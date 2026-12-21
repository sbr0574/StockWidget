"""Designer 原生组框的参数绑定、同步及编辑状态；不创建静态布局。"""

from contextlib import ExitStack
import os
import sys

from PySide6.QtCore import QObject, QSignalBlocker, QUrl
from PySide6.QtGui import QColor, QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QFileDialog,
    QGroupBox,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSlider,
    QSpinBox,
    QToolTip,
    QWidget,
)

from stockwidget.core.config_store import config_paths
from stockwidget.core.view_options import MENUBAR_PAGE_MODES, PAGE_MODES
from stockwidget.platform.capabilities import menubar_supported, taskbar_supported
from stockwidget.ui.controls.metrics import MetricPoolWidget
from stockwidget.ui.controls.style import set_color_button


class _SettingsGroup(QObject):
    """Bind Designer controls without creating or replacing their layouts."""

    def __init__(self, group):
        super().__init__(group)
        self.group = group

    def _publish(self, **controls):
        for name, control in controls.items():
            setattr(self, name, control)
            setattr(self.group, name, control)

    def bind(self, source):
        self.source = source
        self._publish(body=self._control(QWidget, self.group.objectName() + "_body"))

    def _control(self, kind, name):
        control = self.group.findChild(kind, name)
        if control is None:
            raise ValueError(f"settings.ui 缺少控件：{name}")
        return control

    def _value_control(self, key, kind=QSpinBox):
        control = self._control(kind, key)
        control.valueChanged.connect(lambda value: self.source.set_view_options(**{key: value}))
        return control

    def _connect_sync(self):
        self.source.configuration_changed.connect(self.sync)
        self.sync()

    def _page_controls(self, prefix):
        self._publish(mode=self._control(QComboBox, f"{prefix}_page_mode"))
        for index, (value, _label) in enumerate(PAGE_MODES):
            self.mode.setItemData(index, value)
        self.mode.currentIndexChanged.connect(
            lambda _: self.source.set_view_options(**{f"{prefix}_page_mode": self.mode.currentData()}))
        self._publish(interval=self._value_control(f"{prefix}_page_interval"))

    def sync(self):
        with ExitStack() as stack:
            stack.enter_context(QSignalBlocker(self.group))
            for control in self.group.findChildren(QWidget):
                stack.enter_context(QSignalBlocker(control))
            self._sync()


class _SyncedGroup(_SettingsGroup):
    def _connect_sync(self):
        # TaskbarSettings owns source subscriptions and refreshes all children.
        # Child groups only own their controls.
        self.sync()

    def bind(self, source, key):
        super().bind(source)
        self.sync_key = key
        self._publish(sync_toggle=self._control(QCheckBox, key))
        self.sync_toggle.toggled.connect(lambda checked: source.set_view_options(**{key: checked}))

    def _sync_switch(self):
        checked = getattr(self.source.view_options, self.sync_key)
        self.sync_toggle.setChecked(checked)
        self.body.setVisible(not checked)
        self.body.setEnabled(not checked)


class FloatRowSettings(_SettingsGroup):
    def bind(self, source):
        super().bind(source)
        self.group.toggled.connect(lambda value: source.set_view_options(float_paging_enabled=value))
        self._publish(rows=self._value_control("float_max_rows"))
        self._publish(paging=self._control(QCheckBox, "float_paging_enabled"),
                      paging_body=self._control(QWidget, "float_paging_settings_body"),
                      auto=self._control(QCheckBox, "float_page_mode"),
                      interval=self._value_control("float_page_interval"))
        self.paging.toggled.connect(self._set_page_mode)
        self.auto.toggled.connect(self._set_page_mode)
        self._connect_sync()

    def _set_page_mode(self, _checked):
        mode = "auto" if self.auto.isChecked() else "manual"
        self.source.set_view_options(float_page_mode=mode if self.paging.isChecked() else "first")

    def _sync(self):
        options = self.source.view_options
        self.group.setChecked(options.float_paging_enabled)
        self.body.setEnabled(options.float_paging_enabled)
        self.rows.setValue(options.float_max_rows)
        paging = options.float_page_mode != "first"
        self.paging.setChecked(paging)
        self.paging_body.setVisible(paging)
        self.paging_body.setEnabled(paging)
        self.auto.setChecked(options.float_page_mode == "auto")
        self.interval.setValue(options.float_page_interval)
        self.interval.setEnabled(options.float_page_mode == "auto")


class TaskbarMetricSettings(_SyncedGroup):
    def bind(self, source):
        super().bind(source, "taskbar_sync_metrics")
        self._publish(metric_pool=self._control(MetricPoolWidget, "taskbar_metric_pool"))
        self.metric_pool.visible_metrics_changed.connect(self._metrics_changed)
        self._connect_sync()

    def _metrics_changed(self, metrics):
        if not self.source.view_options.taskbar_sync_metrics:
            self.source.set_view_options(taskbar_metrics=metrics)

    def _sync(self):
        self._sync_switch()
        self.metric_pool.set_visible_metrics(self.source.get_surface_metrics("taskbar"))


class TaskbarStyleSettings(_SettingsGroup):
    def bind(self, source):
        super().bind(source)
        self._publish(font_size=self._value_control("taskbar_font_size", QSlider),
                      font_size_label=self._control(QLabel, "taskbar_font_size_label"))
        self.font_size.sliderMoved.connect(lambda value: self.font_size_label.setText(f"{value} pt"))
        self._publish(color=self._control(QPushButton, "btn_taskbar_color"))
        self.color.clicked.connect(self._pick_color)
        self._publish(auto_color=self._control(QCheckBox, "taskbar_auto_color"))
        self.auto_color.toggled.connect(lambda value: source.set_view_options(taskbar_auto_color=value))
        self._publish(opacity=self._value_control("taskbar_opacity_pct", QSlider),
                      opacity_label=self._control(QLabel, "taskbar_opacity_pct_label"))
        self.opacity.sliderMoved.connect(lambda value: self.opacity_label.setText(f"{value}%"))
        self.sync()

    def _pick_color(self):
        color = QColorDialog.getColor(QColor(self.source.view_options.taskbar_color), self.group, "任务栏文字颜色")
        if color.isValid():
            self.source.set_view_options(taskbar_color=color.name())

    def _sync(self):
        _font, color, opacity, _unicolor = self.source.get_taskbar_appearance()
        self.font_size.setMaximum(self.source.taskbar_font_size_limit())
        self.font_size.setValue(self.source.view_options.taskbar_font_size)
        self.font_size_label.setText(f"{self.font_size.value()} pt")
        set_color_button(self.color, color, "任务栏文字颜色")
        self.opacity.setValue(opacity)
        self.opacity_label.setText(f"{opacity}%")
        automatic = self.source.view_options.taskbar_auto_color
        self.auto_color.setChecked(automatic)
        self.color.setEnabled(not automatic)


class DataDirectorySettings(_SettingsGroup):
    def bind(self, source, app):
        super().bind(source)
        self.app = app
        self._publish(path=self._control(QLineEdit, "data_directory"),
                      status=self._control(QLabel, "data_directory_status"),
                      choose=self._control(QPushButton, "btn_data_directory"),
                      open=self._control(QPushButton, "btn_open_cache_dir"),
                      clear=self._control(QPushButton, "btn_clear_cache"))
        self.choose.setEnabled(app is not None)
        self.choose.clicked.connect(self._choose_directory)
        self.open.clicked.connect(self._open_directory)
        self.clear.clicked.connect(self._clear_cache)
        if app is not None:
            app.save_state_changed.connect(self.sync)
        self.sync()

    def _sync(self):
        pending = self.app.pending_data_directory if self.app is not None else None
        self.path.setText(pending or config_paths())
        error = self.app.save_error if self.app is not None else ""
        self.status.setText(error or ("目录已复制，重启后使用新位置。重启前的缓存仍保存在原目录。" if pending else ""))
        self.status.setVisible(bool(self.status.text()))

    def _choose_directory(self):
        path = QFileDialog.getExistingDirectory(self.group, "选择数据目录", self.path.text())
        if not path:
            return
        try:
            self.app.change_data_directory(path)
        except OSError:
            QMessageBox.warning(self.group, "目录切换失败", "无法复制数据或保存目录选择。请检查权限、可用空间及目录是否正在使用，或选择其他文件夹。原目录保持不变。")

    @staticmethod
    def _tooltip(button, message):
        QToolTip.showText(button.mapToGlobal(button.rect().center()), message, button)

    def _open_directory(self):
        path = config_paths()
        try:
            os.makedirs(path, exist_ok=True)
            opened = QDesktopServices.openUrl(QUrl.fromLocalFile(path))
        except OSError:
            opened = False
        if not opened:
            self._tooltip(self.open, "无法打开程序数据目录，请检查目录权限。")

    def _clear_cache(self):
        cleared = self.app.clear_history_cache() if self.app is not None else self.source.history.clear_cache()
        message = "已清理图表缓存。" if cleared else "部分图表缓存未能清理，请稍后重试。"
        self._tooltip(self.clear, message)


class TaskbarPagingSettings(_SyncedGroup):
    def bind(self, source):
        super().bind(source, "taskbar_sync_paging")
        self._page_controls("taskbar")
        self._connect_sync()

    def _sync(self):
        self._sync_switch()
        mode, seconds = self.source.view_options.page_settings("taskbar")
        self.mode.setCurrentIndex(self.mode.findData(mode))
        self.interval.setValue(seconds)
        self.interval.setEnabled(mode == "auto")


class FloatSplitSettings(_SettingsGroup):
    def bind(self, source):
        super().bind(source)
        self.group.toggled.connect(lambda value: source.set_view_options(float_split_enabled=value))
        self._publish(separator=self._control(QCheckBox, "float_split_separator"))
        self.separator.toggled.connect(lambda value: source.set_view_options(float_split_separator=value))
        self._connect_sync()

    def _sync(self):
        options = self.source.view_options
        self.group.setChecked(options.float_split_enabled)
        self.body.setEnabled(options.float_split_enabled)
        self.separator.setChecked(options.float_split_separator)


class TaskbarSplitSettings(_SyncedGroup):
    def bind(self, source):
        super().bind(source, "taskbar_sync_split")
        self._publish(enabled=self._control(QCheckBox, "taskbar_split_enabled"),
                      separator=self._control(QCheckBox, "taskbar_split_separator"))
        self.enabled.toggled.connect(lambda value: source.set_view_options(taskbar_split_enabled=value))
        self.separator.toggled.connect(lambda value: source.set_view_options(taskbar_split_separator=value))
        self._connect_sync()

    def _sync(self):
        self._sync_switch()
        enabled, separator = self.source.view_options.split_settings("taskbar")
        self.enabled.setChecked(enabled)
        self.separator.setChecked(separator)
        self.separator.setEnabled(enabled)


class TaskbarSettings(_SettingsGroup):
    def bind(self, source):
        super().bind(source)
        self._publish(enabled=self._control(QCheckBox, "taskbar_enabled"),
                      dual=self._control(QCheckBox, "taskbar_dual_open"))
        self.dual.toggled.connect(lambda value: source.set_view_options(taskbar_dual_open=value))
        self._publish(rows=self._value_control("taskbar_rows"))
        self.bindings = []
        for name, kind in (("metrics", TaskbarMetricSettings), ("style", TaskbarStyleSettings),
                           ("paging", TaskbarPagingSettings), ("split", TaskbarSplitSettings)):
            object_name = "taskbar_metric_settings" if name == "metrics" else f"taskbar_{name}_settings"
            group = self._control(QGroupBox, object_name)
            self._publish(**{name: group})
            binding = kind(group)
            binding.bind(source)
            self.bindings.append(binding)
        self._publish(metric_pool=self.metrics.metric_pool)
        self.enabled.toggled.connect(lambda value: source.set_view_options(taskbar_enabled=value))
        source.taskbar_status_changed.connect(self.enabled.setToolTip)
        source.taskbar_geometry_changed.connect(self.sync)
        self._connect_sync()

    def _sync(self):
        source = self.source
        self.enabled.setChecked(source.view_options.taskbar_enabled)
        self.body.setVisible(source.view_options.taskbar_enabled)
        self.body.setEnabled(source.view_options.taskbar_enabled)
        self.dual.setChecked(source.view_options.taskbar_dual_open)
        self.rows.setValue(source.view_options.taskbar_rows)
        self.group.setEnabled(taskbar_supported())
        self.enabled.setToolTip(source.taskbar_status)
        for binding in self.bindings:
            binding.sync()


class MenuBarMetricSettings(_SyncedGroup):
    def bind(self, source):
        super().bind(source, "menubar_sync_metrics")
        self._publish(
            two_lines=self._control(QCheckBox, "menubar_two_lines"),
            metric_pool=self._control(MetricPoolWidget, "menubar_metric_pool"),
        )
        self.two_lines.toggled.connect(
            lambda checked: source.set_view_options(menubar_lines=2 if checked else 1)
        )
        self.metric_pool.visible_metrics_changed.connect(self._metrics_changed)
        self.metric_pool.metric_rows_changed.connect(self._metric_rows_changed)
        self._connect_sync()

    def _metrics_changed(self, metrics):
        options = self.source.view_options
        if not options.menubar_sync_metrics and options.menubar_lines < 2:
            self.source.set_view_options(menubar_metrics=metrics)

    def _metric_rows_changed(self, top_metrics, bottom_metrics):
        options = self.source.view_options
        if not options.menubar_sync_metrics and options.menubar_lines == 2:
            self.source.set_view_options(
                menubar_top_metrics=top_metrics,
                menubar_bottom_metrics=bottom_metrics,
            )

    def _sync(self):
        self._sync_switch()
        options = self.source.view_options
        two_row = not options.menubar_sync_metrics and options.menubar_lines == 2
        self.two_lines.setChecked(options.menubar_lines == 2)
        self.metric_pool.set_two_row_mode(two_row)
        if two_row:
            self.metric_pool.set_metric_rows(options.menubar_top_metrics, options.menubar_bottom_metrics)
        else:
            self.metric_pool.set_visible_metrics(self.source.get_surface_metrics("menubar"))


class MenuBarStyleSettings(_SettingsGroup):
    def bind(self, source):
        super().bind(source)
        self._publish(max_items=self._value_control("menubar_max_items"))
        self._publish(
            font_size=self._value_control("menubar_font_size", QSlider),
            font_size_label=self._control(QLabel, "menubar_font_size_label"),
        )
        self.font_size.sliderMoved.connect(lambda value: self.font_size_label.setText(f"{value} pt"))
        self._publish(color=self._control(QPushButton, "btn_menubar_color"))
        self.color.clicked.connect(self._pick_color)
        self._publish(auto_color=self._control(QCheckBox, "menubar_auto_color"))
        self.auto_color.toggled.connect(lambda value: source.set_view_options(menubar_auto_color=value))
        self._publish(
            opacity=self._value_control("menubar_opacity_pct", QSlider),
            opacity_label=self._control(QLabel, "menubar_opacity_pct_label"),
        )
        self.opacity.sliderMoved.connect(lambda value: self.opacity_label.setText(f"{value}%"))
        self._publish(
            item_spacing=self._value_control("menubar_item_spacing", QSlider),
            item_spacing_label=self._control(QLabel, "menubar_item_spacing_label"),
        )
        self.item_spacing.sliderMoved.connect(lambda value: self.item_spacing_label.setText(f"{value} px"))
        self._publish(show_separator=self._control(QCheckBox, "menubar_show_separator"))
        self.show_separator.toggled.connect(lambda value: source.set_view_options(menubar_show_separator=value))
        self.sync()

    def _pick_color(self):
        color = QColorDialog.getColor(QColor(self.source.view_options.menubar_color), self.group, "菜单栏文字颜色")
        if color.isValid():
            self.source.set_view_options(menubar_color=color.name())

    def _sync(self):
        options = self.source.view_options
        _font, color, opacity, _unicolor = self.source.get_menubar_appearance()
        self.max_items.setValue(options.menubar_max_items)
        self.font_size.setMaximum(self.source.menubar_font_size_limit())
        self.font_size.setValue(options.menubar_font_size)
        self.font_size_label.setText(f"{self.font_size.value()} pt")
        set_color_button(self.color, color, "菜单栏文字颜色")
        self.opacity.setValue(opacity)
        self.opacity_label.setText(f"{opacity}%")
        self.item_spacing.setValue(options.menubar_item_spacing)
        self.item_spacing_label.setText(f"{options.menubar_item_spacing} px")
        self.show_separator.setChecked(options.menubar_show_separator)
        automatic = options.menubar_auto_color
        self.auto_color.setChecked(automatic)
        self.color.setEnabled(not automatic)


class MenuBarPagingSettings(_SettingsGroup):
    def bind(self, source):
        super().bind(source)
        self._publish(mode=self._control(QComboBox, "menubar_page_mode"))
        for index, (value, _label) in enumerate(MENUBAR_PAGE_MODES):
            self.mode.setItemData(index, value)
        self.mode.currentIndexChanged.connect(
            lambda _: self.source.set_view_options(menubar_page_mode=self.mode.currentData())
        )
        self._publish(interval=self._value_control("menubar_page_interval"))
        self.sync()

    def _sync(self):
        mode, seconds = self.source.view_options.page_settings("menubar")
        self.mode.setCurrentIndex(max(0, self.mode.findData(mode)))
        self.interval.setValue(seconds)
        self.interval.setEnabled(mode == "auto")


class MenuBarSettings(_SettingsGroup):
    def bind(self, source):
        super().bind(source)
        self._publish(
            enabled=self._control(QCheckBox, "menubar_enabled"),
            dual=self._control(QCheckBox, "menubar_dual_open"),
        )
        self.dual.toggled.connect(lambda value: source.set_view_options(menubar_dual_open=value))
        self.bindings = []
        for name, kind in (
            ("style", MenuBarStyleSettings),
            ("metrics", MenuBarMetricSettings),
            ("paging", MenuBarPagingSettings),
        ):
            object_name = "menubar_metric_settings" if name == "metrics" else f"menubar_{name}_settings"
            group = self._control(QGroupBox, object_name)
            self._publish(**{name: group})
            binding = kind(group)
            binding.bind(source)
            self.bindings.append(binding)
        self._publish(metric_pool=self.metrics.metric_pool)
        self.enabled.toggled.connect(lambda value: source.set_view_options(menubar_enabled=value))
        source.menubar_status_changed.connect(self.enabled.setToolTip)
        source.menubar_geometry_changed.connect(self.sync)
        self._connect_sync()

    def _sync(self):
        source = self.source
        self.enabled.setChecked(source.view_options.menubar_enabled)
        self.body.setVisible(source.view_options.menubar_enabled)
        self.body.setEnabled(source.view_options.menubar_enabled)
        self.dual.setChecked(source.view_options.menubar_dual_open)
        self.group.setEnabled(menubar_supported())
        self.enabled.setToolTip(source.menubar_status)
        for binding in self.bindings:
            binding.sync()
