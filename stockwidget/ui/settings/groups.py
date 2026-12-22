"""Designer 原生组框的参数绑定、同步及编辑状态；不创建静态布局。"""

from contextlib import ExitStack
import os
import sys

from PySide6.QtCore import QObject, QSignalBlocker, QUrl
from PySide6.QtGui import QColor, QDesktopServices
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QFileDialog,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QSlider,
    QSpinBox,
    QToolTip,
    QWidget,
)

from stockwidget.core.config_store import config_paths
from stockwidget.core.updates import DEVELOPMENT, STABLE
from stockwidget.core.view_options import (
    MAX_TASKBAR_ROWS,
    MAX_TASKBAR_TWO_LINE_ROWS,
    MENUBAR_PAGE_MODES,
    PAGE_MODES,
)
from stockwidget.platform.capabilities import bar_mode_supported, menubar_supported, taskbar_supported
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
        body = self.group.findChild(QWidget, self.group.objectName() + "_body")
        if body is not None:
            self._publish(body=body)

    def _control(self, kind, name):
        control = self.group.findChild(kind, name)
        if control is None:
            raise ValueError(f"settings.ui 缺少控件：{name}")
        return control

    def _value_control(self, key, kind=QSpinBox, widget_name=None):
        control = self._control(kind, widget_name or key)
        control.valueChanged.connect(lambda value: self.source.set_view_options(**{key: value}))
        return control

    def _connect_sync(self):
        self.source.configuration_changed.connect(self.sync)
        self.sync()

    def _bind_radio_group(self, mapping, option_key):
        group = QButtonGroup(self)
        buttons = {}
        for value, name in mapping:
            button = self._control(QRadioButton, name)
            buttons[value] = button
            group.addButton(button)
            button.toggled.connect(
                lambda checked, value=value: checked and self.source.set_view_options(**{option_key: value})
            )
        return buttons

    @staticmethod
    def _select_radio(buttons, value):
        button = buttons.get(value)
        if button is not None:
            button.setChecked(True)

    def sync(self):
        with ExitStack() as stack:
            stack.enter_context(QSignalBlocker(self.group))
            for control in self.group.findChildren(QWidget):
                stack.enter_context(QSignalBlocker(control))
            self._sync()


class UpdateSettings(QObject):
    """只同步更新选项和进度，后台任务的生命周期独立于对话框。"""

    def __init__(self, ui, source, controller):
        super().__init__(ui.gb_update)
        self.ui = ui
        self.source = source
        self.controller = controller
        ui.rb_update_stable.toggled.connect(
            lambda checked: checked and source.set_update_options(channel=STABLE))
        ui.rb_update_development.toggled.connect(
            lambda checked: checked and source.set_update_options(channel=DEVELOPMENT))
        ui.cb_auto_update.toggled.connect(lambda enabled: source.set_update_options(automatic=enabled))
        ui.cb_auto_update_row.setVisible(sys.platform in ("win32", "darwin"))
        if controller is not None:
            controller.changed.connect(self.render)
            ui.btn_update_action.clicked.connect(self._action)
        if controller is None or not controller.supported:
            ui.cb_auto_update.setEnabled(False)
            ui.cb_auto_update_description.setText("自动安装仅适用于已安装的 Windows 和 macOS 发行包。")
        source.configuration_changed.connect(self.sync)
        self.sync()
        self.render()

    def sync(self):
        ui = self.ui
        with QSignalBlocker(ui.rb_update_stable), QSignalBlocker(ui.rb_update_development), QSignalBlocker(ui.cb_auto_update):
            if self.source.update_channel == DEVELOPMENT:
                ui.rb_update_development.setChecked(True)
            else:
                ui.rb_update_stable.setChecked(True)
            ui.cb_auto_update.setChecked(self.source.auto_update)

    def _action(self):
        task = self.controller
        if task.state == "downloading":
            task.cancel()
        elif task.state == "ready":
            task.install()
        else:
            task.start_download()

    def render(self):
        ui, task = self.ui, self.controller
        state = task.state if task else "idle"
        ui.btn_check_update.setEnabled(state not in ("checking", "downloading", "preparing", "ready"))
        ui.btn_check_update.setText("检查中…" if state == "checking" else "检查更新")
        ui.update_channel_row.setEnabled(state != "preparing")
        ui.btn_reset_settings.setEnabled(state != "preparing")
        ui.cb_auto_update_row.setEnabled(state != "preparing")
        ui.update_progress.setVisible(state == "downloading")
        status = {
            "current": "当前已是最新版本。",
            "available": "发现新版本，可查看版本说明。",
            "downloading": "正在验证发布清单…",
            "preparing": "正在准备安装，完成后将自动重启…",
            "ready": "更新包已验证，可以重启安装。",
        }.get(state, "")
        if state == "downloading":
            progress = task.progress
            ui.update_progress.setRange(0, 100 if progress else 0)
            if progress:
                percent = progress.received * 100 // progress.total
                ui.update_progress.setValue(percent)
                status = (f"{progress.source}  ·  {percent}%    "
                          f"{progress.received / 1048576:.1f} / {progress.total / 1048576:.1f} MB"
                          f"    {progress.speed / 1024:.0f} KB/s")
        if task and task.error:
            status = task.error
        ui.label_update_status.setText(status)
        ui.label_update_status.setVisible(bool(status))
        action = {"available": "下载更新", "error": "重新下载", "downloading": "取消下载",
                  "ready": "重启并更新"}.get(state)
        ui.btn_update_action.setVisible(bool(task and task.supported and task.available and action))
        if action:
            ui.btn_update_action.setText(action)


class BarModeSettings(_SettingsGroup):
    """常规页：系统栏（任务栏/菜单栏）模式开关、保留浮窗、拖动启用与程序坞图标。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            enabled=self._control(QCheckBox, "bar_enabled"),
            enabled_title=self._control(QLabel, "bar_enabled_title"),
            enabled_desc=self._control(QLabel, "bar_enabled_description"),
            dual=self._control(QCheckBox, "bar_dual_open"),
            dual_title=self._control(QLabel, "bar_dual_open_title"),
            dual_desc=self._control(QLabel, "bar_dual_open_description"),
            drag_row=self._control(QWidget, "taskbar_drag_enable_row"),
            drag_enable=self._control(QCheckBox, "taskbar_drag_enable"),
            dock_row=self._control(QWidget, "cb_show_dock_icon_row"),
            show_dock_icon=self._control(QCheckBox, "cb_show_dock_icon"),
        )
        self.enabled.toggled.connect(self._on_enabled_toggled)
        self.dual.toggled.connect(self._on_dual_toggled)
        self.drag_enable.toggled.connect(
            lambda checked: source.set_view_options(taskbar_drag_enable=bool(checked))
        )
        self.show_dock_icon.toggled.connect(
            lambda checked: source.set_view_options(show_dock_icon=bool(checked))
        )
        source.taskbar_status_changed.connect(self._refresh_tooltip)
        source.menubar_status_changed.connect(self._refresh_tooltip)
        self._connect_sync()

    def _on_enabled_toggled(self, checked):
        if menubar_supported():
            self.source.set_view_options(menubar_enabled=bool(checked))
        elif taskbar_supported():
            self.source.set_view_options(taskbar_enabled=bool(checked))

    def _on_dual_toggled(self, checked):
        if menubar_supported():
            self.source.set_view_options(menubar_dual_open=bool(checked))
        elif taskbar_supported():
            self.source.set_view_options(taskbar_dual_open=bool(checked))

    def _refresh_tooltip(self, _text=None):
        if menubar_supported():
            self.enabled.setToolTip(self.source.menubar_status)
        elif taskbar_supported():
            self.enabled.setToolTip(self.source.taskbar_status)

    def _sync(self):
        is_mac = menubar_supported()
        is_win = taskbar_supported()
        supported = bar_mode_supported()
        self.group.setVisible(supported)
        if not supported:
            return
        options = self.source.view_options
        if is_mac:
            self.group.setTitle("菜单栏")
            enabled_title = "在菜单栏中显示行情"
            enabled_desc = "在屏幕顶部菜单栏显示行情，点击个股查看图表，点击程序图标或右键打开菜单。"
            dual_title = "开启菜单栏行情时保留浮窗"
            dual_desc = "关闭时，开启菜单栏行情会自动隐藏主浮窗。"
            self.enabled.setChecked(options.menubar_enabled)
            self.dual.setChecked(options.menubar_dual_open)
            self.show_dock_icon.setChecked(options.show_dock_icon)
        else:
            self.group.setTitle("任务栏")
            enabled_title = "在任务栏中显示行情"
            enabled_desc = "将行情嵌入 Windows 任务栏，可沿任务栏左右拖动。"
            dual_title = "开启任务栏行情时保留浮窗"
            dual_desc = "关闭时，开启任务栏行情会自动隐藏主浮窗。"
            self.enabled.setChecked(options.taskbar_enabled)
            self.dual.setChecked(options.taskbar_dual_open)
            self.drag_enable.setChecked(options.taskbar_drag_enable)
        self.enabled_title.setText(enabled_title)
        self.enabled_desc.setText(enabled_desc)
        self.enabled.setText(enabled_title)
        self.enabled.setAccessibleName(enabled_title)
        self.enabled.setAccessibleDescription(enabled_desc)
        self.dual_title.setText(dual_title)
        self.dual_desc.setText(dual_desc)
        self.dual.setText(dual_title)
        self.dual.setAccessibleName(dual_title)
        self.dual.setAccessibleDescription(dual_desc)
        self.drag_row.setVisible(is_win)
        self.dock_row.setVisible(is_mac)
        self._refresh_tooltip()


class PagingSettings(_SettingsGroup):
    """常规页：统一承载浮窗、任务栏（Windows）与菜单栏（macOS）的翻页设置。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            float_mode=self._control(QComboBox, "float_page_mode"),
            float_interval=self._value_control("float_page_interval"),
            float_mode_label=self._control(QLabel, "float_paging_mode_label"),
            float_interval_label=self._control(QLabel, "float_paging_interval_label"),
            taskbar_section=self._control(QWidget, "taskbar_paging_settings"),
            taskbar_sync=self._control(QCheckBox, "taskbar_sync_paging"),
            taskbar_body=self._control(QWidget, "taskbar_paging_settings_body"),
            taskbar_mode=self._control(QComboBox, "taskbar_page_mode"),
            taskbar_interval=self._value_control("taskbar_page_interval"),
            menubar_section=self._control(QWidget, "menubar_paging_settings"),
            menubar_mode=self._control(QComboBox, "menubar_page_mode"),
            menubar_interval=self._value_control("menubar_page_interval"),
        )
        for combo, modes in (
            (self.float_mode, PAGE_MODES),
            (self.taskbar_mode, PAGE_MODES),
            (self.menubar_mode, MENUBAR_PAGE_MODES),
        ):
            for index, (value, _label) in enumerate(modes):
                combo.setItemData(index, value)
        self.float_mode.currentIndexChanged.connect(
            lambda _: self.source.set_view_options(float_page_mode=self.float_mode.currentData())
        )
        self.taskbar_sync.toggled.connect(
            lambda checked: self.source.set_view_options(taskbar_sync_paging=bool(checked))
        )
        self.taskbar_mode.currentIndexChanged.connect(
            lambda _: self.source.set_view_options(taskbar_page_mode=self.taskbar_mode.currentData())
        )
        self.menubar_mode.currentIndexChanged.connect(
            lambda _: self.source.set_view_options(menubar_page_mode=self.menubar_mode.currentData())
        )
        self._connect_sync()

    def _sync(self):
        options = self.source.view_options
        paging_active = options.float_paging_active
        tip = "" if paging_active else "未限制显示数量（当前显示全部自选），无需翻页"
        self.float_mode.setCurrentIndex(max(0, self.float_mode.findData(options.float_page_mode)))
        self.float_interval.setValue(options.float_page_interval)
        for control in (self.float_mode, self.float_mode_label, self.float_interval_label):
            control.setEnabled(paging_active)
            control.setToolTip(tip)
        self.float_interval.setEnabled(paging_active and options.float_page_mode == "auto")
        self.float_interval.setToolTip(tip)

        show_tb = taskbar_supported()
        self.taskbar_section.setVisible(show_tb)
        if show_tb:
            self.taskbar_sync.setChecked(options.taskbar_sync_paging)
            self.taskbar_body.setVisible(not options.taskbar_sync_paging)
            self.taskbar_body.setEnabled(not options.taskbar_sync_paging)
            tb_mode, tb_seconds = options.page_settings("taskbar")
            self.taskbar_mode.setCurrentIndex(max(0, self.taskbar_mode.findData(tb_mode)))
            self.taskbar_interval.setValue(tb_seconds)
            self.taskbar_interval.setEnabled(tb_mode == "auto")

        show_mb = menubar_supported()
        self.menubar_section.setVisible(show_mb)
        if show_mb:
            mb_mode, mb_seconds = options.page_settings("menubar")
            self.menubar_mode.setCurrentIndex(max(0, self.menubar_mode.findData(mb_mode)))
            self.menubar_interval.setValue(mb_seconds)
            self.menubar_interval.setEnabled(mb_mode == "auto")


class FloatLayoutSettings(_SettingsGroup):
    """外观页：主浮窗排列方向、显示数量/矩阵维度、排列顺序、指标方向与双行对齐。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            limit_container=self._control(QWidget, "float_limit_container"),
            limit_enabled=self._control(QCheckBox, "cb_float_limit_enabled"),
            max_items=self._value_control("float_max_items", widget_name="sb_float_max_items"),
            max_items_label=self._control(QLabel, "sb_float_max_items_label"),
            matrix_container=self._control(QWidget, "float_matrix_container"),
            matrix_rows=self._value_control("float_matrix_rows", widget_name="sb_float_matrix_rows"),
            matrix_cols=self._value_control("float_matrix_cols", widget_name="sb_float_matrix_cols"),
            metric_dir_row=self._control(QWidget, "float_metric_dir_row"),
            dual_align_row=self._control(QWidget, "float_dual_align_row"),
        )
        self.layout_buttons = self._bind_radio_group(
            (
                ("vertical", "rb_layout_vertical"),
                ("horizontal", "rb_layout_horizontal"),
                ("matrix", "rb_layout_matrix"),
            ),
            "float_layout_mode",
        )
        self.order_buttons = self._bind_radio_group(
            (("row_major", "rb_matrix_row_major"), ("col_major", "rb_matrix_col_major")),
            "float_matrix_order",
        )
        self.metric_dir_buttons = self._bind_radio_group(
            (("column", "rb_metric_col"), ("row", "rb_metric_row")),
            "float_metric_direction",
        )
        self.dual_align_buttons = self._bind_radio_group(
            (
                ("left", "rb_dual_align_left"),
                ("center", "rb_dual_align_center"),
                ("right", "rb_dual_align_right"),
            ),
            "float_dual_row_align",
        )
        self.limit_enabled.toggled.connect(
            lambda checked: source.set_view_options(float_limit_enabled=bool(checked))
        )
        self._connect_sync()

    def _sync(self):
        options = self.source.view_options
        self._select_radio(self.layout_buttons, options.float_layout_mode)
        self._select_radio(self.order_buttons, options.float_matrix_order)
        self._select_radio(self.metric_dir_buttons, options.float_metric_direction)
        self._select_radio(self.dual_align_buttons, options.float_dual_row_align)

        is_matrix = options.float_layout_mode == "matrix"
        self.limit_container.setVisible(not is_matrix)
        self.matrix_container.setVisible(is_matrix)
        self.limit_enabled.setChecked(options.float_limit_enabled)
        self.max_items.setValue(options.float_max_items)
        self.max_items.setEnabled(options.float_limit_enabled)
        self.max_items_label.setEnabled(options.float_limit_enabled)
        self.matrix_rows.setValue(options.float_matrix_rows)
        self.matrix_cols.setValue(options.float_matrix_cols)

        two_line = options.float_lines == 2
        self.metric_dir_row.setEnabled(not two_line)
        self.metric_dir_row.setToolTip("双行指标模式下不可设置指标方向" if two_line else "")
        self.dual_align_row.setEnabled(two_line)
        self.dual_align_row.setToolTip("" if two_line else "仅双行指标模式下可设置对齐方式")


class TaskbarStyleSettings(_SettingsGroup):
    """外观页：Windows 任务栏外观（始终可见）。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            rows=self._value_control("taskbar_rows"),
            font_size=self._value_control("taskbar_font_size", QSlider),
            font_size_label=self._control(QLabel, "taskbar_font_size_label"),
            color=self._control(QPushButton, "btn_taskbar_color"),
            auto_color=self._control(QCheckBox, "taskbar_auto_color"),
            opacity=self._value_control("taskbar_opacity_pct", QSlider),
            opacity_label=self._control(QLabel, "taskbar_opacity_pct_label"),
        )
        self.font_size.sliderMoved.connect(lambda value: self.font_size_label.setText(f"{value} pt"))
        self.color.clicked.connect(self._pick_color)
        self.auto_color.toggled.connect(lambda value: source.set_view_options(taskbar_auto_color=value))
        self.opacity.sliderMoved.connect(lambda value: self.opacity_label.setText(f"{value}%"))
        source.taskbar_geometry_changed.connect(self.sync)
        self._connect_sync()

    def _pick_color(self):
        color = QColorDialog.getColor(QColor(self.source.view_options.taskbar_color), self.group, "任务栏文字颜色")
        if color.isValid():
            self.source.set_view_options(taskbar_color=color.name())

    def _sync(self):
        supported = taskbar_supported()
        self.group.setVisible(supported)
        if not supported:
            return
        options = self.source.view_options
        max_rows = MAX_TASKBAR_TWO_LINE_ROWS if options.effective_taskbar_lines == 2 else MAX_TASKBAR_ROWS
        self.rows.setMaximum(max_rows)
        self.rows.setValue(min(options.taskbar_rows, max_rows))
        self.rows.setToolTip("双行指标模式下最多显示 2 行" if max_rows == MAX_TASKBAR_TWO_LINE_ROWS else "")
        _font, color, opacity, _unicolor = self.source.get_taskbar_appearance()
        self.font_size.setMaximum(self.source.taskbar_font_size_limit())
        self.font_size.setValue(options.taskbar_font_size)
        self.font_size_label.setText(f"{self.font_size.value()} pt")
        set_color_button(self.color, color, "任务栏文字颜色")
        self.opacity.setValue(opacity)
        self.opacity_label.setText(f"{opacity}%")
        automatic = options.taskbar_auto_color
        self.auto_color.setChecked(automatic)
        self.color.setEnabled(not automatic)


class MenuBarStyleSettings(_SettingsGroup):
    """外观页：macOS 菜单栏外观（始终可见）。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            max_items=self._value_control("menubar_max_items"),
            font_size=self._value_control("menubar_font_size", QSlider),
            font_size_label=self._control(QLabel, "menubar_font_size_label"),
            color=self._control(QPushButton, "btn_menubar_color"),
            auto_color=self._control(QCheckBox, "menubar_auto_color"),
            opacity=self._value_control("menubar_opacity_pct", QSlider),
            opacity_label=self._control(QLabel, "menubar_opacity_pct_label"),
            item_spacing=self._value_control("menubar_item_spacing", QSlider),
            item_spacing_label=self._control(QLabel, "menubar_item_spacing_label"),
        )
        self.font_size.sliderMoved.connect(lambda value: self.font_size_label.setText(f"{value} pt"))
        self.color.clicked.connect(self._pick_color)
        self.auto_color.toggled.connect(lambda value: source.set_view_options(menubar_auto_color=value))
        self.opacity.sliderMoved.connect(lambda value: self.opacity_label.setText(f"{value}%"))
        self.item_spacing.sliderMoved.connect(lambda value: self.item_spacing_label.setText(f"{value} px"))
        source.menubar_geometry_changed.connect(self.sync)
        self._connect_sync()

    def _pick_color(self):
        color = QColorDialog.getColor(QColor(self.source.view_options.menubar_color), self.group, "菜单栏文字颜色")
        if color.isValid():
            self.source.set_view_options(menubar_color=color.name())

    def _sync(self):
        supported = menubar_supported()
        self.group.setVisible(supported)
        if not supported:
            return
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
        automatic = options.menubar_auto_color
        self.auto_color.setChecked(automatic)
        self.color.setEnabled(not automatic)


class DataDirectorySettings(_SettingsGroup):
    def bind(self, source, app):
        super().bind(source)
        self.app = app
        self._publish(
            path=self._control(QLineEdit, "data_directory"),
            status=self._control(QLabel, "data_directory_status"),
            choose=self._control(QPushButton, "btn_data_directory"),
            open=self._control(QPushButton, "btn_open_cache_dir"),
            clear=self._control(QPushButton, "btn_clear_cache"),
        )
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
            QMessageBox.warning(
                self.group,
                "目录切换失败",
                "无法复制数据或保存目录选择。请检查权限、可用空间及目录是否正在使用，或选择其他文件夹。原目录保持不变。",
            )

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
