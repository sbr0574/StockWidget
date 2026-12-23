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

from stockwidget.core.config_store import (
    config_paths, directory_size_bytes, format_byte_size, history_cache_dir,
)
from stockwidget.core.updates import DEVELOPMENT, STABLE
from stockwidget.core.view_options import (
    MAX_TASKBAR_ROWS,
    MAX_TASKBAR_TWO_LINE_ROWS,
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
        ui.cb_auto_download.toggled.connect(
            lambda enabled: source.set_update_options(auto_download=enabled))
        ui.cb_auto_install.toggled.connect(
            lambda enabled: source.set_update_options(auto_install=enabled))
        show_auto_rows = sys.platform in ("win32", "darwin")
        ui.cb_auto_download_row.setVisible(show_auto_rows)
        ui.cb_auto_install_row.setVisible(show_auto_rows)
        if controller is not None:
            controller.changed.connect(self.render)
            ui.btn_update_action.clicked.connect(self._action)
        source.configuration_changed.connect(self.sync)
        self.sync()
        self.render()

    def _sync_auto_install_enabled(self):
        ui, task = self.ui, self.controller
        state = task.state if task else "idle"
        supported = bool(task is not None and task.supported)
        dl_on = bool(self.source.auto_download_update)
        unsupported_tip = "仅适用于已安装的 Windows 和 macOS 发行包。"
        ui.cb_auto_download.setEnabled(supported and state != "preparing")
        ui.cb_auto_download.setToolTip("" if supported else unsupported_tip)
        ui.cb_auto_install.setEnabled(supported and dl_on and state != "preparing")
        if not supported:
            ui.cb_auto_install.setToolTip(unsupported_tip)
        elif not dl_on:
            ui.cb_auto_install.setToolTip("需先开启“自动下载更新”")
        else:
            ui.cb_auto_install.setToolTip("")

    def sync(self):
        ui = self.ui
        with (
            QSignalBlocker(ui.rb_update_stable),
            QSignalBlocker(ui.rb_update_development),
            QSignalBlocker(ui.cb_auto_download),
            QSignalBlocker(ui.cb_auto_install),
        ):
            if self.source.update_channel == DEVELOPMENT:
                ui.rb_update_development.setChecked(True)
            else:
                ui.rb_update_stable.setChecked(True)
            dl_on = bool(self.source.auto_download_update)
            inst_on = dl_on and bool(self.source.auto_install_update)
            ui.cb_auto_download.setChecked(dl_on)
            ui.cb_auto_install.setChecked(inst_on)
        self._sync_auto_install_enabled()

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
        ui.btn_manual_download.setEnabled(state != "preparing")
        ui.update_channel_row.setEnabled(state != "preparing")
        ui.btn_reset_settings.setEnabled(state != "preparing")
        ui.cb_auto_download_row.setEnabled(state != "preparing")
        ui.cb_auto_install_row.setEnabled(state != "preparing")
        self._sync_auto_install_enabled()
        ui.update_progress.setVisible(state == "downloading")
        status = {
            "downloading": "正在验证发布清单…",
            "preparing": "正在准备安装，完成后将自动重启…",
            "ready": "更新包已下载完成，可点击“立即更新”重启安装，或在下次启动时自动安装。",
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
        if task and task.error and state == "error" and task.available:
            status = task.error
        elif task and task.error and state == "ready":
            status = task.error
        ui.label_update_status.setText(status)
        ui.label_update_status.setVisible(bool(status))
        action = {"available": "下载更新", "error": "重新下载", "downloading": "取消下载",
                  "ready": "立即更新"}.get(state)
        show_action = bool(task and task.supported and task.available and action)
        ui.btn_update_action.setVisible(show_action)
        if action:
            ui.btn_update_action.setText(action)
        ui.update_status_row.setVisible(bool(status) or show_action)


class BarModeSettings(_SettingsGroup):
    """数据与显示页“行情数据”组内：系统栏（任务栏/菜单栏）模式开关、保留浮窗与拖动启用。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            enabled_row=self._control(QWidget, "bar_enabled_row"),
            enabled=self._control(QCheckBox, "bar_enabled"),
            enabled_title=self._control(QLabel, "bar_enabled_title"),
            dual_row=self._control(QWidget, "bar_dual_open_row"),
            dual=self._control(QCheckBox, "bar_dual_open"),
            dual_title=self._control(QLabel, "bar_dual_open_title"),
            drag_row=self._control(QWidget, "taskbar_drag_enable_row"),
            drag_enable=self._control(QCheckBox, "taskbar_drag_enable"),
        )
        self.enabled.toggled.connect(self._on_enabled_toggled)
        self.dual.toggled.connect(self._on_dual_toggled)
        self.drag_enable.toggled.connect(
            lambda checked: source.set_view_options(taskbar_drag_enable=bool(checked))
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
        self.enabled_row.setVisible(supported)
        self.dual_row.setVisible(supported)
        self.drag_row.setVisible(is_win)
        if not supported:
            return
        options = self.source.view_options
        if is_mac:
            enabled_title = "在菜单栏中显示行情"
            dual_title = "开启菜单栏行情时保留浮窗"
            self.enabled.setChecked(options.menubar_enabled)
            self.dual.setChecked(options.menubar_dual_open)
        else:
            enabled_title = "在任务栏中显示行情"
            dual_title = "开启任务栏行情时保留浮窗"
            self.enabled.setChecked(options.taskbar_enabled)
            self.dual.setChecked(options.taskbar_dual_open)
            self.drag_enable.setChecked(options.taskbar_drag_enable)
        self.enabled_title.setText(enabled_title)
        self.enabled.setText(enabled_title)
        self.enabled.setAccessibleName(enabled_title)
        self.dual_title.setText(dual_title)
        self.dual.setText(dual_title)
        self.dual.setAccessibleName(dual_title)
        self._refresh_tooltip()


class PagingSettings(_SettingsGroup):
    """数据与显示页“布局与翻页”组：统一承载浮窗、任务栏与菜单栏翻页设置及共用间隔滑块。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            float_mode_row=self._control(QWidget, "float_paging_settings"),
            float_mode_label=self._control(QLabel, "float_paging_mode_label"),
            menubar_section=self._control(QWidget, "menubar_paging_settings"),
            taskbar_section=self._control(QWidget, "taskbar_paging_settings"),
            taskbar_sync=self._control(QCheckBox, "taskbar_sync_paging"),
            taskbar_body=self._control(QWidget, "taskbar_paging_settings_body"),
            interval_row=self._control(QWidget, "page_interval_row"),
            interval=self._control(QSlider, "slider_page_interval"),
            interval_label=self._control(QLabel, "label_page_interval"),
        )
        self.float_page_buttons = self._bind_radio_group(
            (
                ("first", "rb_float_page_first"),
                ("manual", "rb_float_page_manual"),
                ("auto", "rb_float_page_auto"),
            ),
            "float_page_mode",
        )
        self.menubar_page_buttons = self._bind_radio_group(
            (
                ("first", "rb_menubar_page_first"),
                ("manual", "rb_menubar_page_manual"),
                ("auto", "rb_menubar_page_auto"),
            ),
            "menubar_page_mode",
        )
        self.taskbar_page_buttons = self._bind_radio_group(
            (
                ("first", "rb_taskbar_page_first"),
                ("manual", "rb_taskbar_page_manual"),
                ("auto", "rb_taskbar_page_auto"),
            ),
            "taskbar_page_mode",
        )
        self.taskbar_sync.toggled.connect(
            lambda checked: self.source.set_view_options(taskbar_sync_paging=bool(checked))
        )
        self.interval.valueChanged.connect(self._on_interval_changed)
        self.interval.sliderMoved.connect(lambda value: self.interval_label.setText(f"{value} 秒"))
        self._connect_sync()

    def _on_interval_changed(self, value: int):
        self.interval_label.setText(f"{value} 秒")
        self.source.set_view_options(
            float_page_interval=value,
            menubar_page_interval=value,
            taskbar_page_interval=value,
        )

    def _sync(self):
        options = self.source.view_options
        paging_active = options.float_paging_active
        tip = "" if paging_active else "未限制显示数量（当前显示全部自选），无需翻页"
        self._select_radio(self.float_page_buttons, options.float_page_mode)
        self.float_mode_label.setEnabled(paging_active)
        self.float_mode_label.setToolTip(tip)
        for button in self.float_page_buttons.values():
            button.setEnabled(paging_active)
            button.setToolTip(tip)

        show_tb = taskbar_supported()
        self.taskbar_section.setVisible(show_tb)
        tb_auto = False
        if show_tb:
            self.taskbar_sync.setChecked(options.taskbar_sync_paging)
            self.taskbar_body.setVisible(not options.taskbar_sync_paging)
            self.taskbar_body.setEnabled(not options.taskbar_sync_paging)
            tb_mode, _tb_seconds = options.page_settings("taskbar")
            self._select_radio(self.taskbar_page_buttons, tb_mode)
            tb_auto = tb_mode == "auto"

        show_mb = menubar_supported()
        self.menubar_section.setVisible(show_mb)
        mb_auto = False
        if show_mb:
            mb_mode, _mb_seconds = options.page_settings("menubar")
            self._select_radio(self.menubar_page_buttons, mb_mode)
            mb_auto = mb_mode == "auto"

        float_auto = paging_active and options.float_page_mode == "auto"
        any_auto = float_auto or mb_auto or tb_auto
        if not self.interval.isSliderDown():
            self.interval.setValue(options.float_page_interval)
            self.interval_label.setText(f"{options.float_page_interval} 秒")
        self.interval_row.setEnabled(any_auto)
        self.interval_row.setToolTip("" if any_auto else "选择“自动翻页”后可调整翻页间隔")


class FloatLayoutSettings(_SettingsGroup):
    """数据与显示页：主浮窗排列、行/列间距、系统栏数量/行数限制、指标方向与分隔线。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            limit_container=self._control(QWidget, "float_limit_container"),
            limit_enabled=self._control(QCheckBox, "cb_float_limit_enabled"),
            max_items=self._value_control("float_max_items", widget_name="sb_float_max_items"),
            matrix_container=self._control(QWidget, "float_matrix_container"),
            matrix_rows=self._value_control("float_matrix_rows", widget_name="sb_float_matrix_rows"),
            matrix_cols=self._value_control("float_matrix_cols", widget_name="sb_float_matrix_cols"),
            metric_dir_row=self._control(QWidget, "float_metric_dir_row"),
            col_spacing=self._value_control("menubar_item_spacing", QSlider),
            col_spacing_label=self._control(QLabel, "menubar_item_spacing_label"),
            menubar_max_items_row=self._control(QWidget, "menubar_max_items_row"),
            menubar_max_items=self._value_control("menubar_max_items"),
            taskbar_rows_row=self._control(QWidget, "taskbar_rows_row"),
            taskbar_rows=self._value_control("taskbar_rows"),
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
        self.limit_enabled.toggled.connect(
            lambda checked: source.set_view_options(float_limit_enabled=bool(checked))
        )
        self.col_spacing.sliderMoved.connect(
            lambda value: self.col_spacing_label.setText(f"{value} px")
        )
        self._connect_sync()

    def _sync(self):
        options = self.source.view_options
        self._select_radio(self.layout_buttons, options.float_layout_mode)
        self._select_radio(self.order_buttons, options.float_matrix_order)
        self._select_radio(self.metric_dir_buttons, options.float_metric_direction)
        self.metric_dir_row.setEnabled(True)
        self.metric_dir_row.setToolTip(
            "双行/双列模式下：横向 = 上下双行，纵向 = 左右双列"
            if options.float_lines == 2 else ""
        )

        is_matrix = options.float_layout_mode == "matrix"
        self.limit_container.setVisible(not is_matrix)
        self.matrix_container.setVisible(is_matrix)
        self.limit_enabled.setChecked(options.float_limit_enabled)
        self.max_items.setValue(options.float_max_items)
        self.max_items.setEnabled(options.float_limit_enabled)
        self.matrix_rows.setValue(options.float_matrix_rows)
        self.matrix_cols.setValue(options.float_matrix_cols)

        if not self.col_spacing.isSliderDown():
            self.col_spacing.setValue(options.menubar_item_spacing)
            self.col_spacing_label.setText(f"{options.menubar_item_spacing} px")

        show_mb = menubar_supported()
        self.menubar_max_items_row.setVisible(show_mb)
        if show_mb:
            self.menubar_max_items.setValue(options.menubar_max_items)

        show_tb = taskbar_supported()
        self.taskbar_rows_row.setVisible(show_tb)
        if show_tb:
            max_rows = MAX_TASKBAR_TWO_LINE_ROWS if options.effective_taskbar_lines == 2 else MAX_TASKBAR_ROWS
            self.taskbar_rows.setMaximum(max_rows)
            self.taskbar_rows.setValue(min(options.taskbar_rows, max_rows))
            self.taskbar_rows.setToolTip("双行指标模式下最多显示 2 行" if max_rows == MAX_TASKBAR_TWO_LINE_ROWS else "")


class BarAppearanceSettings(QObject):
    """外观页：绑定嵌入在文字/背景组内的 macOS 菜单栏与 Windows 任务栏样式行。"""

    def __init__(self, ui, source):
        super().__init__(ui.gb_text)
        self.ui = ui
        self.source = source
        self.menubar_font_size_row = ui.menubar_font_size_row
        self.menubar_font_size = ui.menubar_font_size
        self.menubar_font_size_label = ui.menubar_font_size_label
        self.menubar_auto_color = ui.menubar_auto_color
        self.btn_menubar_color_row = ui.btn_menubar_color_row
        self.btn_menubar_color = ui.btn_menubar_color
        self.menubar_opacity_row = ui.menubar_opacity_row
        self.menubar_opacity_pct = ui.menubar_opacity_pct
        self.menubar_opacity_pct_label = ui.menubar_opacity_pct_label

        self.taskbar_font_size_row = ui.taskbar_font_size_row
        self.taskbar_font_size = ui.taskbar_font_size
        self.taskbar_font_size_label = ui.taskbar_font_size_label
        self.taskbar_auto_color = ui.taskbar_auto_color
        self.btn_taskbar_color_row = ui.btn_taskbar_color_row
        self.btn_taskbar_color = ui.btn_taskbar_color
        self.taskbar_opacity_row = ui.taskbar_opacity_row
        self.taskbar_opacity_pct = ui.taskbar_opacity_pct
        self.taskbar_opacity_pct_label = ui.taskbar_opacity_pct_label

        self.menubar_font_size.valueChanged.connect(lambda v: source.set_view_options(menubar_font_size=v))
        self.menubar_font_size.sliderMoved.connect(lambda v: self.menubar_font_size_label.setText(f"{v} pt"))
        self.menubar_auto_color.toggled.connect(lambda v: source.set_view_options(menubar_auto_color=v))
        self.btn_menubar_color.clicked.connect(self._pick_menubar_color)
        self.menubar_opacity_pct.valueChanged.connect(lambda v: source.set_view_options(menubar_opacity_pct=v))
        self.menubar_opacity_pct.sliderMoved.connect(lambda v: self.menubar_opacity_pct_label.setText(f"{v}%"))

        self.taskbar_font_size.valueChanged.connect(lambda v: source.set_view_options(taskbar_font_size=v))
        self.taskbar_font_size.sliderMoved.connect(lambda v: self.taskbar_font_size_label.setText(f"{v} pt"))
        self.taskbar_auto_color.toggled.connect(lambda v: source.set_view_options(taskbar_auto_color=v))
        self.btn_taskbar_color.clicked.connect(self._pick_taskbar_color)
        self.taskbar_opacity_pct.valueChanged.connect(lambda v: source.set_view_options(taskbar_opacity_pct=v))
        self.taskbar_opacity_pct.sliderMoved.connect(lambda v: self.taskbar_opacity_pct_label.setText(f"{v}%"))

        source.menubar_geometry_changed.connect(self.sync)
        source.taskbar_geometry_changed.connect(self.sync)
        source.configuration_changed.connect(self.sync)
        self.sync()

    def _pick_menubar_color(self):
        color = QColorDialog.getColor(QColor(self.source.view_options.menubar_color), self.ui.gb_text, "菜单栏文字颜色")
        if color.isValid():
            self.source.set_view_options(menubar_color=color.name())

    def _pick_taskbar_color(self):
        color = QColorDialog.getColor(QColor(self.source.view_options.taskbar_color), self.ui.gb_text, "任务栏文字颜色")
        if color.isValid():
            self.source.set_view_options(taskbar_color=color.name())

    def sync(self):
        show_mb = menubar_supported()
        show_tb = taskbar_supported()
        for row in (
            self.menubar_font_size_row,
            self.btn_menubar_color_row,
            self.menubar_opacity_row,
        ):
            row.setVisible(show_mb)
        for row in (
            self.taskbar_font_size_row,
            self.btn_taskbar_color_row,
            self.taskbar_opacity_row,
        ):
            row.setVisible(show_tb)
        options = self.source.view_options
        with ExitStack() as stack:
            for control in (
                self.menubar_font_size,
                self.menubar_auto_color,
                self.menubar_opacity_pct,
                self.taskbar_font_size,
                self.taskbar_auto_color,
                self.taskbar_opacity_pct,
            ):
                stack.enter_context(QSignalBlocker(control))
            if show_mb:
                _font, color, opacity, _unicolor = self.source.get_menubar_appearance()
                self.menubar_font_size.setMaximum(self.source.menubar_font_size_limit())
                self.menubar_font_size.setValue(options.menubar_font_size)
                self.menubar_font_size_label.setText(f"{self.menubar_font_size.value()} pt")
                set_color_button(self.btn_menubar_color, color, "菜单栏文字颜色")
                self.menubar_opacity_pct.setValue(opacity)
                self.menubar_opacity_pct_label.setText(f"{opacity}%")
                self.menubar_auto_color.setChecked(options.menubar_auto_color)
                self.btn_menubar_color.setEnabled(not options.menubar_auto_color)
            if show_tb:
                _font, color, opacity, _unicolor = self.source.get_taskbar_appearance()
                self.taskbar_font_size.setMaximum(self.source.taskbar_font_size_limit())
                self.taskbar_font_size.setValue(options.taskbar_font_size)
                self.taskbar_font_size_label.setText(f"{self.taskbar_font_size.value()} pt")
                set_color_button(self.btn_taskbar_color, color, "任务栏文字颜色")
                self.taskbar_opacity_pct.setValue(opacity)
                self.taskbar_opacity_pct_label.setText(f"{opacity}%")
                self.taskbar_auto_color.setChecked(options.taskbar_auto_color)
                self.btn_taskbar_color.setEnabled(not options.taskbar_auto_color)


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

    def _refresh_cache_size(self):
        size = directory_size_bytes(history_cache_dir())
        self.clear.setText(f"清理缓存（{format_byte_size(size)}）")

    def _sync(self):
        pending = self.app.pending_data_directory if self.app is not None else None
        self.path.setText(pending or config_paths())
        error = self.app.save_error if self.app is not None else ""
        self.status.setText(error or ("目录已复制，重启后使用新位置。重启前的缓存仍保存在原目录。" if pending else ""))
        self.status.setVisible(bool(self.status.text()))
        self._refresh_cache_size()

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
        self._refresh_cache_size()
        message = "已清理图表缓存。" if cleared else "部分图表缓存未能清理，请稍后重试。"
        self._tooltip(self.clear, message)
