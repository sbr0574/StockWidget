"""Designer 原生组框的参数绑定、同步及编辑状态；不创建静态布局。"""

from contextlib import ExitStack
import os
import sys

from PySide6.QtCore import QEvent, QEventLoop, QObject, QSignalBlocker, QThread, Qt, QUrl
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
    QStyle,
    QStyleOptionFrame,
    QToolTip,
    QWidget,
)

from stockwidget.core.config_store import cache_root, config_paths, format_byte_size
from stockwidget.core.updates import DEVELOPMENT, STABLE
from stockwidget.core.view_options import (
    MAX_TASKBAR_ROWS,
    MAX_TASKBAR_TWO_LINE_ROWS,
)
from stockwidget.diagnostics import clear_logs, log_error, log_size_bytes
from stockwidget.platform.capabilities import bar_mode_supported, menubar_supported, taskbar_supported
from stockwidget.ui.controls.style import set_color_button


def active_layout_surfaces(options) -> tuple[bool, bool, bool]:
    """返回“布局与翻页”当前应展示的 (show_float, show_taskbar, show_menubar)。"""
    if taskbar_supported():
        if options.taskbar_enabled:
            return (bool(options.taskbar_dual_open), True, False)
        return (True, False, False)
    if menubar_supported():
        if options.menubar_enabled:
            return (bool(options.menubar_dual_open), False, True)
        return (True, False, False)
    return (True, False, False)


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
    """系统栏（任务栏/菜单栏）模式开关、保留浮窗（布局与翻页组）及拖动启用（窗口行为组）。"""

    def __init__(self, group, *, drag_group=None):
        super().__init__(group)
        self._drag_group = drag_group or group

    def _drag_control(self, kind, name):
        control = self._drag_group.findChild(kind, name)
        if control is None:
            raise ValueError(f"settings.ui 缺少控件：{name}")
        return control

    def bind(self, source):
        super().bind(source)
        self._publish(
            enabled_row=self._control(QWidget, "bar_enabled_row"),
            enabled=self._control(QCheckBox, "bar_enabled"),
            enabled_title=self._control(QLabel, "bar_enabled_title"),
            dual_row=self._control(QWidget, "bar_dual_open_row"),
            dual=self._control(QCheckBox, "bar_dual_open"),
            dual_title=self._control(QLabel, "bar_dual_open_title"),
            drag_row=self._drag_control(QWidget, "taskbar_drag_enable_row"),
            drag_enable=self._drag_control(QCheckBox, "taskbar_drag_enable"),
        )
        self.enabled.toggled.connect(self._on_enabled_toggled)
        self.dual.toggled.connect(self._on_dual_toggled)
        self.drag_enable.toggled.connect(
            lambda checked: source.set_view_options(taskbar_drag_enable=bool(checked))
        )
        source.taskbar_status_changed.connect(self._refresh_tooltip)
        source.menubar_status_changed.connect(self._refresh_tooltip)
        self._connect_sync()

    def sync(self):
        with ExitStack() as stack:
            stack.enter_context(QSignalBlocker(self.group))
            for control in self.group.findChildren(QWidget):
                stack.enter_context(QSignalBlocker(control))
            if self._drag_group is not self.group:
                stack.enter_context(QSignalBlocker(self.drag_enable))
            self._sync()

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
    """数据与显示页“布局与翻页”组：按当前生效显示面切换浮窗、任务栏与菜单栏翻页设置及共用间隔滑块。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            float_mode_row=self._control(QWidget, "float_paging_settings"),
            float_mode_label=self._control(QLabel, "float_paging_mode_label"),
            menubar_section=self._control(QWidget, "menubar_paging_settings"),
            menubar_mode_label=self._control(QLabel, "menubar_paging_mode_label"),
            taskbar_section=self._control(QWidget, "taskbar_paging_settings"),
            taskbar_mode_label=self._control(QLabel, "taskbar_paging_mode_label"),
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
        show_float, show_taskbar, show_menubar = active_layout_surfaces(options)
        both_surfaces = show_float and (show_taskbar or show_menubar)

        self.float_mode_row.setVisible(show_float)
        self.float_mode_label.setText("浮窗翻页方式" if both_surfaces else "翻页方式")
        paging_active = options.float_paging_active
        tip = "" if paging_active else "未限制显示数量（当前显示全部自选），无需翻页"
        self._select_radio(self.float_page_buttons, options.float_page_mode)
        self.float_mode_label.setEnabled(paging_active)
        self.float_mode_label.setToolTip(tip)
        for button in self.float_page_buttons.values():
            button.setEnabled(paging_active)
            button.setToolTip(tip)

        self.taskbar_section.setVisible(show_taskbar)
        self.taskbar_mode_label.setText("任务栏翻页方式" if both_surfaces else "翻页方式")
        tb_mode, _tb_seconds = options.page_settings("taskbar")
        self._select_radio(self.taskbar_page_buttons, tb_mode)
        tb_auto = show_taskbar and tb_mode == "auto"

        self.menubar_section.setVisible(show_menubar)
        self.menubar_mode_label.setText("菜单栏翻页方式" if both_surfaces else "翻页方式")
        mb_mode, _mb_seconds = options.page_settings("menubar")
        self._select_radio(self.menubar_page_buttons, mb_mode)
        mb_auto = show_menubar and mb_mode == "auto"

        float_auto = show_float and paging_active and options.float_page_mode == "auto"
        any_auto = float_auto or mb_auto or tb_auto
        if not self.interval.isSliderDown():
            interval = (
                options.float_page_interval if float_auto
                else options.taskbar_page_interval if tb_auto
                else options.menubar_page_interval if mb_auto
                else options.float_page_interval
            )
            self.interval.setValue(interval)
            self.interval_label.setText(f"{interval} 秒")
        self.interval_row.setEnabled(any_auto)
        self.interval_row.setToolTip("" if any_auto else "选择“自动翻页”后可调整翻页间隔")


class FloatLayoutSettings(_SettingsGroup):
    """数据与显示页：按当前显示模式切换浮窗/任务栏布局子组、数量/矩阵限制与间距。"""

    def bind(self, source):
        super().bind(source)
        self._publish(
            float_subgroup=self._control(QWidget, "float_layout_subgroup"),
            float_layout_row=self._control(QWidget, "float_layout_row"),
            float_layout_title=self._control(QLabel, "float_layout_row_title"),
            limit_container=self._control(QWidget, "float_limit_container"),
            limit_enabled_title=self._control(QLabel, "cb_float_limit_enabled_title"),
            limit_enabled=self._control(QCheckBox, "cb_float_limit_enabled"),
            max_items=self._value_control("float_max_items", widget_name="sb_float_max_items"),
            matrix_container=self._control(QWidget, "float_matrix_container"),
            matrix_dims_label=self._control(QLabel, "matrix_dims_label"),
            matrix_order_title=self._control(QLabel, "float_matrix_order_row_title"),
            matrix_rows=self._value_control("float_matrix_rows", widget_name="sb_float_matrix_rows"),
            matrix_cols=self._value_control("float_matrix_cols", widget_name="sb_float_matrix_cols"),
            taskbar_subgroup=self._control(QWidget, "taskbar_layout_subgroup"),
            taskbar_layout_row=self._control(QWidget, "taskbar_layout_row"),
            taskbar_layout_title=self._control(QLabel, "taskbar_layout_row_title"),
            taskbar_rows_row=self._control(QWidget, "taskbar_rows_row"),
            taskbar_rows_title=self._control(QLabel, "taskbarLimitsLayout_label_0"),
            taskbar_rows=self._value_control("taskbar_rows"),
            taskbar_max_items_row=self._control(QWidget, "taskbar_max_items_row"),
            taskbar_max_items_title=self._control(QLabel, "taskbar_max_items_title"),
            taskbar_max_items=self._value_control("taskbar_max_items", widget_name="sb_taskbar_max_items"),
            taskbar_matrix_container=self._control(QWidget, "taskbar_matrix_container"),
            taskbar_matrix_dims_label=self._control(QLabel, "taskbar_matrix_dims_label"),
            taskbar_matrix_order_title=self._control(QLabel, "taskbar_matrix_order_row_title"),
            taskbar_matrix_rows=self._value_control("taskbar_matrix_rows", widget_name="sb_taskbar_matrix_rows"),
            taskbar_matrix_cols=self._value_control("taskbar_matrix_cols", widget_name="sb_taskbar_matrix_cols"),
            menubar_max_items_row=self._control(QWidget, "menubar_max_items_row"),
            menubar_max_items_title=self._control(QLabel, "menubar_max_items_title"),
            menubar_max_items=self._value_control("menubar_max_items"),
            line_interval_row=self._control(QWidget, "line_interval_row"),
            col_spacing=self._value_control("menubar_item_spacing", QSlider),
            col_spacing_label=self._control(QLabel, "menubar_item_spacing_label"),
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
        self.taskbar_layout_buttons = self._bind_radio_group(
            (
                ("vertical", "rb_taskbar_layout_vertical"),
                ("horizontal", "rb_taskbar_layout_horizontal"),
                ("matrix", "rb_taskbar_layout_matrix"),
            ),
            "taskbar_layout_mode",
        )
        self.taskbar_order_buttons = self._bind_radio_group(
            (("row_major", "rb_taskbar_matrix_row_major"), ("col_major", "rb_taskbar_matrix_col_major")),
            "taskbar_matrix_order",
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
        show_float, show_taskbar, show_menubar = active_layout_surfaces(options)
        both_surfaces = show_float and (show_taskbar or show_menubar)

        self._select_radio(self.layout_buttons, options.float_layout_mode)
        self._select_radio(self.order_buttons, options.float_matrix_order)

        is_float_matrix = options.float_layout_mode == "matrix"
        self.float_subgroup.setVisible(show_float)
        self.limit_container.setVisible(not is_float_matrix)
        self.matrix_container.setVisible(is_float_matrix)
        self.line_interval_row.setVisible(show_float)

        self.limit_enabled.setChecked(options.float_limit_enabled)
        self.max_items.setValue(options.float_max_items)
        self.max_items.setEnabled(options.float_limit_enabled)
        self.matrix_rows.setValue(options.float_matrix_rows)
        self.matrix_cols.setValue(options.float_matrix_cols)

        self._select_radio(self.taskbar_layout_buttons, options.taskbar_layout_mode)
        self._select_radio(self.taskbar_order_buttons, options.taskbar_matrix_order)
        tb_mode = options.taskbar_layout_mode
        self.taskbar_subgroup.setVisible(show_taskbar)
        self.taskbar_rows_row.setVisible(tb_mode == "vertical")
        self.taskbar_max_items_row.setVisible(tb_mode == "horizontal")
        self.taskbar_matrix_container.setVisible(tb_mode == "matrix")

        max_rows = options.taskbar_max_stock_rows
        self.taskbar_rows.setMaximum(max_rows)
        self.taskbar_rows.setValue(min(options.taskbar_rows, max_rows))
        self.taskbar_matrix_rows.setMaximum(max_rows)
        self.taskbar_matrix_rows.setValue(max(self.taskbar_matrix_rows.minimum(), min(options.taskbar_matrix_rows, max_rows)))
        self.taskbar_matrix_cols.setValue(options.taskbar_matrix_cols)
        self.taskbar_max_items.setValue(options.taskbar_max_items)
        metric_limit = options.taskbar_vertical_metric_limit
        if options.float_metric_direction == "row":
            row_tip = (
                f"纵向指标模式下最多显示 2 行，当前每只个股最多显示 {metric_limit} 个指标（双列最多 {metric_limit * 2} 个）"
                if metric_limit is not None else "纵向指标模式下最多显示 2 行"
            )
        elif max_rows == MAX_TASKBAR_TWO_LINE_ROWS:
            row_tip = "双行指标模式下最多显示 2 行"
        else:
            row_tip = ""
        self.taskbar_rows.setToolTip(row_tip)
        self.taskbar_matrix_rows.setToolTip(row_tip)
        self.taskbar_max_items.setToolTip(
            "纵向指标模式下每只个股最多显示 4 个指标（双列最多 8 个）"
            if options.float_metric_direction == "row" else ""
        )

        self.menubar_max_items_row.setVisible(show_menubar)
        if show_menubar:
            self.menubar_max_items_title.setText("菜单栏显示数量" if both_surfaces else "显示数量")
            self.menubar_max_items.setValue(options.menubar_max_items)

        if not self.col_spacing.isSliderDown():
            self.col_spacing.setValue(options.menubar_item_spacing)
            self.col_spacing_label.setText(f"{options.menubar_item_spacing} px")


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
                self.taskbar_font_size,
                self.taskbar_auto_color,
                self.taskbar_opacity_pct,
            ):
                stack.enter_context(QSignalBlocker(control))
            if show_mb:
                _font, color = self.source.get_menubar_appearance()
                self.menubar_font_size.setMaximum(self.source.menubar_font_size_limit())
                self.menubar_font_size.setValue(options.menubar_font_size)
                self.menubar_font_size_label.setText(f"{self.menubar_font_size.value()} pt")
                set_color_button(self.btn_menubar_color, color, "菜单栏文字颜色")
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


class _DirectoryCopy(QThread):
    def __init__(self, copy_files):
        super().__init__()
        self.copy_files = copy_files
        self.error = None

    def run(self):
        try:
            self.copy_files()
        except Exception as exc:
            self.error = exc


class DataDirectorySettings(_SettingsGroup):
    def bind(self, source, app):
        super().bind(source)
        self.app = app
        self._moving = False
        self._publish(
            path=self._control(QLineEdit, "data_directory"),
            status=self._control(QLabel, "data_directory_status"),
            choose=self._control(QPushButton, "btn_data_directory"),
            cache_path=self._control(QLineEdit, "cache_directory"),
            choose_cache=self._control(QPushButton, "btn_cache_directory"),
            follow=self._control(QPushButton, "btn_follow_data_directory"),
            open=self._control(QPushButton, "btn_open_cache_dir"),
            clear=self._control(QPushButton, "btn_clear_cache"),
            size_label=self._control(QLabel, "cache_size_label"),
        )
        self.choose.setEnabled(app is not None)
        self.choose.clicked.connect(self._choose_directory)
        self.choose_cache.setEnabled(app is not None)
        self.choose_cache.clicked.connect(lambda: self._choose_directory(cache=True))
        self.follow.clicked.connect(lambda: self._choose_directory(cache=True, follow=True))
        self.open.clicked.connect(self._open_directory)
        self.clear.clicked.connect(self._clear_cache)
        for field in (self.path, self.cache_path):
            field.installEventFilter(self)
        if app is not None:
            app.save_state_changed.connect(self.sync)
        self.sync()

    def eventFilter(self, field, event):
        if event.type() == QEvent.ToolTip:
            option = QStyleOptionFrame()
            field.initStyleOption(option)
            rect = field.style().subElementRect(QStyle.SE_LineEditContents, option, field)
            if field.fontMetrics().horizontalAdvance(field.text()) > rect.marginsRemoved(field.textMargins()).width() - 4:
                QToolTip.showText(event.globalPos(), field.text(), field)
            return True
        return super().eventFilter(field, event)

    def _refresh_cache_size(self):
        size = self.source.history.cache.size_bytes() + log_size_bytes(config_paths())
        self.size_label.setText(format_byte_size(size))

    def _sync(self):
        if self._moving:
            return
        pending = self.app.pending_data_directory if self.app is not None else None
        self.path.setText(pending or config_paths())
        custom = getattr(self.app, "custom_cache_root", None)
        self.cache_path.setText(custom or self.path.text())
        self.follow.setEnabled(bool(custom))
        pending = pending or os.path.realpath(self.cache_path.text()) != os.path.realpath(cache_root())
        error = self.app.save_error if self.app is not None else ""
        self.status.setText(error or ("目录已复制，重启后使用新位置。重启前的缓存和日志仍保存在原目录。" if pending else ""))
        self.status.setVisible(bool(self.status.text()))
        self._refresh_cache_size()

    def _choose_directory(self, *, cache=False, follow=False):
        if self._moving:
            return
        field = self.cache_path if cache else self.path
        title = "选择行情缓存目录" if cache else "选择配置与自选目录"
        path = "" if follow else QFileDialog.getExistingDirectory(self.group, title, field.text())
        if not follow and not path:
            return
        self._moving = True
        self.group.setEnabled(False)
        self.status.setText("正在复制并备份数据，请稍候…")
        self.status.show()
        try:
            if cache:
                self.app.change_data_directory(self.path.text(), cache_directory=path, run_copy=self._run_copy)
            else:
                self.app.change_data_directory(path, run_copy=self._run_copy)
        except OSError:
            log_error("数据目录迁移失败")
            QMessageBox.warning(
                self.group,
                "目录切换失败",
                "无法复制数据或保存目录选择。请检查权限、可用空间及目录是否正在使用，或选择其他文件夹。原目录保持不变。",
            )
        finally:
            self._moving = False
            self.group.setEnabled(True)
            self.sync()

    @staticmethod
    def _run_copy(copy_files):
        # 仅禁用目录操作。Qt 仍可绘制、收取行情和处理其他设置。
        worker = _DirectoryCopy(copy_files)
        loop = QEventLoop()
        worker.finished.connect(loop.quit, Qt.QueuedConnection)
        worker.start()
        loop.exec()
        # 应用退出也会结束局部事件循环，须等待事务结束再决定提交或回滚。
        worker.wait()
        if worker.error is not None:
            raise OSError("复制数据目录失败") from worker.error

    @staticmethod
    def _tooltip(button, message):
        QToolTip.showText(button.mapToGlobal(button.rect().center()), message, button)

    def _open_directory(self):
        path = config_paths()
        try:
            os.makedirs(path, exist_ok=True)
            opened = QDesktopServices.openUrl(QUrl.fromLocalFile(path))
        except OSError:
            log_error("数据目录打开失败")
            opened = False
        if not opened:
            self._tooltip(self.open, "无法打开程序数据目录，请检查目录权限。")

    def _clear_cache(self):
        failed = []
        if not clear_logs(config_paths()):
            failed.append("错误日志")
        history_cleared = self.app.clear_history_cache() if self.app is not None else self.source.history.clear_cache()
        if not history_cleared:
            failed.append("图表缓存")
        self._refresh_cache_size()
        message = f"部分{'和'.join(failed)}未能清理，请稍后重试。" if failed else "已清理图表缓存和错误日志。"
        self._tooltip(self.clear, message)
