# -*- coding: utf-8 -*-
"""系统托盘封装：统一 Windows / macOS / Linux 的菜单与点击行为。

平台差异：
- Windows：左键单击/双击切换显示隐藏，右键弹出菜单。
- macOS / Linux：单击（不区分左右键）直接弹出菜单，无左键切换逻辑。
"""

from functools import partial
import sys

from PySide6.QtCore import QPoint, Qt, QSignalBlocker, QUrl
from PySide6.QtGui import QAction, QActionGroup, QColor, QCursor, QDesktopServices, QPalette
from PySide6.QtWidgets import QApplication, QMenu, QSystemTrayIcon

from stockwidget.core.quote_presentation import METRIC_SPECS, SORTABLE_HEADERS, metric_headers
from stockwidget.data.update_check import project_links
from stockwidget.platform.capabilities import (
    background_blur_supported,
    click_through_supported,
    is_cocoa,
    opacity_supported,
    tray_click_toggles,
)


def _sync_toggles(toggles):
    for action, getter in toggles:
        with QSignalBlocker(action):
            action.setChecked(bool(getter()))


def _view_toggles(menu, source, surface="float", *, include_taskbar=False):
    """Bind both menus to the same saved options as the settings page."""
    toggles = []

    def add(text, getter, setter):
        action = menu.addAction(text)
        action.setCheckable(True)
        action.toggled.connect(setter)
        toggles.append((action, getter))
        return action

    if include_taskbar and sys.platform == "win32":
        add("任务栏行情", lambda: source.view_options.taskbar_enabled,
            lambda enabled: source.set_view_options(taskbar_enabled=enabled))

    def split_key():
        current = surface() if callable(surface) else surface
        return "float_split_enabled" if current == "float" or source.view_options.taskbar_sync_split else "taskbar_split_enabled"

    add("分栏", lambda: getattr(source.view_options, split_key()),
        lambda enabled: source.set_view_options(**{split_key(): enabled}))
    through = add("鼠标穿透", lambda: source.click_through, source.set_click_through)
    if not click_through_supported():
        through.setEnabled(False)
    _sync_toggles(toggles)
    return toggles


class _QuoteMenu(QMenu):
    def add_quit_action(self, callback):
        action = self.addAction("退出", callback)
        action.setProperty("destructive", True)

    def initStyleOption(self, option, action):
        super().initStyleOption(option, action)
        if action.property("destructive"):
            palette = option.palette
            dark = palette.color(QPalette.Window).lightness() < 128
            red = QColor("#ff7676" if dark else "#b3261e")
            for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText, QPalette.HighlightedText):
                palette.setColor(role, red)
            option.palette = palette


class TrayIcon(QSystemTrayIcon):
    """托盘图标 + 右键菜单 + 平台感知的点击行为。"""

    def __init__(self, icon, app_name, *,
                 on_toggle, on_open_settings, on_quit,
                 source):
        super().__init__(icon)
        self._on_toggle = on_toggle
        self._source = source

        self.setToolTip(app_name)

        self._menu = menu = _QuoteMenu()
        self._visibility_action = QAction("显示行情", self, triggered=self._on_toggle)
        menu.addAction(self._visibility_action)
        self._locate_action = QAction("显示浮窗位置", self, checkable=True)
        self._locate_action.toggled.connect(source.position_controller.set_locating)
        menu.addAction(self._locate_action)
        menu.addSeparator()
        self._toggles = _view_toggles(
            menu, source, lambda: "taskbar" if source.display_mode == "taskbar" else "float",
            include_taskbar=True,
        )
        menu.addSeparator()
        self._settings_action = QAction("设置…", self, triggered=on_open_settings)
        menu.addAction(self._settings_action)
        menu.addSeparator()
        for title, key in (("使用帮助", "readme"), ("问题反馈", "issues")):
            menu.addAction(QAction(title, self, triggered=lambda _checked=False, link=key:
                                  QDesktopServices.openUrl(QUrl(project_links()[link]))))
        menu.addSeparator()
        menu.add_quit_action(on_quit)
        menu.aboutToShow.connect(self.sync_settings)
        # AppKit's tray NSMenu renders its own colors. Use the same Qt menu
        # on activation so its quit action can keep the application palette.
        self._cocoa_menu = is_cocoa()
        if not self._cocoa_menu:
            self.setContextMenu(menu)
        source.widget_visibility_changed.connect(self.sync_settings)
        if hasattr(source, "update_availability_changed"):
            source.update_availability_changed.connect(self.sync_settings)
        self.sync_settings()

        self.activated.connect(self._on_activated)

    def sync_settings(self):
        self._visibility_action.setText("隐藏行情" if self._source.widget_visible else "显示行情")
        self._settings_action.setText(
            "设置（更新可用）" if getattr(self._source, "has_update", False) else "设置…"
        )
        location = self._source.position_controller
        with QSignalBlocker(self._locate_action):
            self._locate_action.setChecked(location.locating)
            self._locate_action.setEnabled(location.locatable_surface is not None)
        _sync_toggles(self._toggles)

    def _on_activated(self, reason):
        # Windows 左键切换；macOS/Linux 单击即弹菜单，无切换逻辑
        if tray_click_toggles() and reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.DoubleClick):
            self._on_toggle()
        elif self._cocoa_menu and reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.Context):
            icon = self.geometry()
            self._menu.popup(icon.bottomLeft() + QPoint(0, 1) if icon.isValid() else QCursor.pos())


def build_quote_menu(source, surface="float"):
    menu = _QuoteMenu(source)
    sub_cols = QMenu("显示指标", menu)
    metrics = source.get_surface_metrics(surface)
    for spec in METRIC_SPECS:
        action = QAction(spec.label, sub_cols, checkable=True)
        action.setChecked(spec.metric_id in metrics)
        action.toggled.connect(partial(source.set_surface_metric_visible, surface, spec.metric_id))
        sub_cols.addAction(action)
    menu.addMenu(sub_cols)

    sort_menu = QMenu("排序", menu)
    visible_headers = metric_headers(metrics)
    sort_headers = [header for header in visible_headers if header in SORTABLE_HEADERS]
    current_sort = source.quotes.sort_header
    if current_sort in SORTABLE_HEADERS and current_sort not in sort_headers:
        sort_headers.append(current_sort)
    for header_name in sort_headers:
        title = header_name if header_name in visible_headers else f"{header_name}（当前排序，未显示）"
        metric_menu = QMenu(title, sort_menu)
        asc = QAction("升序", metric_menu, checkable=True)
        desc = QAction("降序", metric_menu, checkable=True)
        asc.setChecked(
            source.quotes.sort_header == header_name
            and source.quotes.sort_order == Qt.SortOrder.AscendingOrder
        )
        desc.setChecked(
            source.quotes.sort_header == header_name
            and source.quotes.sort_order == Qt.SortOrder.DescendingOrder
        )
        asc.triggered.connect(
            partial(source.quotes.set_sort, header_name, Qt.SortOrder.AscendingOrder)
        )
        desc.triggered.connect(
            partial(source.quotes.set_sort, header_name, Qt.SortOrder.DescendingOrder)
        )
        metric_menu.addAction(asc)
        metric_menu.addAction(desc)
        sort_menu.addMenu(metric_menu)
    if sort_headers:
        sort_menu.addSeparator()
    clear_action = QAction("恢复自选顺序", sort_menu)
    clear_action.setEnabled(source.quotes.sort_header is not None)
    clear_action.triggered.connect(source.quotes.clear_sort)
    sort_menu.addAction(clear_action)
    if not sort_headers:
        sort_menu.setEnabled(False)
    menu.addMenu(sort_menu)
    menu.addSeparator()

    if surface == "float":
        act_header = QAction("显示表头", menu, checkable=True)
        act_header.setChecked(source.header_visible)
        act_header.toggled.connect(source.set_header_visible)
        menu.addAction(act_header)

    act_grid = QAction("显示网格", menu, checkable=True)
    act_grid.setChecked(source.grid_visible)
    act_grid.toggled.connect(source.set_grid_visible)
    menu.addAction(act_grid)

    act_color = QAction("统一颜色", menu, checkable=True)
    if surface == "taskbar":
        auto_color = QAction("自动配色", menu, checkable=True)
        auto_color.setChecked(source.view_options.taskbar_auto_color)
        auto_color.toggled.connect(lambda enabled: source.set_view_options(taskbar_auto_color=enabled))
        menu.addAction(auto_color)
    act_color.setChecked(source.get_taskbar_appearance()[3] if surface == "taskbar" else source.unicolor)
    act_color.toggled.connect(source.set_unicolor)
    menu.addAction(act_color)

    if surface == "float":
        def set_float_opacity(value):
            if value == "blur":
                source.set_view_options(float_bg_blur=True)
            else:
                if source.view_options.float_bg_blur:
                    source.set_view_options(float_bg_blur=False)
                source.set_window_opacity_percent(value)

        current = "blur" if getattr(source, "float_blur_active", False) else source.opacity_pct
        _add_opacity_menu(menu, current, set_float_opacity, include_blur=True)
    elif surface == "taskbar":
        _add_opacity_menu(menu, source.view_options.taskbar_opacity_pct,
                          lambda percent: source.set_view_options(taskbar_opacity_pct=percent))

    _view_toggles(menu, source, surface)

    menu.addSeparator()
    _add_settings_action(menu, source)

    menu.addSeparator()
    menu.addAction(QAction("隐藏", menu, triggered=source.hide_widget))
    menu.addSeparator()
    menu.add_quit_action(source._quit_cb or QApplication.instance().quit)
    return menu


def build_history_menu(dialog):
    menu = QMenu(dialog)
    menu.setToolTipsVisible(False)
    menu.addAction("关闭图表窗口", dialog.close)
    for label, control in (
        ("固定", dialog.pin_button),
        ("大盘总览", dialog.overview_button),
        ("显示数据", dialog.details_button),
        ("成交量", dialog.volume_button),
        (dialog.order_book_button.toolTip() or "五档", dialog.order_book_button),
    ):
        action = menu.addAction(label)
        action.setCheckable(True)
        action.setChecked(control.isChecked())
        action.setEnabled(control.isEnabled())
        action.toggled.connect(control.setChecked)
        control.toggled.connect(action.setChecked)
    avg_action = menu.addAction("均线")
    avg_action.setCheckable(True)
    avg_action.setChecked(dialog.average_enabled)
    avg_action.setEnabled(not dialog.overview_mode)
    avg_action.toggled.connect(dialog.set_average_enabled)
    menu.addSeparator()
    source = dialog.parentWidget()
    options = getattr(source, "view_options", None)
    if options is not None:
        def set_opacity(value):
            if value is None:
                dialog.options_changed.emit({"chart_sync_opacity": True})
            elif value == "blur":
                dialog.options_changed.emit({"chart_sync_opacity": False, "chart_bg_blur": True})
            else:
                dialog.options_changed.emit({
                    "chart_sync_opacity": False,
                    "chart_bg_blur": False,
                    "chart_opacity_pct": value,
                })

        current = (None if options.chart_sync_opacity else
                   "blur" if getattr(source, "chart_blur_active", False) else
                   options.chart_opacity_pct)
        _add_opacity_menu(menu, current, set_opacity, can_sync=True, include_blur=True)
    _add_settings_action(menu, source, "设置")
    menu.addAction("隐藏所有浮窗").triggered.connect(dialog.hide_quotes_requested)
    return menu


def _add_opacity_menu(menu, current, setter, *, can_sync=False, include_blur=False):
    submenu = menu.addMenu("不透明度")
    group = QActionGroup(submenu)
    opacity_ok = opacity_supported()
    blur_ok = include_blur and background_blur_supported()
    presets = [(f"{percent}%", percent) for percent in (20, 40, 60, 80, 100)]
    if can_sync:
        presets.insert(0, ("同步主浮窗", None))
    for label, value in presets:
        action = submenu.addAction(label)
        action.setCheckable(True)
        group.addAction(action)
        action.setChecked(current == value)
        if value is not None:
            action.setEnabled(opacity_ok)
        action.triggered.connect(lambda checked=False, value=value: setter(value))
    if include_blur:
        submenu.addSeparator()
        blur_action = submenu.addAction("背景模糊")
        blur_action.setCheckable(True)
        group.addAction(blur_action)
        blur_action.setChecked(current == "blur")
        blur_action.setEnabled(blur_ok)
        blur_action.triggered.connect(lambda checked=False: setter("blur"))
    submenu.menuAction().setEnabled(opacity_ok or blur_ok)


def _add_settings_action(menu, source, text="设置…"):
    label = "设置（更新可用）" if getattr(source, "has_update", False) else text
    action = menu.addAction(label)
    callback = getattr(source, "_open_settings_cb", None)
    if callable(callback):
        action.triggered.connect(callback)
    else:
        action.setEnabled(False)
