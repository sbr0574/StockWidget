# -*- coding: utf-8 -*-
"""系统托盘封装：统一 Windows / macOS / Linux 的菜单与点击行为。

平台差异：
- Windows：左键单击/双击切换显示隐藏，右键弹出菜单。
- macOS / Linux：单击（不区分左右键）直接弹出菜单，无左键切换逻辑。
"""

from functools import partial
import sys
import time

from PySide6.QtCore import QPoint, QPointF, QRect, QRectF, QSize, Qt, QSignalBlocker, QTimer
from PySide6.QtGui import QAction, QActionGroup, QColor, QCursor, QPainter, QPainterPath, QPalette, QPen
from PySide6.QtWidgets import QApplication, QMenu, QProxyStyle, QStyle, QStyleOptionMenuItem, QSystemTrayIcon
from shiboken6 import isValid

from stockwidget.core.quote_presentation import METRIC_SPECS, SORTABLE_HEADERS, metric_headers
from stockwidget.platform.capabilities import (
    background_blur_supported,
    click_through_supported,
    is_cocoa,
    macos_liquid_glass_supported,
    menubar_supported,
    opacity_supported,
    taskbar_supported,
    tray_click_toggles,
)
from stockwidget.platform.macos_menu import macos_native_menu_supported, popup_native_menu
from stockwidget.ui.controls.style import accent_color, apply_popup_material, contrast_text, is_dark_theme, paint_popup_panel


def _sync_toggles(toggles):
    for action, getter in toggles:
        with QSignalBlocker(action):
            action.setChecked(bool(getter()))


def _view_toggles(menu, source, surface="float", *, include_taskbar=False, include_menubar=False):
    """Bind both menus to the same saved options as the settings page."""
    toggles = []

    def add(text, getter, setter):
        action = menu.addAction(text)
        action.setCheckable(True)
        action.toggled.connect(setter)
        toggles.append((action, getter))
        return action

    if include_taskbar and taskbar_supported():
        add("任务栏行情", lambda: source.view_options.taskbar_enabled,
            lambda enabled: source.set_view_options(taskbar_enabled=enabled))
    elif (include_taskbar or include_menubar) and menubar_supported():
        add("菜单栏行情", lambda: source.view_options.menubar_enabled,
            lambda enabled: source.set_view_options(menubar_enabled=enabled))

    through = add("鼠标穿透", lambda: source.click_through, source.set_click_through)
    if not click_through_supported():
        through.setEnabled(False)
    _sync_toggles(toggles)
    return toggles


class _QuoteMenuStyle(QProxyStyle):
    """现代圆角菜单绘制：胶囊高亮、矢量勾号与纤细子菜单箭头，配合底层液态玻璃/毛玻璃背板。"""

    _OUTER_MARGIN = 5
    _PILL_RADIUS = 7.0
    _LEFT_GUTTER = 22
    _RIGHT_GUTTER = 20

    def pixelMetric(self, metric, option=None, widget=None):
        if metric == QStyle.PixelMetric.PM_MenuPanelWidth:
            return 0
        if metric in (QStyle.PixelMetric.PM_MenuHMargin, QStyle.PixelMetric.PM_MenuVMargin):
            return self._OUTER_MARGIN
        if metric == QStyle.PixelMetric.PM_MenuDesktopFrameWidth:
            return 0
        if metric == QStyle.PixelMetric.PM_SubMenuOverlap:
            return -2
        return super().pixelMetric(metric, option, widget)

    def sizeFromContents(self, contents_type, option, size, widget=None):
        if contents_type == QStyle.ContentsType.CT_MenuItem and isinstance(option, QStyleOptionMenuItem):
            if option.menuItemType == QStyleOptionMenuItem.MenuItemType.Separator:
                return QSize(max(80, size.width()), 9)
            text = option.text.replace("&", "")
            text_width = option.fontMetrics.horizontalAdvance(text)
            width = max(120, self._LEFT_GUTTER + text_width + self._RIGHT_GUTTER + 4)
            height = max(24, option.fontMetrics.height() + 8)
            return QSize(width, height)
        return super().sizeFromContents(contents_type, option, size, widget)

    def drawPrimitive(self, element, option, painter, widget=None):
        if element in (QStyle.PrimitiveElement.PE_PanelMenu, QStyle.PrimitiveElement.PE_FrameMenu):
            return
        super().drawPrimitive(element, option, painter, widget)

    def drawControl(self, element, option, painter, widget=None):
        if element == QStyle.ControlElement.CE_MenuEmptyArea:
            return
        if element != QStyle.ControlElement.CE_MenuItem or not isinstance(option, QStyleOptionMenuItem):
            return super().drawControl(element, option, painter, widget)

        dark = (
            widget._is_dark()
            if hasattr(widget, "_is_dark")
            else option.palette.color(QPalette.ColorRole.Window).lightness() < 128
        )
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

        if option.menuItemType == QStyleOptionMenuItem.MenuItemType.Separator:
            line_color = QColor(255, 255, 255, 30) if dark else QColor(0, 0, 0, 22)
            y = option.rect.center().y() + 0.5
            painter.setPen(QPen(line_color, 1.0))
            painter.drawLine(QPointF(option.rect.left() + 6, y), QPointF(option.rect.right() - 6, y))
            painter.restore()
            return

        enabled = bool(option.state & QStyle.StateFlag.State_Enabled)
        selected = enabled and bool(option.state & QStyle.StateFlag.State_Selected)
        opt_text_color = option.palette.color(QPalette.ColorRole.Text)
        destructive = opt_text_color.red() > opt_text_color.green() + 50

        if selected:
            pill = QRectF(option.rect)
            pill_bg = QColor("#e5484d") if destructive else accent_color()
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(pill_bg)
            painter.drawRoundedRect(pill, self._PILL_RADIUS, self._PILL_RADIUS)
            fg = contrast_text(pill_bg)
        elif destructive:
            fg = QColor("#ff7676" if dark else "#c5221f")
        else:
            fg = QColor(255, 255, 255, 236) if dark else QColor(0, 0, 0, 224)
        if not enabled:
            fg.setAlpha(round(fg.alpha() * 0.38))

        if option.checked:
            check_pen = QPen(fg, 1.7, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
            painter.setPen(check_pen)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            cx = option.rect.left() + 11.0
            cy = option.rect.center().y() + 0.5
            path = QPainterPath(QPointF(cx - 4.2, cy + 0.2))
            path.lineTo(QPointF(cx - 1.2, cy + 3.2))
            path.lineTo(QPointF(cx + 4.3, cy - 3.3))
            painter.drawPath(path)

        text_rect = QRect(
            option.rect.left() + self._LEFT_GUTTER,
            option.rect.top(),
            max(0, option.rect.width() - self._LEFT_GUTTER - self._RIGHT_GUTTER),
            option.rect.height(),
        )
        painter.setFont(option.font)
        painter.setPen(fg)
        painter.drawText(
            text_rect,
            Qt.AlignmentFlag.AlignLeft
            | Qt.AlignmentFlag.AlignVCenter
            | Qt.TextFlag.TextSingleLine
            | Qt.TextFlag.TextHideMnemonic,
            option.text,
        )

        if option.menuItemType == QStyleOptionMenuItem.MenuItemType.SubMenu:
            chevron_color = QColor(fg)
            if not selected:
                chevron_color.setAlpha(round(chevron_color.alpha() * 0.68))
            chevron_pen = QPen(
                chevron_color, 1.5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin
            )
            painter.setPen(chevron_pen)
            painter.setBrush(Qt.BrushStyle.NoBrush)
            ax = option.rect.right() - 10.0
            ay = option.rect.center().y() + 0.5
            chevron = QPainterPath(QPointF(ax - 2.0, ay - 3.6))
            chevron.lineTo(QPointF(ax + 2.0, ay))
            chevron.lineTo(QPointF(ax - 2.0, ay + 3.6))
            painter.drawPath(chevron)

        painter.restore()


class _QuoteMenu(QMenu):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setWindowFlags(self.windowFlags() | Qt.FramelessWindowHint | Qt.NoDropShadowWindowHint)
        self._native_surface = False
        self._native_session = None
        self._native_pending_pos = None
        self._native_open = False
        self._native_closing = False
        self._theme_source = None
        if sys.platform == "win32":
            # 菜单反复创建和释放时，不为每个子菜单实例化 Windows 原生样式。
            app = QApplication.instance()
            if not hasattr(app, "_quote_menu_style"):
                app._quote_menu_style = _QuoteMenuStyle("Fusion")
                app._quote_menu_style.setParent(app)
            self._menu_style = app._quote_menu_style
        else:
            self._menu_style = _QuoteMenuStyle()
            self._menu_style.setParent(self)
        self.setStyle(self._menu_style)

    def add_submenu(self, title: str) -> "_QuoteMenu":
        submenu = _QuoteMenu(title, self)
        self.addMenu(submenu)
        return submenu

    def _color_mode(self) -> str:
        app = QApplication.instance()
        theme = getattr(app, "theme", None)
        mode = getattr(theme, "mode", "system")
        if mode == "system" and self._theme_source is not None:
            view_options = getattr(self._theme_source, "view_options", None)
            if view_options is not None:
                mode = getattr(view_options, "color_mode", "system")
        if mode == "system":
            parent = self.parentWidget()
            while parent is not None:
                view_options = getattr(parent, "view_options", None)
                if view_options is not None:
                    mode = getattr(view_options, "color_mode", "system")
                    break
                parent = parent.parentWidget()
        return mode if mode in ("dark", "light") else "system"

    def _is_dark(self) -> bool:
        mode = self._color_mode()
        if mode == "dark":
            return True
        if mode == "light":
            return False
        return is_dark_theme()

    def _use_native_macos_menu(self) -> bool:
        return is_cocoa() and macos_native_menu_supported()

    def _set_native_session(self, session) -> None:
        self._native_session = session

    @property
    def was_closed_programmatically(self) -> bool:
        return self._native_closing

    def isVisible(self) -> bool:
        return self._native_open or self._native_pending_pos is not None or super().isVisible()

    def close(self) -> bool:
        if self._native_session is not None:
            self._native_closing = True
            self._native_session.cancel()
            return True
        if self._native_pending_pos is not None:
            self._native_pending_pos = None
            self._native_closing = True
            try:
                self.aboutToHide.emit()
            finally:
                self._native_closing = False
            return True
        return super().close()

    def _run_native_macos_menu(self, pos: QPoint):
        self._native_open = True
        self._native_closing = False
        self.aboutToShow.emit()
        selected_action = None
        handled = False
        try:
            handled, selected_action = popup_native_menu(
                self,
                pos,
                color_mode=self._color_mode(),
                on_session=self._set_native_session,
            )
        finally:
            self._native_session = None
            self._native_open = False
        if not handled:
            self._native_closing = False
            return False, None
        try:
            self.aboutToHide.emit()
        finally:
            self._native_closing = False
        if selected_action is not None and isValid(selected_action):
            selected_action.trigger()
        return True, selected_action

    def _run_pending_native_popup(self) -> None:
        pos = self._native_pending_pos
        if pos is None:
            return
        self._native_pending_pos = None
        handled, _selected = self._run_native_macos_menu(pos)
        if not handled:
            self._sync_popup_size()
            super().popup(pos, None)

    def _sync_popup_size(self) -> None:
        self.ensurePolished()
        hint = self.sizeHint()
        if hint.isValid() and self.size() != hint:
            self.resize(hint)

    def exec(self, *args, **kwargs):
        if self._use_native_macos_menu():
            if args and isinstance(args[0], QPoint):
                pos = QPoint(args[0])
            elif isinstance(kwargs.get("pos"), QPoint):
                pos = QPoint(kwargs["pos"])
            else:
                pos = QCursor.pos()
            handled, selected = self._run_native_macos_menu(pos)
            if handled:
                return selected
        return super().exec(*args, **kwargs)

    def popup(self, pos, at=None):
        if self._use_native_macos_menu():
            if self._native_open:
                return
            already_pending = self._native_pending_pos is not None
            self._native_pending_pos = QPoint(pos)
            if not already_pending:
                QTimer.singleShot(0, self, self._run_pending_native_popup)
            return
        self._sync_popup_size()
        super().popup(pos, at)

    def showEvent(self, event):
        self._sync_popup_size()
        super().showEvent(event)
        self._native_surface = apply_popup_material(self, self._is_dark())

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self.isVisible():
            self._native_surface = apply_popup_material(self, self._is_dark())

    def paintEvent(self, event):
        paint_popup_panel(self, self._is_dark(), native=self._native_surface)
        super().paintEvent(event)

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
        self._on_open_settings = on_open_settings
        self._source = source

        self.setToolTip(app_name)

        self._menu = menu = _QuoteMenu()
        menu._theme_source = source
        self._toggles = _view_toggles(
            menu, source,
            lambda: ("menubar" if source.display_mode == "menubar"
                     else "taskbar" if source.display_mode == "taskbar" else "float"),
            include_taskbar=True,
        )
        menu.addSeparator()
        self._settings_action = QAction("设置…", self, triggered=self._open_settings)
        menu.addAction(self._settings_action)
        self._view_update_action = QAction("查看更新", self, triggered=self._open_about)
        menu.addAction(self._view_update_action)
        self._install_update_action = QAction("安装更新", self, triggered=self._install_update)
        menu.addAction(self._install_update_action)
        menu.addSeparator()
        self._reset_position_action = QAction(
            "重置浮窗位置", self, triggered=lambda _checked=False: source.position_controller.reset_to_default()
        )
        menu.addAction(self._reset_position_action)
        self._locate_action = QAction("显示浮窗位置", self, checkable=True)
        self._locate_action.toggled.connect(source.position_controller.set_locating)
        menu.addAction(self._locate_action)
        self._visibility_action = QAction("显示行情", self, triggered=self._on_toggle)
        menu.addAction(self._visibility_action)
        menu.addSeparator()
        menu.add_quit_action(on_quit)
        menu.aboutToShow.connect(self.sync_settings)
        menu.aboutToHide.connect(self._on_menu_about_to_hide)
        self._suppress_reopen_until = 0.0
        self._closing_from_tray = False
        self._tray_click_rect = QRect()
        # macOS 上保持由激活回调统一弹出 _QuoteMenu（映射为原生 NSMenu），
        # 以保留动态红色“退出”项及跟随应用 color_mode 的深浅外观。
        self._cocoa_menu = is_cocoa()
        if not self._cocoa_menu:
            self.setContextMenu(menu)
        source.widget_visibility_changed.connect(self.sync_settings)
        if hasattr(source, "update_availability_changed"):
            source.update_availability_changed.connect(self.sync_settings)
        if hasattr(source, "update_ready_changed"):
            source.update_ready_changed.connect(self.sync_settings)
        self.sync_settings()

        self.activated.connect(self._on_activated)

    def _open_settings(self):
        if callable(self._on_open_settings):
            self._on_open_settings()

    def _open_about(self):
        _trigger_open_about(self._on_open_settings, self._source)

    def _install_update(self):
        callback = getattr(self._source, "_install_update_cb", None)
        if callable(callback):
            callback()

    def sync_settings(self):
        self._visibility_action.setText("隐藏行情" if self._source.widget_visible else "显示行情")
        self._view_update_action.setVisible(bool(getattr(self._source, "has_update", False)))
        self._install_update_action.setVisible(
            bool(getattr(self._source, "update_ready", False))
            and callable(getattr(self._source, "_install_update_cb", None))
        )
        location = self._source.position_controller
        with QSignalBlocker(self._locate_action):
            self._locate_action.setChecked(location.locating)
            self._locate_action.setEnabled(location.locatable_surface is not None)
        _sync_toggles(self._toggles)

    def _on_menu_about_to_hide(self):
        if (
            self._closing_from_tray
            or getattr(self._menu, "was_closed_programmatically", False)
            or not self._cocoa_menu
        ):
            self._suppress_reopen_until = 0.0
            return
        cursor = QCursor.pos()
        icon = self.geometry()
        hit_icon = (
            (icon.isValid() and icon.adjusted(-4, -4, 4, 4).contains(cursor))
            or (self._tray_click_rect.isValid() and self._tray_click_rect.contains(cursor))
        )
        self._suppress_reopen_until = time.monotonic() + 0.35 if hit_icon else 0.0

    def _on_activated(self, reason):
        # Windows 左键切换；macOS/Linux 单击即弹菜单，再次点击状态栏图标收起菜单
        if tray_click_toggles() and reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.DoubleClick):
            self._on_toggle()
        elif self._cocoa_menu and reason in (QSystemTrayIcon.Trigger, QSystemTrayIcon.Context):
            self.show_cocoa_menu(self.geometry())

    def show_cocoa_menu(self, icon: QRect):
        if self._menu.isVisible():
            self._closing_from_tray = True
            try:
                self._menu.close()
            finally:
                self._closing_from_tray = False
            self._suppress_reopen_until = 0.0
            return
        if time.monotonic() < self._suppress_reopen_until:
            self._suppress_reopen_until = 0.0
            return
        self.sync_settings()
        cursor = QCursor.pos()
        self._tray_click_rect = (
            icon.adjusted(-10, -6, 10, 6)
            if icon.isValid()
            else QRect(cursor.x() - 22, cursor.y() - 16, 44, 32)
        )
        self._menu.popup(icon.bottomLeft() + QPoint(0, 1) if icon.isValid() else cursor)


def build_quote_menu(source, surface="float"):
    menu = _QuoteMenu(source)
    sub_cols = menu.add_submenu("显示指标")
    metrics = source.get_surface_metrics(surface)
    for spec in METRIC_SPECS:
        action = QAction(spec.label, sub_cols, checkable=True)
        action.setChecked(spec.metric_id in metrics)
        action.toggled.connect(partial(source.set_surface_metric_visible, surface, spec.metric_id))
        sub_cols.addAction(action)

    sort_menu = menu.add_submenu("排序")
    visible_headers = metric_headers(metrics)
    sort_headers = [header for header in visible_headers if header in SORTABLE_HEADERS]
    current_sort = source.quotes.sort_header
    if current_sort in SORTABLE_HEADERS and current_sort not in sort_headers:
        sort_headers.append(current_sort)
    for header_name in sort_headers:
        title = header_name if header_name in visible_headers else f"{header_name}（当前排序，未显示）"
        metric_menu = sort_menu.add_submenu(title)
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
    if sort_headers:
        sort_menu.addSeparator()
    clear_action = QAction("恢复自选顺序", sort_menu)
    clear_action.setEnabled(source.quotes.sort_header is not None)
    clear_action.triggered.connect(source.quotes.clear_sort)
    sort_menu.addAction(clear_action)
    if not sort_headers:
        sort_menu.setEnabled(False)
    menu.addSeparator()

    if surface == "float":
        act_header = QAction("显示表头", menu, checkable=True)
        allows_header = source.view_options.float_allows_header
        act_header.setChecked(source.header_visible and allows_header)
        act_header.setEnabled(allows_header)
        act_header.toggled.connect(source.set_header_visible)
        menu.addAction(act_header)

    act_grid = QAction("显示分隔线", menu, checkable=True)
    act_grid.setChecked(source.grid_visible)
    act_grid.toggled.connect(source.set_grid_visible)
    menu.addAction(act_grid)

    act_color = QAction("统一颜色", menu, checkable=True)
    if surface == "taskbar":
        auto_color = QAction("自动配色", menu, checkable=True)
        auto_color.setChecked(source.view_options.taskbar_auto_color)
        auto_color.toggled.connect(lambda enabled: source.set_view_options(taskbar_auto_color=enabled))
        menu.addAction(auto_color)
    elif surface == "menubar":
        auto_color = QAction("自动配色", menu, checkable=True)
        auto_color.setChecked(source.view_options.menubar_auto_color)
        auto_color.toggled.connect(lambda enabled: source.set_view_options(menubar_auto_color=enabled))
        menu.addAction(auto_color)
    act_color.setChecked(
        source.get_menubar_appearance()[3] if surface == "menubar"
        else source.get_taskbar_appearance()[3] if surface == "taskbar"
        else source.unicolor
    )
    act_color.toggled.connect(source.set_unicolor)
    menu.addAction(act_color)

    if surface == "float":
        def set_float_opacity(value):
            if value in ("glass", "blur"):
                source.set_view_options(float_bg_blur=True, float_blur_mode=value)
            else:
                if source.view_options.float_bg_blur:
                    source.set_view_options(float_bg_blur=False)
                source.set_window_opacity_percent(value)

        _add_opacity_menu(menu, source.opacity_pct, set_float_opacity,
                          blur_mode=source.view_options.float_blur_mode, blur_active=source.float_blur_active)
        _view_toggles(menu, source, surface, include_menubar=True)
    elif surface == "taskbar":
        _add_opacity_menu(menu, source.view_options.taskbar_opacity_pct,
                          lambda percent: source.set_view_options(taskbar_opacity_pct=percent))
        _view_toggles(menu, source, surface)
    elif surface == "menubar":
        _add_opacity_menu(menu, source.view_options.menubar_opacity_pct,
                          lambda percent: source.set_view_options(menubar_opacity_pct=percent))
        if source.quotes.get_page("menubar").controls:
            menu.addSeparator()
            prev_act = QAction("上一页", menu)
            prev_act.triggered.connect(lambda: source.quotes.change_page("menubar", -1))
            menu.addAction(prev_act)
            next_act = QAction("下一页", menu)
            next_act.triggered.connect(lambda: source.quotes.change_page("menubar", 1))
            menu.addAction(next_act)
        menu.addSeparator()
        dual_action = QAction("保留浮窗", menu, checkable=True)
        dual_action.setChecked(source.view_options.menubar_dual_open)
        dual_action.toggled.connect(lambda enabled: source.set_view_options(menubar_dual_open=enabled))
        menu.addAction(dual_action)
        exit_menubar = QAction("关闭菜单栏", menu)
        exit_menubar.triggered.connect(lambda: source.set_view_options(menubar_enabled=False))
        menu.addAction(exit_menubar)

    menu.addSeparator()
    _add_settings_action(menu, source)
    _add_view_update_action(menu, source)
    _add_install_update_action(menu, source)

    menu.addSeparator()
    menu.addAction(QAction("隐藏", menu, triggered=source.hide_widget))
    menu.addSeparator()
    menu.add_quit_action(source._quit_cb or QApplication.instance().quit)
    return menu


def build_history_menu(dialog):
    menu = _QuoteMenu(dialog)
    menu.setToolTipsVisible(False)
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
            elif value in ("glass", "blur"):
                dialog.options_changed.emit({
                    "chart_sync_opacity": False,
                    "chart_bg_blur": True,
                    "chart_blur_mode": value,
                })
            else:
                dialog.options_changed.emit({
                    "chart_sync_opacity": False,
                    "chart_bg_blur": False,
                    "chart_opacity_pct": value,
                })

        _add_opacity_menu(menu, options.chart_opacity_pct, set_opacity, sync=options.chart_sync_opacity,
                          blur_mode=options.chart_blur_mode, blur_active=source.chart_blur_active)
    _add_settings_action(menu, source, "设置")
    _add_view_update_action(menu, source)
    _add_install_update_action(menu, source)
    menu.addSeparator()
    menu.addAction("关闭图表", dialog.close)
    menu.addAction("隐藏浮窗").triggered.connect(dialog.hide_quotes_requested)
    return menu


def _add_opacity_menu(menu, percent, setter, *, sync=None, blur_mode=None, blur_active=False):
    """同步、固定不透明度和背景材质互斥。只有图表可同步，任务栏仅提供百分比。"""
    submenu = menu.add_submenu("背景样式" if blur_mode is not None else "不透明度")
    group = QActionGroup(submenu)
    group.triggered.connect(lambda action: setter(action.data()))
    current = None if sync else (blur_mode if blur_active else percent)
    opacity_ok = opacity_supported()
    blur_ok = blur_mode is not None and background_blur_supported()

    def add(label, value, enabled):
        action = submenu.addAction(label)
        action.setData(value)
        action.setCheckable(True)
        group.addAction(action)
        action.setChecked(current == value)
        action.setEnabled(enabled)

    if sync is not None:
        add("同步主浮窗", None, True)
        submenu.addSeparator()
    for preset in (20, 40, 60, 80, 100):
        add(f"{preset}%", preset, opacity_ok)
    if blur_mode is not None:
        submenu.addSeparator()
        if macos_liquid_glass_supported():
            add("液态玻璃", "glass", blur_ok)
            add("背景模糊", "blur", blur_ok)
        else:
            # 其他平台只有一种效果，打开模糊时保留已保存的 macOS 材质偏好。
            add("背景模糊", blur_mode, blur_ok)
    submenu.menuAction().setEnabled(opacity_ok or blur_ok)


def _trigger_open_about(callback, source=None):
    cb = callback or getattr(source, "_open_settings_cb", None)
    if not callable(cb):
        return
    try:
        cb(page="about")
    except TypeError:
        cb()


def _add_install_update_action(menu, source):
    callback = getattr(source, "_install_update_cb", None)
    if getattr(source, "update_ready", False) and callable(callback):
        menu.addAction(QAction("安装更新", menu, triggered=callback))


def _add_view_update_action(menu, source):
    if not getattr(source, "has_update", False):
        return
    action = menu.addAction("查看更新")
    callback = getattr(source, "_open_settings_cb", None)
    if callable(callback):
        action.triggered.connect(lambda _checked=False: _trigger_open_about(callback, source))
    else:
        action.setEnabled(False)


def _add_settings_action(menu, source, text="设置…"):
    action = menu.addAction(text)
    callback = getattr(source, "_open_settings_cb", None)
    if callable(callback):
        action.triggered.connect(lambda _checked=False: callback())
    else:
        action.setEnabled(False)
