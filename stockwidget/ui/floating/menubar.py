"""macOS 菜单栏行情绘制与控制器；复用行情展示与图表/菜单交互入口。"""

import logging
import time

from PySide6.QtCore import QObject, QPoint, QRect, QSize, Qt, QTimer
from PySide6.QtGui import QColor, QCursor, QFont, QFontMetrics, QGuiApplication, QImage, QPainter
from PySide6.QtWidgets import QApplication

from stockwidget.core.quote_presentation import BidAskCell, MiniChartCell, metric_headers
from stockwidget.core.view_options import (
    MAX_MENUBAR_ITEMS,
    menubar_font_pixels,
)
from stockwidget.platform.capabilities import is_cocoa, menubar_supported
from stockwidget.platform.menubar import NativeMenuBarHost
from stockwidget.ui.controls.mini_chart import mini_chart_width
from stockwidget.ui.controls.quote_view import bid_ask_width, paint_bid_ask


def menubar_message(source) -> str:
    if source.hide_notice.text():
        return source.hide_notice.text()
    if not source.get_surface_metrics("menubar"):
        return "请选择菜单栏显示指标"
    message = source.message_label.text()
    if source._message_kind != "metrics" and message:
        return message
    return "暂无行情" if not source.menubar_model.rowCount() else ""


def _measure_cell_width(model, row: int, col: int, font: QFont, fm: QFontMetrics, dpr: float, mini_chart_type: str) -> int:
    header = str(model.headerData(col, Qt.Horizontal) or "")
    index = model.index(row, col)
    cell = index.data(Qt.UserRole)
    if header == "迷你图" or isinstance(cell, MiniChartCell):
        return round(24 * dpr) if mini_chart_type == "kline" else mini_chart_width(font, mini_chart_type)
    if isinstance(cell, BidAskCell):
        return bid_ask_width(cell, font, max(1, round(2 * dpr)))
    text = str(model.data(index, Qt.DisplayRole) or "")
    # 给最后一个字符留出 2px 余量，避免小数宽度截断。
    return fm.horizontalAdvance(text) + max(2, round(1.5 * dpr))


def _fit_line_widths(model, row: int, cols: list[int], raw_widths: list[int], max_content_px: int,
                     col_gap: int, mini_chart_type: str) -> list[int]:
    if not cols:
        return []
    total_gap = col_gap * max(0, len(cols) - 1)
    available = max(1, max_content_px - total_gap)
    total = sum(raw_widths)
    if total <= available:
        return list(raw_widths)
    fixed = {
        i for i, col in enumerate(cols)
        if str(model.headerData(col, Qt.Horizontal) or "") == "迷你图" and mini_chart_type != "kline"
    }
    fixed_width = sum(raw_widths[i] for i in fixed)
    variable_width = sum(width for i, width in enumerate(raw_widths) if i not in fixed)
    remaining = max(0, available - fixed_width)
    return [
        width if i in fixed else max(1, int(width * remaining / max(1, variable_width)))
        for i, width in enumerate(raw_widths)
    ]


def _paint_line(painter: QPainter, source, model, row: int, cols: list[int], widths: list[int],
                start_x: int, center_y: float, graphic_top: int, graphic_height: int,
                font: QFont, fm: QFontMetrics, col_gap: int, dpr: float) -> None:
    text_height = max(graphic_height, fm.height() + 2)
    text_top = round(center_y - text_height / 2)
    x = start_x
    bid_ask_pad = max(1, round(2 * dpr))
    for i, (col, width) in enumerate(zip(cols, widths)):
        index = model.index(row, col)
        cell = model.data(index, Qt.UserRole)
        painter.save()
        if isinstance(cell, BidAskCell):
            rect = QRect(x, graphic_top, width, max(1, graphic_height))
            painter.setClipRect(rect)
            paint_bid_ask(painter, rect, font, cell, model, bid_ask_pad)
        elif isinstance(cell, MiniChartCell):
            rect = QRect(x, graphic_top, width, max(1, graphic_height))
            painter.setClipRect(rect)
            source.menubar_k_delegate.paint_cell(painter, rect, cell, draw_axis=True)
        else:
            rect = QRect(x, text_top, width, text_height)
            painter.setClipRect(QRect(x, 0, width, painter.device().height()))
            painter.setPen(model.data(index, Qt.ForegroundRole))
            raw = str(model.data(index, Qt.DisplayRole) or "")
            text = fm.elidedText(raw, Qt.ElideRight, max(1, width))
            align = Qt.AlignCenter if len(cols) == 1 else (Qt.AlignLeft | Qt.AlignVCenter)
            painter.drawText(rect, align, text)
        painter.restore()
        x += width + (col_gap if i + 1 < len(cols) else 0)


def _slot_tooltip(source, model, row: int) -> str:
    parts = []
    instrument = source.quotes.instrument_at("menubar", row, 0)
    inst_name = str((instrument or {}).get("name") or "").strip()
    headers = [str(model.headerData(c, Qt.Horizontal) or "") for c in range(model.columnCount())]
    for col, header in enumerate(headers):
        index = model.index(row, col)
        cell = model.data(index, Qt.UserRole)
        if isinstance(cell, MiniChartCell):
            continue
        text = str(model.data(index, Qt.DisplayRole) or "").strip()
        if text:
            parts.append(text)
    if inst_name and "名称" not in headers:
        parts.insert(0, inst_name)
    return " ".join(parts)


_EDGE_PAD_PT = 2


def _menubar_gap_parts(spacing_pt: int, show_separator: bool) -> tuple[int, int, int]:
    """将相邻项间距拆分为左侧余量、右侧余量及可选分隔线槽宽（单位 pt）。"""
    gap_pt = max(2, int(spacing_pt)) if show_separator else max(0, int(spacing_pt))
    left_half = gap_pt // 2
    right_half = gap_pt - left_half
    return left_half, right_half, (1 if show_separator else 0)


def _paint_separator(painter: QPainter, height_px: int, dpr: float, color: QColor, opacity: int) -> None:
    sep_w = max(1, round(dpr * 0.5))
    sep_strip_px = max(1, round(1 * dpr))
    sep_x = (sep_strip_px - sep_w) // 2
    margin_y = max(3, round(height_px * 0.22))
    sep_h = max(4, height_px - margin_y * 2)
    sep_color = QColor(color)
    sep_color.setAlpha(max(24, round(255 * 0.32 * (opacity / 100))))
    painter.save()
    painter.setOpacity(1.0)
    painter.setRenderHint(QPainter.Antialiasing, False)
    painter.fillRect(sep_x, margin_y, sep_w, sep_h, sep_color)
    painter.restore()


def render_menubar_slots(source, height_pt: float = 22.0, dpr: float = 2.0, *,
                         max_slot_width_pt: int = 180,
                         has_leading_icon: bool = False) -> list[tuple[QImage, str]]:
    """渲染 macOS 菜单栏的独立个股项图像列表（最多 4 只，每项返回 (QImage, tooltip)）。"""
    dpr = max(1.0, float(dpr))
    height_px = max(16, round(float(height_pt) * dpr))
    edge_pad_px = round(_EDGE_PAD_PT * dpr)
    col_gap = max(3, round(4 * dpr))
    max_width_px = max(round(60 * dpr), round(max_slot_width_pt * dpr))
    options = source.view_options
    left_half_pt, right_half_pt, sep_pt = _menubar_gap_parts(
        options.menubar_item_spacing, options.menubar_show_separator
    )
    appearance_font, color, opacity, _unicolor = source.get_menubar_appearance()

    message = menubar_message(source)
    if message:
        font = QFont(appearance_font)
        font.setPixelSize(menubar_font_pixels(height_px, dpr, 1, appearance_font.pointSizeF()))
        fm = QFontMetrics(font)
        draw_sep = bool(options.menubar_show_separator and has_leading_icon)
        sep_px = round(sep_pt * dpr) if draw_sep else 0
        pad_left_px = round(right_half_pt * dpr) if has_leading_icon else edge_pad_px
        pad_right_px = edge_pad_px
        text_w = min(round(260 * dpr), max(round(60 * dpr), fm.horizontalAdvance(message) + 2))
        width_px = sep_px + pad_left_px + text_w + pad_right_px
        image = QImage(width_px, height_px, QImage.Format_ARGB32_Premultiplied)
        image.fill(Qt.transparent)
        painter = QPainter(image)
        try:
            if draw_sep:
                _paint_separator(painter, height_px, dpr, color, opacity)
            painter.setOpacity(opacity / 100)
            painter.setFont(font)
            painter.setRenderHint(QPainter.TextAntialiasing)
            painter.setPen(QColor("#ff6666") if source.message_label.text() and source._message_kind is None else color)
            painter.drawText(
                QRect(sep_px + pad_left_px, 0, text_w, height_px),
                Qt.AlignCenter,
                fm.elidedText(message, Qt.ElideRight, max(1, text_w)),
            )
        finally:
            painter.end()
        image.setDevicePixelRatio(dpr)
        return [(image, message)]

    model = source.menubar_model
    rows = min(model.rowCount(), MAX_MENUBAR_ITEMS)
    cols = model.columnCount()
    if rows <= 0 or cols <= 0:
        return []

    if options.effective_menubar_lines == 2:
        top_metrics, bottom_metrics = source.get_menubar_metric_rows()
        header_to_col = {str(model.headerData(c, Qt.Horizontal) or ""): c for c in range(cols)}
        top_cols = [header_to_col[header] for header in metric_headers(top_metrics) if header in header_to_col]
        bottom_cols = [header_to_col[header] for header in metric_headers(bottom_metrics) if header in header_to_col]
        if not top_cols and bottom_cols:
            top_cols, bottom_cols = bottom_cols, []
    else:
        top_cols, bottom_cols = list(range(cols)), []
    two_line = bool(bottom_cols)
    effective_lines = 2 if two_line else 1
    px_size = menubar_font_pixels(height_px, dpr, effective_lines, appearance_font.pointSizeF())
    font = QFont(appearance_font)
    font.setPixelSize(px_size)
    fm = QFontMetrics(font)
    source.menubar_k_delegate.set_point_size(max(5, round(px_size / dpr)))
    max_content_px = max(1, max_width_px - edge_pad_px * 2)

    slots: list[tuple[QImage, str]] = []
    for row in range(rows):
        has_left = row > 0 or has_leading_icon
        has_right = row + 1 < rows
        draw_sep = bool(options.menubar_show_separator and has_left)
        sep_px = round(sep_pt * dpr) if draw_sep else 0
        pad_left_px = round(right_half_pt * dpr) if has_left else edge_pad_px
        pad_right_px = round(left_half_pt * dpr) if has_right else edge_pad_px

        top_raw = [_measure_cell_width(model, row, col, font, fm, dpr, options.mini_chart_type) for col in top_cols]
        bottom_raw = [
            _measure_cell_width(model, row, col, font, fm, dpr, options.mini_chart_type) for col in bottom_cols
        ]
        top_widths = _fit_line_widths(model, row, top_cols, top_raw, max_content_px, col_gap, options.mini_chart_type)
        bottom_widths = _fit_line_widths(
            model, row, bottom_cols, bottom_raw, max_content_px, col_gap, options.mini_chart_type
        )
        top_line_w = sum(top_widths) + col_gap * max(0, len(top_widths) - 1)
        bottom_line_w = sum(bottom_widths) + col_gap * max(0, len(bottom_widths) - 1)
        content_w = max(round(20 * dpr), top_line_w, bottom_line_w)
        width_px = sep_px + pad_left_px + content_w + pad_right_px
        origin_x = sep_px + pad_left_px

        image = QImage(width_px, height_px, QImage.Format_ARGB32_Premultiplied)
        image.fill(Qt.transparent)
        painter = QPainter(image)
        try:
            if draw_sep:
                _paint_separator(painter, height_px, dpr, color, opacity)
            painter.setOpacity(opacity / 100)
            painter.setFont(font)
            painter.setRenderHint(QPainter.TextAntialiasing)
            painter.setRenderHint(QPainter.Antialiasing)
            if two_line:
                half = height_px // 2
                top_start_x = origin_x + (content_w - top_line_w) // 2
                bottom_start_x = origin_x + (content_w - bottom_line_w) // 2
                _paint_line(
                    painter, source, model, row, top_cols, top_widths,
                    top_start_x, height_px * 0.27, 1, max(1, half - 1),
                    font, fm, col_gap, dpr,
                )
                _paint_line(
                    painter, source, model, row, bottom_cols, bottom_widths,
                    bottom_start_x, height_px * 0.73, half, max(1, height_px - half - 1),
                    font, fm, col_gap, dpr,
                )
            else:
                start_x = origin_x + (content_w - top_line_w) // 2
                _paint_line(
                    painter, source, model, row, top_cols, top_widths,
                    start_x, height_px * 0.5, 2, max(1, height_px - 4),
                    font, fm, col_gap, dpr,
                )
        finally:
            painter.end()
        image.setDevicePixelRatio(dpr)
        slots.append((image, _slot_tooltip(source, model, row)))
    return slots


_ICON_SLOT = -1


def _icon_image(icon, height_pt, dpr, *, right_pad_pt: int = _EDGE_PAD_PT):
    size = min(18, round(height_pt) - 2)
    left_pad = _EDGE_PAD_PT
    right_pad = max(0, int(right_pad_pt))
    image = QImage(round((left_pad + size + right_pad) * dpr), round(height_pt * dpr), QImage.Format_ARGB32_Premultiplied)
    image.setDevicePixelRatio(dpr)
    image.fill(Qt.transparent)
    with QPainter(image) as painter:
        pixmap = icon.pixmap(QSize(size, size), dpr)
        painter.drawPixmap(QRect(left_pad, round((height_pt - size) / 2), size, size), pixmap)
    return image


class MenuBarController(QObject):
    """协调 macOS 菜单栏状态项生命周期、自动配色监测与点击交互。"""

    def __init__(self, source, open_settings, parent=None, *, tray=None):
        super().__init__(parent)
        self.source = source
        self.tray = tray
        self._pressed = None
        self._preview = False
        self._waiting_since = None
        source.set_open_settings_callback(open_settings)
        self.native = None
        self._active = False
        self._closed = False
        self._refresh_pending = False
        self._last_dark = None
        self._active_menu = None
        self._closing_menu = False
        self._suppress_menu_until = 0.0
        self._last_menu_slot = None
        self._last_menu_anchor = QRect()

        self.timer = QTimer(self)
        self.timer.setInterval(1000)
        self.timer.timeout.connect(self.refresh)
        self._drag_timer = QTimer(self)
        self._drag_timer.setInterval(16)
        self._drag_timer.timeout.connect(self._poll_pointer)

        source.menubar_options_changed.connect(self.apply_mode)
        source.widget_visibility_changed.connect(self.apply_mode)
        source.presentation_changed.connect(self.schedule_refresh)
        source.drag_moved.connect(self._drag_moved)
        source.drag_finished.connect(self._drag_finished)
        QGuiApplication.styleHints().colorSchemeChanged.connect(self.schedule_refresh)
        QApplication.instance().paletteChanged.connect(self.schedule_refresh)

        source.set_menubar_visibility_provider(lambda: self._active and not self._closed)
        source.set_menubar_dark_provider(self._is_dark_menubar)

    @property
    def enabled(self) -> bool:
        return (
            menubar_supported()
            and self.source.widget_visible
            and (self._preview or (
                self.source.view_options.menubar_enabled and self.source.display_mode != "float"
            ))
        )

    def _status(self, text: str):
        if self.source.menubar_status != text:
            self.source.menubar_status = text
            self.source.menubar_status_changed.emit(text)

    def _is_dark_menubar(self) -> bool | None:
        if self.native is None or self._closed:
            return None
        try:
            return self.native.is_dark_menubar()
        except Exception:
            return None

    def screen(self):
        if not self._active:
            return None
        rect = self.native.active_rect() if self.native is not None else None
        if rect is not None:
            point = QPoint(rect[0] + rect[2] // 2, rect[1] + rect[3] // 2)
            target = QApplication.screenAt(point)
            if target is not None:
                return target
        return QApplication.primaryScreen()

    def apply_mode(self):
        if self._closed:
            return
        if self.enabled:
            if not self.timer.isActive():
                self.timer.start()
            self.refresh()
        else:
            self.timer.stop()
            self._stop_pointer_tracking()
            self._waiting_since = None
            self._close_context_menu()
            if self.native:
                self.native.hide()
            self._pressed = None
            self._active = False
            self._sync_tray()
            if not self.source.widget_visible:
                self._status("已隐藏")
            elif self.source.view_options.menubar_enabled:
                self._status("浮窗显示中，可拖至屏幕顶部菜单栏")
            else:
                self._status("菜单栏显示已关闭")
        if not self.source.widget_visible or (self.source.display_mode == "menubar" and self._active):
            self.source.hide()
        else:
            self.source.show()
        self.source.sync_refresh_timer()

    def schedule_refresh(self):
        if not self._closed and self.enabled and not self._refresh_pending:
            self._refresh_pending = True
            QTimer.singleShot(0, self, self.refresh)

    def _display_dpr(self) -> float:
        screen = self.screen() or QApplication.primaryScreen()
        if screen is not None:
            return max(1.0, float(screen.devicePixelRatio()))
        return max(1.0, float(self.source.devicePixelRatioF()))

    def _sync_tray(self):
        if self.tray is not None:
            self.tray.setVisible(not self._active and not self.source.view_options.hide_tray_icon)

    def _present(self, height_pt, dpr):
        options = self.source.view_options
        has_icon = self.tray is not None and not options.hide_tray_icon
        slots = render_menubar_slots(
            self.source, height_pt=height_pt, dpr=dpr, has_leading_icon=has_icon
        )
        regions = list(enumerate(slots))
        template = False
        if has_icon:
            icon = self.tray.icon()
            template = icon.isMask()
            left_half_pt, _right_half_pt, _sep_pt = _menubar_gap_parts(
                options.menubar_item_spacing, options.menubar_show_separator
            )
            icon_right_pad = left_half_pt if slots else _EDGE_PAD_PT
            regions.insert(
                0,
                (_ICON_SLOT, (_icon_image(icon, height_pt, dpr, right_pad_pt=icon_right_pad), self.tray.toolTip())),
            )
        self.native.present([
            (slot, image.width(), image.height(), image.bytesPerLine(), bytes(image.constBits()),
             image.width() / dpr, image.height() / dpr, tooltip, slot == _ICON_SLOT and template)
            for slot, (image, tooltip) in regions
        ])

    def refresh(self):
        self._refresh_pending = False
        if self._closed or not self.enabled or self._pressed is not None:
            return
        was_active = self._active
        try:
            if not is_cocoa():
                raise OSError("菜单栏显示需要 macOS 桌面会话")
            if self.native is None:
                self.native = NativeMenuBarHost(self._native_click)
            height_pt = self.native.thickness()
            dpr = self._display_dpr()
            height_px = max(16, round(height_pt * dpr))
            self.source.set_menubar_geometry(height_px, dpr)

            dark = self._is_dark_menubar()
            if dark is not None and dark != self._last_dark:
                self._last_dark = dark
                if self.source.view_options.menubar_auto_color:
                    self.source._sync_colors_to_views()

            self._present(height_pt, dpr)
            # 首次挂载状态按钮后再采样一次真实菜单栏深浅外观，确保与壁纸一致。
            refreshed_dark = self._is_dark_menubar()
            if refreshed_dark is not None and refreshed_dark != self._last_dark:
                self._last_dark = refreshed_dark
                if self.source.view_options.menubar_auto_color:
                    self.source._sync_colors_to_views()
                    self._present(height_pt, dpr)

            # AppKit 首次挂载和快速重建时，窗口会暂时没有大小或位于屏外。
            # 不在此时销毁重建它，否则每次重试都会再次从零开始。
            rect = self.native.active_rect()
            self._active = rect is not None and QApplication.screenAt(QRect(*rect).center()) is not None
            if self._active:
                self._waiting_since = None
                page = self.source.quotes.get_page("menubar")
                self._status(f"已显示在菜单栏 · 第 {page.index + 1}/{page.count} 页")
                if not was_active and self.source.display_mode == "menubar":
                    self.source.hide()
            else:
                if self._waiting_since is None:
                    self._waiting_since = time.monotonic()
                self._status("等待菜单栏显示，暂用浮窗")
                if self.source.display_mode == "menubar":
                    self.source.show()
        except (OSError, ValueError) as error:
            self._waiting_since = None
            if self.native:
                self.native.hide()
            self._active = False
            status = f"{error}；暂用浮窗，将自动重试"
            if self.source.menubar_status != status:
                logging.getLogger(__name__).warning("%s", status)
            self._status(status)
            if self.source.display_mode == "menubar":
                self.source.show()
        waiting = self._waiting_since is not None and time.monotonic() - self._waiting_since < 1
        interval = 60 if waiting else 1000
        if self.timer.interval() != interval:
            self.timer.setInterval(interval)
        self._sync_tray()
        if was_active != self._active:
            self.source.sync_refresh_timer()

    def _native_click(self, slot: int, kind: str, rect, pos=None):
        cursor = QPoint(*pos) if pos is not None else QCursor.pos()
        anchor = QRect(*rect) if rect is not None else QRect(cursor.x() - 24, cursor.y() - 12, 48, 24)
        # 保证在 AppKit 返回后才打开菜单或移除当前状态项。
        QTimer.singleShot(0, self, lambda: self._pointer(slot, kind, anchor, cursor))

    def _over_bar(self, cursor):
        screen = QApplication.screenAt(cursor)
        if screen is None:
            return False
        top = screen.geometry().top()
        inset = screen.availableGeometry().top() - top
        # 刘海屏预留区域可能高于状态按钮。自动隐藏时仍保留顶部吸附区。
        return 0 <= cursor.y() - top < (inset if 16 <= inset <= 64 else 22)

    def _drag_moved(self):
        source = self.source
        options = source.view_options
        if (self._closed or source._drag_surface != "float" or source.display_mode != "float"
                or (options.menubar_enabled and options.menubar_dual_open)):
            return
        over = self._over_bar(source._drag_global_pos)
        if over != self._preview:
            # 保留浮窗的鼠标捕获，松开时再隐藏它、写入显示位置。
            self._preview = over
            self.apply_mode()

    def _drag_finished(self, accepted):
        source = self.source
        if self._closed:
            return
        if source._drag_surface == "menubar":
            self._stop_pointer_tracking()
            self._pressed = None
            if accepted:
                source.set_display_mode("float")
                if source.isVisible():
                    source.raise_()
                    source.activateWindow()
            else:
                self.apply_mode()
        elif self._preview:
            self._preview = False
            # 即使挂载失败，也不能把拖入菜单栏时的屏外坐标写回配置。
            source.move(source._drag_start_window_pos)
            if not accepted or (not self._active and self._waiting_since is None):
                self.apply_mode()
            elif source.view_options.menubar_enabled:
                source.set_display_mode("menubar")
            else:
                source.set_view_options(menubar_enabled=True)

    def _stop_pointer_tracking(self):
        self._drag_timer.stop()
        if self.native is not None and hasattr(self.native, "stop_tracking"):
            self.native.stop_tracking()

    def _poll_pointer(self):
        if self._closed or self._pressed is None or self.native is None:
            self._stop_pointer_tracking()
            return
        poll = getattr(self.native, "poll_pointer", None)
        if not callable(poll):
            self._drag_timer.stop()
            return
        sample = poll()
        if not sample:
            return
        kind, pos = sample
        slot, _start, anchor = self._pressed
        cursor = QPoint(*pos) if pos is not None else QCursor.pos()
        self._pointer(slot, kind, anchor, cursor)

    def _show_drag_preview(self):
        source = self.source
        if source.isVisible():
            return
        # 拖动预览期间不抢占窗口激活，避免 AppKit 中断菜单栏拖出跟踪。
        previous = source.testAttribute(Qt.WA_ShowWithoutActivating)
        source.setAttribute(Qt.WA_ShowWithoutActivating, True)
        try:
            source.show()
            source.raise_()
        finally:
            source.setAttribute(Qt.WA_ShowWithoutActivating, previous)

    def _pointer(self, slot, kind, anchor, cursor):
        if self._closed or not self._active:
            return
        if kind == "press":
            self._pressed = (slot, QPoint(cursor), QRect(anchor))
            if self.native is not None and getattr(self.native, "live_tracking", False):
                self._drag_timer.start()
            return
        if kind == "cancel":
            self._stop_pointer_tracking()
            self._pressed = None
            if self.source._dragging:
                self.source.finish_drag(False)
            return
        if kind not in ("move", "release"):
            self._dispatch_click(slot, kind, anchor)
            return
        if self._pressed is None:
            return
        pressed_slot, start, pressed_anchor = self._pressed
        effective_anchor = anchor if anchor.isValid() else pressed_anchor
        source = self.source
        moved = (cursor - start).manhattanLength() >= QApplication.startDragDistance()
        releasing = kind == "release"
        if releasing:
            self._stop_pointer_tracking()
        if not source._dragging and not moved:
            if releasing:
                self._pressed = None
                if slot == pressed_slot and effective_anchor.adjusted(-10, -6, 10, 6).contains(cursor):
                    self._dispatch_click(slot, "left", effective_anchor)
            return
        if source.view_options.menubar_dual_open:
            self._stop_pointer_tracking()
            self._pressed = None
            return
        if not source._dragging:
            self._close_context_menu()
            size = source.position_controller.full_geometry().size()
            source.begin_drag(start, surface="menubar", offset=QPoint(size.width() // 2, min(12, size.height() // 2)))
        source.move_drag(cursor)
        over = self._over_bar(cursor)
        if releasing:
            source.finish_drag(not over)
        elif over:
            source.hide()
        elif not source.isVisible():
            self._show_drag_preview()

    def _dispatch_click(self, slot: int, button: str, anchor: QRect):
        if self._closed or not self._active:
            return
        if slot == _ICON_SLOT and self.tray is not None:
            self._close_context_menu()
            if self.native is not None:
                self.native.activate_app()
            self.tray.show_cocoa_menu(anchor)
            return
        if button == "right":
            self._show_context_menu(slot, anchor)
            return
        self._close_context_menu()
        if menubar_message(self.source):
            return
        if 0 <= slot < self.source.menubar_model.rowCount():
            opened = self.source.history.toggle_or_open_row("menubar", slot, 0, anchor_rect=anchor)
            if opened and self.native is not None:
                self.native.activate_app()

    def _close_context_menu(self):
        menu = self._active_menu
        if menu is not None:
            self._closing_menu = True
            try:
                menu.close()
            finally:
                self._closing_menu = False
            self._active_menu = None

    def _on_menu_about_to_hide(self, menu):
        if self._active_menu is menu:
            self._active_menu = None
        if not self._closing_menu and not getattr(menu, "was_closed_programmatically", False):
            hit_slot = self._last_menu_anchor.isValid() and self._last_menu_anchor.adjusted(-4, -4, 4, 4).contains(
                QCursor.pos()
            )
            self._suppress_menu_until = time.monotonic() + 0.35 if hit_slot else 0.0
        else:
            self._suppress_menu_until = 0.0
        menu.deleteLater()

    def _show_context_menu(self, slot: int, anchor: QRect):
        if self._active_menu is not None and self._active_menu.isVisible():
            same_slot = self._last_menu_slot == slot
            self._close_context_menu()
            if same_slot:
                self._suppress_menu_until = 0.0
                return
        if self._last_menu_slot == slot and time.monotonic() < self._suppress_menu_until:
            self._suppress_menu_until = 0.0
            return
        self._last_menu_slot = slot
        self._last_menu_anchor = QRect(anchor)
        if self.native is not None:
            self.native.activate_app()
        menu = self.source.build_context_menu("menubar")
        self._active_menu = menu
        menu.aboutToHide.connect(lambda m=menu: self._on_menu_about_to_hide(m))
        menu.popup(anchor.bottomLeft() + QPoint(0, 1))

    def close(self):
        self._closed = True
        self._stop_pointer_tracking()
        if self._pressed is not None and self.source._dragging:
            self.source.finish_drag(False)
        self._pressed = None
        self.timer.stop()
        self._close_context_menu()
        self._active = False
        if self.native:
            self.native.close()
            self.native = None
