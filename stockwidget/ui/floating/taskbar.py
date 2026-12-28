"""任务栏行情绘制及显示位置协调；复用行情展示和浮窗交互入口。"""

from PySide6.QtCore import QObject, QPoint, QRect, QRectF, Qt, QTimer
from PySide6.QtGui import QColor, QCursor, QFont, QFontMetrics, QImage, QPainter
from PySide6.QtWidgets import QApplication

from stockwidget.core.quote_presentation import BidAskCell, MiniChartCell, metric_headers
from stockwidget.core.view_options import matrix_slot, taskbar_content_height, taskbar_font_pixels
from stockwidget.diagnostics import log_error
from stockwidget.platform.taskbar import NativeTaskbarWindow, find_taskbar, taskbar_pointer
from stockwidget.ui.controls.quote_view import bid_ask_width, paint_bid_ask, paint_pager, paint_quote_grid, pager_hit, pager_size
from stockwidget.ui.controls.mini_chart import mini_chart_width, paint_amplitude_axis
from stockwidget.ui.controls.style import accent_color


def taskbar_message(source):
    if source.installing_update:
        return source.message_label.text()
    if source.hide_notice.text():
        return source.hide_notice.text()
    if not source.get_surface_metrics("taskbar"):
        return "请选择任务栏显示指标"
    message = source.message_label.text()
    if source._message_kind != "metrics" and message:
        return message
    return "暂无行情" if not source.taskbar_model.rowCount() else ""


def _taskbar_pager_orientation(source):
    return Qt.Horizontal if source.view_options.taskbar_layout_mode == "horizontal" else Qt.Vertical


def taskbar_pager_rect(source, height, dpi):
    page = source.quotes.get_page("taskbar")
    if page.controls and not taskbar_message(source):
        options = source.view_options
        raw_top, raw_bottom = source.quotes.effective_metric_rows("taskbar")
        visual_rows = options.taskbar_visual_text_lines(raw_top, raw_bottom)
        appearance_font, *_ = source.get_taskbar_appearance()
        font = QFont(appearance_font)
        font.setPixelSize(taskbar_font_pixels(height, dpi, visual_rows, font.pointSizeF()))
        orientation = _taskbar_pager_orientation(source)
        width = pager_size(page, font, round(38 * dpi / 96), orientation=orientation).width()
        return QRect(0, 0, width, height)
    return QRect()


def _taskbar_measure_cell(model, row, col, font, fm, scale, mini_chart_type, padding):
    header = model.headerData(col, Qt.Horizontal)
    if header == "迷你图":
        return round(30 * scale) if mini_chart_type == "kline" else mini_chart_width(font, mini_chart_type)
    index = model.index(row, col)
    cell = index.data(Qt.UserRole)
    if isinstance(cell, BidAskCell):
        return bid_ask_width(cell, font, padding)
    return fm.horizontalAdvance(str(index.data())) + padding * 2 + 2


def _paint_taskbar_cell(painter, source, model, row, col, rect, font, fm, padding, align, *, draw_axis=True):
    index = model.index(row, col)
    cell = model.data(index, Qt.UserRole)
    painter.save()
    painter.setClipRect(rect)
    if isinstance(cell, BidAskCell):
        paint_bid_ask(painter, rect, font, cell, model, padding)
    elif isinstance(cell, MiniChartCell):
        source.taskbar_k_delegate.paint_cell(painter, rect, cell, draw_axis=draw_axis)
    else:
        painter.setPen(model.data(index, Qt.ForegroundRole))
        text = fm.elidedText(str(model.data(index, Qt.DisplayRole)), Qt.ElideRight, max(0, rect.width() - padding * 2))
        painter.drawText(rect.adjusted(padding, 0, -padding, 0), int(align), text)
    painter.restore()


def _scale_widths(widths: list[int], available: int, fixed_indices=()) -> list[int]:
    total = sum(widths)
    if total <= available or not widths:
        return list(widths)
    fixed = set(fixed_indices)
    fixed_width = sum(widths[i] for i in fixed)
    variable_width = sum(w for i, w in enumerate(widths) if i not in fixed)
    remaining = max(0, available - fixed_width)
    return [
        w if i in fixed else max(1, int(w * remaining / max(1, variable_width)))
        for i, w in enumerate(widths)
    ]


def _render_taskbar_grid(
    source,
    model,
    height,
    dpi,
    scale,
    content_width,
    pager_rect,
    pager_orientation,
    font,
    fm,
    color,
    opacity,
    hit_regions,
):
    """渲染任务栏的横向、矩阵、双行、双列及纵向指标卡片网格（总文字高度不超过 4 行）。"""
    options = source.view_options
    rows, cols = model.rowCount(), model.columnCount()
    layout_mode = options.taskbar_layout_mode
    metric_dir = options.taskbar_metric_direction
    two_line = options.effective_taskbar_lines == 2
    dual_col = options.taskbar_is_dual_column
    dual_align = options.float_dual_row_align
    grid_rows, grid_cols = options.taskbar_grid_dimensions
    order = options.taskbar_matrix_order if layout_mode == "matrix" else "row_major"

    raw_top, raw_bottom = source.quotes.effective_metric_rows("taskbar")
    top_metrics, bottom_metrics = options.taskbar_render_metric_rows(raw_top, raw_bottom)
    header_to_col = {str(model.headerData(c, Qt.Horizontal) or ""): c for c in range(cols)}
    top_cols = [header_to_col[h] for h in metric_headers(top_metrics) if h in header_to_col]
    bottom_cols = [header_to_col[h] for h in metric_headers(bottom_metrics) if h in header_to_col]
    if not top_cols and bottom_cols:
        top_cols, bottom_cols = bottom_cols, []

    slots: dict[tuple[int, int], int] = {}
    capacity = grid_rows * grid_cols
    for idx in range(min(rows, capacity)):
        r, c = matrix_slot(idx, grid_rows, grid_cols, order)
        if 0 <= r < grid_rows and 0 <= c < grid_cols:
            slots[(r, c)] = idx

    page = source.quotes.get_page("taskbar")
    active_cols = grid_cols if page.count > 1 else max((c + 1 for (_r, c) in slots), default=1)
    active_cols = max(1, active_cols)

    spacing_px = options.menubar_item_spacing
    card_pad_x = max(2, round((3 + spacing_px / 2) * scale))
    metric_gap = max(2, round((2 + spacing_px) * scale))
    cell_pad_x = max(2, round((2 + spacing_px / 2) * scale))
    tight_pad = max(1, round(2 * scale))
    min_slot_w = round(60 * scale) if (active_cols == 1 and two_line and metric_dir == "column") else max(
        round(28 * scale), fm.horizontalAdvance("—") + card_pad_x * 2
    )

    slot_row_h = max(1, (height - 4) // grid_rows)
    row_bounds = [
        (2 + r * slot_row_h, height - 2 if r == grid_rows - 1 else 2 + (r + 1) * slot_row_h)
        for r in range(grid_rows)
    ]

    col_widths = [0] * active_cols
    sub_widths: dict[int, list[int]] = {}
    dual_col_widths: dict[int, tuple[int, int, int]] = {}
    max_seen = min_slot_w

    if dual_col:
        gap = metric_gap if (top_cols and bottom_cols) else 0
        for c in range(active_cols):
            lw = rw = 0
            has_item = False
            for r in range(grid_rows):
                idx = slots.get((r, c))
                if idx is None:
                    continue
                has_item = True
                for m in top_cols:
                    lw = max(lw, _taskbar_measure_cell(model, idx, m, font, fm, scale, options.mini_chart_type, tight_pad))
                for m in bottom_cols:
                    rw = max(rw, _taskbar_measure_cell(model, idx, m, font, fm, scale, options.mini_chart_type, tight_pad))
            if has_item:
                dual_col_widths[c] = (lw, rw, gap)
                col_widths[c] = max(min_slot_w, lw + gap + rw + card_pad_x * 2)
                max_seen = max(max_seen, col_widths[c])
        col_widths = [w if w > 0 else max_seen for w in col_widths]
    elif two_line:
        for c in range(active_cols):
            cw = 0
            for r in range(grid_rows):
                idx = slots.get((r, c))
                if idx is None:
                    continue
                top_raw = [_taskbar_measure_cell(model, idx, m, font, fm, scale, options.mini_chart_type, tight_pad) for m in top_cols]
                bot_raw = [_taskbar_measure_cell(model, idx, m, font, fm, scale, options.mini_chart_type, tight_pad) for m in bottom_cols]
                top_w = sum(top_raw) + metric_gap * max(0, len(top_raw) - 1)
                bot_w = sum(bot_raw) + metric_gap * max(0, len(bot_raw) - 1)
                cw = max(cw, top_w, bot_w)
            if cw > 0:
                col_widths[c] = max(min_slot_w, cw + card_pad_x * 2)
                max_seen = max(max_seen, col_widths[c])
        col_widths = [w if w > 0 else max_seen for w in col_widths]
    elif metric_dir == "column":
        edge_extra = max(0, card_pad_x - cell_pad_x) * 2
        for c in range(active_cols):
            widths = [0] * len(top_cols)
            has_item = False
            for r in range(grid_rows):
                idx = slots.get((r, c))
                if idx is None:
                    continue
                has_item = True
                for i, m in enumerate(top_cols):
                    w = _taskbar_measure_cell(model, idx, m, font, fm, scale, options.mini_chart_type, cell_pad_x)
                    header = model.headerData(m, Qt.Horizontal)
                    if header != "迷你图":
                        maximum = 360 if header == "盘口" else 180
                        w = min(round(maximum * scale), w)
                    widths[i] = max(widths[i], w)
            if has_item:
                sub_widths[c] = widths
                col_widths[c] = max(min_slot_w, sum(widths) + edge_extra)
                max_seen = max(max_seen, col_widths[c])
        col_widths = [w if w > 0 else max_seen for w in col_widths]
    else:
        for c in range(active_cols):
            cw = 0
            for r in range(grid_rows):
                idx = slots.get((r, c))
                if idx is None:
                    continue
                for m in top_cols:
                    cw = max(cw, _taskbar_measure_cell(model, idx, m, font, fm, scale, options.mini_chart_type, tight_pad))
            if cw > 0:
                col_widths[c] = max(min_slot_w, cw + card_pad_x * 2)
                max_seen = max(max_seen, col_widths[c])
        col_widths = [w if w > 0 else max_seen for w in col_widths]

    col_widths = _scale_widths(col_widths, content_width)
    total_w = max(1, sum(col_widths))
    image = QImage(max(1, total_w + pager_rect.width()), height, QImage.Format_ARGB32_Premultiplied)
    image.fill(QColor(0, 0, 0, 1))
    painter = QPainter(image)
    painter.setOpacity(opacity / 100)
    painter.setFont(font)
    painter.setRenderHint(QPainter.TextAntialiasing)
    try:
        if not pager_rect.isEmpty():
            paint_pager(painter, pager_rect, page, color, font, orientation=pager_orientation)
        x0 = pager_rect.width()
        source.taskbar_k_delegate.set_point_size(max(5, round(font.pixelSize() * 72 / dpi)))

        col_positions = []
        cx = x0
        for cw in col_widths:
            col_positions.append((cx, cw))
            cx += cw

        if not two_line and metric_dir == "column" and grid_rows > 1 and options.mini_chart_type == "amplitude":
            edge_pad = max(0, card_pad_x - cell_pad_x)
            for c, (col_x, cw) in enumerate(col_positions):
                widths = sub_widths.get(c)
                if not widths:
                    continue
                fixed = {
                    i for i, m in enumerate(top_cols)
                    if model.headerData(m, Qt.Horizontal) == "迷你图" and options.mini_chart_type != "kline"
                }
                fitted = _scale_widths(widths, max(1, cw - edge_pad * 2), fixed)
                mx = col_x + edge_pad
                for i, (m, mw) in enumerate(zip(top_cols, fitted)):
                    if model.headerData(m, Qt.Horizontal) == "迷你图":
                        limits = None
                        for r in range(grid_rows):
                            idx = slots.get((r, c))
                            if idx is not None:
                                cell = model.index(idx, m).data(Qt.UserRole)
                                if isinstance(cell, MiniChartCell) and cell.limits is not None:
                                    limits = cell.limits
                                    break
                        if limits is not None:
                            paint_amplitude_axis(painter, QRect(mx, 2, mw, height - 4), limits)
                    mx += mw

        for r, (top, bottom) in enumerate(row_bounds):
            slot_h = max(1, bottom - top)
            for c, (col_x, cw) in enumerate(col_positions):
                idx = slots.get((r, c))
                if idx is None:
                    continue
                slot_rect = QRect(col_x, top, cw, slot_h)
                if hit_regions is not None:
                    hit_regions.append((slot_rect, idx, 0))
                inner_w = max(1, cw - card_pad_x * 2)

                if dual_col:
                    lw, rw, gap = dual_col_widths.get(c, (inner_w, 0, 0))
                    if lw + gap + rw > inner_w and (lw + rw) > 0:
                        g = min(gap, max(0, inner_w - 2)) if (top_cols and bottom_cols) else 0
                        avail = max(1, inner_w - g)
                        lw_s = max(1, int(lw * avail / (lw + rw))) if lw else 0
                        rw_s = max(1, avail - lw_s) if rw else 0
                        lw, rw, gap = lw_s, rw_s, g
                    stack_rows = max(1, len(top_cols), len(bottom_cols))
                    line_h = max(1, slot_h // stack_rows)
                    for col_metrics, col_left, col_w in (
                        (top_cols, col_x + card_pad_x, lw),
                        (bottom_cols, col_x + card_pad_x + lw + gap, rw),
                    ):
                        if not col_metrics or col_w <= 0:
                            continue
                        stack_h = len(col_metrics) * line_h
                        if dual_align == "right":
                            sy = bottom - stack_h
                        elif dual_align == "center":
                            sy = top + (slot_h - stack_h) // 2
                        else:
                            sy = top
                        for i, m in enumerate(col_metrics):
                            y = sy + i * line_h
                            h = max(1, min(bottom - y, line_h))
                            rect = QRect(col_left, y, col_w, h)
                            _paint_taskbar_cell(
                                painter, source, model, idx, m, rect, font, fm, 1,
                                Qt.AlignHCenter | Qt.AlignVCenter, draw_axis=True,
                            )
                elif two_line:
                    sub_h = max(1, slot_h // 2)
                    lines = (
                        ((top_cols, top, sub_h), (bottom_cols, top + sub_h, max(1, bottom - (top + sub_h))))
                        if bottom_cols
                        else ((top_cols, top, slot_h),)
                    )
                    for line_cols, line_y, line_h in lines:
                        if not line_cols:
                            continue
                        raw_w = [_taskbar_measure_cell(model, idx, m, font, fm, scale, options.mini_chart_type, tight_pad) for m in line_cols]
                        available = max(1, inner_w - metric_gap * max(0, len(line_cols) - 1))
                        line_w = _scale_widths(raw_w, available)
                        line_total = sum(line_w) + metric_gap * max(0, len(line_w) - 1)
                        if dual_align == "right":
                            lx = col_x + card_pad_x + max(0, inner_w - line_total)
                        elif dual_align == "center":
                            lx = col_x + card_pad_x + max(0, (inner_w - line_total) // 2)
                        else:
                            lx = col_x + card_pad_x
                        for i, (m, w) in enumerate(zip(line_cols, line_w)):
                            rect = QRect(lx, line_y, w, line_h)
                            _paint_taskbar_cell(
                                painter, source, model, idx, m, rect, font, fm, tight_pad,
                                Qt.AlignHCenter | Qt.AlignVCenter, draw_axis=True,
                            )
                            lx += w + (metric_gap if i + 1 < len(line_cols) else 0)
                elif metric_dir == "column":
                    edge_pad = max(0, card_pad_x - cell_pad_x)
                    widths = sub_widths.get(c, [])
                    fixed = {
                        i for i, m in enumerate(top_cols)
                        if model.headerData(m, Qt.Horizontal) == "迷你图" and options.mini_chart_type != "kline"
                    }
                    fitted = _scale_widths(widths, max(1, cw - edge_pad * 2), fixed)
                    mx = col_x + edge_pad
                    for m, mw in zip(top_cols, fitted):
                        rect = QRect(mx, top, mw, slot_h)
                        cell = model.index(idx, m).data(Qt.UserRole)
                        draw_axis = not (grid_rows > 1 and isinstance(cell, MiniChartCell) and cell.kind == "amplitude")
                        align = int(model.data(model.index(idx, m), Qt.TextAlignmentRole))
                        _paint_taskbar_cell(painter, source, model, idx, m, rect, font, fm, cell_pad_x, align, draw_axis=draw_axis)
                        mx += mw
                else:
                    stack_rows = max(1, len(top_cols))
                    line_h = max(1, slot_h // stack_rows)
                    for i, m in enumerate(top_cols):
                        y = top + i * line_h
                        h = max(1, bottom - y) if i == stack_rows - 1 else line_h
                        rect = QRect(col_x + card_pad_x, y, inner_w, h)
                        _paint_taskbar_cell(
                            painter, source, model, idx, m, rect, font, fm, 1,
                            Qt.AlignHCenter | Qt.AlignVCenter, draw_axis=True,
                        )

        if source.grid_visible:
            grid_color = QColor(color)
            grid_color.setAlpha(80)
            bounds = QRectF(x0, 2, total_w, height - 4).adjusted(0.5, 0.5, -0.5, -0.5)
            col_edges = []
            edge = x0
            for cw in col_widths[:-1]:
                edge += cw
                col_edges.append(edge - 0.5)
            max_row_limit = grid_rows if page.count > 1 else min(grid_rows, max((r + 1 for (r, _c) in slots), default=0) + 1)
            row_edges = [2 + r * slot_row_h - 0.5 for r in range(1, min(grid_rows, max_row_limit))]
            paint_quote_grid(painter, bounds, grid_color, col_edges, row_edges, radius=3 * scale)
    finally:
        painter.end()
    return image


def render_taskbar(source, height, dpi=96, max_width=480, hit_regions=None, *, opacity_override=None):
    """Render independent metrics/style and layout (vertical/horizontal/matrix, <= 4 text lines) at physical DPI."""
    scale = dpi / 96
    if hit_regions is not None:
        hit_regions.clear()
    options = source.view_options
    padding = max(2, round((3 + options.menubar_item_spacing / 2) * scale))
    raw_top, raw_bottom = source.quotes.effective_metric_rows("taskbar")
    visual_rows = options.taskbar_visual_text_lines(raw_top, raw_bottom)
    appearance_font, color, opacity, _unicolor = source.get_taskbar_appearance()
    if opacity_override is not None:
        opacity = opacity_override
    font = QFont(appearance_font)
    font.setPixelSize(taskbar_font_pixels(height, dpi, visual_rows, font.pointSizeF()))
    fm = QFontMetrics(font)
    model = source.taskbar_model
    rows, cols = model.rowCount(), model.columnCount()
    message = taskbar_message(source)
    if message:
        text = message
        width = min(max_width, max(round(120 * scale), fm.horizontalAdvance(text) + padding * 2))
        image = QImage(width, height, QImage.Format_ARGB32_Premultiplied)
        image.fill(QColor(0, 0, 0, 1))
        painter = QPainter(image)
        painter.setOpacity(opacity / 100)
        painter.setFont(font)
        painter.setPen(QColor("#ff6666") if source.message_label.text() and source._message_kind is None else color)
        painter.drawText(image.rect().adjusted(padding, 0, -padding, 0), Qt.AlignCenter,
                         fm.elidedText(text, Qt.ElideRight, width - padding * 2))
        painter.end()
        return image
    pager_rect = taskbar_pager_rect(source, height, dpi)
    pager_orientation = _taskbar_pager_orientation(source)
    content_width = max(1, max_width - pager_rect.width())
    two_line = options.effective_taskbar_lines == 2
    if two_line or options.taskbar_layout_mode != "vertical" or options.taskbar_metric_direction != "column":
        return _render_taskbar_grid(
            source, model, height, dpi, scale, content_width, pager_rect, pager_orientation,
            font, fm, color, opacity, hit_regions,
        )

    stock_rows = options.effective_taskbar_rows
    row_height = max(1, (height - 4) // stock_rows)
    widths = []
    for c in range(cols):
        if model.headerData(c, Qt.Horizontal) == "迷你图":
            widths.append(round(30 * scale) if options.mini_chart_type == "kline"
                          else mini_chart_width(font, options.mini_chart_type))
        else:
            sizes = []
            for r in range(rows):
                index = model.index(r, c)
                cell = index.data(Qt.UserRole)
                sizes.append(bid_ask_width(cell, font, padding) if isinstance(cell, BidAskCell)
                             else fm.horizontalAdvance(str(index.data())) + padding * 2 + 2)
            maximum = 360 if model.headerData(c, Qt.Horizontal) == "盘口" else 180
            widths.append(min(round(maximum * scale), max(sizes)))
    fixed = {c for c in range(cols) if model.headerData(c, Qt.Horizontal) == "迷你图"
             and options.mini_chart_type != "kline"}
    widths = _scale_widths(widths, content_width, fixed)
    image = QImage(max(1, sum(widths) + pager_rect.width()), height, QImage.Format_ARGB32_Premultiplied)
    # Alpha 1 is visually transparent but retains clicks between text glyphs.
    image.fill(QColor(0, 0, 0, 1))
    painter = QPainter(image)
    painter.setOpacity(opacity / 100)
    painter.setFont(font)
    painter.setRenderHint(QPainter.TextAntialiasing)
    try:
        if not pager_rect.isEmpty():
            paint_pager(painter, pager_rect, source.quotes.get_page("taskbar"), color, font, orientation=pager_orientation)
        x = pager_rect.width()
        block_left = x
        source.taskbar_k_delegate.set_point_size(max(5, round(font.pixelSize() * 72 / dpi)))
        for c, width in enumerate(widths):
            if rows > 0:
                cell = model.index(0, c).data(Qt.UserRole)
                if isinstance(cell, MiniChartCell) and cell.kind == "amplitude":
                    paint_amplitude_axis(painter, QRect(x, 2, width, rows * row_height), cell.limits)
            for r in range(rows):
                top = 2 + r * row_height
                bottom = height - 2 if r == stock_rows - 1 else top + row_height
                rect = QRect(x, top, width, bottom - top)
                if hit_regions is not None:
                    hit_regions.append((rect, r, 0))
                index = model.index(r, c)
                align = int(model.data(index, Qt.TextAlignmentRole))
                _paint_taskbar_cell(painter, source, model, r, c, rect, font, fm, padding, align, draw_axis=False)
            x += width
        if source.grid_visible:
            grid_color = QColor(color)
            grid_color.setAlpha(80)
            bounds = QRectF(block_left, 2, sum(widths), height - 4).adjusted(0.5, 0.5, -0.5, -0.5)
            edges, edge = [], block_left
            for width in widths:
                edge += width
                edges.append(edge - 0.5)
            row_edges = (2 + r * row_height - 0.5
                         for r in range(1, min(rows + 1, stock_rows)))
            paint_quote_grid(painter, bounds, grid_color, edges, row_edges, radius=3 * scale)
    finally:
        painter.end()
    return image


class TaskbarController(QObject):
    def __init__(self, source, open_settings, parent=None):
        super().__init__(parent)
        self.source = source
        source.set_open_settings_callback(open_settings)
        self.native = None
        self._active = False
        self._closed = False
        self._dragging = False
        self._drag_over = None
        self._drag_screen_x = None
        self._pointer_sample = None
        self._native_press = None
        self._dpi = 96
        self._pager_rect = QRect()
        self._pager_orientation = Qt.Vertical
        self._hit_regions = []
        self._area = None
        self._frame = QRect()
        self.timer = QTimer(self)
        self.timer.setInterval(1000)
        self.timer.timeout.connect(self.refresh)
        self.input_timer = QTimer(self)
        self.input_timer.setInterval(25)
        self.input_timer.timeout.connect(self._poll_pointer)
        source.taskbar_options_changed.connect(self.apply_mode)
        source.widget_visibility_changed.connect(self.apply_mode)
        source.presentation_changed.connect(self.schedule_refresh)
        source.click_through_changed.connect(self.schedule_refresh)
        source.position_controller.taskbar_location_changed.connect(self.schedule_refresh)
        source.drag_started.connect(self.drag_started)
        source.drag_moved.connect(self.drag_moved)
        source.drag_finished.connect(self.drag_finished)
        self._refresh_pending = False
        source.set_taskbar_visibility_provider(lambda: self._active and not self._closed)

    @property
    def enabled(self):
        if not self.source.widget_visible:
            return False
        if self._dragging and not self.source.view_options.taskbar_dual_open:
            return self._drag_over is not None
        return self.source.view_options.taskbar_enabled and self.source.display_mode != "float"

    def _status(self, text):
        if self.source.taskbar_status != text:
            self.source.taskbar_status = text
            self.source.taskbar_status_changed.emit(text)

    def screen(self):
        """Qt may use a friendly monitor name instead of the Win32 device name.

        Windows keeps physical screen origins when Qt scales screen sizes, so
        the monitor origin maps both naming schemes without scaling global points.
        """
        if not self._active or self._area is None:
            return None
        screens = QApplication.screens()
        named = next((s for s in screens if s.name() == self._area.device_name), None)
        if named is not None or self._area.monitor_rect is None:
            return named
        origin = self._area.monitor_rect[:2]
        return next((s for s in screens if (s.geometry().x(), s.geometry().y()) == origin), None)

    def apply_mode(self):
        if self._closed:
            return
        if self.enabled:
            if not self.timer.isActive():
                self.timer.start()
            self.refresh()
        else:
            self.timer.stop()
            if self.native:
                self.native.hide()
            self._set_inactive()
            self._status("已隐藏" if not self.source.widget_visible else "任务栏显示已关闭")
        if self._dragging:
            return
        if not self.source.widget_visible or (self.source.display_mode == "taskbar" and self._active):
            self.source.hide()
        else:
            self.source.show()
        self.source.sync_refresh_timer()

    def _set_inactive(self):
        self._active = False
        location = self.source.position_controller
        if location.location_surface == "taskbar":
            location.set_locating(False)

    def schedule_refresh(self):
        if not self._closed and self.enabled and not self._refresh_pending:
            self._refresh_pending = True
            QTimer.singleShot(0, self, self.refresh)

    def _taskbar_left(self, area, width):
        scale = area.dpi / 96
        if self._dragging and self._drag_screen_x is not None:
            return self._drag_screen_x - area.left - round(self._drag_grab_x * scale)
        if self.source.taskbar_x is not None:
            return round(self.source.taskbar_x * scale)
        return area.right - width - round(self.source._legacy_taskbar_offset * scale)

    def _present_taskbar(self, hwnd):
        area = find_taskbar(window=int(self.source.winId()), device_name=self.source.taskbar_screen, hwnd=hwnd)
        if area is None:
            raise OSError("等待 Windows 任务栏恢复")
        height = taskbar_content_height(area.height, area.dpi)
        max_width = area.right
        if max_width < 80 or height < 24:
            raise OSError("任务栏空间不足，请使用标准高度的横向任务栏")
        locating = self.source.position_controller.location_surface == "taskbar"
        image = render_taskbar(self.source, height, area.dpi, max_width, self._hit_regions,
                               opacity_override=100 if locating else None)
        width = image.width()
        if locating:
            scale = area.dpi / 96
            painter = QPainter(image)
            painter.scale(scale, scale)
            border = QRectF(0, 0, width / scale, height / scale).adjusted(.5, .5, -.5, -.5)
            paint_quote_grid(painter, border, accent_color())
            painter.end()
        if self.native is None:
            self.native = NativeTaskbarWindow(self._native_pointer, self._context_menu)
        x, y = area.position(width, height, self._taskbar_left(area, width))
        self.native.present(area, width, height, bytes(image.constBits()), x=x,
                            click_through=self.source.click_through and not locating)
        self.source.set_taskbar_geometry(height, area.dpi)
        self._pager_rect = taskbar_pager_rect(self.source, height, area.dpi)
        self._pager_orientation = _taskbar_pager_orientation(self.source)
        self._dpi = area.dpi
        self._area = area
        self._frame.setRect(x, y, width, height)
        return area

    def refresh(self):
        self._refresh_pending = False
        if self._closed or not self.enabled:
            return
        was_active = self._active
        dual = self.source.view_options.taskbar_dual_open
        # In dual mode the last attached bar remains active across gaps.
        previous = self._area.hwnd if self._dragging and dual and self._area is not None else None
        target = self._drag_over or previous
        try:
            if QApplication.platformName() != "windows":
                raise OSError("任务栏显示需要 Windows 桌面会话")
            try:
                area = self._present_taskbar(target)
            except (OSError, ValueError):
                if previous is None or previous == target:
                    raise
                log_error("目标任务栏嵌入失败")
                area = self._present_taskbar(previous)
            if area.device_name and not self._dragging:
                self.source.taskbar_screen = area.device_name
            self._active = True
            page = self.source.quotes.get_page("taskbar")
            screen = area.device_name or "当前屏幕"
            self._status(f"已显示在 {screen} 任务栏 · 第 {page.index + 1}/{page.count} 页")
            if not dual and self._drag_over is not None and self.source.isVisible():
                self.native.release_pointer()
                self.source.hide()
                # Qt hiding releases capture; reacquire it after the handoff.
                self.native.capture_pointer()
                self.input_timer.start()
            elif not was_active and self.source.display_mode == "taskbar" and not self._dragging:
                self.source.hide()
        except (OSError, ValueError) as error:
            if self.native:
                self.native.hide()
            self._set_inactive()
            status = f"{error}；暂用浮窗，将自动重试"
            if self.source.taskbar_status != status:
                log_error("任务栏行情显示失败")
            self._status(status)
            if self.source.display_mode == "taskbar" or self._dragging:
                self.source.show()
        if was_active != self._active:
            self.source.sync_refresh_timer()

    def _click(self, x, y, global_pos=None):
        orientation = getattr(self, "_pager_orientation", Qt.Vertical)
        delta = pager_hit(self._pager_rect, x, y, orientation)
        if delta:
            self.source.quotes.change_page("taskbar", delta)
            return
        for rect, row, block in self._hit_regions:
            if rect.contains(x, y):
                self.source.history.request_row("taskbar", row, block, global_pos=global_pos)
                break

    def _double_click(self, x, y):
        self.source.hide_widget()

    def _native_pointer(self, kind, x, y):
        # Snapshot before queuing: the pointer can move again before Qt runs.
        position = QCursor.pos()
        pointer = taskbar_pointer()
        QTimer.singleShot(0, self, lambda: self._dispatch_pointer(kind, x, y, position, pointer))

    def _dispatch_pointer(self, kind, x, y, position, pointer):
        if self._closed:
            return
        self._pointer_sample = pointer
        try:
            if kind in ("press", "other_press"):
                self.source.position_controller.dismiss_location_on_press("taskbar")
            if kind == "other_press":
                return
            if kind == "press":
                if not self._active or self.source.click_through:
                    self._release_pointer()
                    return
                grab_x = x * 96 / self._dpi
                orientation = getattr(self, "_pager_orientation", Qt.Vertical)
                self._native_press = (pager_hit(self._pager_rect, x, y, orientation), grab_x)
                full = self.source.position_controller.full_geometry()
                offset = QPoint(max(0, min(round(grab_x), full.width() - 1)),
                                max(0, min(round(y * 96 / self._dpi), full.height() - 1)))
                self.source.begin_drag(position, surface="taskbar", offset=offset)
                self.input_timer.start()
            elif kind == "move" and self.input_timer.isActive():
                self.source.move_drag(position)
            elif kind in ("release", "cancel") and self.input_timer.isActive():
                orientation = getattr(self, "_pager_orientation", Qt.Vertical)
                clicked = (kind == "release" and self._native_press is not None
                           and self.source._drag_pos is not None and not self.source._is_drag_position(position)
                           and self._native_press[0] == pager_hit(self._pager_rect, x, y, orientation))
                self.source.finish_drag(kind == "release", global_pos=position)
                if self.input_timer.isActive():
                    self._release_pointer()
                if clicked:
                    self._click(x, y, position)
            elif kind == "double_click":
                self._double_click(x, y)
        finally:
            self._pointer_sample = None

    def drag_started(self):
        options = self.source.view_options
        if QApplication.platformName() != "windows":
            return
        surface = self.source._drag_surface
        # 从任务栏拖动（移动或拖回桌面）始终允许；从浮窗拖入任务栏受 taskbar_drag_enable 控制。
        if surface == "taskbar":
            if not self._active and not options.taskbar_enabled:
                return
        else:
            if not options.taskbar_drag_enable or options.taskbar_dual_open or options.taskbar_enabled:
                return
        self._dragging = True
        if self._active:
            self._drag_over = self._area.hwnd
        self._drag_grab_x = self._native_press[1] if self._native_press is not None else self.source._drag_pos.x()
        self._drag_origin_position = self.source._drag_start_window_pos

    def _poll_pointer(self):
        if self.native:
            event = self.native.poll_pointer()
            if event:
                self._native_pointer(*event)

    def drag_moved(self):
        if not self._dragging:
            return
        over, self._drag_screen_x = self._pointer_sample or taskbar_pointer()
        if over != self._drag_over:
            self._drag_over = over
            if not self.source.view_options.taskbar_dual_open:
                self._preview_taskbar()
                return
            if over is not None and (not self._active or over != self._area.hwnd):
                self.refresh()
                return
        if not self._active or self._drag_screen_x is None:
            return
        area, frame = self._area, self._frame
        x, y = area.position(frame.width(), frame.height(), self._taskbar_left(area, frame.width()))
        if x == frame.x():
            return
        try:
            self.native.move(x, y)
        except OSError:
            log_error("任务栏定位失败")
            self.refresh()
        else:
            frame.moveLeft(x)

    def _preview_taskbar(self):
        self.source.taskbar_preview_active = self._drag_over is not None
        self.apply_mode()
        if self._active or not self.source.widget_visible:
            return
        # Showing a preview must not steal the native pointer capture.
        previous = self.source.testAttribute(Qt.WA_ShowWithoutActivating)
        self.source.setAttribute(Qt.WA_ShowWithoutActivating, True)
        try:
            self.source.show()
            self.source.raise_()
        finally:
            self.source.setAttribute(Qt.WA_ShowWithoutActivating, previous)
        self.source.sync_refresh_timer()

    def _release_pointer(self):
        self.input_timer.stop()
        self._native_press = None
        if self.native:
            self.native.release_pointer()

    def drag_finished(self, accepted):
        if not self._dragging:
            if self._native_press is not None:
                self._release_pointer()
            return
        if accepted:
            self.drag_moved()
        self._release_pointer()
        dual = self.source.view_options.taskbar_dual_open
        docked = accepted and self._active and (dual or self._drag_over is not None)
        if docked:
            self.source.taskbar_x = self._frame.x() * 96 / self._area.dpi
            if self._area.device_name:
                self.source.taskbar_screen = self._area.device_name
        self._dragging = False
        self._drag_over = self._drag_screen_x = None
        if accepted and not dual:
            if docked:
                # Remember a usable position for a later drag out of the bar.
                self.source.move(self._drag_origin_position)
                if not self.source.view_options.taskbar_enabled:
                    try:
                        self.source.set_view_options(taskbar_enabled=True)
                    finally:
                        self.source.taskbar_preview_active = False
                    return
            elif self.source.view_options.taskbar_enabled:
                self.source.taskbar_preview_active = False
                self.source.set_view_options(taskbar_enabled=False)
                return
            self.source.taskbar_preview_active = False
            mode = "taskbar" if docked else "float"
            if mode != self.source.display_mode:
                self.source.set_display_mode(mode, taskbar_screen=self.source.taskbar_screen)
                return
        self.source.taskbar_preview_active = False
        self.apply_mode()

    def _context_menu(self):
        QTimer.singleShot(0, self, self._show_menu)

    def _show_menu(self):
        self.source.show_context_menu(QCursor.pos(), "taskbar")

    def close(self):
        self._closed = True
        self.timer.stop()
        self.input_timer.stop()
        self._set_inactive()
        self.source.taskbar_preview_active = False
        if self.native:
            self.native.close()
            self.native = None
