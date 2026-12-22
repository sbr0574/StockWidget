"""主浮窗非表格模式视图：双行指标卡片、矩阵排列及同向排列渲染与命中测试。"""

from PySide6.QtCore import QPoint, QRect, QRectF, QSize, Qt
from PySide6.QtGui import QColor, QFont, QFontMetrics, QPainter
from PySide6.QtWidgets import QWidget

from stockwidget.core.quote_presentation import (
    BidAskCell,
    COLOR_ROLE_DOWN,
    COLOR_ROLE_NEUTRAL,
    COLOR_ROLE_TEXT,
    COLOR_ROLE_UP,
    MiniChartCell,
)
from stockwidget.core.view_options import matrix_slot
from stockwidget.ui.controls.mini_chart import mini_chart_width, paint_amplitude_axis
from stockwidget.ui.controls.quote_view import (
    DEFAULT_DOWN_COLOR,
    DEFAULT_NEUTRAL_COLOR,
    DEFAULT_TEXT_COLOR,
    DEFAULT_UP_COLOR,
    bid_ask_width,
    paint_bid_ask,
    paint_quote_grid,
)


_CELL_PAD_X = 4
_CARD_PAD_X = 6
_CARD_PAD_Y = 3
_METRIC_GAP = 6


class _RoleColorAdapter:
    """复用 paint_bid_ask 所需的 color_for_role 接口。"""

    def __init__(self, view):
        self._view = view

    def color_for_role(self, role):
        return self._view.color_for_role(role)


class QuoteCardView(QWidget):
    """渲染双行指标、矩阵排列及非正交单行排列，并维护个股点击命中区域。"""

    def __init__(self, parent=None, mini_chart_delegate=None):
        super().__init__(parent)
        self.mini_chart_delegate = mini_chart_delegate
        self._color_adapter = _RoleColorAdapter(self)
        self.unicolor = True
        self.text_color = QColor(DEFAULT_TEXT_COLOR)
        self.up_color = QColor(DEFAULT_UP_COLOR)
        self.down_color = QColor(DEFAULT_DOWN_COLOR)
        self.neutral_color = QColor(DEFAULT_NEUTRAL_COLOR)
        self.grid_visible = False
        self.grid_color = QColor(255, 255, 255, 80)
        self.line_extra_px = 1
        self.col_extra_px = 4
        self._rows: list[list] = []
        self._color_roles: list[list[str]] = []
        self._headers: list[str] = []
        self._right_cols: set[int] = set()
        self._top_cols: list[int] = []
        self._bottom_cols: list[int] = []
        self._lines = 1
        self._layout_mode = "vertical"
        self._metric_direction = "column"
        self._dual_direction = "row"
        self._matrix_order = "row_major"
        self._dual_row_align = "left"
        self._grid_rows = 0
        self._grid_cols = 1
        self._mini_chart_type = "kline"
        self._hit_regions: list[tuple[QRect, int]] = []
        self._cached_size = QSize(1, 1)
        self._cached_layout = None
        self.setFocusPolicy(Qt.NoFocus)

    def color_for_role(self, role):
        if self.unicolor:
            return self.text_color
        return {
            COLOR_ROLE_UP: self.up_color,
            COLOR_ROLE_DOWN: self.down_color,
            COLOR_ROLE_NEUTRAL: self.neutral_color,
        }.get(role, self.text_color)

    def set_colors(self, unicolor: bool, text_color: QColor, up_color: QColor, down_color: QColor, neutral_color: QColor):
        self.unicolor = bool(unicolor)
        self.text_color = QColor(text_color)
        self.up_color = QColor(up_color)
        self.down_color = QColor(down_color)
        self.neutral_color = QColor(neutral_color)
        self.update()

    def set_grid_appearance(self, enabled: bool, color: QColor):
        self.grid_visible = bool(enabled)
        self.grid_color = QColor(color)
        self.update()

    def set_font_metrics_options(self, font: QFont, line_extra_px: int, col_extra_px: int = 4):
        self.setFont(font)
        self.line_extra_px = max(0, int(line_extra_px))
        self.col_extra_px = max(0, int(col_extra_px))
        if self.mini_chart_delegate is not None:
            self.mini_chart_delegate.set_point_size(font.pointSize())
        self._invalidate_layout()

    def set_data(
        self,
        *,
        rows: list[list],
        headers: list[str],
        color_roles: list[list[str]],
        right_cols,
        top_cols: list[int],
        bottom_cols: list[int],
        lines: int,
        layout_mode: str,
        metric_direction: str,
        matrix_order: str,
        dual_row_align: str,
        grid_rows: int,
        grid_cols: int,
        mini_chart_type: str,
        dual_direction: str = "row",
    ):
        self._rows = rows
        self._headers = list(headers)
        self._color_roles = color_roles
        self._right_cols = set(right_cols or ())
        self._top_cols = list(top_cols)
        self._bottom_cols = list(bottom_cols)
        self._lines = 2 if int(lines) >= 2 else 1
        self._layout_mode = layout_mode
        self._metric_direction = metric_direction
        self._dual_direction = "column" if dual_direction == "column" else "row"
        self._matrix_order = matrix_order
        self._dual_row_align = dual_row_align if dual_row_align in ("left", "center", "right") else "left"
        self._grid_rows = max(0, int(grid_rows))
        self._grid_cols = max(0, int(grid_cols))
        self._mini_chart_type = mini_chart_type or "kline"
        self._invalidate_layout()

    def _invalidate_layout(self):
        self._cached_layout = self._compute_layout()
        self._cached_size = self._cached_layout["size"]
        self.updateGeometry()
        self.update()

    def sizeHint(self) -> QSize:
        if self._cached_layout is None:
            self._invalidate_layout()
        return self._cached_size

    def stock_index_at(self, pos: QPoint) -> int | None:
        for rect, idx in self._hit_regions:
            if rect.contains(pos):
                return idx
        return None

    def _cell_width(self, cell, fm: QFontMetrics, pad: int) -> int:
        if isinstance(cell, MiniChartCell):
            return mini_chart_width(self.font(), cell.kind) + 2
        if isinstance(cell, BidAskCell):
            return bid_ask_width(cell, self.font(), pad)
        return fm.horizontalAdvance(str(cell)) + pad * 2 + 2

    def _compute_layout(self) -> dict:
        fm = QFontMetrics(self.font())
        line_h = fm.height() + max(0, self.line_extra_px)
        card_pad_x = 4 + self.col_extra_px // 2
        metric_gap = max(2, 2 + self.col_extra_px)
        cell_pad_x = max(2, 2 + self.col_extra_px // 2)
        grid_rows, grid_cols = self._grid_rows, self._grid_cols
        if grid_rows <= 0 or grid_cols <= 0 or not self._headers:
            return {
                "size": QSize(1, 1), "col_widths": [], "row_heights": [], "slots": {},
                "sub_widths": {}, "dual_col_widths": {}, "card_pad_x": card_pad_x,
                "metric_gap": metric_gap, "cell_pad_x": cell_pad_x,
            }

        slots: dict[tuple[int, int], int] = {}
        capacity = grid_rows * grid_cols
        for idx in range(min(len(self._rows), capacity)):
            r, c = matrix_slot(idx, grid_rows, grid_cols, self._matrix_order)
            if 0 <= r < grid_rows and 0 <= c < grid_cols:
                slots[(r, c)] = idx

        col_widths = [0] * grid_cols
        row_heights = [0] * grid_rows
        sub_widths: dict[int, list[int]] = {}
        dual_col_widths: dict[int, tuple[int, int, int]] = {}
        min_placeholder_w = max(36, fm.horizontalAdvance("—") + card_pad_x * 2)

        if self._lines == 2 and self._dual_direction == "column":
            left_cols, right_cols = self._top_cols, self._bottom_cols
            max_stack = max(len(left_cols), len(right_cols), 1)
            row_h = max_stack * line_h + _CARD_PAD_Y * 2
            row_heights = [row_h] * grid_rows
            gap = metric_gap if (left_cols and right_cols) else 0
            max_seen = min_placeholder_w
            for c in range(grid_cols):
                col_left_w = 0
                col_right_w = 0
                has_item = False
                for r in range(grid_rows):
                    idx = slots.get((r, c))
                    if idx is None:
                        continue
                    has_item = True
                    row_data = self._rows[idx]
                    for m in left_cols:
                        if m < len(row_data):
                            col_left_w = max(col_left_w, self._cell_width(row_data[m], fm, 1))
                    for m in right_cols:
                        if m < len(row_data):
                            col_right_w = max(col_right_w, self._cell_width(row_data[m], fm, 1))
                if has_item:
                    dual_col_widths[c] = (col_left_w, col_right_w, gap)
                    col_w = col_left_w + gap + col_right_w + card_pad_x * 2
                    col_widths[c] = col_w
                    max_seen = max(max_seen, col_w)
            col_widths = [w if w > 0 else max_seen for w in col_widths]
        elif self._lines == 2:
            top_cols, bottom_cols = self._top_cols, self._bottom_cols
            has_two = bool(top_cols and bottom_cols)
            row_h = (line_h * 2 + _CARD_PAD_Y * 2) if has_two else (line_h + _CARD_PAD_Y * 2)
            row_heights = [row_h] * grid_rows
            max_seen = min_placeholder_w
            for c in range(grid_cols):
                col_w = 0
                for r in range(grid_rows):
                    idx = slots.get((r, c))
                    if idx is None:
                        continue
                    row_data = self._rows[idx]
                    top_w = self._flow_line_width(row_data, top_cols, fm, metric_gap)
                    bottom_w = self._flow_line_width(row_data, bottom_cols, fm, metric_gap)
                    card_w = max(top_w, bottom_w) + card_pad_x * 2
                    col_w = max(col_w, card_w)
                if col_w > 0:
                    max_seen = max(max_seen, col_w)
                col_widths[c] = col_w
            col_widths = [w if w > 0 else max_seen for w in col_widths]
        elif self._metric_direction == "column":
            # 单行指标按列（横向或矩阵）：同一矩阵列内对齐各指标子列
            row_h = line_h + _CARD_PAD_Y * 2
            row_heights = [row_h] * grid_rows
            metric_count = len(self._headers)
            default_sub = [self._cell_width("—", fm, cell_pad_x)] * metric_count
            max_total = 0
            for c in range(grid_cols):
                widths = [0] * metric_count
                has_item = False
                for r in range(grid_rows):
                    idx = slots.get((r, c))
                    if idx is None:
                        continue
                    has_item = True
                    row_data = self._rows[idx]
                    for m in range(metric_count):
                        cell = row_data[m] if m < len(row_data) else ""
                        widths[m] = max(widths[m], self._cell_width(cell, fm, cell_pad_x))
                if has_item:
                    sub_widths[c] = widths
                    col_widths[c] = sum(widths) + card_pad_x * 2 - cell_pad_x * 2
                    max_total = max(max_total, col_widths[c])
                else:
                    sub_widths[c] = list(default_sub)
            fallback_w = max(min_placeholder_w, max_total)
            for c in range(grid_cols):
                if col_widths[c] <= 0:
                    col_widths[c] = fallback_w
        else:
            # 单行指标按行（纵向或矩阵）：每只个股内部指标纵向堆叠
            metric_count = max(1, len(self._headers))
            row_h = metric_count * line_h + _CARD_PAD_Y * 2
            row_heights = [row_h] * grid_rows
            max_seen = min_placeholder_w
            for c in range(grid_cols):
                col_w = 0
                for r in range(grid_rows):
                    idx = slots.get((r, c))
                    if idx is None:
                        continue
                    row_data = self._rows[idx]
                    for m in range(len(self._headers)):
                        cell = row_data[m] if m < len(row_data) else ""
                        col_w = max(col_w, self._cell_width(cell, fm, cell_pad_x) + card_pad_x * 2 - cell_pad_x * 2)
                if col_w > 0:
                    max_seen = max(max_seen, col_w)
                col_widths[c] = col_w
            col_widths = [w if w > 0 else max_seen for w in col_widths]

        total_w = max(1, sum(col_widths) + (1 if self.grid_visible else 0))
        total_h = max(1, sum(row_heights) + (1 if self.grid_visible else 0))
        col_positions = []
        cx = 0
        for w in col_widths:
            col_positions.append((cx, w))
            cx += w
        row_positions = []
        ry = 0
        for h in row_heights:
            row_positions.append((ry, h))
            ry += h
        hit_regions: list[tuple[QRect, int]] = []
        for r, (y_pos, h) in enumerate(row_positions):
            for c, (x_pos, w) in enumerate(col_positions):
                idx = slots.get((r, c))
                if idx is not None:
                    hit_regions.append((QRect(x_pos, y_pos, w, h), idx))
        self._hit_regions = hit_regions
        return {
            "size": QSize(total_w, total_h),
            "col_widths": col_widths,
            "row_heights": row_heights,
            "col_positions": col_positions,
            "row_positions": row_positions,
            "slots": slots,
            "sub_widths": sub_widths,
            "dual_col_widths": dual_col_widths,
            "card_pad_x": card_pad_x,
            "metric_gap": metric_gap,
            "cell_pad_x": cell_pad_x,
            "line_h": line_h,
        }

    def _flow_line_width(self, row_data, cols: list[int], fm: QFontMetrics, metric_gap: int = _METRIC_GAP) -> int:
        if not cols:
            return 0
        widths = [self._cell_width(row_data[m], fm, 1) if m < len(row_data) else 0 for m in cols]
        return sum(widths) + metric_gap * max(0, len(cols) - 1)

    def _paint_cell_content(self, painter: QPainter, rect: QRect, cell, role: str, align, fm: QFontMetrics, pad: int, *, draw_axis: bool = True):
        painter.save()
        painter.setClipRect(rect)
        if isinstance(cell, BidAskCell):
            paint_bid_ask(painter, rect, self.font(), cell, self._color_adapter, pad)
        elif isinstance(cell, MiniChartCell) and self.mini_chart_delegate is not None:
            self.mini_chart_delegate.paint_cell(painter, rect, cell, draw_axis=draw_axis)
        else:
            painter.setPen(self.color_for_role(role))
            text = str(cell)
            painter.drawText(
                rect.adjusted(pad, 0, -pad, 0),
                int(align | Qt.AlignVCenter),
                fm.elidedText(text, Qt.ElideRight, max(0, rect.width() - pad * 2)),
            )
        painter.restore()

    def _paint_flow_line(self, painter: QPainter, inner_rect: QRect, row_data, role_data, cols: list[int], fm: QFontMetrics, metric_gap: int = _METRIC_GAP):
        if not cols:
            return
        widths = [self._cell_width(row_data[m], fm, 1) if m < len(row_data) else 0 for m in cols]
        total_w = sum(widths) + metric_gap * max(0, len(cols) - 1)
        if self._dual_row_align == "right":
            x = inner_rect.right() + 1 - total_w
        elif self._dual_row_align == "center":
            x = inner_rect.x() + (inner_rect.width() - total_w) // 2
        else:
            x = inner_rect.x()
        for i, (m, w) in enumerate(zip(cols, widths)):
            if m < len(row_data):
                cell = row_data[m]
                role = role_data[m] if m < len(role_data) else COLOR_ROLE_TEXT
                cell_rect = QRect(x, inner_rect.y(), w, inner_rect.height())
                self._paint_cell_content(painter, cell_rect, cell, role, Qt.AlignCenter, fm, 1, draw_axis=True)
            x += w + (metric_gap if i + 1 < len(cols) else 0)

    def _paint_stack_column(self, painter: QPainter, col_x: int, inner_top: int, col_w: int, inner_h: int,
                            row_data, role_data, cols: list[int], fm: QFontMetrics, line_h: int):
        if not cols or col_w <= 0:
            return
        stack_h = len(cols) * line_h
        if self._dual_row_align == "right":
            y = inner_top + (inner_h - stack_h)
        elif self._dual_row_align == "center":
            y = inner_top + (inner_h - stack_h) // 2
        else:
            y = inner_top
        for i, m in enumerate(cols):
            if m < len(row_data):
                cell = row_data[m]
                role = role_data[m] if m < len(role_data) else COLOR_ROLE_TEXT
                align = Qt.AlignRight if m in self._right_cols else Qt.AlignLeft
                cell_rect = QRect(col_x, y + i * line_h, col_w, line_h)
                self._paint_cell_content(painter, cell_rect, cell, role, align, fm, 1, draw_axis=True)

    def paintEvent(self, event):
        if self._cached_layout is None:
            self._invalidate_layout()
        layout = self._cached_layout
        col_widths = layout["col_widths"]
        row_heights = layout["row_heights"]
        col_positions = layout["col_positions"]
        row_positions = layout["row_positions"]
        slots = layout["slots"]
        sub_widths = layout["sub_widths"]
        dual_col_widths = layout["dual_col_widths"]
        card_pad_x = layout["card_pad_x"]
        metric_gap = layout["metric_gap"]
        cell_pad_x = layout["cell_pad_x"]
        if not col_widths or not row_heights:
            return

        fm = QFontMetrics(self.font())
        line_h = layout["line_h"]
        painter = QPainter(self)
        painter.setFont(self.font())
        painter.setRenderHint(QPainter.TextAntialiasing)

        if self._lines == 1 and self._metric_direction == "column":
            for c, (cx, cw) in enumerate(col_positions):
                widths = sub_widths.get(c, [])
                mx = cx + card_pad_x - cell_pad_x
                for m, mw in enumerate(widths):
                    if m < len(self._headers) and self._headers[m] == "迷你图" and self._mini_chart_type == "amplitude":
                        limits = None
                        for r in range(len(row_positions)):
                            idx = slots.get((r, c))
                            if idx is not None and m < len(self._rows[idx]):
                                cell = self._rows[idx][m]
                                if isinstance(cell, MiniChartCell) and cell.limits is not None:
                                    limits = cell.limits
                                    break
                        if limits is not None:
                            axis_rect = QRectF(mx, 0, mw, sum(row_heights))
                            paint_amplitude_axis(painter, axis_rect, limits)
                    mx += mw

        for r, (ry, rh) in enumerate(row_positions):
            for c, (cx, cw) in enumerate(col_positions):
                idx = slots.get((r, c))
                if idx is None:
                    continue
                row_data = self._rows[idx]
                role_data = self._color_roles[idx] if idx < len(self._color_roles) else []

                if self._lines == 2 and self._dual_direction == "column":
                    inner_top = ry + _CARD_PAD_Y
                    inner_h = max(1, rh - _CARD_PAD_Y * 2)
                    lw, rw, gap = dual_col_widths.get(c, (0, 0, 0))
                    left_x = cx + card_pad_x
                    self._paint_stack_column(
                        painter, left_x, inner_top, lw, inner_h,
                        row_data, role_data, self._top_cols, fm, line_h,
                    )
                    self._paint_stack_column(
                        painter, left_x + lw + gap, inner_top, rw, inner_h,
                        row_data, role_data, self._bottom_cols, fm, line_h,
                    )
                elif self._lines == 2:
                    inner_x = cx + card_pad_x
                    inner_w = max(1, cw - card_pad_x * 2)
                    top_cols, bottom_cols = self._top_cols, self._bottom_cols
                    if top_cols and bottom_cols:
                        top_rect = QRect(inner_x, ry + _CARD_PAD_Y, inner_w, line_h)
                        bot_rect = QRect(inner_x, ry + _CARD_PAD_Y + line_h, inner_w, line_h)
                        self._paint_flow_line(painter, top_rect, row_data, role_data, top_cols, fm, metric_gap)
                        self._paint_flow_line(painter, bot_rect, row_data, role_data, bottom_cols, fm, metric_gap)
                    else:
                        active_cols = top_cols or bottom_cols
                        single_rect = QRect(inner_x, ry + _CARD_PAD_Y, inner_w, line_h)
                        self._paint_flow_line(painter, single_rect, row_data, role_data, active_cols, fm, metric_gap)
                elif self._metric_direction == "column":
                    widths = sub_widths.get(c, [])
                    mx = cx + card_pad_x - cell_pad_x
                    for m, mw in enumerate(widths):
                        if m < len(row_data):
                            cell = row_data[m]
                            role = role_data[m] if m < len(role_data) else COLOR_ROLE_TEXT
                            align = Qt.AlignRight if m in self._right_cols else Qt.AlignLeft
                            draw_axis = not (isinstance(cell, MiniChartCell) and cell.kind == "amplitude")
                            cell_rect = QRect(mx, ry + _CARD_PAD_Y, mw, line_h)
                            self._paint_cell_content(painter, cell_rect, cell, role, align, fm, cell_pad_x, draw_axis=draw_axis)
                        mx += mw
                else:
                    inner_x = cx + card_pad_x - cell_pad_x
                    inner_w = max(1, cw - (card_pad_x - cell_pad_x) * 2)
                    for m in range(len(self._headers)):
                        if m < len(row_data):
                            cell = row_data[m]
                            role = role_data[m] if m < len(role_data) else COLOR_ROLE_TEXT
                            cell_rect = QRect(inner_x, ry + _CARD_PAD_Y + m * line_h, inner_w, line_h)
                            self._paint_cell_content(painter, cell_rect, cell, role, Qt.AlignLeft, fm, cell_pad_x, draw_axis=True)

        if self.grid_visible:
            bounds = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
            col_edges = []
            edge = 0
            for w in col_widths[:-1]:
                edge += w
                col_edges.append(edge + 0.5)
            row_edges = []
            edge = 0
            for h in row_heights[:-1]:
                edge += h
                row_edges.append(edge + 0.5)
            paint_quote_grid(painter, bounds, self.grid_color, col_edges, row_edges)

        painter.end()
