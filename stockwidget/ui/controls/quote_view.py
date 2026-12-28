"""行情视图组件：表格模型、指标绘制、表头、统一网格和共用分页控件。"""

from PySide6.QtCore import (
    Qt,
    QRect,
    QRectF,
    QSize,
    QAbstractTableModel,
    QModelIndex,
    QPointF,
    QPoint,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QFontMetrics,
    QPainter,
    QPen,
    QBrush,
    QPalette,
    QPolygonF,
    QPainterPath,
    QRegion,
)
from PySide6.QtWidgets import (
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QApplication,
    QProxyStyle,
    QStyle,
    QStyleOptionHeader,
    QTableView,
    QWidget,
)

from stockwidget.platform.capabilities import is_cocoa
from stockwidget.core.quote_presentation import (
    BidAskCell,
    MiniChartCell,
    COLOR_ROLE_TEXT,
    COLOR_ROLE_UP,
    COLOR_ROLE_DOWN,
    COLOR_ROLE_NEUTRAL,
)


# ----- 颜色配置 -----
DEFAULT_TEXT_COLOR = QColor("#FFFFFF")
DEFAULT_UP_COLOR = QColor("#dd2100")
DEFAULT_DOWN_COLOR = QColor("#019933")
DEFAULT_NEUTRAL_COLOR = QColor("#494949")


_ALIGN_LEFT = Qt.AlignLeft | Qt.AlignVCenter
_ALIGN_RIGHT = Qt.AlignRight | Qt.AlignVCenter
_HANDLED_ROLES = frozenset((Qt.DisplayRole, Qt.UserRole, Qt.TextAlignmentRole, Qt.ForegroundRole))


class SimpleTableModel(QAbstractTableModel):
    """
    主浮窗表格数据与格式（支持标准按行个股与转置按列个股两种正交表格）。
    """
    def __init__(self, rows=None, headers=None, align_right_cols=None, parent=None):
        super().__init__(parent)
        self.unicolor = True
        self.text_color = QColor(DEFAULT_TEXT_COLOR)
        self.up_color = QColor(DEFAULT_UP_COLOR)
        self.down_color = QColor(DEFAULT_DOWN_COLOR)
        self.neutral_color = QColor(DEFAULT_NEUTRAL_COLOR)
        self._rows = rows or []
        self._headers = headers or []
        self._align_right = set(align_right_cols or [])
        self._color_roles = []
        self.transposed = False
        self.fixed_slots = 0

    def set_colors(
        self,
        unicolor: bool,
        text_color: QColor,
        up_color: QColor,
        down_color: QColor,
        neutral_color: QColor,
    ):
        unicolor = bool(unicolor)
        if (self.unicolor == unicolor
                and self.text_color == text_color
                and self.up_color == up_color
                and self.down_color == down_color
                and self.neutral_color == neutral_color):
            return
        self.unicolor = unicolor
        self.text_color = QColor(text_color)
        self.up_color = QColor(up_color)
        self.down_color = QColor(down_color)
        self.neutral_color = QColor(neutral_color)
        if self.rowCount() and self.columnCount():
            self.dataChanged.emit(
                self.index(0, 0),
                self.index(self.rowCount() - 1, self.columnCount() - 1),
                [Qt.ItemDataRole.ForegroundRole],
            )
        if self.transposed and self.rowCount():
            self.headerDataChanged.emit(Qt.Orientation.Vertical, 0, self.rowCount() - 1)
        elif not self.transposed and self.columnCount():
            self.headerDataChanged.emit(Qt.Orientation.Horizontal, 0, self.columnCount() - 1)

    def _slot_count(self):
        return max(len(self._rows), self.fixed_slots) if self.fixed_slots > 0 else len(self._rows)

    def rowCount(self, parent=QModelIndex()):
        return len(self._headers) if self.transposed else self._slot_count()

    def columnCount(self, parent=QModelIndex()):
        return self._slot_count() if self.transposed else len(self._headers)

    def data(self, index, role=Qt.DisplayRole):
        if role not in _HANDLED_ROLES or not index.isValid():
            return None
        if self.transposed:
            stock_idx, metric_idx = index.column(), index.row()
        else:
            stock_idx, metric_idx = index.row(), index.column()
        if stock_idx >= len(self._rows) or metric_idx >= len(self._rows[stock_idx]):
            if role == Qt.DisplayRole:
                return ""
            if role == Qt.ForegroundRole:
                return self.text_color
            if role == Qt.TextAlignmentRole:
                return Qt.AlignCenter if self.transposed else (_ALIGN_RIGHT if metric_idx in self._align_right else _ALIGN_LEFT)
            return None
        cell = self._rows[stock_idx][metric_idx]

        if role == Qt.DisplayRole:
            return "" if isinstance(cell, (dict, MiniChartCell)) else str(cell)

        if role == Qt.UserRole:
            if isinstance(cell, (BidAskCell, MiniChartCell)):
                return cell
            if isinstance(cell, dict) and "k" in cell:
                return cell["k"]
            return None

        if role == Qt.ForegroundRole:
            if stock_idx >= len(self._color_roles) or metric_idx >= len(self._color_roles[stock_idx]):
                return self.text_color
            return self.color_for_role(self._color_roles[stock_idx][metric_idx])

        if self.transposed or isinstance(cell, BidAskCell):
            return Qt.AlignCenter
        return _ALIGN_RIGHT if metric_idx in self._align_right else _ALIGN_LEFT

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        expected = Qt.Vertical if self.transposed else Qt.Horizontal
        if orientation == expected and 0 <= section < len(self._headers):
            if role == Qt.DisplayRole:
                return self._headers[section]
            if role == Qt.ForegroundRole:
                return self.text_color
        return None

    def set_rows_headers(self, rows, headers, color_roles, *, transposed: bool | None = None, fixed_slots: int | None = None):
        new_transposed = self.transposed if transposed is None else bool(transposed)
        new_fixed = self.fixed_slots if fixed_slots is None else max(0, int(fixed_slots))
        if (len(rows) == len(self._rows)
                and headers == self._headers
                and new_transposed == self.transposed
                and new_fixed == self.fixed_slots):
            self._rows = rows
            self._color_roles = color_roles
            if self.rowCount() and self.columnCount():
                self.dataChanged.emit(
                    self.index(0, 0),
                    self.index(self.rowCount() - 1, self.columnCount() - 1),
                    [
                        Qt.ItemDataRole.DisplayRole,
                        Qt.ItemDataRole.ForegroundRole,
                        Qt.ItemDataRole.UserRole,
                        Qt.ItemDataRole.TextAlignmentRole,
                    ],
                )
            return
        self.beginResetModel()
        self._rows = rows
        self._headers = headers
        self._color_roles = color_roles
        self.transposed = new_transposed
        self.fixed_slots = new_fixed
        self.endResetModel()

    def set_align_right_cols(self, cols_idx):
        self._align_right = set(cols_idx or [])

    def color_for_role(self, role):
        if self.unicolor:
            return self.text_color
        return {COLOR_ROLE_UP: self.up_color, COLOR_ROLE_DOWN: self.down_color,
                COLOR_ROLE_NEUTRAL: self.neutral_color}.get(role, self.text_color)


def _bid_ask_slot(fm):
    if is_cocoa():
        return max(6, round(fm.capHeight() * 1.1))
    return max(fm.horizontalAdvance(symbol) for symbol in ("▶", "◀")) + 2


def bid_ask_width(cell, font, padding=4):
    """Symmetric halves keep the axis fixed even when the digit counts differ."""
    fm = QFontMetrics(font)
    half = max(fm.horizontalAdvance(cell.buy), fm.horizontalAdvance(cell.sell))
    slot = _bid_ask_slot(fm)
    return half * 2 + slot + padding * 2 + 2


def paint_bid_ask(painter, rect, font, cell, model, padding=4):
    fm = QFontMetrics(font)
    gap = min(_bid_ask_slot(fm), max(0, rect.width() - padding * 2))
    center = rect.x() + rect.width() / 2
    left_edge, right_edge = center - gap / 2, center + gap / 2
    left = QRectF(rect.x() + padding, rect.y(), max(0, left_edge - rect.x() - padding), rect.height())
    right = QRectF(right_edge, rect.y(), max(0, rect.right() + 1 - padding - right_edge), rect.height())
    middle = QRectF(left_edge, rect.y(), gap, rect.height())
    painter.save()
    painter.setClipRect(rect)
    painter.setFont(font)
    for area, text, role, alignment in (
        (left, cell.buy, cell.buy_role, Qt.AlignRight),
        (right, cell.sell, cell.sell_role, Qt.AlignLeft),
        (middle, cell.marker, COLOR_ROLE_TEXT, Qt.AlignHCenter),
    ):
        painter.setPen(model.color_for_role(role))
        if area is middle and is_cocoa():
            # macOS 回退字体的三角字形明显偏大，按数字高度绘制并保持盘口中轴不变。
            if text in ("▶", "◀") and gap >= 4:
                half = min(max(2.0, fm.capHeight() * 0.34), area.height() / 2, (gap - 2) / 2)
                dx = half * (0.8 if text == "▶" else -0.8)
                cy = area.center().y()
                painter.setRenderHint(QPainter.Antialiasing)
                painter.setBrush(painter.pen().color())
                painter.setPen(Qt.NoPen)
                painter.drawPolygon(QPolygonF([QPointF(center - dx, cy - half), QPointF(center + dx, cy),
                                               QPointF(center - dx, cy + half)]))
            continue
        painter.drawText(area, int(alignment | Qt.AlignVCenter),
                         fm.elidedText(text, Qt.ElideRight, max(0, int(area.width()))))
    painter.restore()


class QuoteItemDelegate(QStyledItemDelegate):
    """Render paired bid/ask and mini-chart cells consistently in normal and transposed tables."""

    def __init__(self, parent=None, mini_chart_delegate=None):
        super().__init__(parent)
        self.mini_chart_delegate = mini_chart_delegate

    def sizeHint(self, option, index):
        cell = index.data(Qt.UserRole)
        if isinstance(cell, MiniChartCell) and self.mini_chart_delegate is not None:
            return self.mini_chart_delegate.sizeHint(option, index)
        if not isinstance(cell, BidAskCell):
            return super().sizeHint(option, index)
        styled = QStyleOptionViewItem(option)
        self.initStyleOption(styled, index)
        return QSize(bid_ask_width(cell, styled.font), QFontMetrics(styled.font).height())

    def paint(self, painter, option, index):
        cell = index.data(Qt.UserRole)
        if isinstance(cell, MiniChartCell) and self.mini_chart_delegate is not None:
            model = index.model()
            transposed = bool(getattr(model, "transposed", False))
            painter.save()
            painter.setFont(option.font)
            self.mini_chart_delegate.paint_cell(
                painter,
                option.rect,
                cell,
                draw_axis=transposed or not getattr(option.widget, "_shared_amplitude_axis", False),
            )
            painter.restore()
            return
        if not isinstance(cell, BidAskCell):
            return super().paint(painter, option, index)
        styled = QStyleOptionViewItem(option)
        self.initStyleOption(styled, index)
        paint_bid_ask(painter, option.rect, styled.font, cell, index.model())


class KLineDelegate(QStyledItemDelegate):
    """
    当日K线图，基于昨收，今开，最高，最低，实时价
    """
    def __init__(self, parent=None, base_pt=12):
        super().__init__(parent)
        self.unicolor = True
        self.text_color = QColor(DEFAULT_TEXT_COLOR)
        self.up_color = QColor(DEFAULT_UP_COLOR)
        self.down_color = QColor(DEFAULT_DOWN_COLOR)
        self.neutral_color = QColor(DEFAULT_NEUTRAL_COLOR)
        self.base_pt = max(1, int(base_pt))
        self.scale = 1.0  # 缩放

    def set_colors(
        self,
        unicolor: bool,
        text_color: QColor,
        up_color: QColor,
        down_color: QColor,
        neutral_color: QColor,
    ):
        self.unicolor = bool(unicolor)
        self.text_color = QColor(text_color)
        self.up_color = QColor(up_color)
        self.down_color = QColor(down_color)
        self.neutral_color = QColor(neutral_color)

    def candle_color(self, opening, closing) -> QColor:
        if self.unicolor:
            return QColor(self.text_color)
        if closing > opening:
            return QColor(self.up_color)
        if closing < opening:
            return QColor(self.down_color)
        return QColor(self.neutral_color)

    def reference_color(self) -> QColor:
        return QColor(self.text_color if self.unicolor else self.neutral_color)

    def set_point_size(self, pt: int):
        self.scale = max(0.5, min(1.5, float(pt) / float(self.base_pt)))

    def paint(self, painter: QPainter, option, index):
        k = index.data(Qt.UserRole)
        if not k or not isinstance(k, tuple) or len(k) != 5:
            super().paint(painter, option, index)
            return

        self.paint_candle(painter, option.rect, k)

    def paint_candle(self, painter, cell, k):
        """Shared unchanged candle geometry for table, taskbar and previews."""

        o, c, h, l, p = k
        if h < l: h, l = l, h

        cell = QRect(cell)
        rect = cell.adjusted(2, 2, -2, -2)

        sc = max(0.5, min(1.5, self.scale))
        vpad = max(2, int(rect.height() * (0.12 + 0.06 * (sc - 1))))   # ~12%~18%
        h_eff = max(2, rect.height() - 2 * vpad)
        krect = QRect(rect.left(), rect.top() + vpad, rect.width(), h_eff)

        def y_for(v):
            if h == l == p:
                y = 0.5
            else:
                y = (v - min(l,p)) / (max(h,p) - min(l,p))
            return krect.top() + (1 - y) * krect.height()

        y_o, y_c, y_h, y_l, y_p = (y_for(o), y_for(c), y_for(h), y_for(l), y_for(p))

        painter.save()
        painter.setClipRect(cell)
        painter.setRenderHint(QPainter.Antialiasing, True)

        body_w = max(5, min(int(krect.width() * 0.4 * sc), 10))
        x = krect.center().x()

        # 昨收虚线
        dash_col = self.reference_color()
        dash_col.setAlpha(180)
        painter.setPen(QPen(dash_col, 1, Qt.DashLine))
        painter.drawLine(x - body_w, y_p, x + body_w, y_p)

        kcolor = self.candle_color(o, c)

        top, bot = min(y_o, y_c), max(y_o, y_c)
        body_h = max(2, bot - top)
        body_x = x - body_w // 2

        painter.setPen(QPen(kcolor, 1))
        if c != o:
            # 实体
            painter.drawRect(body_x, top, body_w, body_h)
        else:
            # 一字实体
            painter.drawLine(body_x, y_c, body_x+body_w, y_c)
        if y_h < top:
            # 上影线
            painter.drawLine(x, y_h, x, top)
        if y_l > bot:
            # 下影线
            painter.drawLine(x, bot, x, y_l)
        if c < o:
            # 填充实体（空阳线）
            painter.fillRect(body_x, top, body_w, body_h, QBrush(kcolor))

        painter.restore()


class SortIndicatorStyle(QProxyStyle):
    def __init__(self, header):
        # 按名称创建独立样式，避免代理接管 QApplication 共享样式的所有权。
        super().__init__(QApplication.style().objectName())
        self.setParent(header)

    def sizeFromContents(self, contents_type, option, size, widget=None):
        if contents_type == QStyle.CT_HeaderSection:
            # QHeaderView 会为所有列附加排序标记；尺寸计算忽略它，避免整表变宽。
            option = QStyleOptionHeader(option)
            option.sortIndicator = QStyleOptionHeader.SortIndicator.None_
        return super().sizeFromContents(contents_type, option, size, widget)

    def drawPrimitive(self, element, option, painter, widget=None):
        # 原生箭头锚定列边界；改在文字绘制后按实际文字位置绘制。
        if element != QStyle.PE_IndicatorHeaderArrow:
            return super().drawPrimitive(element, option, painter, widget)

    def subElementRect(self, element, option, widget=None):
        # 自绘箭头不占用原生箭头区域，避免排序时压缩表头文字。
        if element == QStyle.SE_HeaderArrow:
            return QRect()
        return super().subElementRect(element, option, widget)

    def drawItemText(self, painter, rect, flags, palette, enabled, text, text_role=QPalette.NoRole):
        super().drawItemText(painter, rect, flags, palette, enabled, text, text_role)
        header = self.parent()
        if (
            text_role != QPalette.ButtonText
            or not header.isSortIndicatorShown()
            or header.logicalIndexAt(rect.center()) != header.sortIndicatorSection()
        ):
            return

        # 使用样式表已解析的字体与对齐方式；列变宽时，箭头仍紧跟文字。
        text_rect = self.itemTextRect(painter.fontMetrics(), rect, flags, enabled, text)
        arrow_rect = QRectF(text_rect.right() + 3, text_rect.center().y() - 2, 5, 4)
        center = arrow_rect.center()
        half_width = arrow_rect.width() / 2
        half_height = arrow_rect.height() / 2
        direction = 1 if header.sortIndicatorOrder() == Qt.DescendingOrder else -1
        base_y = center.y() - direction * half_height
        arrow = QPolygonF([
            QPointF(center.x() - half_width, base_y),
            QPointF(center.x() + half_width, base_y),
            QPointF(center.x(), center.y() + direction * half_height),
        ])
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(palette.brush(text_role))
        painter.drawPolygon(arrow)
        painter.restore()


def paint_quote_grid(painter, bounds, color, column_edges=(), row_edges=(), radius=3):
    """Draw all cell separators and the rounded frame in one shared stroke."""
    path = QPainterPath()
    path.addRoundedRect(bounds, radius, radius)
    for x in column_edges:
        if bounds.left() < x < bounds.right():
            path.moveTo(x, bounds.top())
            path.lineTo(x, bounds.bottom())
    for y in row_edges:
        if bounds.top() < y < bounds.bottom():
            path.moveTo(bounds.left(), y)
            path.lineTo(bounds.right(), y)
    painter.save()
    painter.setRenderHint(QPainter.Antialiasing)
    pen = QPen(color, 1)
    pen.setCapStyle(Qt.FlatCap)
    painter.setPen(pen)
    painter.setBrush(Qt.NoBrush)
    # One stroke prevents alpha accumulating where cell and frame edges meet.
    painter.drawPath(path)
    painter.restore()


class _TableGrid(QWidget):
    def __init__(self, table):
        super().__init__(table)
        self.table = table
        self.color = QColor()
        # The grid is only paint; hit-testing and dragging reach the usual regions.
        self.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.setFocusPolicy(Qt.NoFocus)
        self.hide()

    def paintEvent(self, event):
        table, model = self.table, self.table.model()
        if model is None or self.width() < 2 or self.height() < 2:
            return
        bounds = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        column_edges, row_edges = [], []
        viewport = table.viewport()
        origin = viewport.mapTo(table, QPoint())
        header = table.horizontalHeader()
        vheader = table.verticalHeader()
        if vheader.isVisible() and bounds.left() < origin.x() - 0.5 < bounds.right():
            column_edges.append(origin.x() - 0.5)
        for c in range(model.columnCount()):
            if table.isColumnHidden(c):
                continue
            x = origin.x() + table.columnViewportPosition(c) + table.columnWidth(c) - 0.5
            column_edges.append(x)
        if header.isVisible() and bounds.top() < origin.y() - 0.5 < bounds.bottom():
            row_edges.append(origin.y() - 0.5)
        for r in range(model.rowCount()):
            if table.isRowHidden(r):
                continue
            y = origin.y() + table.rowViewportPosition(r) + table.rowHeight(r) - 0.5
            row_edges.append(y)
        painter = QPainter(self)
        paint_quote_grid(painter, bounds, self.color, column_edges, row_edges)
        painter.end()


class QuoteTableView(QTableView):
    _shared_amplitude_axis = True

    def __init__(self, parent=None):
        super().__init__(parent)
        self.grid_layer = _TableGrid(self)
        for header in (self.horizontalHeader(), self.verticalHeader()):
            header.sectionResized.connect(self.grid_layer.update)
            header.sectionMoved.connect(self.grid_layer.update)
            header.geometriesChanged.connect(self.grid_layer.update)
        for scrollbar in (self.horizontalScrollBar(), self.verticalScrollBar()):
            scrollbar.valueChanged.connect(self.grid_layer.update)

    def setModel(self, model):
        old = self.model()
        if old is not None:
            old.modelReset.disconnect(self.grid_layer.update)
            old.layoutChanged.disconnect(self.grid_layer.update)
        super().setModel(model)
        if model is not None:
            model.modelReset.connect(self.grid_layer.update)
            model.layoutChanged.connect(self.grid_layer.update)
        self.grid_layer.update()

    def set_grid_appearance(self, enabled, color):
        self.setShowGrid(False)
        self.grid_layer.color = QColor(color)
        self.grid_layer.setGeometry(self.rect())
        self.grid_layer.setVisible(enabled)
        self.grid_layer.raise_()
        self.grid_layer.update()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.grid_layer.setGeometry(self.rect())
        self.grid_layer.raise_()

    def paintEvent(self, event):
        super().paintEvent(event)
        model = self.model()
        if model is None or getattr(model, "transposed", False):
            return
        # Imported here because the chart delegate retains the original candle
        # renderer from this module.
        from stockwidget.ui.controls.mini_chart import amplitude_x, mini_chart_stroke, paint_amplitude_axis
        painter = None
        for column in range(model.columnCount()):
            if self.isColumnHidden(column):
                continue
            cells = []
            for row in range(model.rowCount()):
                if self.isRowHidden(row):
                    continue
                index = model.index(row, column)
                cell = index.data(Qt.UserRole)
                if isinstance(cell, MiniChartCell) and cell.kind == "amplitude" and cell.limits is not None:
                    rect = QRectF(self.visualRect(index))
                    if rect.intersects(QRectF(self.viewport().rect())):
                        cells.append((cell, rect))
            if not cells:
                continue
            limits = cells[0][0].limits
            bounds = cells[0][1].united(cells[-1][1])
            clip = event.region().intersected(QRegion(bounds.toAlignedRect()))
            # The continuous axis lies behind each solid range and current-price
            # dot. Excluding those shapes preserves their exact fill colors.
            for cell, rect in cells:
                if cell.amplitude is None:
                    continue
                low, current, high = cell.amplitude
                left, right = (amplitude_x(rect, v, limits, self.font()) for v in (low, high))
                center_y = rect.center().y()
                stroke = mini_chart_stroke(self.font(), rect.height())
                clip -= QRegion(QRectF(left - stroke / 2, center_y - stroke / 2,
                                      right - left + stroke, stroke).toAlignedRect())
                radius = stroke * 1.5
                center_x = amplitude_x(rect, current, limits, self.font())
                dot = QRectF(center_x - radius, center_y - radius, radius * 2, radius * 2)
                clip -= QRegion(dot.toAlignedRect(), QRegion.Ellipse)
            if painter is None:
                painter = QPainter(self.viewport())
                painter.setFont(self.font())
            painter.save()
            painter.setClipRegion(clip)
            paint_amplitude_axis(painter, bounds, limits)
            painter.restore()
        if painter is not None:
            painter.end()


def pager_regions(rect, orientation=Qt.Vertical):
    if orientation == Qt.Horizontal:
        w = max(1, rect.width() // 4)
        return (QRect(rect.x(), rect.y(), w, rect.height()),
                QRect(rect.x() + w, rect.y(), rect.width() - 2 * w, rect.height()),
                QRect(rect.right() - w + 1, rect.y(), w, rect.height()))
    h = max(1, rect.height() // 3)
    return (QRect(rect.x(), rect.y(), rect.width(), h),
            QRect(rect.x(), rect.y() + h, rect.width(), rect.height() - 2 * h),
            QRect(rect.x(), rect.bottom() - h + 1, rect.width(), h))


def pager_hit(rect, x, y, orientation=Qt.Vertical):
    previous, _, following = pager_regions(rect, orientation)
    if previous.contains(x, y):
        return -1
    if following.contains(x, y):
        return 1
    return 0


def pager_size(page, font, minimum_width=38, orientation=Qt.Vertical):
    fm = QFontMetrics(font)
    digits = len(str(page.count if page else 1))
    # Reserve the widest digits for both numbers, independent of the current page.
    digit_width = max(fm.horizontalAdvance(str(n)) for n in range(10))
    text_width = 2 * digits * digit_width + fm.horizontalAdvance("/") + 8
    if orientation == Qt.Horizontal:
        arrow_w = max(14, fm.height() + 2)
        return QSize(max(minimum_width, text_width * 2, arrow_w * 4), max(18, fm.height() + 4))
    width = max(minimum_width, text_width)
    return QSize(width, max(14, fm.height() + 4) * 3)


def paint_pager(painter, rect, page, color, font, orientation=Qt.Vertical):
    painter.save()
    painter.setClipRect(rect)
    label = f"{page.index + 1}/{page.count}"
    painter.setFont(font)
    painter.setPen(color)
    previous, middle, following = pager_regions(rect, orientation)
    painter.drawText(middle, Qt.AlignCenter, label)
    painter.setRenderHint(QPainter.Antialiasing)
    for area, direction in ((previous, -1), (following, 1)):
        center = QRectF(area).center()
        half = min(QFontMetrics(font).height() / 4, area.width() / 3, area.height() / 3)
        path = QPainterPath()
        if orientation == Qt.Horizontal:
            path.moveTo(center.x() - direction * half / 2, center.y() - half)
            path.lineTo(center.x() + direction * half / 2, center.y())
            path.lineTo(center.x() - direction * half / 2, center.y() + half)
        else:
            path.moveTo(center.x() - half, center.y() - direction * half / 2)
            path.lineTo(center.x(), center.y() + direction * half / 2)
            path.lineTo(center.x() + half, center.y() - direction * half / 2)
        painter.drawPath(path)
    painter.restore()


class PagerWidget(QWidget):
    page_requested = Signal(int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.page = None
        self.color = QColor("white")
        self.orientation = Qt.Vertical
        self.setCursor(Qt.PointingHandCursor)
        self.setToolTip("单击箭头翻页；按住任意位置拖动；双击隐藏")
        self.hide()

    def sizeHint(self):
        return pager_size(self.page, self.font(), orientation=self.orientation)

    def set_page(self, page, color, font, orientation=Qt.Vertical):
        visible = bool(page.controls) if page is not None else False
        if (self.page == page and self.color == color and self.font() == font
                and self.orientation == orientation
                and (not self.isHidden()) == visible):
            return
        self.page, self.color, self.orientation = page, QColor(color), orientation
        self.setFont(font)
        self.setFixedSize(self.sizeHint())
        self.setVisible(visible)
        self.update()

    def paintEvent(self, event):
        if self.page:
            painter = QPainter(self)
            paint_pager(painter, self.rect(), self.page, self.color, self.font(), self.orientation)

    def activate_at(self, position):
        """由宿主的共享拖拽过滤器确认未拖动后调用。"""
        delta = pager_hit(self.rect(), position.x(), position.y(), self.orientation)
        if delta:
            self.page_requested.emit(delta)
