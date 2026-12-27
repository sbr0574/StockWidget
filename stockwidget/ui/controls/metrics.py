"""固定指标目录与已显示指标池；负责浮窗/系统栏双池选择、横纵向布局、拖动排序和编辑交互。"""

from PySide6.QtCore import QByteArray, QMimeData, QPoint, QPointF, QRectF, QSignalBlocker, QSize, Qt, Signal
from PySide6.QtGui import QColor, QCursor, QDrag, QKeyEvent, QPainter, QPalette, QPen, QPixmap
from PySide6.QtWidgets import (
    QBoxLayout,
    QFrame,
    QListWidget,
    QListWidgetItem,
    QSizePolicy,
    QSpacerItem,
    QStyle,
    QStyledItemDelegate,
    QWidget,
)

from stockwidget.core.quote_presentation import (
    METRIC_BY_ID,
    METRIC_SPECS,
    normalize_visible_metrics,
)
from stockwidget.ui.controls.style import accent_color, theme_palette


_METRIC_MIME_TYPE = "application/x-stockwidget-metric"
_OVERFLOW_ROLE = Qt.ItemDataRole.UserRole + 1
_POOL_AVAILABLE = "available"
_POOL_DISPLAYED = "displayed"
_POOL_TOP = "displayed_top"
_POOL_BOTTOM = "displayed_bottom"
_POOL_BAR_DISPLAYED = "bar_displayed"
_POOL_BAR_TOP = "bar_displayed_top"
_POOL_BAR_BOTTOM = "bar_displayed_bottom"
_FLOAT_POOLS = frozenset((_POOL_DISPLAYED, _POOL_TOP, _POOL_BOTTOM))
_BAR_POOLS = frozenset((_POOL_BAR_DISPLAYED, _POOL_BAR_TOP, _POOL_BAR_BOTTOM))
_DISPLAYED_POOLS = _FLOAT_POOLS | _BAR_POOLS


def _pool_side(pool_name: str) -> str:
    if pool_name in _FLOAT_POOLS:
        return "float"
    if pool_name in _BAR_POOLS:
        return "bar"
    return "available"


class MetricLimitBadge(QWidget):
    """红色圆圈感叹号徽标，用于提示任务栏纵向指标数量已达上限。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._dark = False
        self.setFixedSize(16, 16)
        self.setAccessibleName("指标数量达上限")

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        self.update()

    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        bg = QColor("#FF5A5F") if self._dark else QColor("#E53935")
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(bg)
        painter.drawEllipse(QRectF(1.0, 1.0, 14.0, 14.0))

        pen = QPen(QColor("#FFFFFF"), 1.8)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        painter.setPen(pen)
        painter.drawLine(QPointF(8.0, 4.3), QPointF(8.0, 8.8))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor("#FFFFFF"))
        painter.drawEllipse(QPointF(8.0, 11.4), 1.05, 1.05)
        painter.end()


class MetricChipDelegate(QStyledItemDelegate):
    """自绘圆角指标块，支持禁用态及任务栏超上限变灰态。"""

    def paint(self, painter: QPainter, option, index):
        widget = option.widget
        dark = bool(getattr(widget, "_dark", False))
        enabled = bool(option.state & QStyle.StateFlag.State_Enabled)
        hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)
        selected = bool(option.state & QStyle.StateFlag.State_Selected)
        overflow = bool(index.data(_OVERFLOW_ROLE))

        accent = accent_color()
        if not enabled:
            if overflow:
                bg = QColor(255, 255, 255, 6) if dark else QColor(0, 0, 0, 5)
                text_color = QColor("#6E7178") if dark else QColor("#AEAFB5")
            else:
                bg = QColor(255, 255, 255, 10) if dark else QColor(0, 0, 0, 8)
                text_color = QColor("#A8ABB1") if dark else QColor("#888888")
        elif overflow:
            if hovered or selected:
                bg = QColor(accent.red(), accent.green(), accent.blue(), round(255 * (0.10 if dark else 0.07)))
            else:
                bg = QColor(255, 255, 255, 11) if dark else QColor(0, 0, 0, 8)
            text_color = QColor("#787B83") if dark else QColor("#96989E")
        else:
            if hovered or selected:
                bg = QColor(accent.red(), accent.green(), accent.blue(), round(255 * (0.12 if dark else 0.08)))
            else:
                bg = QColor(255, 255, 255, 31) if dark else QColor(0, 0, 0, 18)
            text_color = option.palette.color(QPalette.ColorRole.Text)

        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        rect = QRectF(option.rect)
        if getattr(widget, "_vertical_flow", False):
            # TopToBottom + wrapping 下 QListView 会把左右各 2px spacing 并入 item rect 宽度
            rect = rect.adjusted(2.0, 0.0, -2.0, 0.0)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(bg)
        painter.drawRoundedRect(rect, 5.0, 5.0)
        painter.setFont(option.font)
        painter.setPen(text_color)
        painter.drawText(rect, Qt.AlignmentFlag.AlignCenter, str(index.data(Qt.ItemDataRole.DisplayRole) or ""))
        painter.restore()


class MetricListWidget(QListWidget):
    """圆角矩形指标块列表；拖放结果交由父控件统一更新。"""

    drop_requested = Signal(str, str, int)
    metric_activated = Signal(str, str)
    fixed_catalog = False

    def __init__(self, pool_name="", empty_text="", parent=None):
        if isinstance(pool_name, QWidget):
            parent, pool_name = pool_name, ""
        super().__init__(parent)
        self.pool_name = pool_name
        self.side = _pool_side(pool_name)
        self.empty_text = empty_text
        self.setObjectName(f"metric_{pool_name}_pool")
        self.setAcceptDrops(True)
        self.setDragEnabled(True)
        self.setDropIndicatorShown(True)
        self.setDragDropMode(QListWidget.DragDropMode.DragDrop)
        self.setDefaultDropAction(Qt.DropAction.MoveAction)
        self.setSelectionMode(QListWidget.SelectionMode.SingleSelection)
        self.setFlow(QListWidget.Flow.LeftToRight)
        self.setWrapping(True)
        self.setResizeMode(QListWidget.ResizeMode.Adjust)
        # 指标块按文字宽度自适应，禁省略号，避免文字显示成“...”
        self.setTextElideMode(Qt.TextElideMode.ElideNone)
        self.setHorizontalScrollMode(QListWidget.ScrollMode.ScrollPerPixel)
        self.setVerticalScrollMode(QListWidget.ScrollMode.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.setSpacing(2)
        self.setAttribute(Qt.WidgetAttribute.WA_Hover, True)
        self.viewport().setMouseTracking(True)
        self._chip_delegate = MetricChipDelegate(self)
        self.setItemDelegate(self._chip_delegate)
        self.setToolTip("拖动或双击可用指标添加；拖动已显示指标排序，双击或拖回目录移除")
        self.itemClicked.connect(self._on_item_clicked)
        self.itemDoubleClicked.connect(self._activate_item)
        self._dark = False
        self._drag_chip_bg = QColor(0, 0, 0, 18)
        self._drag_radius = 5.0
        # 拖拽时目标插入位置指示（None 表示未在拖拽中）
        self._drop_indicator_index = None
        self._drop_color = accent_color()
        self._transparent_bg = False
        self._vertical_flow = False
        self._uniform_chip_width = 0
        self._overflow_limit: int | None = None
        self.set_theme(False)

    def _chip_size_hint(self, text: str) -> QSize:
        if self._vertical_flow and self._uniform_chip_width > 0:
            return QSize(self._uniform_chip_width, 22)
        width = self.fontMetrics().horizontalAdvance(text) + 14
        return QSize(max(38, width), 22)

    def set_vertical_flow(self, vertical: bool, *, wrapping: bool = True, uniform_width: int = 0):
        self._vertical_flow = bool(vertical)
        self._uniform_chip_width = max(0, int(uniform_width))
        self.setGridSize(QSize())
        if self._vertical_flow:
            self.setFlow(QListWidget.Flow.TopToBottom)
            self.setWrapping(bool(wrapping))
        else:
            self.setFlow(QListWidget.Flow.LeftToRight)
            self.setWrapping(True)
        for row in range(self.count()):
            item = self.item(row)
            item.setSizeHint(self._chip_size_hint(item.text()))
        self.doItemsLayout()
        self.viewport().update()

    def set_overflow_limit(self, limit: int | None):
        self._overflow_limit = None if limit is None else max(0, int(limit))
        self._apply_overflow_roles()
        self.viewport().update()

    def _apply_overflow_roles(self):
        limit = self._overflow_limit
        for row in range(self.count()):
            item = self.item(row)
            overflow = limit is not None and row >= limit
            item.setData(_OVERFLOW_ROLE, overflow)
            if not self.fixed_catalog:
                item.setToolTip("超出任务栏当前布局显示上限，不会显示" if overflow else "")

    def set_metric_ids(self, metric_ids: list[str]):
        current_metric_id = self.current_metric_id()
        self.clear()
        for metric_id in metric_ids:
            text = METRIC_BY_ID[metric_id].label
            item = QListWidgetItem(text)
            item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            item.setData(Qt.ItemDataRole.UserRole, metric_id)
            item.setFlags(
                Qt.ItemFlag.ItemIsEnabled
                | Qt.ItemFlag.ItemIsSelectable
                | Qt.ItemFlag.ItemIsDragEnabled
            )
            item.setSizeHint(self._chip_size_hint(text))
            self.addItem(item)
            if metric_id == current_metric_id:
                self.setCurrentItem(item)
        self._apply_overflow_roles()
        self.viewport().update()

    def current_metric_id(self) -> str | None:
        item = self.currentItem()
        if item is None:
            return None
        metric_id = str(item.data(Qt.ItemDataRole.UserRole) or "")
        return metric_id if metric_id in METRIC_BY_ID else None

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        foreground = theme_palette(dark, self.palette()).color(QPalette.Text).name()
        if dark:
            pool_bg = "rgba(255, 255, 255, 0.06)"
            pool_disabled_bg = "rgba(255, 255, 255, 0.035)"
            scroll_handle = "rgba(255, 255, 255, 0.34)"
            self._drag_chip_bg = QColor(255, 255, 255, 31)
        else:
            pool_bg = "rgba(0, 0, 0, 0.05)"
            pool_disabled_bg = "rgba(0, 0, 0, 0.03)"
            scroll_handle = "rgba(0, 0, 0, 0.28)"
            self._drag_chip_bg = QColor(0, 0, 0, 18)
        self._drop_color = accent_color()
        pad = "padding: 0px;" if (self.fixed_catalog or self._transparent_bg) else "padding: 2px;"
        if self.fixed_catalog or self._transparent_bg:
            pool_bg = "transparent"
            pool_disabled_bg = "transparent"
        self.setStyleSheet(f"""
            QListWidget {{
                color: {foreground};
                background-color: {pool_bg};
                border: none;
                border-radius: 8px;
                outline: none;
                {pad}
            }}
            QListWidget:disabled {{
                background-color: {pool_disabled_bg};
            }}
            QListWidget::item {{
                background: transparent;
                border: none;
                padding: 0px;
                margin: 0px;
            }}
            QScrollBar:horizontal {{
                height: 5px;
                background: transparent;
                margin: 0;
            }}
            QScrollBar::handle:horizontal {{
                min-width: 24px;
                background: {scroll_handle};
                border-radius: 2px;
            }}
            QScrollBar::add-line:horizontal,
            QScrollBar::sub-line:horizontal {{ width: 0; }}
            QScrollBar::add-page:horizontal,
            QScrollBar::sub-page:horizontal {{ background: transparent; }}
            QScrollBar:vertical {{
                width: 5px;
                background: transparent;
                margin: 0;
            }}
            QScrollBar::handle:vertical {{
                min-height: 24px;
                background: {scroll_handle};
                border-radius: 2px;
            }}
            QScrollBar::add-line:vertical,
            QScrollBar::sub-line:vertical {{ height: 0; }}
            QScrollBar::add-page:vertical,
            QScrollBar::sub-page:vertical {{ background: transparent; }}
        """)
        self.viewport().update()

    def _drag_chip_pixmap(self, text: str, size: QSize) -> QPixmap:
        """渲染跟随鼠标的圆角矩形指标块。"""
        ratio = max(1.0, float(self.devicePixelRatioF()))
        pixmap = QPixmap(
            max(1, round(size.width() * ratio)),
            max(1, round(size.height() * ratio)),
        )
        pixmap.setDevicePixelRatio(ratio)
        pixmap.fill(Qt.GlobalColor.transparent)

        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(self._drag_chip_bg)
        painter.drawRoundedRect(
            QRectF(0, 0, size.width(), size.height()),
            self._drag_radius,
            self._drag_radius,
        )
        painter.setFont(self.font())
        painter.setPen(self.palette().color(QPalette.ColorRole.Text))
        painter.drawText(
            QRectF(0, 0, size.width(), size.height()),
            Qt.AlignmentFlag.AlignCenter,
            text,
        )
        painter.end()
        return pixmap

    def startDrag(self, _supported_actions):
        if not self.isEnabled():
            return
        metric_id = self.current_metric_id()
        if metric_id is None or not self.currentItem().flags() & Qt.ItemFlag.ItemIsDragEnabled:
            return
        rect = self.visualRect(self.currentIndex())
        if not rect.isValid() or rect.isEmpty():
            return
        mime = QMimeData()
        mime.setData(_METRIC_MIME_TYPE, QByteArray(metric_id.encode("utf-8")))
        drag = QDrag(self)
        drag.setMimeData(mime)
        chip_size = (
            QSize(max(1, rect.width() - 4), rect.height())
            if self._vertical_flow else rect.size()
        )
        drag.setPixmap(
            self._drag_chip_pixmap(METRIC_BY_ID[metric_id].label, chip_size)
        )
        cursor = self.viewport().mapFromGlobal(QCursor.pos())
        hotspot = QPoint(
            min(max(cursor.x() - rect.x(), 0), rect.width()),
            min(max(cursor.y() - rect.y(), 0), rect.height()),
        )
        drag.setHotSpot(hotspot)
        drag.exec(Qt.DropAction.MoveAction)

    def dragEnterEvent(self, event):
        if self._accepts_drag(event):
            event.setDropAction(Qt.DropAction.MoveAction)
            event.accept()
            return
        event.ignore()

    def dragMoveEvent(self, event):
        if self._accepts_drag(event):
            event.setDropAction(Qt.DropAction.MoveAction)
            event.accept()
            self._drop_indicator_index = None if self.fixed_catalog else self._drop_insert_index(event.position().toPoint())
            self.viewport().update()
            return
        event.ignore()

    def _accepts_drag(self, event):
        if not self.isEnabled():
            return False
        source = event.source()
        if not event.mimeData().hasFormat(_METRIC_MIME_TYPE) or not isinstance(source, MetricListWidget):
            return False
        if not source.isEnabled():
            return False
        if self.fixed_catalog:
            return source.pool_name in _DISPLAYED_POOLS
        return source.pool_name == _POOL_AVAILABLE or source.side == self.side

    def dragLeaveEvent(self, event):
        self._drop_indicator_index = None
        self.viewport().update()
        super().dragLeaveEvent(event)

    def _drop_insert_index(self, pos: QPoint) -> int:
        """按视觉顺序计算投放位置：拖放点之前的指标块数量。"""
        insert_at = 0
        if self._vertical_flow:
            if not self.isWrapping():
                for row in range(self.count()):
                    rect = self.visualRect(self.model().index(row, 0))
                    if rect.center().y() < pos.y():
                        insert_at += 1
                return insert_at
            for row in range(self.count()):
                rect = self.visualRect(self.model().index(row, 0))
                center = rect.center()
                half_w = max(1, rect.width()) / 2
                if center.x() + half_w < pos.x():
                    insert_at += 1
                elif abs(center.x() - pos.x()) <= half_w and center.y() < pos.y():
                    insert_at += 1
            return insert_at
        for row in range(self.count()):
            rect = self.visualRect(self.model().index(row, 0))
            center = rect.center()
            half = max(1, rect.height()) / 2
            if center.y() + half < pos.y():
                insert_at += 1
            elif abs(center.y() - pos.y()) <= half and center.x() < pos.x():
                insert_at += 1
        return insert_at

    def dropEvent(self, event):
        if not self._accepts_drag(event):
            event.ignore()
            return
        source = event.source()
        raw_metric_id = bytes(event.mimeData().data(_METRIC_MIME_TYPE))
        metric_id = raw_metric_id.decode("utf-8", errors="ignore")
        if metric_id not in METRIC_BY_ID:
            event.ignore()
            return

        insert_at = self._drop_insert_index(event.position().toPoint())
        self._drop_indicator_index = None
        self.viewport().update()

        self.drop_requested.emit(source.pool_name, metric_id, insert_at)
        event.setDropAction(Qt.DropAction.MoveAction)
        event.accept()

    def keyPressEvent(self, event: QKeyEvent):
        if not self.isEnabled():
            return
        if event.key() in (
            Qt.Key.Key_Return,
            Qt.Key.Key_Enter,
            Qt.Key.Key_Space,
            Qt.Key.Key_Delete,
            Qt.Key.Key_Backspace,
        ):
            metric_id = self.current_metric_id()
            if metric_id is not None:
                self.metric_activated.emit(self.pool_name, metric_id)
                event.accept()
                return
        super().keyPressEvent(event)

    def _on_item_clicked(self, _item: QListWidgetItem):
        self.clearSelection()
        self.setCurrentItem(None)
        self.clearFocus()

    def _activate_item(self, item: QListWidgetItem):
        if not self.isEnabled():
            return
        metric_id = str(item.data(Qt.ItemDataRole.UserRole) or "")
        if metric_id not in METRIC_BY_ID or not item.flags() & Qt.ItemFlag.ItemIsEnabled:
            return
        self.metric_activated.emit(self.pool_name, metric_id)

    def mousePressEvent(self, event):
        if (event.button() == Qt.MouseButton.LeftButton
                and not self.indexAt(event.position().toPoint()).isValid()):
            self.clearSelection()
            self.setCurrentItem(None)
            self.clearFocus()
        super().mousePressEvent(event)

    def paintEvent(self, event):
        super().paintEvent(event)
        self._paint_drop_indicator()
        if self.count() or not self.empty_text:
            return
        painter = QPainter(self.viewport())
        color = self.palette().color(QPalette.ColorRole.PlaceholderText)
        painter.setPen(color)
        painter.drawText(
            self.viewport().rect(),
            Qt.AlignmentFlag.AlignCenter,
            self.empty_text,
        )

    def _paint_drop_indicator(self):
        """拖拽过程中在目标插入位置绘制圆角指示条（横向池绘竖条，纵向池绘横条）。"""
        insert_at = self._drop_indicator_index
        if insert_at is None:
            return
        painter = QPainter(self.viewport())
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(self._drop_color)
        if self._vertical_flow:
            if self.count() == 0:
                width = min(max(44, self._uniform_chip_width or 50), max(16, self.viewport().width() - 12))
                painter.drawRoundedRect(QRectF(4, 8, width, 3), 1.5, 1.5)
                painter.end()
                return
            if insert_at < self.count():
                rect = self.visualRect(self.model().index(insert_at, 0))
                y = rect.top() - 3
            else:
                rect = self.visualRect(self.model().index(self.count() - 1, 0))
                y = rect.bottom() + 2
            painter.drawRoundedRect(QRectF(rect.left() + 2, y, max(4, rect.width() - 4), 3), 1.5, 1.5)
            painter.end()
            return
        if self.count() == 0:
            height = min(22, max(12, self.viewport().height() - 10))
            top = (self.viewport().height() - height) / 2
            painter.drawRoundedRect(QRectF(8, top, 3, height), 1.5, 1.5)
            painter.end()
            return
        if insert_at < self.count():
            rect = self.visualRect(self.model().index(insert_at, 0))
            x = rect.left() - 3
        else:
            rect = self.visualRect(self.model().index(self.count() - 1, 0))
            x = rect.right() + 2
        painter.drawRoundedRect(QRectF(x, rect.top(), 3, rect.height()), 1.5, 1.5)
        painter.end()


class MetricCatalogWidget(MetricListWidget):
    """A fixed, frameless catalog whose selected entries stay in place."""

    fixed_catalog = True

    def __init__(self, parent=None):
        super().__init__(_POOL_AVAILABLE, parent=parent)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)


class MetricPoolWidget(QWidget):
    """指标显示池：支持横向（上下布局）与纵向（左右布局），并常驻展示浮窗与系统栏双池。"""

    visible_metrics_changed = Signal(list)
    metric_rows_changed = Signal(list, list)
    two_row_mode_changed = Signal(bool)
    bar_visible_metrics_changed = Signal(list)
    bar_metric_rows_changed = Signal(list, list)
    bar_two_row_mode_changed = Signal(bool)
    bar_sync_changed = Signal(bool)

    _HORIZ_AVAILABLE_DESC = "双击或拖动指标块添加到下方显示指标池。"
    _HORIZ_DISPLAYED_DESC = "拖动指标块调整顺序或分入第一/二行，双击或拖回上方取消显示。"
    _VERT_AVAILABLE_DESC = "双击或拖动添加至右侧显示池。"
    _VERT_DISPLAYED_DESC = "拖动指标块调整顺序或分入第一/二列，双击或拖回左侧取消显示。"
    _BADGE_STYLE = (
        "QLabel { background-color: #FFFFFF; color: #1C1C1E; border: none;"
        " border-radius: 5px; font-weight: 600; font-size: 11px; }"
    )
    _DISABLED_BADGE_LIGHT = (
        "QLabel { background-color: rgba(255, 255, 255, 0.55); color: #8E8E93; border: none;"
        " border-radius: 5px; font-weight: 600; font-size: 11px; }"
    )
    _DISABLED_BADGE_DARK = (
        "QLabel { background-color: rgba(255, 255, 255, 0.22); color: #9A9CA2; border: none;"
        " border-radius: 5px; font-weight: 600; font-size: 11px; }"
    )

    def __init__(self, parent=None):
        super().__init__(parent)
        self._visible_metrics: list[str] = []
        self._top_metrics: list[str] = []
        self._bottom_metrics: list[str] = []
        self._two_row_mode = False
        self._float_dual_column = False

        self._bar_visible_metrics: list[str] = []
        self._bar_top_metrics: list[str] = []
        self._bar_bottom_metrics: list[str] = []
        self._bar_two_row_mode = False
        self._bar_dual_column = False

        self._bar_visible = False
        self._bar_synced = False
        self._vertical_orientation = False
        self._bar_title = "任务栏"
        self._bar_overflow_limit: int | None = None
        self._display_mode_provider = None
        self._dark = False

        from stockwidget.ui.generated.ui_metric_pool import Ui_MetricPool
        self.ui = Ui_MetricPool()
        self.ui.setupUi(self)
        self.available_section = self.ui.metric_available_section
        self.displayed_section = self.ui.metric_displayed_section
        self.available_label = self.ui.available_label
        self.available_description = self.ui.available_description
        self.available_pool = self.ui.metric_available_pool
        self.displayed_section_label = self.ui.displayed_section_label
        self.displayed_description = self.ui.displayed_description

        self._avail_bottom_spacer = QSpacerItem(
            0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Minimum
        )
        self.ui.metricAvailableSectionLayout.addItem(self._avail_bottom_spacer)

        self.left_panel = self.ui.metric_left_panel
        self.displayed_label = self.ui.displayed_label
        self.two_line_switch = self.ui.float_two_line_switch
        self.displayed_container = self.ui.metric_displayed_container
        self.top_row = self.ui.metric_top_row
        self.bottom_row = self.ui.metric_bottom_row
        self.row1_badge = self.ui.metric_row1_badge
        self.row2_badge = self.ui.metric_row2_badge
        self.displayed_pool = self.ui.metric_displayed_pool
        self.rows_divider = self.ui.metric_rows_divider
        self.displayed_bottom_pool = self.ui.metric_displayed_bottom_pool

        self.right_panel = self.ui.metric_right_panel
        self.bar_displayed_label = self.ui.bar_displayed_label
        self.bar_limit_badge = self.ui.bar_limit_badge
        self.bar_sync_label = self.ui.bar_sync_label
        self.bar_sync_switch = self.ui.bar_sync_switch
        self.bar_two_line_switch = self.ui.bar_two_line_switch
        self.bar_displayed_container = self.ui.metric_bar_displayed_container
        self.bar_top_row = self.ui.metric_bar_top_row
        self.bar_bottom_row = self.ui.metric_bar_bottom_row
        self.bar_row1_badge = self.ui.metric_bar_row1_badge
        self.bar_row2_badge = self.ui.metric_bar_row2_badge
        self.bar_displayed_pool = self.ui.metric_bar_displayed_pool
        self.bar_rows_divider = self.ui.metric_bar_rows_divider
        self.bar_displayed_bottom_pool = self.ui.metric_bar_displayed_bottom_pool

        self.bar_limit_badge.hide()
        self.available_description.setText(self._HORIZ_AVAILABLE_DESC)
        self.displayed_description.setText(self._HORIZ_DISPLAYED_DESC)
        for badge in (self.row1_badge, self.row2_badge, self.bar_row1_badge, self.bar_row2_badge):
            badge.setStyleSheet(self._BADGE_STYLE)
            badge.setAcceptDrops(False)

        self._single_empty_text = self.displayed_pool.property("emptyText") or "拖入要显示的指标"
        self._bottom_empty_text = self.displayed_bottom_pool.property("emptyText") or "拖入指标"

        self.available_pool.pool_name = _POOL_AVAILABLE
        self.available_pool.side = "available"
        self.available_pool.empty_text = self.available_pool.property("emptyText")

        self.displayed_pool.pool_name = _POOL_DISPLAYED
        self.displayed_pool.side = "float"
        self.displayed_pool.empty_text = self._single_empty_text
        self.displayed_bottom_pool.pool_name = _POOL_BOTTOM
        self.displayed_bottom_pool.side = "float"
        self.displayed_bottom_pool.empty_text = self._bottom_empty_text

        self.bar_displayed_pool.pool_name = _POOL_BAR_DISPLAYED
        self.bar_displayed_pool.side = "bar"
        self.bar_displayed_pool.empty_text = self._single_empty_text
        self.bar_displayed_bottom_pool.pool_name = _POOL_BAR_BOTTOM
        self.bar_displayed_bottom_pool.side = "bar"
        self.bar_displayed_bottom_pool.empty_text = self._bottom_empty_text

        for pool in self.metric_lists():
            pool.drop_requested.connect(
                lambda source, metric_id, index, target_pool=pool:
                self.move_metric(source, target_pool.pool_name, metric_id, index)
            )
            pool.metric_activated.connect(self._toggle_metric)

        self.two_line_switch.toggled.connect(self._on_two_line_toggled)
        self.bar_two_line_switch.toggled.connect(self._on_bar_two_line_toggled)
        self.bar_sync_switch.toggled.connect(self._on_bar_sync_toggled)

        self.available_pool.set_metric_ids([spec.metric_id for spec in METRIC_SPECS])
        self._apply_bar_visibility_and_sync()
        self._apply_orientation_layout()
        self._apply_container_theme()
        self._rebuild_pools()

    def metric_lists(self) -> tuple[MetricListWidget, ...]:
        return (
            self.available_pool,
            self.displayed_pool,
            self.displayed_bottom_pool,
            self.bar_displayed_pool,
            self.bar_displayed_bottom_pool,
        )

    @property
    def bar_visible(self) -> bool:
        return self._bar_visible

    @property
    def bar_synced(self) -> bool:
        return self._bar_synced

    @property
    def split_mode(self) -> bool:
        """是否存在可独立编辑的系统栏池（兼容旧调用）。"""
        return self._bar_visible and not self._bar_synced

    @property
    def vertical_orientation(self) -> bool:
        return self._vertical_orientation

    @property
    def two_row_mode(self) -> bool:
        return self._two_row_mode

    @property
    def bar_two_row_mode(self) -> bool:
        return self._two_row_mode if self._bar_synced else self._bar_two_row_mode

    @property
    def visible_metrics(self) -> list[str]:
        if self._two_row_mode:
            return list(self._top_metrics) + list(self._bottom_metrics)
        return list(self._visible_metrics)

    @property
    def metric_rows(self) -> tuple[list[str], list[str]]:
        return list(self._top_metrics), list(self._bottom_metrics)

    @property
    def bar_visible_metrics(self) -> list[str]:
        if self._bar_synced:
            return self.visible_metrics
        if self._bar_two_row_mode:
            return list(self._bar_top_metrics) + list(self._bar_bottom_metrics)
        return list(self._bar_visible_metrics)

    @property
    def bar_metric_rows(self) -> tuple[list[str], list[str]]:
        if self._bar_synced:
            return self.metric_rows
        return list(self._bar_top_metrics), list(self._bar_bottom_metrics)

    def set_bar_title(self, title: str):
        raw = str(title or "任务栏").strip()
        short = raw[:-4] if raw.endswith("显示指标") and len(raw) > 4 else raw
        self._bar_title = short or "任务栏"
        self.bar_displayed_label.setText(self._bar_title)

    def set_display_mode_provider(self, provider):
        self._display_mode_provider = provider

    def set_bar_visible(self, visible: bool):
        visible = bool(visible)
        if self._bar_visible == visible:
            return
        self._bar_visible = visible
        self._apply_bar_visibility_and_sync()
        self._apply_container_theme()
        self._rebuild_pools()

    def _mirror_float_to_bar(self):
        self._bar_two_row_mode = self._two_row_mode
        self._bar_visible_metrics = list(self._visible_metrics)
        self._bar_top_metrics = list(self._top_metrics)
        self._bar_bottom_metrics = list(self._bottom_metrics)

    def set_bar_synced(self, synced: bool):
        synced = bool(synced)
        with QSignalBlocker(self.bar_sync_switch):
            self.bar_sync_switch.setChecked(synced)
        if self._bar_synced == synced:
            return
        self._bar_synced = synced
        if synced:
            self._mirror_float_to_bar()
        self._apply_bar_visibility_and_sync()
        self._apply_side_row_layout("bar")
        self._apply_container_theme()
        self._rebuild_pools()

    def set_split_mode(self, enabled: bool):
        """兼容测试/调用方：True 展示独立双池，False 仅展示浮窗单池。"""
        enabled = bool(enabled)
        self.set_bar_visible(enabled)
        self.set_bar_synced(False)

    def set_vertical_orientation(self, vertical: bool):
        vertical = bool(vertical)
        if self._vertical_orientation == vertical:
            return
        self._vertical_orientation = vertical
        self._apply_orientation_layout()
        self._apply_container_theme()
        self._rebuild_pools()

    def set_bar_limit_state(self, limit: int | None):
        self._bar_overflow_limit = None if limit is None else max(1, int(limit))
        self._refresh_bar_limit_indicators()

    def set_float_dual_column(self, enabled: bool, *, label: str | None = None):
        enabled = bool(enabled)
        self._float_dual_column = enabled
        text = label if label is not None else ("双列" if enabled else "双行")
        self.ui.float_two_line_label.setText(text)
        self.two_line_switch.setText(text)
        self.two_line_switch.setAccessibleName(text)
        self._apply_side_row_layout("float")
        self.displayed_pool.viewport().update()
        self.displayed_bottom_pool.viewport().update()

    def set_bar_dual_column(self, enabled: bool):
        enabled = bool(enabled)
        self._bar_dual_column = enabled
        text = "双列" if enabled else "双行"
        self.ui.bar_two_line_label.setText(text)
        self.bar_two_line_switch.setText(text)
        self.bar_two_line_switch.setAccessibleName(text)
        self._apply_side_row_layout("bar")
        self.bar_displayed_pool.viewport().update()
        self.bar_displayed_bottom_pool.viewport().update()

    def set_two_row_mode(self, enabled: bool):
        enabled = bool(enabled)
        with QSignalBlocker(self.two_line_switch):
            self.two_line_switch.setChecked(enabled)
        changed = self._two_row_mode != enabled
        self._two_row_mode = enabled
        if self._bar_synced:
            self._mirror_float_to_bar()
            with QSignalBlocker(self.bar_two_line_switch):
                self.bar_two_line_switch.setChecked(enabled)
        if not changed:
            return
        self._apply_side_row_layout("float")
        if self._bar_synced:
            self._apply_side_row_layout("bar")
        self._apply_container_theme()
        self._rebuild_pools()

    def set_bar_two_row_mode(self, enabled: bool):
        enabled = bool(enabled)
        changed = self._bar_two_row_mode != enabled
        self._bar_two_row_mode = enabled
        if not self._bar_synced:
            with QSignalBlocker(self.bar_two_line_switch):
                self.bar_two_line_switch.setChecked(enabled)
        if not changed or self._bar_synced:
            return
        self._apply_side_row_layout("bar")
        self._apply_container_theme()
        self._rebuild_pools()

    def _on_two_line_toggled(self, checked: bool):
        self.set_two_row_mode(checked)
        self.two_row_mode_changed.emit(bool(checked))

    def _on_bar_two_line_toggled(self, checked: bool):
        if self._bar_synced:
            return
        self.set_bar_two_row_mode(checked)
        self.bar_two_row_mode_changed.emit(bool(checked))

    def _on_bar_sync_toggled(self, checked: bool):
        self.set_bar_synced(checked)
        self.bar_sync_changed.emit(bool(checked))

    def _apply_bar_visibility_and_sync(self):
        self.right_panel.setVisible(self._bar_visible)
        self.displayed_label.setText("浮窗")
        self.bar_displayed_label.setText(self._bar_title)
        editable_bar = not self._bar_synced
        self.bar_displayed_container.setEnabled(editable_bar)
        self.bar_two_line_switch.setEnabled(editable_bar)
        self.ui.bar_two_line_label.setEnabled(editable_bar)
        with QSignalBlocker(self.bar_two_line_switch):
            self.bar_two_line_switch.setChecked(self.bar_two_row_mode)

    def _uniform_chip_width(self) -> int:
        # 纵向指标块固定为 3 个汉字宽度 + 14px 左右内边距，与横向指标块边距一致
        return self.available_pool.fontMetrics().horizontalAdvance("成交量") + 14

    def _vertical_container_heights(self) -> tuple[int, int]:
        """计算纵向池容器高度，使可用+显示指标整体高度在横向与纵向切换时保持一致。"""
        desc_line = max(1, self.displayed_description.heightForWidth(10000))
        # 横向：可用(22+6+d+6+56) + 6 + 显示(22+6+d+6+26+6+56/61) = 218/223 + 2d
        # 纵向右侧：显示(22+6+d+6+52+6+container_h) = 92 + d + container_h
        single_h = 126 + desc_line
        dual_h = 131 + desc_line
        return single_h, dual_h

    def _apply_header_layout(self, grid, title_widget, controls_widget, title_label, vertical: bool):
        grid.removeWidget(title_widget)
        grid.removeWidget(controls_widget)
        if vertical:
            title_label.setFixedHeight(22)
            grid.addWidget(title_widget, 0, 0, 1, 2, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            grid.addWidget(controls_widget, 1, 0, 1, 2, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            grid.setColumnStretch(0, 1)
            grid.setColumnStretch(1, 0)
        else:
            title_label.setFixedHeight(26)
            grid.addWidget(title_widget, 0, 0, 1, 1, Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
            grid.addWidget(controls_widget, 0, 1, 1, 1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            grid.setColumnStretch(0, 1)
            grid.setColumnStretch(1, 0)

    def _apply_orientation_layout(self):
        vertical = self._vertical_orientation
        outer = self.ui.metricPoolLayout
        if vertical:
            chip_w = self._uniform_chip_width()
            avail_pool_w = (chip_w + 4) * 2 + 2
            avail_sec_w = max(avail_pool_w, 130)
            outer.setDirection(QBoxLayout.Direction.LeftToRight)
            outer.setSpacing(12)
            self.available_section.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Preferred)
            self.available_section.setMinimumWidth(avail_sec_w)
            self.available_section.setMaximumWidth(avail_sec_w)
            self.available_description.setText(self._VERT_AVAILABLE_DESC)
            self.displayed_description.setText(self._VERT_DISPLAYED_DESC)
            self.available_pool.set_vertical_flow(True, wrapping=True, uniform_width=chip_w)
            self.available_pool.setMinimumSize(avail_pool_w, 162)
            self.available_pool.setMaximumSize(avail_pool_w, 162)
            self._avail_bottom_spacer.changeSize(0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Expanding)
            self.ui.displayedPanelsLayout.setSpacing(10)
        else:
            outer.setDirection(QBoxLayout.Direction.TopToBottom)
            outer.setSpacing(6)
            self.available_section.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
            self.available_section.setMinimumWidth(0)
            self.available_section.setMaximumWidth(16777215)
            self.available_description.setText(self._HORIZ_AVAILABLE_DESC)
            self.displayed_description.setText(self._HORIZ_DISPLAYED_DESC)
            self.available_pool.set_vertical_flow(False)
            self.available_pool.setMinimumSize(0, 56)
            self.available_pool.setMaximumSize(16777215, 56)
            self._avail_bottom_spacer.changeSize(0, 0, QSizePolicy.Policy.Minimum, QSizePolicy.Policy.Minimum)
            self.ui.displayedPanelsLayout.setSpacing(12)

        self._apply_header_layout(
            self.ui.displayedHeaderLayout,
            self.displayed_label,
            self.ui.float_header_controls,
            self.displayed_label,
            vertical,
        )
        self._apply_header_layout(
            self.ui.barDisplayedHeaderLayout,
            self.ui.bar_title_container,
            self.ui.bar_header_controls,
            self.bar_displayed_label,
            vertical,
        )
        self.ui.metricAvailableSectionLayout.invalidate()
        self._apply_side_row_layout("float")
        self._apply_side_row_layout("bar")

    def _apply_side_row_layout(self, side: str):
        vertical = self._vertical_orientation
        if side == "bar":
            two_row = self.bar_two_row_mode
            container = self.bar_displayed_container
            container_layout = self.ui.metricBarDisplayedContainerLayout
            top_row = self.bar_top_row
            top_row_layout = self.ui.metricBarTopRowLayout
            bottom_row = self.bar_bottom_row
            bottom_row_layout = self.ui.metricBarBottomRowLayout
            badge_1 = self.bar_row1_badge
            badge_2 = self.bar_row2_badge
            top_pool = self.bar_displayed_pool
            bottom_pool = self.bar_displayed_bottom_pool
            divider = self.bar_rows_divider
            single_name, top_name = _POOL_BAR_DISPLAYED, _POOL_BAR_TOP
        else:
            two_row = self._two_row_mode
            container = self.displayed_container
            container_layout = self.ui.metricDisplayedContainerLayout
            top_row = self.top_row
            top_row_layout = self.ui.metricTopRowLayout
            bottom_row = self.bottom_row
            bottom_row_layout = self.ui.metricBottomRowLayout
            badge_1 = self.row1_badge
            badge_2 = self.row2_badge
            top_pool = self.displayed_pool
            bottom_pool = self.displayed_bottom_pool
            divider = self.rows_divider
            single_name, top_name = _POOL_DISPLAYED, _POOL_TOP

        badge_1.setVisible(two_row)
        badge_2.setVisible(two_row)
        divider.setVisible(two_row)
        bottom_row.setVisible(two_row)
        bottom_pool.setVisible(two_row)

        if vertical:
            chip_w = self._uniform_chip_width()
            single_h, dual_h = self._vertical_container_heights()
            top_pool.set_vertical_flow(True, wrapping=True, uniform_width=chip_w)
            bottom_pool.set_vertical_flow(True, wrapping=True, uniform_width=chip_w)
            top_row_layout.setDirection(QBoxLayout.Direction.TopToBottom)
            bottom_row_layout.setDirection(QBoxLayout.Direction.TopToBottom)
            top_row_layout.setAlignment(badge_1, Qt.AlignmentFlag.AlignLeft)
            bottom_row_layout.setAlignment(badge_2, Qt.AlignmentFlag.AlignLeft)
            if two_row:
                dual_col = self._bar_dual_column if side == "bar" else self._float_dual_column
                badge_1.setAccessibleName("第 1 列" if dual_col else "第 1 行")
                badge_2.setAccessibleName("第 2 列" if dual_col else "第 2 行")
                # 横向双行(上下 2+2、左 4 右 2)的 90° 转置：左右 2+2、上 4 下 2，四边与块间距均为 4px
                container_layout.setDirection(QBoxLayout.Direction.LeftToRight)
                container_layout.setContentsMargins(2, 0, 2, 0)
                container_layout.setSpacing(2)
                top_row_layout.setContentsMargins(0, 4, 0, 2)
                top_row_layout.setSpacing(2)
                bottom_row_layout.setContentsMargins(0, 4, 0, 2)
                bottom_row_layout.setSpacing(2)
                badge_1.setFixedSize(24, 22)
                badge_2.setFixedSize(24, 22)
                divider.setFrameShape(QFrame.Shape.VLine)
                divider.setMinimumSize(1, 0)
                divider.setMaximumSize(1, 16777215)
                top_pool.pool_name = top_name
                top_pool.empty_text = "拖入指标"
                bottom_pool.empty_text = "拖入指标"
                list_h = dual_h - 4 - 22 - 2 - 2
                top_pool.setMinimumHeight(list_h)
                top_pool.setMaximumHeight(list_h)
                bottom_pool.setMinimumHeight(list_h)
                bottom_pool.setMaximumHeight(list_h)
                top_row.setFixedHeight(dual_h)
                bottom_row.setFixedHeight(dual_h)
                container.setFixedHeight(dual_h)
                top_pool._transparent_bg = True
                bottom_pool._transparent_bg = True
            else:
                container_layout.setDirection(QBoxLayout.Direction.TopToBottom)
                container_layout.setContentsMargins(0, 0, 0, 0)
                container_layout.setSpacing(0)
                top_row_layout.setContentsMargins(0, 0, 0, 0)
                top_row_layout.setSpacing(0)
                bottom_row_layout.setContentsMargins(0, 0, 0, 0)
                bottom_row_layout.setSpacing(0)
                badge_1.setFixedSize(22, 22)
                badge_2.setFixedSize(22, 22)
                top_pool.pool_name = single_name
                top_pool.empty_text = self._single_empty_text
                top_pool.setMinimumHeight(single_h)
                top_pool.setMaximumHeight(single_h)
                top_row.setFixedHeight(single_h)
                bottom_row.setFixedHeight(single_h)
                container.setFixedHeight(single_h)
                top_pool._transparent_bg = False
                bottom_pool._transparent_bg = False
            return

        # 横向布局
        badge_1.setFixedSize(22, 22)
        badge_2.setFixedSize(22, 22)
        top_pool.set_vertical_flow(False)
        bottom_pool.set_vertical_flow(False)
        container_layout.setDirection(QBoxLayout.Direction.TopToBottom)
        top_row_layout.setDirection(QBoxLayout.Direction.LeftToRight)
        bottom_row_layout.setDirection(QBoxLayout.Direction.LeftToRight)
        top_row_layout.setAlignment(badge_1, Qt.AlignmentFlag.AlignVCenter)
        bottom_row_layout.setAlignment(badge_2, Qt.AlignmentFlag.AlignVCenter)
        if two_row:
            dual_col = self._bar_dual_column if side == "bar" else self._float_dual_column
            badge_1.setAccessibleName("第 1 列" if dual_col else "第 1 行")
            badge_2.setAccessibleName("第 2 列" if dual_col else "第 2 行")
            container_layout.setContentsMargins(0, 2, 0, 2)
            container_layout.setSpacing(2)
            top_row_layout.setContentsMargins(4, 0, 2, 0)
            top_row_layout.setSpacing(2)
            bottom_row_layout.setContentsMargins(4, 0, 2, 0)
            bottom_row_layout.setSpacing(2)
            divider.setFrameShape(QFrame.Shape.HLine)
            divider.setMinimumSize(0, 1)
            divider.setMaximumSize(16777215, 1)
            top_pool.pool_name = top_name
            top_pool.empty_text = "拖入指标"
            bottom_pool.empty_text = "拖入指标"
            top_pool.setFixedHeight(26)
            bottom_pool.setFixedHeight(26)
            top_row.setFixedHeight(26)
            bottom_row.setFixedHeight(26)
            container.setFixedHeight(61)
            top_pool._transparent_bg = True
            bottom_pool._transparent_bg = True
        else:
            container_layout.setContentsMargins(0, 0, 0, 0)
            container_layout.setSpacing(0)
            top_row_layout.setContentsMargins(0, 0, 0, 0)
            top_row_layout.setSpacing(0)
            bottom_row_layout.setContentsMargins(0, 0, 0, 0)
            bottom_row_layout.setSpacing(0)
            top_pool.pool_name = single_name
            top_pool.empty_text = self._single_empty_text
            top_pool.setFixedHeight(56)
            top_row.setFixedHeight(56)
            bottom_row.setFixedHeight(26)
            container.setFixedHeight(56)
            top_pool._transparent_bg = False
            bottom_pool._transparent_bg = False

    def _apply_container_theme(self):
        pool_bg = "rgba(255, 255, 255, 0.06)" if self._dark else "rgba(0, 0, 0, 0.05)"
        disabled_pool_bg = "rgba(255, 255, 255, 0.035)" if self._dark else "rgba(0, 0, 0, 0.03)"
        divider_color = "rgba(255, 255, 255, 0.16)" if self._dark else "rgba(0, 0, 0, 0.14)"
        divider_margin = "4px 0" if self._vertical_orientation else "0 4px"
        margin_rule = " margin-left: 2px;" if self._vertical_orientation else ""
        float_badge_style = self._BADGE_STYLE[:-2] + margin_rule + " }"
        bar_base = (
            (self._DISABLED_BADGE_DARK if self._dark else self._DISABLED_BADGE_LIGHT)
            if self._bar_synced else self._BADGE_STYLE
        )
        bar_badge_style = bar_base[:-2] + margin_rule + " }"
        for badge in (self.row1_badge, self.row2_badge):
            badge.setStyleSheet(float_badge_style)
        for badge in (self.bar_row1_badge, self.bar_row2_badge):
            badge.setStyleSheet(bar_badge_style)
        for container, divider, name, two_row, disabled in (
            (self.displayed_container, self.rows_divider, "metric_displayed_container", self._two_row_mode, False),
            (
                self.bar_displayed_container,
                self.bar_rows_divider,
                "metric_bar_displayed_container",
                self.bar_two_row_mode,
                self._bar_synced,
            ),
        ):
            div_name = divider.objectName()
            bg = disabled_pool_bg if disabled else pool_bg
            if two_row:
                container.setStyleSheet(
                    f"QFrame#{name} {{ background-color: {bg}; border-radius: 8px; }}"
                )
                divider.setStyleSheet(
                    f"QFrame#{div_name} {{ background-color: {divider_color}; border: none; margin: {divider_margin}; }}"
                )
            else:
                container.setStyleSheet(f"QFrame#{name} {{ background: transparent; }}")
                divider.setStyleSheet("")
        self.bar_limit_badge.set_theme(self._dark)
        for pool in self.metric_lists():
            pool.set_theme(self._dark)

    def _refresh_bar_limit_indicators(self):
        limit = self._bar_overflow_limit
        two_row = self.bar_two_row_mode
        if two_row:
            top, bottom = self.bar_metric_rows
        else:
            top, bottom = self.bar_visible_metrics, []

        self.bar_displayed_pool.set_overflow_limit(limit)
        self.bar_displayed_bottom_pool.set_overflow_limit(limit if two_row else None)

        if not self._bar_visible or limit is None:
            self.bar_limit_badge.hide()
            self.bar_limit_badge.setToolTip("")
            return

        if two_row:
            at_or_over = len(top) >= limit or len(bottom) >= limit
            has_overflow = len(top) > limit or len(bottom) > limit
        else:
            at_or_over = len(top) >= limit
            has_overflow = len(top) > limit

        self.bar_limit_badge.setVisible(at_or_over)
        if not at_or_over:
            self.bar_limit_badge.setToolTip("")
            return
        if two_row:
            if has_overflow:
                tip = f"指标数量达上限（任务栏当前布局每列最多显示 {limit} 个指标，灰色项不会显示）"
            else:
                tip = f"指标数量已达上限（任务栏当前布局每列最多显示 {limit} 个指标，共 {limit * 2} 个）"
        else:
            if has_overflow:
                tip = f"指标数量达上限（任务栏当前布局最多显示 {limit} 个指标，灰色项不会显示）"
            else:
                tip = f"指标数量已达上限（任务栏当前布局最多显示 {limit} 个指标）"
        self.bar_limit_badge.setToolTip(tip)
        self.bar_limit_badge.setAccessibleDescription(tip)

    def set_visible_metrics(self, metric_ids):
        normalized = normalize_visible_metrics(metric_ids)
        if normalized == self._visible_metrics:
            return
        self._visible_metrics = normalized
        if self._bar_synced:
            self._mirror_float_to_bar()
        if not self._two_row_mode:
            self._rebuild_pools()

    def set_metric_rows(self, top_metrics, bottom_metrics):
        top = normalize_visible_metrics(top_metrics)
        seen = set(top)
        bottom = [metric for metric in normalize_visible_metrics(bottom_metrics) if metric not in seen]
        if top == self._top_metrics and bottom == self._bottom_metrics:
            return
        self._top_metrics = top
        self._bottom_metrics = bottom
        self._visible_metrics = top + bottom
        if self._bar_synced:
            self._mirror_float_to_bar()
        if self._two_row_mode:
            self._rebuild_pools()

    def set_bar_visible_metrics(self, metric_ids):
        normalized = normalize_visible_metrics(metric_ids)
        if normalized == self._bar_visible_metrics:
            return
        self._bar_visible_metrics = normalized
        if not self._bar_synced and not self._bar_two_row_mode:
            self._rebuild_pools()

    def set_bar_metric_rows(self, top_metrics, bottom_metrics):
        top = normalize_visible_metrics(top_metrics)
        seen = set(top)
        bottom = [metric for metric in normalize_visible_metrics(bottom_metrics) if metric not in seen]
        if top == self._bar_top_metrics and bottom == self._bar_bottom_metrics:
            return
        self._bar_top_metrics = top
        self._bar_bottom_metrics = bottom
        self._bar_visible_metrics = top + bottom
        if not self._bar_synced and self._bar_two_row_mode:
            self._rebuild_pools()

    def _side_state(self, side: str):
        if side == "bar":
            return (
                self._bar_two_row_mode,
                self._bar_visible_metrics,
                self._bar_top_metrics,
                self._bar_bottom_metrics,
                _POOL_BAR_DISPLAYED,
                _POOL_BAR_TOP,
                _POOL_BAR_BOTTOM,
            )
        return (
            self._two_row_mode,
            self._visible_metrics,
            self._top_metrics,
            self._bottom_metrics,
            _POOL_DISPLAYED,
            _POOL_TOP,
            _POOL_BOTTOM,
        )

    def _side_has_metric(self, side: str, metric_id: str) -> bool:
        two_row, visible, top, bottom, *_ = self._side_state(side)
        if two_row:
            return metric_id in top or metric_id in bottom
        return metric_id in visible

    def move_metric(
        self,
        source_pool: str,
        target_pool: str,
        metric_id: str,
        insert_at: int,
    ):
        """应用一次成功投放；同步开启时忽略系统栏侧修改，双池模式跨侧拖动被忽略。"""
        if metric_id not in METRIC_BY_ID:
            return
        if source_pool == target_pool == _POOL_AVAILABLE:
            return
        if target_pool == _POOL_AVAILABLE:
            side = _pool_side(source_pool)
            if side == "available" or (side == "bar" and self._bar_synced):
                return
            self._move_side_metric(side, source_pool, target_pool, metric_id, insert_at)
            return
        target_side = _pool_side(target_pool)
        if target_side == "available" or (target_side == "bar" and self._bar_synced):
            return
        source_side = _pool_side(source_pool)
        if source_side not in ("available", target_side):
            return
        self._move_side_metric(target_side, source_pool, target_pool, metric_id, insert_at)

    def _move_side_metric(
        self,
        side: str,
        source_pool: str,
        target_pool: str,
        metric_id: str,
        insert_at: int,
    ):
        two_row, visible, top, bottom, single_pool, top_pool, bottom_pool = self._side_state(side)
        allow_duplicate_reorder = self.split_mode or side == "bar"

        if two_row:
            all_displayed = set(top) | set(bottom)
            if source_pool == _POOL_AVAILABLE and metric_id in all_displayed and not allow_duplicate_reorder:
                return
            new_top = list(top)
            new_bottom = list(bottom)
            source_index = None
            if metric_id in new_top:
                source_index = new_top.index(metric_id)
                new_top.pop(source_index)
            elif metric_id in new_bottom:
                source_index = new_bottom.index(metric_id)
                new_bottom.pop(source_index)

            if target_pool == top_pool:
                if source_pool == top_pool and source_index is not None and source_index < insert_at:
                    insert_at -= 1
                insert_at = max(0, min(int(insert_at), len(new_top)))
                new_top.insert(insert_at, metric_id)
            elif target_pool == bottom_pool:
                if source_pool == bottom_pool and source_index is not None and source_index < insert_at:
                    insert_at -= 1
                insert_at = max(0, min(int(insert_at), len(new_bottom)))
                new_bottom.insert(insert_at, metric_id)
            elif target_pool != _POOL_AVAILABLE:
                return

            if new_top == top and new_bottom == bottom:
                return
            if side == "bar":
                self._bar_top_metrics = new_top
                self._bar_bottom_metrics = new_bottom
                self._bar_visible_metrics = new_top + new_bottom
            else:
                self._top_metrics = new_top
                self._bottom_metrics = new_bottom
                self._visible_metrics = new_top + new_bottom
                if self._bar_synced:
                    self._mirror_float_to_bar()
            self._rebuild_pools()
            self.clear_selections()
            if side == "bar":
                self.bar_metric_rows_changed.emit(list(new_top), list(new_bottom))
                self.bar_visible_metrics_changed.emit(list(self._bar_visible_metrics))
            else:
                self.metric_rows_changed.emit(list(new_top), list(new_bottom))
                self.visible_metrics_changed.emit(list(self._visible_metrics))
            return

        if source_pool == _POOL_AVAILABLE and metric_id in visible and not allow_duplicate_reorder:
            return
        updated = list(visible)
        source_index = updated.index(metric_id) if metric_id in updated else None
        if source_index is not None:
            updated.pop(source_index)

        if target_pool == single_pool:
            if source_pool == single_pool and source_index is not None and source_index < insert_at:
                insert_at -= 1
            insert_at = max(0, min(int(insert_at), len(updated)))
            updated.insert(insert_at, metric_id)
        elif target_pool != _POOL_AVAILABLE:
            return

        if updated == visible:
            return
        if side == "bar":
            self._bar_visible_metrics = updated
        else:
            self._visible_metrics = updated
            if self._bar_synced:
                self._mirror_float_to_bar()
        self._rebuild_pools()
        self.clear_selections()
        if side == "bar":
            self.bar_visible_metrics_changed.emit(list(self._bar_visible_metrics))
        else:
            self.visible_metrics_changed.emit(list(self._visible_metrics))

    def _add_or_move_to_end(self, side: str, metric_id: str):
        two_row, visible, top, bottom, single_pool, top_pool, bottom_pool = self._side_state(side)
        if not two_row:
            self._move_side_metric(side, _POOL_AVAILABLE, single_pool, metric_id, len(visible))
            return
        present = metric_id in top or metric_id in bottom
        if present:
            target = bottom_pool if bottom else top_pool
        else:
            target = bottom_pool if (top or bottom) else top_pool
        insert_at = len(bottom) if target == bottom_pool else len(top)
        self._move_side_metric(side, _POOL_AVAILABLE, target, metric_id, insert_at)

    def clear_selections(self):
        for pool in self.metric_lists():
            pool.clearSelection()
            pool.setCurrentItem(None)
            pool.clearFocus()

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        if self._vertical_orientation:
            self._apply_orientation_layout()
        self._apply_container_theme()

    def _toggle_metric(self, source_pool: str, metric_id: str):
        if source_pool in _DISPLAYED_POOLS:
            if _pool_side(source_pool) == "bar" and self._bar_synced:
                return
            self.move_metric(source_pool, _POOL_AVAILABLE, metric_id, 0)
            return
        if not self.split_mode:
            if self._two_row_mode:
                target = _POOL_BOTTOM if self._top_metrics else _POOL_TOP
                count = len(self._bottom_metrics) if target == _POOL_BOTTOM else len(self._top_metrics)
                self.move_metric(_POOL_AVAILABLE, target, metric_id, count)
            else:
                self.move_metric(_POOL_AVAILABLE, _POOL_DISPLAYED, metric_id, len(self._visible_metrics))
            return
        mode = self._display_mode_provider() if callable(self._display_mode_provider) else "float"
        if mode == "float":
            self._add_or_move_to_end("float", metric_id)
        elif mode in ("taskbar", "menubar"):
            self._add_or_move_to_end("bar", metric_id)
        elif not self._side_has_metric("float", metric_id):
            self._add_or_move_to_end("float", metric_id)
        elif not self._side_has_metric("bar", metric_id):
            self._add_or_move_to_end("bar", metric_id)
        else:
            self._add_or_move_to_end("float", metric_id)

    def _rebuild_pools(self):
        if self._two_row_mode:
            float_visible = set(self._top_metrics) | set(self._bottom_metrics)
            self.displayed_pool.set_metric_ids(self._top_metrics)
            self.displayed_bottom_pool.set_metric_ids(self._bottom_metrics)
        else:
            float_visible = set(self._visible_metrics)
            self.displayed_pool.set_metric_ids(self._visible_metrics)
            self.displayed_bottom_pool.set_metric_ids([])

        if self.bar_two_row_mode:
            bar_top, bar_bottom = self.bar_metric_rows
            self.bar_displayed_pool.set_metric_ids(bar_top)
            self.bar_displayed_bottom_pool.set_metric_ids(bar_bottom)
        else:
            self.bar_displayed_pool.set_metric_ids(self.bar_visible_metrics)
            self.bar_displayed_bottom_pool.set_metric_ids([])

        independent_dual = self.split_mode
        for row in range(self.available_pool.count()):
            item = self.available_pool.item(row)
            if independent_dual:
                item.setFlags(
                    Qt.ItemFlag.ItemIsEnabled
                    | Qt.ItemFlag.ItemIsSelectable
                    | Qt.ItemFlag.ItemIsDragEnabled
                )
                item.setToolTip(
                    "双击按当前显示模式添加，或拖动到右侧任意一侧"
                    if self._vertical_orientation else
                    "双击按当前显示模式添加，或拖动到下方任意一侧"
                )
            else:
                selected = item.data(Qt.ItemDataRole.UserRole) in float_visible
                item.setFlags(
                    Qt.ItemFlag.NoItemFlags if selected else
                    Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsDragEnabled
                )
                item.setToolTip(
                    ("已显示；可在右侧双击移除" if self._vertical_orientation else "已显示；可在下方双击移除")
                    if selected else "拖动或双击添加到已显示指标"
                )
        self._refresh_bar_limit_indicators()
