"""固定指标目录与已显示指标池；负责单/双池选择、拖动排序和编辑交互。"""

from PySide6.QtCore import QByteArray, QMimeData, QPoint, QRectF, QSignalBlocker, QSize, Qt, Signal
from PySide6.QtGui import QColor, QCursor, QDrag, QKeyEvent, QPainter, QPalette, QPixmap
from PySide6.QtWidgets import QListWidget, QListWidgetItem, QWidget

from stockwidget.core.quote_presentation import (
    METRIC_BY_ID,
    METRIC_SPECS,
    normalize_visible_metrics,
)
from stockwidget.ui.controls.style import accent_color, accent_rgba, theme_palette


_METRIC_MIME_TYPE = "application/x-stockwidget-metric"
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
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.setSpacing(2)
        self.setToolTip("拖动或双击可用指标添加；拖动已显示指标排序，双击或拖回目录移除")
        self.itemClicked.connect(self._on_item_clicked)
        self.itemDoubleClicked.connect(self._activate_item)
        self._drag_chip_bg = QColor(0, 0, 0, 18)
        self._drag_radius = 5.0
        # 拖拽时目标插入位置指示（None 表示未在拖拽中）
        self._drop_indicator_index = None
        self._drop_color = accent_color()
        self._transparent_bg = False
        self.set_theme(False)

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
            width = self.fontMetrics().horizontalAdvance(text) + 14
            item.setSizeHint(QSize(max(38, width), 22))
            self.addItem(item)
            if metric_id == current_metric_id:
                self.setCurrentItem(item)
        self.viewport().update()

    def current_metric_id(self) -> str | None:
        item = self.currentItem()
        if item is None:
            return None
        metric_id = str(item.data(Qt.ItemDataRole.UserRole) or "")
        return metric_id if metric_id in METRIC_BY_ID else None

    def set_theme(self, dark: bool):
        foreground = theme_palette(dark, self.palette()).color(QPalette.Text).name()
        if dark:
            pool_bg = "rgba(255, 255, 255, 0.06)"
            chip = "rgba(255, 255, 255, 0.12)"
            hover = accent_rgba(0.12)
            scroll_handle = "rgba(255, 255, 255, 0.34)"
            self._drag_chip_bg = QColor(255, 255, 255, 31)
        else:
            pool_bg = "rgba(0, 0, 0, 0.05)"
            chip = "rgba(0, 0, 0, 0.07)"
            hover = accent_rgba(0.08)
            scroll_handle = "rgba(0, 0, 0, 0.28)"
            self._drag_chip_bg = QColor(0, 0, 0, 18)
        self._drop_color = accent_color()
        disabled_chip = "rgba(255, 255, 255, 0.04)" if dark else "rgba(0, 0, 0, 0.03)"
        disabled_text = "#A8ABB1" if dark else "#888888"
        pad = "padding: 0px;" if (self.fixed_catalog or self._transparent_bg) else "padding: 2px;"
        if self.fixed_catalog or self._transparent_bg:
            pool_bg = "transparent"
        self.setStyleSheet(f"""
            QListWidget {{
                color: {foreground};
                background-color: {pool_bg};
                border: none;
                border-radius: 8px;
                outline: none;
                {pad}
            }}
            QListWidget::item {{
                color: {foreground};
                background: {chip};
                border: none;
                border-radius: 5px;
                padding: 0px;
                margin: 0px;
            }}
            QListWidget::item:hover {{ background: {hover}; }}
            QListWidget::item:selected {{
                background: {hover};
                color: palette(text);
            }}
            QListWidget::item:disabled {{
                background: {disabled_chip};
                color: {disabled_text};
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
        drag.setPixmap(
            self._drag_chip_pixmap(METRIC_BY_ID[metric_id].label, rect.size())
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
        source = event.source()
        if not event.mimeData().hasFormat(_METRIC_MIME_TYPE) or not isinstance(source, MetricListWidget):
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
        """拖拽过程中在目标插入位置绘制竖向圆角指示条。"""
        insert_at = self._drop_indicator_index
        if insert_at is None:
            return
        painter = QPainter(self.viewport())
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(self._drop_color)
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
    """固定目录在上，下方支持同步单池或左右双池（浮窗 / 系统栏），每侧独立支持单/双行。"""

    visible_metrics_changed = Signal(list)
    metric_rows_changed = Signal(list, list)
    two_row_mode_changed = Signal(bool)
    bar_visible_metrics_changed = Signal(list)
    bar_metric_rows_changed = Signal(list, list)
    bar_two_row_mode_changed = Signal(bool)

    _UNIFIED_AVAILABLE_DESC = "双击或拖动指标块添加到下方显示指标池。"
    _UNIFIED_DISPLAYED_DESC = "拖动指标块调整顺序或分入第一/二行，双击或拖回上方取消显示。"
    _BADGE_STYLE = (
        "QLabel { background-color: #FFFFFF; color: #1C1C1E; border: none;"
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

        self._split_mode = False
        self._bar_title = "任务栏"
        self._synced_title = "浮窗与任务栏"
        self._display_mode_provider = None
        self._dark = False

        from stockwidget.ui.generated.ui_metric_pool import Ui_MetricPool
        self.ui = Ui_MetricPool()
        self.ui.setupUi(self)
        self.available_label = self.ui.available_label
        self.available_description = self.ui.available_description
        self.available_pool = self.ui.metric_available_pool
        self.displayed_section_label = self.ui.displayed_section_label
        self.displayed_description = self.ui.displayed_description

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
        self.bar_two_line_switch = self.ui.bar_two_line_switch
        self.bar_displayed_container = self.ui.metric_bar_displayed_container
        self.bar_top_row = self.ui.metric_bar_top_row
        self.bar_bottom_row = self.ui.metric_bar_bottom_row
        self.bar_row1_badge = self.ui.metric_bar_row1_badge
        self.bar_row2_badge = self.ui.metric_bar_row2_badge
        self.bar_displayed_pool = self.ui.metric_bar_displayed_pool
        self.bar_rows_divider = self.ui.metric_bar_rows_divider
        self.bar_displayed_bottom_pool = self.ui.metric_bar_displayed_bottom_pool

        self.available_description.setText(self._UNIFIED_AVAILABLE_DESC)
        self.displayed_description.setText(self._UNIFIED_DISPLAYED_DESC)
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

        self.available_pool.set_metric_ids([spec.metric_id for spec in METRIC_SPECS])
        self._apply_split_layout()
        self._apply_side_row_layout("float")
        self._apply_side_row_layout("bar")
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
    def split_mode(self) -> bool:
        return self._split_mode

    @property
    def two_row_mode(self) -> bool:
        return self._two_row_mode

    @property
    def bar_two_row_mode(self) -> bool:
        return self._bar_two_row_mode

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
        if self._bar_two_row_mode:
            return list(self._bar_top_metrics) + list(self._bar_bottom_metrics)
        return list(self._bar_visible_metrics)

    @property
    def bar_metric_rows(self) -> tuple[list[str], list[str]]:
        return list(self._bar_top_metrics), list(self._bar_bottom_metrics)

    def set_bar_title(self, title: str):
        raw = str(title or "任务栏").strip()
        short = raw[:-4] if raw.endswith("显示指标") and len(raw) > 4 else raw
        self._bar_title = short or "任务栏"
        self._synced_title = f"浮窗与{self._bar_title}" if self._bar_title in ("菜单栏", "任务栏") else "浮窗"
        self._apply_split_layout()

    def set_display_mode_provider(self, provider):
        self._display_mode_provider = provider

    def set_split_mode(self, enabled: bool):
        enabled = bool(enabled)
        if self._split_mode == enabled:
            return
        self._split_mode = enabled
        self._apply_split_layout()
        self._rebuild_pools()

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
        if self._two_row_mode == enabled:
            return
        self._two_row_mode = enabled
        self._apply_side_row_layout("float")
        self._apply_container_theme()
        self._rebuild_pools()

    def set_bar_two_row_mode(self, enabled: bool):
        enabled = bool(enabled)
        with QSignalBlocker(self.bar_two_line_switch):
            self.bar_two_line_switch.setChecked(enabled)
        if self._bar_two_row_mode == enabled:
            return
        self._bar_two_row_mode = enabled
        self._apply_side_row_layout("bar")
        self._apply_container_theme()
        self._rebuild_pools()

    def _on_two_line_toggled(self, checked: bool):
        self.set_two_row_mode(checked)
        self.two_row_mode_changed.emit(bool(checked))

    def _on_bar_two_line_toggled(self, checked: bool):
        self.set_bar_two_row_mode(checked)
        self.bar_two_row_mode_changed.emit(bool(checked))

    def _apply_split_layout(self):
        split = self._split_mode
        self.right_panel.setVisible(split)
        self.displayed_label.setText("浮窗" if split else self._synced_title)
        self.bar_displayed_label.setText(self._bar_title)

    def _apply_side_row_layout(self, side: str):
        if side == "bar":
            two_row = self._bar_two_row_mode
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
        divider_color = "rgba(255, 255, 255, 0.16)" if self._dark else "rgba(0, 0, 0, 0.14)"
        for container, divider, name, two_row in (
            (self.displayed_container, self.rows_divider, "metric_displayed_container", self._two_row_mode),
            (self.bar_displayed_container, self.bar_rows_divider, "metric_bar_displayed_container", self._bar_two_row_mode),
        ):
            div_name = divider.objectName()
            if two_row:
                container.setStyleSheet(
                    f"QFrame#{name} {{ background-color: {pool_bg}; border-radius: 8px; }}"
                )
                divider.setStyleSheet(
                    f"QFrame#{div_name} {{ background-color: {divider_color}; border: none; margin: 0 4px; }}"
                )
            else:
                container.setStyleSheet(f"QFrame#{name} {{ background: transparent; }}")
                divider.setStyleSheet("")
        for pool in self.metric_lists():
            pool.set_theme(self._dark)

    def set_visible_metrics(self, metric_ids):
        normalized = normalize_visible_metrics(metric_ids)
        if normalized == self._visible_metrics:
            return
        self._visible_metrics = normalized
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
        if self._two_row_mode:
            self._rebuild_pools()

    def set_bar_visible_metrics(self, metric_ids):
        normalized = normalize_visible_metrics(metric_ids)
        if normalized == self._bar_visible_metrics:
            return
        self._bar_visible_metrics = normalized
        if not self._bar_two_row_mode:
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
        if self._bar_two_row_mode:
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
        """应用一次成功投放；双池模式下跨侧拖动被忽略，从目录拖入已有项改为重排。"""
        if metric_id not in METRIC_BY_ID:
            return
        if source_pool == target_pool == _POOL_AVAILABLE:
            return
        if target_pool == _POOL_AVAILABLE:
            side = _pool_side(source_pool)
            if side == "available":
                return
            self._move_side_metric(side, source_pool, target_pool, metric_id, insert_at)
            return
        target_side = _pool_side(target_pool)
        if target_side == "available":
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
        allow_duplicate_reorder = self._split_mode or side == "bar"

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
        self._apply_container_theme()

    def _toggle_metric(self, source_pool: str, metric_id: str):
        if source_pool in _DISPLAYED_POOLS:
            self.move_metric(source_pool, _POOL_AVAILABLE, metric_id, 0)
            return
        if not self._split_mode:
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

        if self._bar_two_row_mode:
            self.bar_displayed_pool.set_metric_ids(self._bar_top_metrics)
            self.bar_displayed_bottom_pool.set_metric_ids(self._bar_bottom_metrics)
        else:
            self.bar_displayed_pool.set_metric_ids(self._bar_visible_metrics)
            self.bar_displayed_bottom_pool.set_metric_ids([])

        for row in range(self.available_pool.count()):
            item = self.available_pool.item(row)
            if self._split_mode:
                item.setFlags(
                    Qt.ItemFlag.ItemIsEnabled
                    | Qt.ItemFlag.ItemIsSelectable
                    | Qt.ItemFlag.ItemIsDragEnabled
                )
                item.setToolTip("双击按当前显示模式添加，或拖动到下方任意一侧")
            else:
                selected = item.data(Qt.ItemDataRole.UserRole) in float_visible
                item.setFlags(
                    Qt.ItemFlag.NoItemFlags if selected else
                    Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsDragEnabled
                )
                item.setToolTip("已显示；可在下方双击移除" if selected else "拖动或双击添加到已显示指标")
