"""自选标的添加面板及专用搜索、筛选、结果绘制控件。"""

from PySide6.QtCore import (
    QEvent,
    QModelIndex,
    QPoint,
    QRect,
    QRectF,
    QSize,
    QSignalBlocker,
    Qt,
    QTimer,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QKeyEvent,
    QPainter,
    QPalette,
    QPen,
    QStandardItem,
    QStandardItemModel,
)
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFrame,
    QLineEdit,
    QListView,
    QSizePolicy,
    QStyle,
    QStyledItemDelegate,
    QStyleOption,
    QStyleOptionViewItem,
    QWidget,
)

from stockwidget.core.watchlist import query_search_index
from stockwidget.platform.capabilities import (
    background_blur_supported,
    effective_blur_bg_alpha,
    is_cocoa,
)
from stockwidget.platform.window import apply_background_blur
from stockwidget.ui.controls.settings_widgets import FilledCheckBox
from stockwidget.ui.controls.style import accent_rgba, theme_palette


ENTRY_ROLE = Qt.ItemDataRole.UserRole + 1
ADDED_ROLE = Qt.ItemDataRole.UserRole + 2
PAGE_SIZE = 10
RESULT_ROW_HEIGHT = 24
ADDED_BADGE_TEXT = "已添加"

CATEGORY_FILTER_ITEMS = (
    ("股票", "stock"),
    ("基金", "fund"),
    ("指数", "index"),
    ("期货", "futures"),
)
REGION_FILTER_ITEMS = (
    ("沪", "sh"),
    ("深", "sz"),
    ("京", "bj"),
    ("港", "hk"),
    ("美", "us"),
    ("其他", "other"),
)


def entry_display_text(entry: dict, *, added: bool = False) -> str:
    parts = (
        str(entry.get("type", "") or "").strip(),
        str(entry.get("code", "") or "").strip(),
        str(entry.get("name", "") or "").strip(),
    )
    label = "/".join(part for part in parts if part)
    return f"（已添加）{label}" if added else label


class SelectAllCheckBox(FilledCheckBox):
    """半选状态只用于展示；用户点击时切换为全选或全不选。"""

    def nextCheckState(self):
        state = (
            Qt.CheckState.Unchecked
            if self.checkState() == Qt.CheckState.Checked
            else Qt.CheckState.Checked
        )
        self.setCheckState(state)


class FilterCheckRow(QWidget):
    selection_changed = Signal()

    def bind(self, object_prefix, items):
        self.all_checkbox = self.findChild(QCheckBox, f"{object_prefix}_filter_all")
        self.option_checkboxes = {
            value: self.findChild(QCheckBox, f"{object_prefix}_filter_{value}")
            for _label, value in items
        }

        self.all_checkbox.stateChanged.connect(self._set_all_options)
        for checkbox in self.option_checkboxes.values():
            checkbox.stateChanged.connect(self._sync_all_checkbox)

    def selected_values(self) -> frozenset[str]:
        return frozenset(
            value for value, checkbox in self.option_checkboxes.items()
            if checkbox.isChecked()
        )

    def _set_all_options(self, state):
        checked = getattr(state, "value", state) == Qt.CheckState.Checked.value
        blockers = [QSignalBlocker(box) for box in self.option_checkboxes.values()]
        for checkbox in self.option_checkboxes.values():
            checkbox.setChecked(checked)
        del blockers
        self.selection_changed.emit()

    def _sync_all_checkbox(self, _state=None):
        selected = len(self.selected_values())
        total = len(self.option_checkboxes)
        if selected == 0:
            state = Qt.CheckState.Unchecked
        elif selected == total:
            state = Qt.CheckState.Checked
        else:
            state = Qt.CheckState.PartiallyChecked
        blocker = QSignalBlocker(self.all_checkbox)
        self.all_checkbox.setCheckState(state)
        del blocker
        self.selection_changed.emit()


class CodeSearchInput(QLineEdit):
    navigation_requested = Signal(int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.composing = False

    def inputMethodEvent(self, event):
        self.composing = bool(event.preeditString())
        super().inputMethodEvent(event)

    def focusOutEvent(self, event):
        super().focusOutEvent(event)
        self.composing = False

    def keyPressEvent(self, event):
        if self.composing and event.key() in (
            Qt.Key.Key_Up, Qt.Key.Key_Down, Qt.Key.Key_Return,
            Qt.Key.Key_Enter, Qt.Key.Key_Escape,
        ):
            # 输入法通常先消费选词按键；透传时也不能触发结果选择或添加。
            event.accept()
            return
        if (event.key() in (Qt.Key.Key_Up, Qt.Key.Key_Down)
                and event.modifiers() == Qt.KeyboardModifier.NoModifier):
            self.navigation_requested.emit(event.key())
            event.accept()
            return
        super().keyPressEvent(event)


class SearchResultList(QListView):
    entry_requested = Signal(QModelIndex)

    def mouseDoubleClickEvent(self, event):
        index = self.indexAt(event.position().toPoint())
        super().mouseDoubleClickEvent(event)
        if index.isValid():
            self.entry_requested.emit(index)

    def keyPressEvent(self, event: QKeyEvent):
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            index = self.currentIndex()
            if index.isValid():
                self.entry_requested.emit(index)
            event.accept()
            return
        super().keyPressEvent(event)


class SearchResultDelegate(QStyledItemDelegate):
    """固定结果行高，并为已添加条目绘制状态徽标。"""

    _BADGE_HORIZONTAL_PADDING = 6
    _BADGE_HEIGHT = 18
    _CONTENT_MARGIN = 5
    _BADGE_GAP = 7

    def __init__(self, parent=None):
        super().__init__(parent)
        self.set_theme(False)

    def set_theme(self, dark: bool):
        if dark:
            self._badge_background = QColor(48, 209, 88, 58)
            self._badge_foreground = QColor(119, 235, 146)
        else:
            self._badge_background = QColor(52, 199, 89, 46)
            self._badge_foreground = QColor(24, 122, 63)

    def sizeHint(self, option, index):
        size = super().sizeHint(option, index)
        return QSize(size.width(), RESULT_ROW_HEIGHT)

    def paint(self, painter, option, index):
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        # 保留键盘焦点和回车操作，只去除原生的粗焦点框。
        opt.state &= ~QStyle.StateFlag.State_HasFocus

        if not bool(index.data(ADDED_ROLE)):
            super().paint(painter, opt, index)
            return

        label = opt.text
        widget = opt.widget
        style = widget.style() if widget is not None else QApplication.style()
        text_area = style.subElementRect(QStyle.SubElement.SE_ItemViewItemText, opt, widget)
        opt.text = ""
        style.drawControl(QStyle.ControlElement.CE_ItemViewItem, opt, painter, widget)

        content_rect = opt.rect.adjusted(
            self._CONTENT_MARGIN, 0, -self._CONTENT_MARGIN, 0
        )
        left_x = text_area.left() if text_area.isValid() else content_rect.left()
        font_metrics = opt.fontMetrics
        badge_width = (
            font_metrics.horizontalAdvance(ADDED_BADGE_TEXT)
            + 2 * self._BADGE_HORIZONTAL_PADDING
        )
        badge_height = min(self._BADGE_HEIGHT, max(0, content_rect.height() - 4))
        badge_rect = QRect(
            content_rect.right() - badge_width + 1,
            content_rect.center().y() - badge_height // 2,
            badge_width,
            badge_height,
        )
        text_rect = QRect(
            left_x,
            content_rect.top(),
            max(0, badge_rect.left() - self._BADGE_GAP - left_x),
            content_rect.height(),
        )

        painter.save()
        painter.setFont(opt.font)
        painter.setPen(
            opt.palette.color(
                QPalette.ColorGroup.Disabled, QPalette.ColorRole.Text
            )
        )
        painter.drawText(
            text_rect,
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
            font_metrics.elidedText(
                label, Qt.TextElideMode.ElideRight, text_rect.width()
            ),
        )
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(self._badge_background)
        radius = badge_height / 2
        painter.drawRoundedRect(badge_rect, radius, radius)
        painter.setPen(self._badge_foreground)
        painter.drawText(badge_rect, Qt.AlignmentFlag.AlignCenter, ADDED_BADGE_TEXT)
        painter.restore()


class AddCodePanel(QFrame):
    """带多选筛选与分页的自选标的添加面板。"""

    entry_requested = Signal(object)

    def __init__(self, placeholder: str, parent=None):
        # 使用可激活的工具窗口，让 Windows 输入法获得搜索框所在窗口的焦点。
        super().__init__(parent, Qt.WindowType.Tool | Qt.WindowType.FramelessWindowHint)
        self.setObjectName("add_code_panel")
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setFrameShape(QFrame.Shape.StyledPanel)
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)

        self._search_index = ()
        self._existing_keys = set()
        self._page = 1
        self.current_result = None
        self._dark = False
        self._panel_tint = (250, 250, 250, 220)

        from stockwidget.ui.generated.ui_add_code_panel import Ui_AddCodePanel
        self.ui = Ui_AddCodePanel()
        self.ui.setupUi(self)
        self.search_input = self.ui.add_code_search_input
        self.search_input.setPlaceholderText(placeholder)
        self.search_input.setToolTip(placeholder)
        self.category_filters = self.ui.category_filters
        self.region_filters = self.ui.region_filters
        self.category_filters.bind("category", CATEGORY_FILTER_ITEMS)
        self.region_filters.bind("region", REGION_FILTER_ITEMS)
        self.result_model = QStandardItemModel(self)
        self.result_list = self.ui.add_code_results
        self.result_list.setModel(self.result_model)
        self.result_delegate = SearchResultDelegate(self.result_list)
        self.result_list.setItemDelegate(self.result_delegate)
        self.previous_button = self.ui.add_code_previous_page
        self.page_label = self.ui.add_code_page_label
        self.next_button = self.ui.add_code_next_page

        self.search_input.textChanged.connect(
            lambda _text: self.refresh_results(reset_page=True)
        )
        self.search_input.returnPressed.connect(self._activate_current_result)
        self.search_input.navigation_requested.connect(self._navigate_results)
        self.category_filters.selection_changed.connect(
            lambda: self.refresh_results(reset_page=True)
        )
        self.region_filters.selection_changed.connect(
            lambda: self.refresh_results(reset_page=True)
        )
        self.previous_button.clicked.connect(self._previous_page)
        self.next_button.clicked.connect(self._next_page)
        self.result_list.entry_requested.connect(self._activate_index)

        self.set_theme(False)
        self.refresh_results()

    def _blur_material(self) -> str:
        parent = self.parentWidget()
        win = getattr(parent, "win", None) if parent is not None else None
        options = getattr(win, "view_options", None)
        mode = getattr(options, "float_blur_mode", "glass")
        return mode if mode in ("glass", "blur") else "glass"

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        blur_ok = background_blur_supported() and is_cocoa()
        material = self._blur_material()
        if dark:
            base_rgb = (44, 44, 46)
            foreground = "rgb(242, 242, 247)"
            border = "rgb(103, 103, 104)"
            field = "rgb(58, 58, 60)"
            selected = accent_rgba(0.22)
            hovered = accent_rgba(0.12)
        else:
            base_rgb = (250, 250, 250)
            foreground = "rgb(28, 28, 30)"
            border = "rgb(180, 180, 180)"
            field = "rgb(255, 255, 255)"
            selected = accent_rgba(0.16)
            hovered = accent_rgba(0.08)
        self._panel_tint = (*base_rgb, 220)
        if blur_ok:
            paint_a = effective_blur_bg_alpha(220, True, material)
            background = f"rgba({base_rgb[0]}, {base_rgb[1]}, {base_rgb[2]}, {paint_a})"
        else:
            background = f"rgb({base_rgb[0]}, {base_rgb[1]}, {base_rgb[2]})"
        self.result_delegate.set_theme(dark)
        for checkbox in self.findChildren(FilledCheckBox):
            checkbox.set_theme(dark)
        # QSS 将圆角与直边分段绘制；预混合为不透明边框，避免接缝处叠色。
        self.setStyleSheet(f"""
            QFrame#add_code_panel {{
                background-color: {background};
                color: {foreground};
                border: 1px solid {border};
                border-radius: 8px;
            }}
            QFrame#add_code_panel QLabel,
            QFrame#add_code_panel QCheckBox {{
                color: {foreground};
                border: none;
                background: transparent;
            }}
            QFrame#add_code_panel QListView {{
                color: {foreground};
                background-color: {field};
                border: 1px solid {border};
                border-radius: 5px;
                padding: 4px;
                outline: none;
            }}
            QFrame#add_code_panel QListView::item {{
                padding: 0px 5px;
                border: none;
            }}
            QFrame#add_code_panel QListView::item:hover {{
                background-color: {hovered};
            }}
            QFrame#add_code_panel QListView::item:selected {{
                background-color: {selected};
                color: {foreground};
                border: none;
                outline: none;
            }}
        """)
        # 样式刷新后同步原生搜索框，避免 Tool 窗口沿用系统的另一种颜色模式。
        self.search_input.setPalette(theme_palette(dark, QApplication.palette()))
        if self.isVisible() and blur_ok:
            apply_background_blur(
                self, True, corner_radius=8, dark=self._dark, tint=self._panel_tint, material=material
            )

    def paintEvent(self, event):
        # 透明工具窗口不自动填充矩形底色，只绘制一次带圆角的面板表面。
        option = QStyleOption()
        option.initFrom(self)
        painter = QPainter(self)
        self.style().drawPrimitive(QStyle.PrimitiveElement.PE_Widget, option, painter, self)

    def set_context(self, search_index, existing_keys):
        self._search_index = tuple(search_index or ())
        self._existing_keys = {
            str(key or "").strip().casefold() for key in existing_keys or ()
        }
        self.refresh_results()

    def refresh_results(self, *, reset_page: bool = False):
        if reset_page:
            self._page = 1
        result = query_search_index(
            self._search_index,
            self.search_input.text(),
            categories=self.category_filters.selected_values(),
            regions=self.region_filters.selected_values(),
            page=self._page,
            page_size=PAGE_SIZE,
        )
        self.current_result = result
        self._page = result.page or 1
        self.result_model.clear()
        for entry in result.items:
            key = str(entry.get("key", "") or "").strip().casefold()
            added = key in self._existing_keys
            # “已添加”状态由 delegate 绘制为徽标，不再混入证券名称文本。
            item = QStandardItem(entry_display_text(entry))
            item.setEditable(False)
            item.setData(entry, ENTRY_ROLE)
            item.setData(added, ADDED_ROLE)
            if added:
                item.setEnabled(False)
                item.setSelectable(False)
            self.result_model.appendRow(item)

        self.page_label.setText(
            f"{result.page} / {result.page_count}（共 {result.total} 条）"
        )
        self.previous_button.setEnabled(result.page > 1)
        self.next_button.setEnabled(
            result.page_count > 0 and result.page < result.page_count
        )
        self._select_first_available()

    def show_for(self, anchor: QWidget):
        self.adjustSize()
        position = anchor.mapToGlobal(QPoint(0, anchor.height() + 2))
        screen = anchor.screen()
        available = screen.availableGeometry() if screen is not None else None
        if available is not None:
            max_x = max(available.left(), available.right() - self.width() + 1)
            x = min(max(position.x(), available.left()), max_x)
            below_y = position.y()
            above_y = anchor.mapToGlobal(QPoint(0, -self.height() - 2)).y()
            y = below_y if below_y + self.height() <= available.bottom() + 1 else above_y
            max_y = max(available.top(), available.bottom() - self.height() + 1)
            y = min(max(y, available.top()), max_y)
            position = QPoint(x, y)
        self.move(position)
        self.show()
        self.raise_()
        self.activateWindow()
        QTimer.singleShot(0, self.search_input, self._focus_search_input)

    def _focus_search_input(self):
        if self.isVisible():
            self.search_input.setFocus(Qt.FocusReason.OtherFocusReason)
            self.search_input.selectAll()

    def showEvent(self, event):
        super().showEvent(event)
        if background_blur_supported() and is_cocoa():
            apply_background_blur(
                self, True, corner_radius=8, dark=self._dark, tint=self._panel_tint, material=self._blur_material()
            )
        QApplication.instance().installEventFilter(self)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self.isVisible() and background_blur_supported() and is_cocoa():
            apply_background_blur(
                self, True, corner_radius=8, dark=self._dark, tint=self._panel_tint, material=self._blur_material()
            )

    def hideEvent(self, event):
        QApplication.instance().removeEventFilter(self)
        super().hideEvent(event)

    def eventFilter(self, obj, event):
        if event.type() == QEvent.Type.ApplicationDeactivate:
            self.hide()
        elif (event.type() == QEvent.Type.MouseButtonPress
                and isinstance(obj, QWidget)
                and obj is not self and not self.isAncestorOf(obj)):
            self.hide()
        elif obj is self.parentWidget() and event.type() == QEvent.Type.Hide:
            self.hide()
        return super().eventFilter(obj, event)

    def _navigate_results(self, key):
        # 复用列表的原生导航（含跳过已添加项），同时把输入焦点留在搜索框。
        QApplication.sendEvent(
            self.result_list, QKeyEvent(QEvent.Type.KeyPress, key, Qt.KeyboardModifier.NoModifier)
        )

    def _previous_page(self):
        if self.current_result is not None and self.current_result.page > 1:
            self._page = self.current_result.page - 1
            self.refresh_results()

    def _next_page(self):
        if (self.current_result is not None
                and self.current_result.page < self.current_result.page_count):
            self._page = self.current_result.page + 1
            self.refresh_results()

    def _first_available_index(self) -> QModelIndex:
        for row in range(self.result_model.rowCount()):
            index = self.result_model.index(row, 0)
            if (index.flags() & Qt.ItemFlag.ItemIsEnabled
                    and index.flags() & Qt.ItemFlag.ItemIsSelectable):
                return index
        return QModelIndex()

    def _select_first_available(self):
        index = self._first_available_index()
        if index.isValid():
            self.result_list.setCurrentIndex(index)
        else:
            self.result_list.setCurrentIndex(QModelIndex())

    def _activate_current_result(self):
        index = self.result_list.currentIndex()
        if not index.isValid():
            index = self._first_available_index()
        self._activate_index(index)

    def _activate_index(self, index: QModelIndex):
        if not index.isValid():
            return
        flags = index.flags()
        if not (flags & Qt.ItemFlag.ItemIsEnabled
                and flags & Qt.ItemFlag.ItemIsSelectable):
            return
        if bool(index.data(ADDED_ROLE)):
            return
        entry = index.data(ENTRY_ROLE)
        if isinstance(entry, dict):
            self.entry_requested.emit(entry)

    def keyPressEvent(self, event: QKeyEvent):
        if event.key() == Qt.Key.Key_Escape:
            self.hide()
            event.accept()
            return
        super().keyPressEvent(event)
