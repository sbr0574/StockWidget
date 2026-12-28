"""自选标的添加面板及专用搜索、筛选、结果绘制控件。"""

import math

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
    QFont,
    QFontMetrics,
    QFontMetricsF,
    QKeyEvent,
    QPainter,
    QPalette,
    QStandardItem,
    QStandardItemModel,
)
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFrame,
    QLineEdit,
    QListView,
    QPushButton,
    QSizePolicy,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QWidget,
)

from stockwidget.core.watchlist import query_search_index
from stockwidget.ui.controls.settings_widgets import FilledCheckBox
from stockwidget.ui.controls.style import (
    POPUP_RADIUS,
    accent_color,
    accent_rgba,
    apply_popup_material,
    contrast_text,
    paint_popup_panel,
    theme_palette,
)


ENTRY_ROLE = Qt.ItemDataRole.UserRole + 1
ADDED_ROLE = Qt.ItemDataRole.UserRole + 2
PAGE_SIZE = 10
RESULT_ROW_HEIGHT = 28
RESULT_LIST_RADIUS = 9
ADDED_BADGE_TEXT = "已添加"
_ADDED_PREFIX = "（已添加）"

CATEGORY_FILTER_ITEMS = (
    ("股票", "stock"),
    ("基金", "fund"),
    ("指数", "index"),
    ("期货", "futures"),
    ("汇率", "fx"),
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
    """统一的搜索候选行绘制：圆角高亮、市场标签、代码对齐与已添加徽标。"""

    _HORIZONTAL_PADDING = 8
    _CHIP_HEIGHT = 18
    _CHIP_MIN_WIDTH = 22
    _CHIP_PADDING = 5
    _CHIP_RADIUS = 4.5
    _CHIP_GAP = 8
    _CODE_GAP = 10
    _BADGE_HORIZONTAL_PADDING = 7
    _BADGE_HEIGHT = 18
    _BADGE_GAP = 8

    def __init__(self, parent=None):
        super().__init__(parent)
        self._dark = False
        self.set_theme(False)

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        if dark:
            self._badge_background = QColor(48, 209, 88, 52)
            self._badge_foreground = QColor(124, 236, 150)
            self._chip_background = QColor(255, 255, 255, 24)
            self._chip_foreground = QColor(242, 242, 247, 215)
            self._text_foreground = QColor(242, 242, 247)
            self._secondary_foreground = QColor(242, 242, 247, 148)
            self._disabled_foreground = QColor(242, 242, 247, 108)
            self._hover_background = QColor(255, 255, 255, 22)
        else:
            self._badge_background = QColor(52, 199, 89, 42)
            self._badge_foreground = QColor(22, 126, 62)
            self._chip_background = QColor(0, 0, 0, 15)
            self._chip_foreground = QColor(28, 28, 30, 195)
            self._text_foreground = QColor(28, 28, 30)
            self._secondary_foreground = QColor(28, 28, 30, 138)
            self._disabled_foreground = QColor(28, 28, 30, 105)
            self._hover_background = QColor(0, 0, 0, 14)

    @staticmethod
    def _row_parts(index, fallback_text: str, added: bool) -> tuple[str, str, str]:
        entry = index.data(ENTRY_ROLE)
        if isinstance(entry, dict):
            kind = str(entry.get("type", "") or "").strip()
            code = str(entry.get("code", "") or "").strip()
            name = str(entry.get("name", "") or "").strip()
            if name or code:
                return kind, name or code, code if name else ""
        label = str(fallback_text or "")
        if added and label.startswith(_ADDED_PREFIX):
            label = label[len(_ADDED_PREFIX):]
        return "", label, ""

    @staticmethod
    def _fonts(base_font: QFont) -> tuple[QFont, QFont, QFont]:
        name_font = QFont(base_font)
        name_font.setPixelSize(13)
        name_font.setWeight(QFont.Weight.Normal)
        code_font = QFont(base_font)
        code_font.setPixelSize(12)
        code_font.setWeight(QFont.Weight.Normal)
        chip_font = QFont(base_font)
        chip_font.setPixelSize(11)
        chip_font.setWeight(QFont.Weight.Medium)
        return name_font, code_font, chip_font

    @staticmethod
    def _advance(font: QFont, text: str) -> int:
        # macOS CoreText 的浮点字宽略大于整数 horizontalAdvance，补足上取整余量避免代码被误截断。
        return math.ceil(QFontMetricsF(font).horizontalAdvance(text)) + 2

    def sizeHint(self, option, index):
        added = bool(index.data(ADDED_ROLE))
        kind, primary, code = self._row_parts(index, str(index.data(Qt.ItemDataRole.DisplayRole) or ""), added)
        name_font, code_font, chip_font = self._fonts(option.font)

        width = 2 * self._HORIZONTAL_PADDING
        if kind:
            width += max(self._CHIP_MIN_WIDTH, self._advance(chip_font, kind) + 2 * self._CHIP_PADDING) + self._CHIP_GAP
        if primary:
            width += self._advance(name_font, primary)
        if code:
            width += self._CODE_GAP + self._advance(code_font, code)
        if added:
            width += self._BADGE_GAP + self._advance(chip_font, ADDED_BADGE_TEXT) + 2 * self._BADGE_HORIZONTAL_PADDING
        return QSize(width + 12, RESULT_ROW_HEIGHT)

    def paint(self, painter, option, index):
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        added = bool(index.data(ADDED_ROLE))
        enabled = bool(opt.state & QStyle.StateFlag.State_Enabled) and not added
        selected = enabled and bool(opt.state & QStyle.StateFlag.State_Selected)
        hovered = enabled and not selected and bool(opt.state & QStyle.StateFlag.State_MouseOver)
        kind, primary, code = self._row_parts(index, opt.text, added)
        name_font, code_font, chip_font = self._fonts(opt.font)
        name_fm = QFontMetrics(name_font)
        code_fm = QFontMetrics(code_font)

        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

        if selected or hovered:
            pill_rect = QRectF(opt.rect).adjusted(1, 1, -1, -1)
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(accent_color() if selected else self._hover_background)
            painter.drawRoundedRect(pill_rect, 6.0, 6.0)

        if selected:
            primary_color = contrast_text(accent_color())
            secondary_color = QColor(primary_color)
            secondary_color.setAlpha(205)
            chip_bg = QColor(primary_color)
            chip_bg.setAlpha(46)
            chip_fg = primary_color
        elif not enabled:
            primary_color = self._disabled_foreground
            secondary_color = self._disabled_foreground
            chip_bg = QColor(self._chip_background)
            chip_bg.setAlpha(round(chip_bg.alpha() * 0.65))
            chip_fg = self._disabled_foreground
        else:
            primary_color = self._text_foreground
            secondary_color = self._secondary_foreground
            chip_bg = self._chip_background
            chip_fg = self._chip_foreground

        content = opt.rect.adjusted(self._HORIZONTAL_PADDING, 0, -self._HORIZONTAL_PADDING, 0)
        left_x = content.left()
        right_x = content.right()

        if added:
            badge_width = self._advance(chip_font, ADDED_BADGE_TEXT) + 2 * self._BADGE_HORIZONTAL_PADDING
            badge_height = min(self._BADGE_HEIGHT, max(0, content.height() - 6))
            badge_rect = QRectF(
                right_x - badge_width + 1,
                content.center().y() - badge_height / 2,
                badge_width,
                badge_height,
            )
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(self._badge_background)
            painter.drawRoundedRect(badge_rect, badge_height / 2, badge_height / 2)
            painter.setFont(chip_font)
            painter.setPen(self._badge_foreground)
            painter.drawText(badge_rect, Qt.AlignmentFlag.AlignCenter, ADDED_BADGE_TEXT)
            right_x = int(badge_rect.left()) - self._BADGE_GAP

        if kind and left_x < right_x:
            chip_width = max(self._CHIP_MIN_WIDTH, self._advance(chip_font, kind) + 2 * self._CHIP_PADDING)
            chip_height = min(self._CHIP_HEIGHT, max(0, content.height() - 6))
            chip_rect = QRectF(
                left_x,
                content.center().y() - chip_height / 2,
                chip_width,
                chip_height,
            )
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(chip_bg)
            painter.drawRoundedRect(chip_rect, self._CHIP_RADIUS, self._CHIP_RADIUS)
            painter.setFont(chip_font)
            painter.setPen(chip_fg)
            painter.drawText(chip_rect, Qt.AlignmentFlag.AlignCenter, kind)
            left_x = int(chip_rect.right()) + self._CHIP_GAP

        if code and left_x < right_x:
            code_width = min(self._advance(code_font, code) + 2, max(0, (right_x - left_x) // 2))
            if code_width > 0:
                code_rect = QRect(right_x - code_width + 1, content.top(), code_width, content.height())
                painter.setFont(code_font)
                painter.setPen(secondary_color)
                painter.drawText(
                    code_rect,
                    Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                    code_fm.elidedText(code, Qt.TextElideMode.ElideRight, code_rect.width()),
                )
                right_x = code_rect.left() - self._CODE_GAP

        if primary and left_x <= right_x:
            name_rect = QRect(left_x, content.top(), max(0, right_x - left_x + 1), content.height())
            painter.setFont(name_font)
            painter.setPen(primary_color)
            painter.drawText(
                name_rect,
                Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter,
                name_fm.elidedText(primary, Qt.TextElideMode.ElideRight, name_rect.width()),
            )
        painter.restore()


class AddCodePanel(QFrame):
    """带多选筛选与分页的自选标的添加面板。"""

    entry_requested = Signal(object)

    def __init__(self, placeholder: str, parent=None):
        # 使用可激活的工具窗口，让 Windows 输入法获得搜索框所在窗口的焦点。
        super().__init__(parent, Qt.Tool | Qt.FramelessWindowHint | Qt.NoDropShadowWindowHint)
        self.setObjectName("add_code_panel")
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        self.setFrameShape(QFrame.Shape.StyledPanel)
        self.setSizePolicy(QSizePolicy.Policy.Fixed, QSizePolicy.Policy.Fixed)

        self._search_index = ()
        self._existing_keys = set()
        self._page = 1
        self.current_result = None
        self._dark = False
        self._native_surface = False

        from stockwidget.ui.generated.ui_add_code_panel import Ui_AddCodePanel
        self.ui = Ui_AddCodePanel()
        self.ui.setupUi(self)
        self.ui.addCodeLayout.setContentsMargins(12, 12, 12, 12)
        self.ui.addCodeLayout.setSpacing(8)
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
        self.result_list.setMouseTracking(True)
        self.result_list.viewport().setAutoFillBackground(False)
        # 固定 10 行高度（含 1px 边框与 4px 内边距），保证末行与视口底边齐平。
        self.result_list.setFixedHeight(PAGE_SIZE * RESULT_ROW_HEIGHT + 10)
        self.previous_button = self.ui.add_code_previous_page
        self.page_label = self.ui.add_code_page_label
        self.next_button = self.ui.add_code_next_page
        for control in self.findChildren(QWidget):
            if isinstance(control, (QLineEdit, QPushButton, QCheckBox)):
                control.setAttribute(Qt.WidgetAttribute.WA_MacShowFocusRect, False)
        for row in (self.category_filters, self.region_filters):
            for checkbox in (row.all_checkbox, *row.option_checkboxes.values()):
                checkbox.setFocusPolicy(Qt.FocusPolicy.TabFocus)
        for button in (self.previous_button, self.next_button):
            button.setFocusPolicy(Qt.FocusPolicy.TabFocus)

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

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        self.result_delegate.set_theme(dark)
        for checkbox in self.findChildren(FilledCheckBox):
            checkbox.set_theme(dark)
        if self.isVisible():
            self._native_surface = apply_popup_material(self, self._dark, POPUP_RADIUS)
        self._apply_stylesheet()

    def _apply_stylesheet(self):
        dark = self._dark
        accent = accent_color().name()
        if dark:
            foreground = "rgb(242, 242, 247)"
            description = "rgba(255, 255, 255, 0.56)"
            field_bg = "rgba(255, 255, 255, 0.10)"
            field_border = "rgba(255, 255, 255, 0.08)"
            list_bg = "rgba(255, 255, 255, 0.06)" if self._native_surface else "rgb(42, 44, 50)"
            list_border = "rgba(255, 255, 255, 0.14)" if self._native_surface else "rgb(74, 76, 84)"
            btn_bg = "rgba(255, 255, 255, 0.10)"
            btn_hover = accent_rgba(0.14)
            btn_pressed = accent_rgba(0.24)
            btn_disabled_bg = "rgba(255, 255, 255, 0.05)"
            btn_disabled_fg = "rgba(255, 255, 255, 0.35)"
        else:
            foreground = "rgb(28, 28, 30)"
            description = "rgba(0, 0, 0, 0.52)"
            field_bg = "rgba(0, 0, 0, 0.055)"
            field_border = "rgba(0, 0, 0, 0.06)"
            list_bg = "rgba(255, 255, 255, 0.62)" if self._native_surface else "rgb(255, 255, 255)"
            list_border = "rgba(0, 0, 0, 0.11)" if self._native_surface else "rgb(212, 214, 220)"
            btn_bg = "rgba(0, 0, 0, 0.07)"
            btn_hover = accent_rgba(0.08)
            btn_pressed = accent_rgba(0.16)
            btn_disabled_bg = "rgba(0, 0, 0, 0.04)"
            btn_disabled_fg = "rgba(0, 0, 0, 0.35)"

        self.setStyleSheet(f"""
            QFrame#add_code_panel {{
                background: transparent;
                color: {foreground};
                border: none;
            }}
            QFrame#add_code_panel QLabel {{
                color: {foreground};
                border: none;
                background: transparent;
            }}
            QFrame#add_code_panel QLabel#category_filter_title,
            QFrame#add_code_panel QLabel#region_filter_title,
            QFrame#add_code_panel QLabel#add_code_page_label {{
                color: {description};
                font-size: 12px;
            }}
            QFrame#add_code_panel QCheckBox {{
                color: {foreground};
                border: none;
                background: transparent;
                font-size: 12px;
                spacing: 5px;
            }}
            QFrame#add_code_panel QLineEdit#add_code_search_input {{
                background-color: {field_bg};
                color: {foreground};
                border: 1px solid {field_border};
                border-radius: 7px;
                padding: 4px 10px;
                min-height: 22px;
            }}
            QFrame#add_code_panel QLineEdit#add_code_search_input:focus {{
                border: 1px solid {accent};
            }}
            QFrame#add_code_panel QListView#add_code_results {{
                color: {foreground};
                background-color: {list_bg};
                border: 1px solid {list_border};
                border-radius: {RESULT_LIST_RADIUS}px;
                padding: 4px;
                outline: none;
            }}
            QFrame#add_code_panel QListView#add_code_results::item {{
                border: none;
                padding: 0px;
                background: transparent;
            }}
            QFrame#add_code_panel QPushButton {{
                background-color: {btn_bg};
                color: {foreground};
                border: 1px solid transparent;
                border-radius: 6px;
                padding: 4px 12px;
                min-height: 20px;
                font-size: 12px;
            }}
            QFrame#add_code_panel QPushButton:hover {{
                background-color: {btn_hover};
            }}
            QFrame#add_code_panel QPushButton:pressed {{
                background-color: {btn_pressed};
            }}
            QFrame#add_code_panel QPushButton:disabled {{
                background-color: {btn_disabled_bg};
                color: {btn_disabled_fg};
            }}
        """)
        palette = theme_palette(dark, QApplication.palette())
        self.setPalette(palette)
        self.search_input.setPalette(palette)
        self.result_list.setPalette(palette)
        self.result_list.viewport().update()
        self.update()

    def paintEvent(self, event):
        paint_popup_panel(self, self._dark, native=self._native_surface)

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
        native = apply_popup_material(self, self._dark, POPUP_RADIUS)
        if native != self._native_surface:
            self._native_surface = native
            self._apply_stylesheet()
        QApplication.instance().installEventFilter(self)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self.isVisible():
            native = apply_popup_material(self, self._dark, POPUP_RADIUS)
            if native != self._native_surface:
                self._native_surface = native
                self._apply_stylesheet()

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
