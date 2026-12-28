"""自选表格、编辑代理与列表控制器；统一处理编辑、持仓统计、搜索、拖放和配置提交。"""

from html import escape

from PySide6.QtCore import (
    Qt,
    QPoint,
    QRect,
    QRectF,
    QEvent,
    QItemSelectionModel,
    QModelIndex,
    QObject,
    QSignalBlocker,
    Signal,
)
from PySide6.QtGui import (
    QColor, QCursor, QDrag, QFont, QFontMetrics, QGuiApplication, QPainter, QPalette, QPen,
    QStandardItem, QStandardItemModel,
)
from PySide6.QtWidgets import (
    QApplication,
    QTableWidget,
    QAbstractItemView,
    QTableWidgetItem,
    QAbstractItemDelegate,
    QProxyStyle,
    QStyledItemDelegate,
    QStyle,
    QFrame,
    QLineEdit,
    QCompleter,
    QHeaderView,
    QLabel,
    QToolTip,
    QWidget,
)
from shiboken6 import isValid

from stockwidget.core.exchange_rates import rate_key
from stockwidget.core.watchlist import (
    build_search_index,
    compute_watchlist_holdings,
    format_money,
    format_pnl_percent,
    format_shares,
    normalize_watchlist,
    parse_holding_shares,
    parse_positive_cost,
    search_suggestions,
)
from stockwidget.ui.controls.quote_view import DEFAULT_DOWN_COLOR, DEFAULT_UP_COLOR
from stockwidget.ui.controls.style import (
    POPUP_RADIUS,
    accent_color,
    apply_popup_material,
    draw_checkbox_indicator,
    paint_popup_panel,
    theme_palette,
)
from stockwidget.ui.watchlist.add_panel import (
    ADDED_ROLE,
    ENTRY_ROLE,
    RESULT_ROW_HEIGHT,
    AddCodePanel,
    SearchResultDelegate,
    entry_display_text,
)

COL_CHECK = 0
COL_SECURITY = 1
COL_HOLDING = 2
COL_COST_PRICE = 3
COL_TOTAL_PNL = 4
COL_DAILY_PNL = 5
COL_WEIGHT = 6


class _WatchlistTableStyle(QProxyStyle):
    """屏蔽系统样式自带的单元格选中高亮与竖条，选中外观完全由 _WatchlistDelegate 绘制。"""

    def __init__(self, parent=None):
        super().__init__("Fusion")
        if parent is not None:
            self.setParent(parent)

    def drawPrimitive(self, element, option, painter, widget=None):
        if element in (QStyle.PE_PanelItemViewItem, QStyle.PE_PanelItemViewRow):
            return
        super().drawPrimitive(element, option, painter, widget)


class WatchlistTable(QTableWidget):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._table_style = _WatchlistTableStyle(self)
        self.setStyle(self._table_style)

    def startDrag(self, supported_actions):
        indexes = self.selectedIndexes()
        if not indexes or not supported_actions & Qt.MoveAction:
            return
        mime_data = self.model().mimeData(indexes)
        if mime_data is None:
            return

        rect = self.visualRect(indexes[0])
        for index in indexes[1:]:
            rect = rect.united(self.visualRect(index))
        drag = QDrag(self)
        drag.setMimeData(mime_data)
        drag.setPixmap(self.viewport().grab(rect))
        drag.setHotSpot(self.viewport().mapFromGlobal(QCursor.pos()) - rect.topLeft())
        try:
            # 不调用 QAbstractItemView.startDrag：它在 exec 返回 MoveAction 后
            # 会再次删除选中行。macOS 的嵌套事件循环使定时恢复选中无法规避此行为。
            drag.exec(Qt.MoveAction, Qt.MoveAction)
        finally:
            if isValid(self):
                self.setState(QTableWidget.State.NoState)
                self.viewport().update()


SEARCH_PLACEHOLDER = "搜索代码、名称、拼音或缩写，空格区分关键词"


class CodeSearchEditor(QLineEdit):
    """自选列表的全范围快速搜索输入框。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAttribute(Qt.WidgetAttribute.WA_MacShowFocusRect, False)
        self.setPlaceholderText(SEARCH_PLACEHOLDER)


class _CompleterPopup(QObject):
    """为双击快速搜索候选列表提供与设置窗口一致的圆角弹窗与原生材质。"""

    def __init__(self, completer: QCompleter, owner):
        super().__init__(completer)
        self._owner = owner
        self._popup = completer.popup()
        self._delegate = SearchResultDelegate(self._popup)
        self._dark = bool(owner._dark)
        self._native_surface = False

        popup = self._popup
        popup.setObjectName("watchlist_completer_popup")
        popup.setWindowFlags(popup.windowFlags() | Qt.FramelessWindowHint | Qt.NoDropShadowWindowHint)
        popup.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        popup.setFrameShape(QFrame.Shape.NoFrame)
        popup.setContentsMargins(6, 6, 6, 6)
        popup.setUniformItemSizes(True)
        popup.setSpacing(0)
        popup.setMouseTracking(True)
        popup.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        popup.viewport().setAutoFillBackground(False)
        popup.setItemDelegate(self._delegate)
        popup.installEventFilter(self)
        self.set_theme(self._dark)

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        if not isValid(self._popup):
            return
        self._delegate.set_theme(self._dark)
        scrollbar = "rgba(255, 255, 255, 0.30)" if self._dark else "rgba(0, 0, 0, 0.25)"
        self._popup.setStyleSheet(f"""
            QListView#watchlist_completer_popup {{
                background: transparent;
                border: none;
                padding: 6px;
                outline: none;
            }}
            QListView#watchlist_completer_popup::item {{
                border: none;
                padding: 0px;
                background: transparent;
            }}
            QListView#watchlist_completer_popup QScrollBar:vertical {{
                width: 8px;
                background: transparent;
                margin: 2px;
            }}
            QListView#watchlist_completer_popup QScrollBar::handle:vertical {{
                background: {scrollbar};
                border-radius: 2px;
                min-height: 24px;
            }}
            QListView#watchlist_completer_popup QScrollBar::add-line:vertical,
            QListView#watchlist_completer_popup QScrollBar::sub-line:vertical {{
                height: 0px;
            }}
            QListView#watchlist_completer_popup QScrollBar::add-page:vertical,
            QListView#watchlist_completer_popup QScrollBar::sub-page:vertical {{
                background: transparent;
            }}
        """)
        self._popup.setPalette(theme_palette(self._dark, QApplication.palette()))
        if self._popup.isVisible():
            self._native_surface = apply_popup_material(self._popup, self._dark, POPUP_RADIUS)
        self._popup.viewport().update()
        QWidget.update(self._popup)

    def eventFilter(self, popup, event):
        if event.type() == QEvent.Type.Show or (event.type() == QEvent.Type.Resize and popup.isVisible()):
            if self._dark != bool(self._owner._dark):
                self.set_theme(self._owner._dark)
            self._native_surface = apply_popup_material(popup, self._dark, POPUP_RADIUS)
        elif event.type() == QEvent.Type.Paint:
            paint_popup_panel(popup, self._dark, native=self._native_surface)
            return True
        return False


class _WatchlistDelegate(QStyledItemDelegate):
    """所有列共用一个圆角行背景。各单元格只绘制自己覆盖的部分。"""

    @staticmethod
    def _draw_row(painter, option, index):
        table = option.widget
        selected = table.selectionModel().isRowSelected(index.row(), index.parent())
        last_col = max(0, table.columnCount() - 1)
        row = QRectF(option.rect)
        row.setLeft(table.columnViewportPosition(0) + 1)
        row.setRight(table.columnViewportPosition(last_col) + table.columnWidth(last_col) - 1)
        painter.save()
        painter.setClipRect(option.rect, Qt.IntersectClip)
        if selected:
            painter.setRenderHint(QPainter.Antialiasing)
            accent = accent_color()
            painter.setPen(QPen(accent, 1.5))
            accent.setAlpha(28)
            painter.setBrush(accent)
            painter.drawRoundedRect(row.adjusted(0, 2, 0, -2), 8, 8)
        elif index.row() + 1 < index.model().rowCount():
            color = option.palette.text().color()
            color.setAlpha(24)
            painter.setPen(color)
            painter.drawLine(10, option.rect.bottom(), int(row.right()) - 10, option.rect.bottom())
        painter.restore()

    @staticmethod
    def _is_editing_index(option, index) -> bool:
        if option.state & QStyle.State_Editing:
            return True
        table = option.widget
        if table is None:
            return False
        if table.indexWidget(index) is not None:
            return True
        return (
            table.state() == QAbstractItemView.State.EditingState
            and table.currentIndex() == index
        )

    def paint(self, painter, option, index):
        self._draw_row(painter, option, index)
        if self._is_editing_index(option, index):
            return
        painter.save()
        text = index.data() or ""
        painter.setPen(option.palette.text().color() if text else option.palette.placeholderText().color())
        rect = option.rect.adjusted(4, 0, -12, 0)
        painter.drawText(rect, Qt.AlignRight | Qt.AlignVCenter, option.fontMetrics.elidedText(
            text or "—", Qt.ElideRight, rect.width()))
        painter.restore()


class _TwoLineMetricDelegate(_WatchlistDelegate):
    """自选列表右侧双行数值列代理（支持持仓与成本就地编辑）。"""

    DISPLAY_ROLE = Qt.UserRole + 2

    def __init__(self, owner, *, field: str = ""):
        super().__init__(owner)
        self.owner = owner
        self.field = field

    def _color_for_role(self, role: str, option) -> QColor:
        if role == "up":
            return QColor(self.owner._up_color)
        if role == "down":
            return QColor(self.owner._down_color)
        if role == "muted":
            return option.palette.placeholderText().color()
        if role == "secondary":
            color = option.palette.text().color()
            color.setAlpha(165)
            return color
        return option.palette.text().color()

    def paint(self, painter, option, index):
        self._draw_row(painter, option, index)
        if self._is_editing_index(option, index):
            return
        payload = index.data(self.DISPLAY_ROLE)
        if isinstance(payload, tuple) and len(payload) == 4:
            top, bottom, top_role, bottom_role = payload
        else:
            raw = str(index.data() or "")
            top, bottom, top_role, bottom_role = (raw or "—", "", "" if raw else "muted", "")
        rect = option.rect.adjusted(4, 0, -8, 0)
        painter.save()
        font = QFont(option.font)
        font.setPixelSize(13)
        font.setWeight(QFont.Medium if top != "—" else QFont.Normal)
        painter.setFont(font)
        painter.setPen(self._color_for_role(top_role, option))
        top_rect = rect.adjusted(0, 0, 0, -16) if bottom else rect
        painter.drawText(
            top_rect,
            Qt.AlignRight | Qt.AlignVCenter,
            QFontMetrics(font).elidedText(top, Qt.ElideRight, top_rect.width()),
        )
        if bottom:
            font.setPixelSize(11)
            font.setWeight(QFont.Normal)
            painter.setFont(font)
            painter.setPen(self._color_for_role(bottom_role, option))
            bottom_rect = rect.adjusted(0, 18, 0, 0)
            painter.drawText(
                bottom_rect,
                Qt.AlignRight | Qt.AlignVCenter,
                QFontMetrics(font).elidedText(bottom, Qt.ElideRight, bottom_rect.width()),
            )
        painter.restore()

    def createEditor(self, parent, option, index):
        editor = QLineEdit(parent)
        editor.setAttribute(Qt.WidgetAttribute.WA_MacShowFocusRect, False)
        editor.setPalette(theme_palette(self.owner._dark, QApplication.palette()))
        editor.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        editor.setProperty("_metric_editor_initialized", False)
        if self.field == "shares":
            editor.setPlaceholderText("持仓")
        elif self.field == "cost":
            editor.setPlaceholderText("成本")
        return editor

    def updateEditorGeometry(self, editor, option, index):
        rect = option.rect.adjusted(3, 0, -4, 0)
        height = min(30, max(24, rect.height() - 10))
        top = rect.top() + (rect.height() - height) // 2
        editor.setGeometry(QRect(rect.left(), top, rect.width(), height))

    def setEditorData(self, editor, index):
        if editor.property("_metric_editor_initialized"):
            return
        editor.setProperty("_metric_editor_initialized", True)
        editor.setText(str(index.data(Qt.EditRole) or ""))
        editor.selectAll()

    def setModelData(self, editor, model, index):
        if self.field == "shares":
            parsed = parse_holding_shares(editor.text())
            text = format_shares(parsed, editable=True)
            with QSignalBlocker(self.owner.list_codes):
                model.setData(index, parsed, Qt.UserRole)
            model.setData(index, text, Qt.EditRole)
            return
        if self.field == "cost":
            parsed = parse_positive_cost(editor.text())
            text = format_shares(parsed, editable=True)
            with QSignalBlocker(self.owner.list_codes):
                model.setData(index, parsed, Qt.UserRole)
            model.setData(index, text, Qt.EditRole)
            return
        super().setModelData(editor, model, index)


class CodeCompleterDelegate(_WatchlistDelegate):
    DETAILS_ROLE = Qt.UserRole + 1
    SECURITY_ROLE = Qt.UserRole + 2

    def __init__(self, owner):
        super().__init__(owner)
        self.owner = owner

    @staticmethod
    def _line_font(option, detail=False):
        font = QFont(option.font)
        font.setPixelSize(11 if detail else 13)
        font.setWeight(QFont.Normal if detail else QFont.Medium)
        return font

    def helpEvent(self, event, view, option, index):
        if event.type() != QEvent.ToolTip:
            return super().helpEvent(event, view, option, index)
        name, details = index.data(self.DETAILS_ROLE) or ("", "")
        lines = (name, details) if name else (details,)
        for i, text in enumerate(lines):
            metrics = QFontMetrics(self._line_font(option, detail=i > 0))
            if metrics.elidedText(text, Qt.ElideRight, option.rect.width() - 12) != text:
                QToolTip.showText(event.globalPos(), index.data(), view.viewport(), option.rect)
                return True
        return False

    def paint(self, painter, option, index):
        self._draw_row(painter, option, index)
        if self._is_editing_index(option, index):
            return
        name, details = index.data(self.DETAILS_ROLE) or ("", "")
        rect = option.rect.adjusted(6, 0, -6, 0)
        painter.save()
        font = self._line_font(option)
        painter.setFont(font)
        painter.setPen(option.palette.text().color())
        title = QFontMetrics(font).elidedText(name or details, Qt.ElideRight, rect.width())
        painter.drawText(rect.adjusted(0, 0, 0, -16 if name and details else 0),
                         Qt.AlignLeft | Qt.AlignVCenter, title)
        if name and details:
            font = self._line_font(option, detail=True)
            painter.setFont(font)
            color = option.palette.text().color()
            color.setAlpha(165)
            painter.setPen(color)
            painter.drawText(rect.adjusted(0, 18, 0, 0), Qt.AlignLeft | Qt.AlignVCenter,
                             QFontMetrics(font).elidedText(details, Qt.ElideRight, rect.width()))
        painter.restore()

    def createEditor(self, parent, option, index):
        self.owner._ensure_search_index()
        editor = CodeSearchEditor(parent)
        editor.setPalette(theme_palette(self.owner._dark, QApplication.palette()))
        editor.setProperty("_row", index.row())
        editor.setProperty("_code_editor_committed", False)
        editor.setProperty("_code_editor_initialized", False)
        completer = QCompleter(self.owner.suggestion_model, editor)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setFilterMode(Qt.MatchContains)
        completer.setCompletionMode(QCompleter.UnfilteredPopupCompletion)
        completer.setWrapAround(False)
        completer.activated["QModelIndex"].connect(
            lambda index: self._accept_suggestion(editor, index)
        )
        editor.textEdited.connect(lambda text: self.owner._update_suggestions(editor, text))
        completer.setWidget(editor)
        editor._code_completer = completer
        editor._completer_popup = _CompleterPopup(completer, self.owner)
        self.owner._active_completer_popup = editor._completer_popup
        return editor

    def updateEditorGeometry(self, editor, option, index):
        rect = option.rect.adjusted(4, 0, -4, 0)
        height = min(30, max(24, rect.height() - 10))
        top = rect.top() + (rect.height() - height) // 2
        editor.setGeometry(QRect(rect.left(), top, rect.width(), height))

    def setEditorData(self, editor, index):
        if editor.property("_code_editor_initialized"):
            return
        editor.setProperty("_code_editor_initialized", True)
        editor.clear()

    def setModelData(self, editor, model, index):
        self._commit_editor(editor)

    def destroyEditor(self, editor, index):
        if self.owner._active_completer_popup is getattr(editor, "_completer_popup", None):
            self.owner._active_completer_popup = None
        if self.owner.is_active() and not editor.property("_code_editor_committed"):
            self.owner._cancel_code_editor(editor)
        super().destroyEditor(editor, index)

    def _accept_suggestion(self, editor, index):
        if editor.property("_code_editor_committed"):
            return
        if not self.owner._apply_suggestion(editor, index):
            return
        self.commitData.emit(editor)
        self._commit_editor(editor)
        self.closeEditor.emit(editor, QAbstractItemDelegate.EndEditHint.NoHint)

    def _commit_editor(self, editor):
        if not self.owner.is_active() or editor.property("_code_editor_committed"):
            return
        editor.setProperty("_code_editor_committed", True)
        self.owner._commit_code_editor(editor)


class CenteredCheckBoxDelegate(_WatchlistDelegate):
    """同步居中绘制与点击区域，避免勾选框显示位置和命中位置不一致。"""

    _INDICATOR_SIZE = 15

    def _centered_check_rect(self, cell):
        rect = QRect(0, 0, self._INDICATOR_SIZE, self._INDICATOR_SIZE)
        rect.moveCenter(cell.center())
        return rect

    def paint(self, painter, option, index):
        self._draw_row(painter, option, index)
        draw_checkbox_indicator(
            painter, self._centered_check_rect(option.rect), Qt.CheckState(index.data(Qt.CheckStateRole)),
            enabled=bool(option.state & QStyle.State_Enabled),
            hovered=bool(option.state & QStyle.State_MouseOver),
            dark=option.palette.window().color().lightness() < 128,
        )

    def editorEvent(self, event, model, option, index):
        if (event.type() == QEvent.MouseButtonRelease and event.button() == Qt.LeftButton
                and index.flags() & Qt.ItemIsUserCheckable):
            if not self._centered_check_rect(option.rect).contains(event.position().toPoint()):
                return False
            checked = Qt.CheckState(index.data(Qt.CheckStateRole)) == Qt.Checked
            new_state = Qt.Unchecked if checked else Qt.Checked
            return model.setData(index, new_state.value, Qt.CheckStateRole)
        return super().editorEvent(event, model, option, index)


class WatchlistEditor(QObject):
    # Python 对象保留插入顺序；Qt 的 QVariantMap 会按键排序。
    watchlist_changed = Signal(object)

    def __init__(self, table, add_button, delete_button, top_button, watchlist, codes, parent,
                 summary_label=None):
        super().__init__(table)
        self.list_codes = table
        self._viewport = table.viewport()
        self.btn_add = add_button
        self.btn_del = delete_button
        self.btn_top = top_button
        self.summary_label = summary_label
        self._codes = codes
        self._quotes = {}
        self._up_color = QColor(DEFAULT_UP_COLOR)
        self._down_color = QColor(DEFAULT_DOWN_COLOR)
        self._dark = False
        self._active_completer_popup = None
        self._search_index_source = None
        self._search_index_size = -1
        self._search_index = ()
        self._search_entries_by_key = {}
        self.suggestion_model = QStandardItemModel(self)
        self.add_code_panel = AddCodePanel(SEARCH_PLACEHOLDER, parent)
        self._init_code_table(watchlist)
        self.list_codes.itemChanged.connect(self._on_codes_changed)
        self.add_code_panel.entry_requested.connect(self._add_entry_from_panel)
        self.btn_add.clicked.connect(self._show_add_code_panel)
        self.btn_del.clicked.connect(self._del_code)
        self.btn_top.clicked.connect(self._top_code)
        self.list_codes.itemSelectionChanged.connect(self._update_watchlist_action_buttons)
        self.list_codes.itemSelectionChanged.connect(self._viewport.update)
        self.list_codes.currentCellChanged.connect(self._update_watchlist_action_buttons)
        self._update_watchlist_action_buttons()

    def set_theme(self, dark: bool):
        self._dark = bool(dark)
        # QTableView 在代理绘制前会先铺一层矩形选中底色。
        palette = self.list_codes.palette()
        palette.setColor(QPalette.Highlight, Qt.transparent)
        self.list_codes.setPalette(palette)
        self.add_code_panel.set_theme(dark)
        if self._active_completer_popup is not None and isValid(self._active_completer_popup):
            self._active_completer_popup.set_theme(dark)
        self._refresh_holdings_display()

    def set_colors(self, *, up_color=None, down_color=None):
        changed = False
        if up_color is not None:
            color = QColor(up_color)
            if color.isValid() and color != self._up_color:
                self._up_color = color
                changed = True
        if down_color is not None:
            color = QColor(down_color)
            if color.isValid() and color != self._down_color:
                self._down_color = color
                changed = True
        if changed and self.is_active():
            self._refresh_holdings_display()

    def set_quotes(self, quotes: dict | None, *, up_color=None, down_color=None):
        if up_color is not None and QColor(up_color).isValid():
            self._up_color = QColor(up_color)
        if down_color is not None and QColor(down_color).isValid():
            self._down_color = QColor(down_color)
        self._quotes = {
            str(key).strip().lower(): dict(value)
            for key, value in (quotes or {}).items()
            if isinstance(value, dict)
        }
        if self.is_active():
            self._refresh_holdings_display()

    def is_active(self):
        return isValid(self.list_codes) and isValid(self._viewport)

    def close(self):
        self.add_code_panel.hide()
        for editor in self._viewport.findChildren(QLineEdit):
            if editor.isVisible() and editor.property("_metric_editor_initialized"):
                self.list_codes.commitData(editor)
                self.list_codes.closeEditor(editor, QAbstractItemDelegate.EndEditHint.NoHint)

    def eventFilter(self, obj, ev):
        # 表格析构会先销毁模型，再销毁子对象；此时 Python 回调仍可能到达。
        if not self.is_active() or obj is not self._viewport:
            return False
        if ev.type() == QEvent.Resize:
            self._refresh_empty_watchlist_hint()
        elif ev.type() == QEvent.MouseButtonPress:
            # 单击自选列表空白处：清除选中条目与焦点
            pos = ev.position().toPoint()
            if self.list_codes.itemAt(pos) is None:
                self.list_codes.setCurrentCell(-1, -1)
        elif ev.type() == QEvent.MouseButtonDblClick:
            pos = ev.position().toPoint()
            if self.list_codes.itemAt(pos) is None:
                self._start_quick_add()
                return True
        elif ev.type() == QEvent.Drop:
            self._handle_drop(ev)
            return True
        return super().eventFilter(obj, ev)

    def _init_code_table(self, watchlist):
        self.list_codes.setColumnCount(7)
        self.list_codes.setHorizontalHeaderLabels([
            "显示", "证券", "持仓/市值", "成本/现价", "持仓盈亏", "今日盈亏", "持仓占比",
        ])
        self.list_codes.horizontalHeaderItem(COL_CHECK).setTextAlignment(Qt.AlignCenter)
        self.list_codes.horizontalHeaderItem(COL_SECURITY).setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        for col in (COL_HOLDING, COL_COST_PRICE, COL_TOTAL_PNL, COL_DAILY_PNL, COL_WEIGHT):
            self.list_codes.horizontalHeaderItem(col).setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
        header = self.list_codes.horizontalHeader()
        header.setSectionResizeMode(COL_CHECK, QHeaderView.Fixed)
        header.resizeSection(COL_CHECK, 46)
        header.setSectionResizeMode(COL_SECURITY, QHeaderView.Stretch)
        for col, width in (
            (COL_HOLDING, 96),
            (COL_COST_PRICE, 86),
            (COL_TOTAL_PNL, 94),
            (COL_DAILY_PNL, 88),
            (COL_WEIGHT, 70),
        ):
            header.setSectionResizeMode(col, QHeaderView.Fixed)
            header.resizeSection(col, width)
        # 单击不进入编辑，便于整行拖动排序
        self.list_codes.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked
            | QAbstractItemView.EditTrigger.AnyKeyPressed
            | QAbstractItemView.EditTrigger.EditKeyPressed
        )
        self.list_codes.setDropIndicatorShown(True)
        self.list_codes.setItemDelegateForColumn(COL_CHECK, CenteredCheckBoxDelegate(self))
        self.list_codes.setItemDelegateForColumn(COL_SECURITY, CodeCompleterDelegate(self))
        self.list_codes.setItemDelegateForColumn(COL_HOLDING, _TwoLineMetricDelegate(self, field="shares"))
        self.list_codes.setItemDelegateForColumn(COL_COST_PRICE, _TwoLineMetricDelegate(self, field="cost"))
        for col in (COL_TOTAL_PNL, COL_DAILY_PNL, COL_WEIGHT):
            self.list_codes.setItemDelegateForColumn(col, _TwoLineMetricDelegate(self))

        self.empty_watchlist_hint = QLabel(
            "双击空白处添加条目", self._viewport
        )
        self.empty_watchlist_hint.setObjectName("empty_watchlist_hint")
        self.empty_watchlist_hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.empty_watchlist_hint.setWordWrap(True)
        self.empty_watchlist_hint.setAttribute(
            Qt.WidgetAttribute.WA_TransparentForMouseEvents, True
        )
        self.list_codes.model().rowsInserted.connect(self._refresh_empty_watchlist_hint)
        self.list_codes.model().rowsRemoved.connect(self._refresh_empty_watchlist_hint)
        self.list_codes.model().modelReset.connect(self._refresh_empty_watchlist_hint)

        for code, entry in watchlist.items():
            checked = bool(entry.get("checked", True))
            cost = entry.get("cost")
            shares = entry.get("shares")
            self._append_code_row(code, entry.get("name", ""), checked, cost, shares, entry)
        self._refresh_empty_watchlist_hint()
        self._refresh_holdings_display()
        # 打开面板时不预选任何条目
        self.list_codes.setCurrentCell(-1, -1)
        self._viewport.installEventFilter(self)

    def refresh_code_search(self, codes):
        """代码表异步替换后刷新快速搜索和添加面板。"""
        self._codes = codes
        self._search_index_source = None
        rows = normalize_watchlist(self._collect_watchlist_from_list(), codes)
        with QSignalBlocker(self.list_codes.model()):
            for row in range(self.list_codes.rowCount()):
                item = self.list_codes.item(row, COL_SECURITY)
                key = item.data(Qt.UserRole) if item else None
                if key in rows:
                    entry = rows[key]
                    self._set_code_row(row, key, entry["code"], entry["name"], entry["checked"],
                                       entry["cost"], entry["shares"], entry)
        self._refresh_holdings_display(rows)
        for editor in self.list_codes.findChildren(CodeSearchEditor):
            if editor.isVisible():
                self._update_suggestions(editor, editor.text())
        if self.add_code_panel.isVisible():
            self._ensure_search_index()
            self.add_code_panel.set_context(
                self._search_index, self._existing_code_keys()
            )

    def _refresh_empty_watchlist_hint(self, *_args):
        if not self.is_active() or not isValid(self.empty_watchlist_hint):
            return
        self.empty_watchlist_hint.setGeometry(self._viewport.rect())
        self.empty_watchlist_hint.setVisible(self.list_codes.rowCount() == 0)
        self.empty_watchlist_hint.raise_()

    def _handle_drop(self, ev):
        """移动整行并提交一次；WatchlistTable 的拖放源不再删除源行。"""
        src_row = self.list_codes.currentRow()
        pos = ev.position().toPoint()
        target_row = self.list_codes.rowAt(pos.y())
        if ev.source() is not self.list_codes or src_row < 0:
            ev.ignore()
            return
        if target_row < 0:
            target_row = self.list_codes.rowCount() - 1
        if target_row != src_row:
            self._move_row(src_row, target_row)
        self.list_codes.setCurrentCell(
            target_row, 1,
            QItemSelectionModel.ClearAndSelect | QItemSelectionModel.Rows,
        )
        self.list_codes.setFocus(Qt.MouseFocusReason)
        ev.setDropAction(Qt.MoveAction)
        ev.accept()
        self._on_codes_changed(None)

    def _append_code_row(self, code: str = "", name: str = "", checked: bool = False, cost=None, shares=None, metadata=None):
        self._insert_code_row(
            self.list_codes.rowCount(), code, name, checked, cost, shares, metadata
        )

    def _insert_code_row(self, row: int, code: str = "", name: str = "",
                         checked: bool = False, cost=None, shares=None, metadata=None):
        with QSignalBlocker(self.list_codes):
            row = max(0, min(int(row), self.list_codes.rowCount()))
            self.list_codes.insertRow(row)
            self._set_code_row(row, code, code, name, checked, cost, shares, metadata)

    def _ensure_search_index(self):
        """代码表对象变化时重建索引；普通查询复用已规范化记录。"""
        codes = self._codes if isinstance(self._codes, dict) else {}
        if codes is self._search_index_source and len(codes) == self._search_index_size:
            return
        self._search_index = build_search_index(codes)
        self._search_entries_by_key = {
            record.entry["key"]: record.entry for record in self._search_index
        }
        self._search_index_source = codes
        self._search_index_size = len(codes)

    def _entry_for_text(self, text: str) -> dict | None:
        self._ensure_search_index()
        key = str(text or "").strip().casefold()
        if key in self._search_entries_by_key:
            return self._search_entries_by_key[key]
        suggestions = search_suggestions(
            self._search_index,
            text,
            limit=1,
        )
        return suggestions[0] if suggestions else None

    def _set_code_row(self, row: int, value_key: str, display_code: str = "", name: str = "",
                      checked: bool = False, cost=None, shares=None, metadata=None):
        with QSignalBlocker(self.list_codes):
            value_key = str(value_key or "").strip().lower()
            display_code = str(display_code or "").strip()
            cost = parse_positive_cost(cost)
            shares = parse_holding_shares(shares)
            # 只按证券键精确补全已有行。相似代码仅供用户主动搜索。
            entry = normalize_watchlist({value_key: metadata or {}}, self._codes).get(value_key, {})
            entry["name"] = str(name or "").strip() or entry.get("name", "")
            display_code = entry.get("code") or display_code or value_key
            if entry.get("market") == "fx":
                display_code = display_code.upper()
            read_only = entry.get("type") in {"指", "汇"}

            check_item = self.list_codes.item(row, COL_CHECK)
            if check_item is None:
                check_item = QTableWidgetItem("")
                check_item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled | Qt.ItemIsDragEnabled)
                self.list_codes.setItem(row, COL_CHECK, check_item)
            check_item.setCheckState(Qt.Checked if checked else Qt.Unchecked)

            code_item = self.list_codes.item(row, COL_SECURITY)
            if code_item is None:
                code_item = QTableWidgetItem("")
                code_item.setFlags(Qt.ItemIsSelectable | Qt.ItemIsEditable | Qt.ItemIsEnabled | Qt.ItemIsDragEnabled)
                self.list_codes.setItem(row, COL_SECURITY, code_item)
            code_item.setText(entry_display_text({**entry, "code": display_code}))
            code_item.setData(CodeCompleterDelegate.SECURITY_ROLE, entry)
            code_item.setData(Qt.UserRole, value_key)
            details = "  ·  ".join(str(part) for part in (entry.get("type"), display_code) if part)
            code_item.setData(CodeCompleterDelegate.DETAILS_ROLE, (entry["name"], details))

            readonly_flags = Qt.ItemIsSelectable | Qt.ItemIsEnabled | Qt.ItemIsDragEnabled
            editable_flags = readonly_flags | Qt.ItemIsEditable

            shares_item = self.list_codes.item(row, COL_HOLDING)
            if shares_item is None:
                shares_item = QTableWidgetItem("")
                self.list_codes.setItem(row, COL_HOLDING, shares_item)
            if read_only:
                # 指数和汇率不允许设置持仓
                shares_item.setFlags(readonly_flags)
                shares_item.setText("")
                shares_item.setData(Qt.UserRole, None)
                shares_item.setToolTip("指数和汇率不支持设置持仓")
            else:
                shares_item.setFlags(editable_flags)
                shares_item.setText(format_shares(shares, editable=True))
                shares_item.setData(Qt.UserRole, shares)
                shares_item.setToolTip("双击修改持仓数量（0 或留空为无持仓）")

            cost_item = self.list_codes.item(row, COL_COST_PRICE)
            if cost_item is None:
                cost_item = QTableWidgetItem("")
                self.list_codes.setItem(row, COL_COST_PRICE, cost_item)
            if read_only:
                # 指数和汇率不允许设置成本
                cost_item.setFlags(readonly_flags)
                cost_item.setText("")
                cost_item.setData(Qt.UserRole, None)
                cost_item.setToolTip("指数和汇率不支持设置成本")
            else:
                cost_item.setFlags(editable_flags)
                cost_item.setText(format_shares(cost, editable=True))
                cost_item.setData(Qt.UserRole, cost)
                cost_item.setToolTip("双击修改成本价")

            for col in (COL_TOTAL_PNL, COL_DAILY_PNL, COL_WEIGHT):
                metric_item = self.list_codes.item(row, col)
                if metric_item is None:
                    metric_item = QTableWidgetItem("")
                    self.list_codes.setItem(row, col, metric_item)
                metric_item.setFlags(readonly_flags)
                metric_item.setText("")

    def _refresh_holdings_display(self, watchlist=None):
        if not self.is_active():
            return
        if watchlist is None:
            watchlist = self._collect_watchlist_from_list()
        holdings, summaries = compute_watchlist_holdings(watchlist, self._quotes)
        # 同时阻断表格与底层模型信号，避免行情定时刷新触发 dataChanged -> setEditorData 打断正在编辑的输入框。
        with QSignalBlocker(self.list_codes), QSignalBlocker(self.list_codes.model()):
            for row in range(self.list_codes.rowCount()):
                code_item = self.list_codes.item(row, COL_SECURITY)
                key = str(code_item.data(Qt.UserRole) or "").strip().lower() if code_item else ""
                holding = holdings.get(key)

                shares_item = self.list_codes.item(row, COL_HOLDING)
                cost_item = self.list_codes.item(row, COL_COST_PRICE)
                total_item = self.list_codes.item(row, COL_TOTAL_PNL)
                daily_item = self.list_codes.item(row, COL_DAILY_PNL)
                weight_item = self.list_codes.item(row, COL_WEIGHT)
                if not all((shares_item, cost_item, total_item, daily_item, weight_item)):
                    continue

                if holding is None:
                    empty = ("—", "", "muted", "")
                    for item in (shares_item, cost_item, total_item, daily_item, weight_item):
                        item.setData(_TwoLineMetricDelegate.DISPLAY_ROLE, empty)
                    continue

                if holding.has_holding:
                    mv_text = format_money(holding.market_value)
                    shares_item.setData(
                        _TwoLineMetricDelegate.DISPLAY_ROLE,
                        (
                            format_shares(holding.shares),
                            mv_text,
                            "",
                            "secondary" if holding.market_value is not None else "muted",
                        ),
                    )
                else:
                    shares_item.setData(_TwoLineMetricDelegate.DISPLAY_ROLE, ("—", "", "muted", ""))

                cost_text = "—" if holding.cost is None else f"{holding.cost:g}"
                cost_role = "" if holding.cost is not None else "muted"
                is_fx = watchlist[key].get("market") == "fx"
                if holding.has_position_info or is_fx:
                    price_text = (
                        f"{holding.current_price:.{holding.precision}f}"
                        if holding.current_price is not None
                        else "—"
                    )
                    price_role = "secondary" if holding.current_price is not None else "muted"
                    cost_item.setData(
                        _TwoLineMetricDelegate.DISPLAY_ROLE,
                        (cost_text, price_text, cost_role, price_role),
                    )
                else:
                    cost_item.setData(
                        _TwoLineMetricDelegate.DISPLAY_ROLE,
                        (cost_text, "", cost_role, ""),
                    )

                if holding.cost is not None:
                    if holding.has_holding and holding.total_pnl is not None:
                        role = holding.total_pnl_role
                        total_item.setData(
                            _TwoLineMetricDelegate.DISPLAY_ROLE,
                            (
                                format_money(holding.total_pnl, signed=True),
                                format_pnl_percent(holding.total_pnl_pct),
                                role,
                                role,
                            ),
                        )
                    elif not holding.has_holding and holding.total_pnl_pct is not None:
                        role = holding.total_pnl_role
                        total_item.setData(
                            _TwoLineMetricDelegate.DISPLAY_ROLE,
                            ("—", format_pnl_percent(holding.total_pnl_pct), "muted", role),
                        )
                    else:
                        total_item.setData(_TwoLineMetricDelegate.DISPLAY_ROLE, ("—", "—", "muted", "muted"))
                else:
                    total_item.setData(_TwoLineMetricDelegate.DISPLAY_ROLE, ("—", "", "muted", ""))

                if holding.has_position_info:
                    if holding.has_holding and holding.daily_pnl is not None:
                        role = holding.daily_pnl_role
                        daily_item.setData(
                            _TwoLineMetricDelegate.DISPLAY_ROLE,
                            (
                                format_money(holding.daily_pnl, signed=True),
                                format_pnl_percent(holding.daily_pnl_pct),
                                role,
                                role,
                            ),
                        )
                    elif not holding.has_holding and holding.daily_pnl_pct is not None:
                        role = holding.daily_pnl_role
                        daily_item.setData(
                            _TwoLineMetricDelegate.DISPLAY_ROLE,
                            ("—", format_pnl_percent(holding.daily_pnl_pct), "muted", role),
                        )
                    else:
                        daily_item.setData(_TwoLineMetricDelegate.DISPLAY_ROLE, ("—", "—", "muted", "muted"))
                else:
                    daily_item.setData(_TwoLineMetricDelegate.DISPLAY_ROLE, ("—", "", "muted", ""))

                if holding.weight_pct is not None:
                    weight_item.setData(
                        _TwoLineMetricDelegate.DISPLAY_ROLE,
                        (f"{holding.weight_pct:.2f}%", "", "", ""),
                    )
                    weight_item.setToolTip(f"折合人民币 {format_money(holding.cny_market_value)}，占全部持仓市值的比例")
                else:
                    weight_item.setData(_TwoLineMetricDelegate.DISPLAY_ROLE, ("—", "", "muted", ""))
                    weight_item.setToolTip("缺少持仓报价或汇率，暂不计算整体占比" if holding.has_holding else "")
                if holding.has_position_info or is_fx:
                    quote = self._quotes.get(key, {})
                    stamp = f"{quote.get('date', '')} {quote.get('time', '')}".strip()
                    note = f"上次报价 {stamp}，本轮未更新" if quote.get("stale") else stamp
                    if is_fx:
                        cost_item.setToolTip(f"汇率  {note}\n汇率不支持设置成本")
                    else:
                        cost_item.setToolTip(f"成本与现价（{holding.currency}）  {note}\n双击修改成本价")

        self._update_summary_label(summaries)
        self._viewport.update()

    def _update_summary_label(self, summaries):
        if self.summary_label is None or not isValid(self.summary_label):
            return
        muted = "rgba(255, 255, 255, 0.55)" if self._dark else "rgba(0, 0, 0, 0.52)"
        up_hex = self._up_color.name(QColor.HexRgb)
        down_hex = self._down_color.name(QColor.HexRgb)

        def styled_pnl(amount, pct, role):
            if amount is None:
                return f'<span style="color:{muted};">—</span>'
            text = format_money(amount, signed=True)
            if pct is not None:
                text = f"{text} ({format_pnl_percent(pct)})"
            if role == "up":
                return f'<span style="color:{up_hex}; font-weight:600;">{escape(text)}</span>'
            if role == "down":
                return f'<span style="color:{down_hex}; font-weight:600;">{escape(text)}</span>'
            return f'<span style="font-weight:600;">{escape(text)}</span>'

        if not summaries:
            self.summary_label.setToolTip("")
            self.summary_label.setText(
                f'<span style="color:{muted};">持仓汇总：暂无持仓（双击“持仓/市值”列可设置持仓数量）</span>'
            )
            return

        def coverage(available, count):
            if available == count:
                return ""
            return f' <span style="color:{muted};">{available}/{count}</span>'

        def cells(items):
            return "<tr>" + "".join(
                f'<td align="{"right" if index else "left"}" style="padding:2px 4px;">{item}</td>'
                for index, item in enumerate(items)) + "</tr>"

        partial = any(s.priced_count < s.holding_count for s in summaries if s.currency != "TOTAL")
        headings = ("币种 · 持仓", "已报价市值" if partial else "总市值", "持仓盈亏", "今日盈亏")
        rows_html = [cells([f'<span style="color:{muted};">{heading}</span>' for heading in headings])]
        tips = ["盈亏按可计算的持仓统计，分数表示已覆盖的持仓只数。"]
        for summary in summaries:
            count = summary.holding_count
            label = f"<b>{escape(summary.label)}</b>"
            if summary.currency == "TOTAL":
                if summary.missing_rates or partial:
                    missing = []
                    if partial:
                        missing.append("缺少持仓报价")
                    if summary.missing_rates:
                        missing.append("缺少汇率 " + "、".join(summary.missing_rates))
                    rows_html.append(f'<tr><td colspan="4">{escape("，".join(missing))}，暂不计算折合总额和占比。</td></tr>')
                    continue
                tips.append("按新浪最新汇率折合人民币，不包含汇兑损益。")
            else:
                if summary.currency != "CNY" and summary.exchange_rate:
                    snapshot = self._quotes.get(rate_key(summary.currency), {})
                    tips.append(f"{summary.currency}/CNY  {summary.exchange_rate:.6f}  "
                                f"{snapshot.get('date', '')} {snapshot.get('time', '')}".rstrip())
                count_text = (f"已报价 {summary.priced_count}/{count}" if summary.priced_count < count else f"{count} 只")
                label += f' <span style="color:{muted};">{count_text}</span>'
            rows_html.append(cells((
                label, f"<b>{escape(format_money(summary.market_value))}</b>",
                styled_pnl(summary.total_pnl, summary.total_pnl_pct, summary.total_pnl_role)
                + coverage(summary.cost_count, count),
                styled_pnl(summary.daily_pnl, summary.daily_pnl_pct, summary.daily_pnl_role)
                + coverage(summary.previous_count, count),
            )))
        self.summary_label.setToolTip("\n".join(tips))
        self.summary_label.setText(f'<table width="100%" cellspacing="0" cellpadding="0">{"".join(rows_html)}</table>')

    def _cleanup_code_rows(self):
        with QSignalBlocker(self.list_codes):
            seen = set()
            remove_rows = []
            # 从上到下判重，保留原有条目及其成本、勾选状态和排序。
            for row in range(self.list_codes.rowCount()):
                code_item = self.list_codes.item(row, 1)
                if code_item is None:
                    remove_rows.append(row)
                    continue
                value = str(code_item.data(Qt.UserRole) or "").strip().lower()
                text = str(code_item.text() or "").strip()
                if not text and not value:
                    remove_rows.append(row)
                    continue
                if value and value in seen:
                    remove_rows.append(row)
                    continue
                if value:
                    seen.add(value)
            for row in reversed(remove_rows):
                self.list_codes.removeRow(row)

    def _collect_watchlist_from_list(self):
        """从表格行收集自选列表及其显式 code/market 元数据。"""
        watchlist = {}
        for row in range(self.list_codes.rowCount()):
            check_item = self.list_codes.item(row, COL_CHECK)
            code_item = self.list_codes.item(row, COL_SECURITY)
            shares_item = self.list_codes.item(row, COL_HOLDING)
            cost_item = self.list_codes.item(row, COL_COST_PRICE)
            if code_item is None:
                continue

            value = str(code_item.data(Qt.UserRole) or "").strip().lower()
            if not value:
                continue
            entry = dict(code_item.data(CodeCompleterDelegate.SECURITY_ROLE) or {})
            entry["checked"] = check_item is not None and check_item.checkState() == Qt.Checked
            entry["shares"] = shares_item.data(Qt.UserRole) if shares_item else None
            entry["cost"] = cost_item.data(Qt.UserRole) if cost_item else None
            watchlist[value] = entry
        return watchlist

    def _on_codes_changed(self, item):
        if not self.is_active():
            return
        if item is not None and item.column() in (COL_HOLDING, COL_COST_PRICE):
            parse = parse_holding_shares if item.column() == COL_HOLDING else parse_positive_cost
            with QSignalBlocker(self.list_codes):
                item.setData(Qt.UserRole, parse(item.text()))
        self._cleanup_code_rows()
        watchlist = self._collect_watchlist_from_list()
        self.watchlist_changed.emit(watchlist)
        self._refresh_holdings_display(watchlist)
        self._refresh_empty_watchlist_hint()
        if self.add_code_panel.isVisible():
            self.add_code_panel.set_context(
                self._search_index, self._existing_code_keys()
            )

    def _start_quick_add(self):
        """双击空白处时创建临时行并启动全范围快速搜索。"""
        self._append_code_row("", "", True)
        row = self.list_codes.rowCount() - 1
        self.list_codes.setCurrentCell(row, 1)
        self.list_codes.editItem(self.list_codes.item(row, 1))

    def _show_add_code_panel(self):
        """从添加按钮打开筛选、分页面板，不预先创建表格行。"""
        for editor in self.list_codes.findChildren(CodeSearchEditor):
            if not editor.property("_code_editor_committed"):
                editor.setProperty("_code_editor_committed", True)
                self._cancel_code_editor(editor)
                self.list_codes.closeEditor(
                    editor, QAbstractItemDelegate.EndEditHint.NoHint
                )
        self._ensure_search_index()
        self.add_code_panel.set_context(
            self._search_index, self._existing_code_keys()
        )
        self.add_code_panel.show_for(self.btn_add)

    def _add_entry_from_panel(self, entry):
        if not isinstance(entry, dict):
            return
        key = str(entry.get("key", "") or "").strip().casefold()
        if not key or key in self._existing_code_keys():
            return
        self._insert_code_row(
            0,
            key,
            str(entry.get("name", "") or ""),
            True,
        )
        self.list_codes.setCurrentCell(0, 1)
        self._on_codes_changed(None)

    def _close_active_editors(self, *, cancel_search: bool = False):
        for editor in self.list_codes.findChildren(QLineEdit):
            if isinstance(editor, CodeSearchEditor):
                editor.setProperty("_code_editor_committed", True)
                editor._code_completer.popup().hide()
                if cancel_search:
                    row = editor.property("_row")
                    row = int(row) if row is not None else -1
                    if row >= 0:
                        self._remove_placeholder(row)
            self.list_codes.closeEditor(
                editor, QAbstractItemDelegate.EndEditHint.RevertModelCache
            )

    def clear_watchlist(self):
        self.add_code_panel.hide()
        with QSignalBlocker(self.list_codes):
            self._close_active_editors()
            self.list_codes.setRowCount(0)
        self._update_watchlist_action_buttons()
        self._on_codes_changed(None)

    def clear_holdings(self):
        """清除所有自选条目的持仓数量与成本价，保留条目、顺序与勾选状态。"""
        self.add_code_panel.hide()
        with QSignalBlocker(self.list_codes):
            self._close_active_editors(cancel_search=True)
            for row in range(self.list_codes.rowCount()):
                for col in (COL_HOLDING, COL_COST_PRICE):
                    item = self.list_codes.item(row, col)
                    if item is not None:
                        item.setText("")
                        item.setData(Qt.UserRole, None)
        self._update_watchlist_action_buttons()
        self._on_codes_changed(None)

    def sync_from_watchlist(self, watchlist: dict):
        """按外部自选字典刷新表格内容（如清空所有设置时），不反向触发 watchlist_changed。"""
        self.add_code_panel.hide()
        with QSignalBlocker(self.list_codes):
            self._close_active_editors()
            self.list_codes.setRowCount(0)
            for code, entry in (watchlist or {}).items():
                self._append_code_row(
                    code,
                    entry.get("name", ""),
                    bool(entry.get("checked", True)),
                    entry.get("cost"),
                    entry.get("shares"),
                    entry,
                )
            self.list_codes.setCurrentCell(-1, -1)
        self._update_watchlist_action_buttons()
        self._refresh_holdings_display(watchlist)
        self._refresh_empty_watchlist_hint()

    def _del_code(self):
        row = self.list_codes.currentRow()
        if row >= 0:
            self.list_codes.removeRow(row)
            self._on_codes_changed(None)

    def _top_code(self):
        """把当前选中的自选条目移动到列表顶部。"""
        row = self.list_codes.currentRow()
        if row <= 0:
            return
        self._move_row(row, 0)
        self._on_codes_changed(None)

    def _update_watchlist_action_buttons(self, *_args):
        """按自选列表选中状态更新置顶/删除按钮：
        无选中条目时删除按钮禁用；条目已在顶部时置顶按钮禁用。"""
        if not all(isValid(widget) for widget in (self.list_codes, self.btn_del, self.btn_top)):
            return
        row = self.list_codes.currentRow()
        self.btn_del.setEnabled(row >= 0)
        self.btn_top.setEnabled(row > 0)

    def _move_row(self, src: int, dst: int):
        """将 src 行移动到 dst 位置"""
        row_count = self.list_codes.rowCount()
        if not (0 <= src < row_count and 0 <= dst < row_count):
            return
        if src == dst:
            return
        with QSignalBlocker(self.list_codes):
            items = [self.list_codes.takeItem(src, c) for c in range(self.list_codes.columnCount())]
            self.list_codes.removeRow(src)
            self.list_codes.insertRow(dst)
            for c, item in enumerate(items):
                if item is not None:
                    self.list_codes.setItem(dst, c, item)
        self.list_codes.setCurrentCell(dst, 1)

    def _existing_code_keys(self) -> set[str]:
        keys = set()
        for row in range(self.list_codes.rowCount()):
            item = self.list_codes.item(row, 1)
            if item is None:
                continue
            key = str(item.data(Qt.UserRole) or "").strip().casefold()
            if key:
                keys.add(key)
        return keys

    def _apply_suggestion(self, editor: QLineEdit, index) -> bool:
        if not index.isValid():
            return False
        flags = index.flags()
        if not (flags & Qt.ItemFlag.ItemIsEnabled
                and flags & Qt.ItemFlag.ItemIsSelectable):
            return False
        if bool(index.data(ADDED_ROLE)):
            return False
        entry = index.data(ENTRY_ROLE)
        if not isinstance(entry, dict):
            return False

        editor.setProperty("_selected_entry", entry)
        code = str(entry.get("code", "") or "").strip()
        if not code:
            code = str(entry.get("key", "") or "").strip()
        editor.setText(code)
        editor.selectAll()
        return True

    def _update_suggestions(self, editor: QLineEdit, text: str):
        self._ensure_search_index()
        query = str(text or "").strip()
        candidates = search_suggestions(
            self._search_index,
            query,
            limit=10,
        )
        existing_keys = self._existing_code_keys()
        self.suggestion_model.clear()
        for entry in candidates:
            added = str(entry.get("key", "") or "").casefold() in existing_keys
            model_item = QStandardItem(entry_display_text(entry, added=added))
            model_item.setEditable(False)
            model_item.setData(entry, ENTRY_ROLE)
            model_item.setData(added, ADDED_ROLE)
            if added:
                model_item.setEnabled(False)
                model_item.setSelectable(False)
            self.suggestion_model.appendRow(model_item)
        editor.setProperty("_selected_entry", None)
        self._show_suggestions_for_editor(editor, bool(candidates))

    def _show_suggestions_for_editor(self, editor: QLineEdit, has_items: bool):
        completer = getattr(editor, "_code_completer", None)
        if completer is None:
            return
        popup = completer.popup()
        if not has_items:
            popup.hide()
            return

        base_width = self.list_codes.columnWidth(1) + self.list_codes.columnWidth(2)
        margins = popup.contentsMargins()
        content_width = max(0, popup.sizeHintForColumn(0))
        content_width += margins.left() + margins.right() + 2 * popup.frameWidth()
        if self.suggestion_model.rowCount() > completer.maxVisibleItems():
            content_width += popup.style().pixelMetric(QStyle.PM_ScrollBarExtent) + 4

        screen = editor.screen() or QGuiApplication.primaryScreen()
        available = screen.availableGeometry() if screen is not None else None
        popup_width = max(base_width, content_width)
        if available is not None:
            popup_width = min(popup_width, available.width())

        popup.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        popup.setMinimumWidth(popup_width)
        popup.setMaximumWidth(popup_width)
        rect = editor.rect()
        rect.setWidth(popup_width)
        if available is not None:
            editor_left = editor.mapToGlobal(editor.rect().topLeft()).x()
            room_on_right = available.right() - editor_left + 1
            if popup_width > room_on_right:
                shift = min(popup_width - room_on_right, editor_left - available.left())
                rect.moveLeft(-max(0, shift))
        completer.complete(rect)

        visible_rows = min(self.suggestion_model.rowCount(), completer.maxVisibleItems())
        target_height = visible_rows * RESULT_ROW_HEIGHT + margins.top() + margins.bottom()
        editor_top = editor.mapToGlobal(QPoint(0, 0)).y()
        editor_bottom = editor.mapToGlobal(QPoint(0, editor.height())).y()
        if popup.y() < editor_top:
            target_y = editor_top - target_height - 4
            if available is not None:
                target_y = max(available.top(), target_y)
        else:
            target_y = editor_bottom + 4
            if available is not None and target_y + target_height > available.bottom() + 1:
                above_y = editor_top - target_height - 4
                target_y = max(available.top(), above_y) if above_y >= available.top() else max(
                    available.top(), available.bottom() - target_height + 1
                )
        popup.setGeometry(popup.x(), target_y, popup_width, target_height)
        completion_model = completer.completionModel()
        popup.selectionModel().clearSelection()
        popup.setCurrentIndex(QModelIndex())
        for row in range(completion_model.rowCount()):
            index = completion_model.index(row, completer.completionColumn())
            item_flags = index.flags()
            if (item_flags & Qt.ItemFlag.ItemIsEnabled
                    and item_flags & Qt.ItemFlag.ItemIsSelectable):
                selection_flags = (
                    QItemSelectionModel.SelectionFlag.ClearAndSelect
                    | QItemSelectionModel.SelectionFlag.Rows
                )
                popup.selectionModel().setCurrentIndex(index, selection_flags)
                break

    def _commit_code_editor(self, editor: QLineEdit):
        row = editor.property("_row")
        row = int(row) if row is not None else -1
        if row < 0:
            return
        shares_item = self.list_codes.item(row, COL_HOLDING)
        cost_item = self.list_codes.item(row, COL_COST_PRICE)
        shares = shares_item.data(Qt.UserRole) if shares_item else None
        cost = cost_item.data(Qt.UserRole) if cost_item else None
        entry = editor.property("_selected_entry")
        text = str(editor.text() or "").strip()
        if not isinstance(entry, dict):
            entry = self._entry_for_text(text)

        existing_keys = self._existing_code_keys()
        entry_key = str(entry.get("key", "") or "").casefold() if entry else ""
        if entry and entry_key and entry_key not in existing_keys:
            self._set_code_row(
                row, entry["key"], entry["code"], entry["name"], True, cost, shares
            )
            self._on_codes_changed(None)
        else:
            self._remove_placeholder(row)

    def _cancel_code_editor(self, editor: QLineEdit):
        row = editor.property("_row")
        if row is not None:
            self._remove_placeholder(int(row))

    def _remove_placeholder(self, row: int):
        # 搜索框提交前没有改写原行，取消时仅移除快速新增的空白行。
        item = self.list_codes.item(row, COL_SECURITY)
        if item is not None and not item.data(Qt.UserRole):
            self.list_codes.removeRow(row)
