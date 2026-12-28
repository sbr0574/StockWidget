"""自选规范化、代码搜索和编辑交互。"""

from pathlib import Path
from unittest.mock import patch, Mock
import subprocess
import sys
import textwrap

from PySide6.QtCore import QCoreApplication, QEvent, QMimeData, QPointF, QSignalBlocker, Qt, QPoint
from PySide6.QtGui import QDrag, QDropEvent, QHelpEvent, QImage, QInputMethodEvent, QPalette
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QAbstractItemView, QLineEdit, QPushButton, QWidget
from shiboken6 import delete, isValid

from stockwidget.core.watchlist import build_search_index
from stockwidget.ui.floating.presenter import QuotePresenter

_REAL_PRESENTER_REFRESH = QuotePresenter.refresh
from stockwidget.ui.controls.style import POPUP_RADIUS
from stockwidget.ui.watchlist.add_panel import (
    AddCodePanel,
    ENTRY_ROLE,
    ADDED_ROLE,
    PAGE_SIZE,
    RESULT_LIST_RADIUS,
    RESULT_ROW_HEIGHT,
)
from stockwidget.ui.watchlist.editor import (
    COL_CHECK,
    COL_COST_PRICE,
    COL_DAILY_PNL,
    COL_HOLDING,
    COL_SECURITY,
    COL_TOTAL_PNL,
    COL_WEIGHT,
    WatchlistEditor,
    WatchlistTable,
    CodeSearchEditor,
    SEARCH_PLACEHOLDER,
    _TwoLineMetricDelegate,
)

from tests.support import CODES, QtTestCase, SettingsTestCase


class WatchlistEditorTests(QtTestCase):

    def setUp(self):
        self.parent = QWidget()
        self.table = WatchlistTable(0, 3, self.parent)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setDragDropMode(QAbstractItemView.InternalMove)
        self.codes = {
            "sz000001": {"code": "000001", "market": "sz", "name": "平安银行", "type": "深"},
            "sh600519": {"code": "600519", "market": "sh", "name": "贵州茅台", "type": "沪"},
        }
        self.editor = WatchlistEditor(
            self.table, *(QPushButton(self.parent) for _ in range(3)),
            {}, self.codes, self.parent,
        )

    def tearDown(self):
        if isValid(self.parent):
            self.parent.close()
            self.parent.deleteLater()
        QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)

    def test_deleting_parent_does_not_call_deleted_table(self):
        self.parent.show()
        self.app.processEvents()
        with patch("sys.excepthook") as errors:
            delete(self.parent)
        errors.assert_not_called()
        self.assertFalse(isValid(self.editor))

    def test_deleting_parent_with_active_editor_has_no_late_commits(self):
        self.parent.show()
        self.editor._start_quick_add()
        self.app.processEvents()
        with patch("sys.excepthook") as errors:
            delete(self.parent)
        errors.assert_not_called()

    def test_interpreter_shutdown_with_open_settings_has_no_qt_errors(self):
        script = textwrap.dedent('''
            from unittest.mock import patch
            from PySide6.QtWidgets import QApplication
            from stockwidget.ui.floating.presenter import QuotePresenter
            from stockwidget.ui.floating.widget import FloatLabel
            from stockwidget.ui.settings.dialog import SettingsDialog
            app = QApplication([])
            with patch.object(QuotePresenter, "refresh"), patch.object(SettingsDialog, "_start_github_check"):
                window = FloatLabel({}, {})
                dialog = SettingsDialog(window)
                dialog.show()
                dialog.watchlist_editor._start_quick_add()
                app.processEvents()
        ''')
        result = subprocess.run(
            [sys.executable, "-c", script], cwd=Path(__file__).parents[2],
            capture_output=True, text=True, timeout=15,
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_emits_watchlist_without_application_or_float_window(self):
        received = []
        self.editor.watchlist_changed.connect(received.append)
        for code in self.codes:
            self.editor._add_entry_from_panel({"key": code})

        self.assertEqual(len(received), 2)
        self.assertEqual(list(received[-1]), ["sh600519", "sz000001"])
        self.assertEqual(received[-1]["sh600519"]["name"], "贵州茅台")

    def test_nested_row_updates_preserve_outer_signal_blocker(self):
        changed = []
        self.table.itemChanged.connect(changed.append)
        with QSignalBlocker(self.table):
            self.editor._append_code_row("sz000001", checked=True, cost=10)
            self.assertTrue(self.table.signalsBlocked())
            self.table.item(0, 2).setText("20")
        self.assertEqual(changed, [])
        self.assertFalse(self.table.signalsBlocked())

    def test_code_refresh_rebuilds_search_index(self):
        self.assertIsNone(self.editor._entry_for_text("新标的"))
        codes = {"new": {"code": "new", "market": "us", "name": "新标的", "type": "美"}}
        self.editor.refresh_code_search(codes)
        self.assertEqual(self.editor._entry_for_text("新标的")["key"], "new")

    def test_move_return_after_nested_events_preserves_rows_and_later_edits(self):
        self.editor._append_code_row("sz000001", checked=True, cost=10)
        self.editor._append_code_row("sh600519", checked=False, cost=20)
        self.parent.show()
        self.app.processEvents()
        received = []
        self.editor.watchlist_changed.connect(received.append)
        original = self.editor._collect_watchlist_from_list()
        table = self.table

        class InternalDrop(QDropEvent):
            def source(self):
                return table

        # 下移、上移、原地放下、放到最后一行下面，再重复拖动。
        for source, target in ((0, 1), (1, 0), (0, 0), (0, -1), (1, 0)):
            with self.subTest(source=source, target=target):
                table.setCurrentCell(source, 1)
                dragged = table.item(source, 1)
                expected = list(self.editor._collect_watchlist_from_list())
                destination = target if target >= 0 else table.rowCount() - 1
                expected.insert(destination, expected.pop(source))
                if target < 0:
                    pos = QPointF(10, table.rowViewportPosition(1) + table.rowHeight(1) + 10)
                else:
                    pos = QPointF(table.visualItemRect(table.item(target, 1)).center())
                mime_data = QMimeData()
                event = InternalDrop(pos, Qt.MoveAction, mime_data, Qt.LeftButton, Qt.NoModifier)
                before = len(received)

                def native_drag(*_args):
                    self.assertTrue(self.editor.eventFilter(table.viewport(), event))
                    self.assertTrue(event.isAccepted())
                    self.assertEqual(event.dropAction(), Qt.MoveAction)
                    # 模拟 macOS：exec 尚未返回时仍处理 Qt 事件和零延时回调。
                    self.app.processEvents()
                    self.assertIn(dragged, table.selectedItems())
                    return Qt.MoveAction

                with patch.object(QDrag, "exec", side_effect=native_drag):
                    table.startDrag(Qt.MoveAction)
                self.app.processEvents()
                self.assertEqual(table.rowCount(), 2)
                self.assertIs(table.currentItem(), dragged)
                self.assertEqual(table.currentRow(), destination)
                self.assertEqual(len(received), before + 1)
                self.assertEqual(list(received[-1]), expected)
                self.assertEqual(received[-1], original)
                self.assertEqual(table.state(), QAbstractItemView.NoState)

        table.item(0, COL_COST_PRICE).setText("30")
        self.assertEqual(list(received[-1]), expected)
        self.assertEqual(received[-1][expected[0]]["cost"], 30)
        self.assertEqual(set(received[-1]), set(original))

    def test_cancelled_drag_and_external_drop_leave_watchlist_unchanged(self):
        self.editor._append_code_row("sz000001", checked=True, cost=10)
        self.table.setCurrentCell(0, 1)
        received = []
        self.editor.watchlist_changed.connect(received.append)
        original = self.editor._collect_watchlist_from_list()
        with patch.object(QDrag, "exec", return_value=Qt.IgnoreAction):
            self.table.startDrag(Qt.MoveAction)
        mime_data = QMimeData()
        event = QDropEvent(QPointF(10, 10), Qt.MoveAction, mime_data, Qt.LeftButton, Qt.NoModifier)
        self.editor.eventFilter(self.table.viewport(), event)
        self.app.processEvents()
        self.assertFalse(event.isAccepted())
        self.assertEqual(received, [])
        self.assertEqual(self.editor._collect_watchlist_from_list(), original)


class AddCodePanelInputTests(QtTestCase):

    def setUp(self):
        self.parent = QWidget()
        self.anchor = QPushButton("添加", self.parent)
        self.panel = AddCodePanel("搜索", self.parent)
        self.panel.set_context(build_search_index({
            "sh600000": {"code": "600000", "market": "sh", "type": "沪", "name": "浦发银行"},
            "sh600036": {"code": "600036", "market": "sh", "type": "沪", "name": "招商银行"},
            "sh600519": {"code": "600519", "market": "sh", "type": "沪", "name": "贵州茅台"},
        }), {"sh600036"})
        self.added = []
        self.panel.entry_requested.connect(self.added.append)
        self.parent.show()
        self.panel.show_for(self.anchor)
        self.app.processEvents()

    def tearDown(self):
        delete(self.parent)
        self.app.processEvents()

    def test_opening_panel_activates_search_input(self):
        self.assertEqual(self.app.focusWidget(), self.panel.search_input)
        self.assertTrue(self.panel.isActiveWindow())
        self.assertEqual(self.panel.windowType(), Qt.WindowType.Tool)
        self.assertTrue(self.panel.search_input.testAttribute(Qt.WidgetAttribute.WA_InputMethodEnabled))

    def test_rounded_surfaces_have_transparent_corners_and_continuous_borders(self):
        for dark in (False, True):
            self.panel.set_theme(dark)
            self.app.processEvents()
            for dpr in (1.0, 1.5, 2.0):
                with self.subTest(dark=dark, dpr=dpr):
                    image = QImage(
                        round(self.panel.width() * dpr),
                        round(self.panel.height() * dpr),
                        QImage.Format.Format_ARGB32_Premultiplied,
                    )
                    image.setDevicePixelRatio(dpr)
                    image.fill(Qt.GlobalColor.transparent)
                    self.panel.render(image)
                    for x in (0, image.width() - 1):
                        for y in (0, image.height() - 1):
                            self.assertEqual(image.pixelColor(x, y).alpha(), 0)

                    # 圆角切线与直边应连续，不出现半透明描边叠加产生的深色接缝。
                    for surface, radius, opaque_border in (
                        (self.panel, POPUP_RADIUS, False),
                        (self.panel.result_list, RESULT_LIST_RADIUS, True),
                    ):
                        origin = surface.mapTo(self.panel, QPoint())

                        def pixel(x, y):
                            return image.pixelColor(
                                round((origin.x() + x) * dpr),
                                round((origin.y() + y) * dpr),
                            )

                        straight = pixel(radius + 8, 0)
                        if opaque_border:
                            self.assertEqual(straight.alpha(), 255)
                        else:
                            self.assertGreater(straight.alpha(), 0)
                            self.assertGreater(pixel(radius + 8, 3).alpha(), 230)
                        for x in range(radius, radius + 4):
                            self.assertEqual(pixel(x, 0), straight)

                    # 第一行已选中，其高亮不能覆盖列表圆角或顶部留白。
                    self.assertEqual(
                        pixel(4, 4), pixel(self.panel.result_list.width() // 2, 4)
                    )

    def test_arrow_keys_skip_added_rows_without_leaving_search(self):
        search = self.panel.search_input
        self.assertEqual(self.panel.result_list.currentIndex().row(), 0)
        QTest.keyClick(search, Qt.Key.Key_Down)
        self.assertEqual(self.panel.result_list.currentIndex().row(), 2)
        self.assertEqual(self.app.focusWidget(), search)
        QTest.keyClick(search, Qt.Key.Key_Up)
        self.assertEqual(self.panel.result_list.currentIndex().row(), 0)
        QTest.keyClick(search, Qt.Key.Key_Down)
        QTest.keyClick(search, Qt.Key.Key_Return)
        self.assertEqual([entry["key"] for entry in self.added], ["sh600519"])
        QTest.keyClicks(search, "600000")
        self.assertEqual(self.panel.current_result.total, 1)

    def test_chinese_composition_does_not_navigate_add_or_close(self):
        search = self.panel.search_input
        self.app.sendEvent(search, QInputMethodEvent("pu fa", []))
        self.assertTrue(search.composing)
        for key in (Qt.Key.Key_Down, Qt.Key.Key_Up, Qt.Key.Key_Return, Qt.Key.Key_Escape):
            QTest.keyClick(search, key)
        self.assertEqual(self.panel.result_list.currentIndex().row(), 0)
        self.assertTrue(self.panel.isVisible())
        self.assertEqual(self.added, [])

        commit = QInputMethodEvent()
        commit.setCommitString("浦发")
        self.app.sendEvent(search, commit)
        self.assertFalse(search.composing)
        self.assertEqual(search.text(), "浦发")
        self.assertEqual(self.panel.current_result.total, 1)
        self.assertEqual(self.panel.result_list.currentIndex().data(ENTRY_ROLE)["key"], "sh600000")
        QTest.keyClick(search, Qt.Key.Key_Return)
        self.assertEqual([entry["key"] for entry in self.added], ["sh600000"])

    def test_empty_and_all_added_results_do_not_activate(self):
        search = self.panel.search_input
        for query in ("missing", "招商"):
            search.setText(query)
            QTest.keyClick(search, Qt.Key.Key_Down)
            QTest.keyClick(search, Qt.Key.Key_Up)
            QTest.keyClick(search, Qt.Key.Key_Return)
        self.assertEqual(self.added, [])

    def test_outside_click_closes_panel_but_filter_click_does_not(self):
        checkbox = self.panel.category_filters.option_checkboxes["stock"]
        QTest.mouseClick(checkbox, Qt.MouseButton.LeftButton)
        self.assertTrue(self.panel.isVisible())
        QTest.mouseClick(self.anchor, Qt.MouseButton.LeftButton)
        self.assertFalse(self.panel.isVisible())

    def test_filter_checkbox_renders_white_checkmark_and_hover_without_click(self):
        from PySide6.QtGui import QHoverEvent
        checkbox = self.panel.category_filters.option_checkboxes["stock"]
        checkbox.setChecked(True)
        for dark in (False, True):
            with self.subTest(dark=dark):
                self.panel.set_theme(dark)
                self.app.processEvents()
                # 悬停前
                idle = checkbox.grab().toImage()
                # 未点击直接触发 HoverEnter 应立即绘制悬停背景
                self.app.sendEvent(
                    checkbox,
                    QHoverEvent(
                        QEvent.Type.HoverEnter,
                        QPointF(checkbox.rect().center()),
                        QPointF(checkbox.rect().center()),
                        QPointF(-1, -1),
                    ),
                )
                self.app.processEvents()
                hovered = checkbox.grab().toImage()
                self.assertNotEqual(idle, hovered)
                # 指示器内部应包含纯白色勾号像素
                ind = checkbox._indicator_rect()
                dpr = hovered.devicePixelRatio()
                has_white = any(
                    hovered.pixelColor(round(x * dpr), round(y * dpr)).name() == "#ffffff"
                    for x in range(ind.left(), ind.right() + 1)
                    for y in range(ind.top(), ind.bottom() + 1)
                )
                self.assertTrue(has_white)
                self.app.sendEvent(
                    checkbox,
                    QHoverEvent(
                        QEvent.Type.HoverLeave,
                        QPointF(-1, -1),
                        QPointF(-1, -1),
                        QPointF(checkbox.rect().center()),
                    ),
                )
                self.app.processEvents()
                self.assertEqual(checkbox.grab().toImage(), idle)

    def test_escape_and_parent_hide_close_panel(self):
        QTest.keyClick(self.panel.search_input, Qt.Key.Key_Escape)
        self.assertFalse(self.panel.isVisible())
        self.panel.show_for(self.anchor)
        self.app.processEvents()
        self.parent.hide()
        self.assertFalse(self.panel.isVisible())

    def test_switching_away_from_application_closes_panel(self):
        self.app.sendEvent(self.app, QEvent(QEvent.Type.ApplicationDeactivate))
        self.assertFalse(self.panel.isVisible())


class WatchlistDialogTests(SettingsTestCase):
    def test_watchlist_only_gives_full_text_for_clipped_security_names(self):
        codes = {"sh600519": {**CODES["sh600519"], "name": "贵州茅台"},
                 "sh600520": {"market": "sh", "type": "沪", "code": "600520", "name": "长证券名称" * 30}}
        dialog, _ = self._make_dialog({key: {"checked": True} for key in codes}, codes=codes)
        dialog.resize(840, 500)
        dialog.show()
        self.qt_app.processEvents()
        editor = dialog.watchlist_editor
        table = editor.list_codes
        self.assertEqual(editor.btn_top.toolTip(), "")
        with patch("stockwidget.ui.watchlist.editor.QToolTip.showText") as tooltip:
            for row in (0, 1):
                item = table.item(row, COL_SECURITY)
                pos = table.visualItemRect(item).center()
                self.qt_app.sendEvent(table.viewport(), QHelpEvent(
                    QEvent.ToolTip, pos, table.viewport().mapToGlobal(pos)))
                self.assertEqual(tooltip.call_count, row)
            self.assertEqual(tooltip.call_args.args[1], table.item(1, COL_SECURITY).text())

    def test_conversion_uses_only_required_rates_without_adding_them_to_the_float(self):
        from stockwidget.core.exchange_rates import FX_CODES
        codes = {**FX_CODES, "usa": {"market": "us", "code": "a", "name": "美股", "type": "美"},
                 "sh900901": {"market": "sh", "code": "900901", "name": "沪B", "type": "沪"},
                 "hk00700": {"market": "hk", "code": "00700", "name": "港股", "type": "港"}}
        dialog, win = self._make_dialog({"usa": {"shares": 2}, "sh900901": {"shares": 20},
                                         "hk00700": {"checked": False, "shares": 10}}, codes=codes)
        win.show()
        dialog.resize(840, 500)
        dialog.show()
        self.qt_app.processEvents()
        self.assertEqual(set(win.watchlist_unchecked_tracked_codes), {"fxusdcny", "fxhkdcny", "hk00700"})
        self.assertEqual(set(win.checked_codes), {"usa", "sh900901"})
        editor = dialog.watchlist_editor
        editor.set_quotes({"usa": {"current_price": 100}, "fxusdcny": {"current_price": 7}})
        self.assertIn("缺少汇率 HKD", editor.summary_label.text())
        self.assertIn("已报价 1/2", editor.summary_label.text())
        self.assertNotIn("100.00%", editor.summary_label.text())
        editor.set_quotes({key: {"current_price": value, "prev_close": value - .1} for key, value in
                           (("fxusdcny", 7), ("fxhkdcny", .9), ("hk00700", 350), ("usa", 100), ("sh900901", .5))})
        self.qt_app.processEvents()
        self.assertIn("4,620.00", editor.summary_label.text())
        self.assertIn("USD/CNY", editor.summary_label.toolTip())
        self.assertEqual(dialog.ui.watchlist_scroll.horizontalScrollBar().maximum(), 0)
        self.assertLessEqual(editor.summary_label.minimumSizeHint().width(), editor.summary_label.width())
        dialog.close()
        self.assertFalse(win.watchlist_page_visible)

    def test_fx_category_can_search_add_and_check_a_pair_without_position_fields(self):
        from stockwidget.core.exchange_rates import FX_CODES
        dialog, win = self._make_dialog(codes={**CODES, **FX_CODES})
        editor = dialog.watchlist_editor
        editor._show_add_code_panel()
        panel = editor.add_code_panel
        for key, box in panel.category_filters.option_checkboxes.items():
            box.setChecked(key == "fx")
        for term in ("USD/CNY", "美元人民币", "usdcny"):
            panel.search_input.setText(term)
            panel.refresh_results(reset_page=True)
            self.assertEqual(panel.result_model.item(0).data(ENTRY_ROLE)["key"], "fxusdcny")
        panel._activate_index(panel.result_model.index(0, 0))
        self.assertIn("fxusdcny", win.checked_codes)
        self.assertEqual(win.watchlist["fxusdcny"]["name"], "美元兑人民币")
        for col in (COL_HOLDING, COL_COST_PRICE):
            self.assertFalse(editor.list_codes.item(0, col).flags() & Qt.ItemIsEditable)

    def test_watched_pair_shows_quote_and_time_with_floating_view_hidden(self):
        from stockwidget.core.exchange_rates import FX_CODES
        dialog, win = self._make_dialog({"fxusdcny": {"checked": True}, "fxeurusd": {"checked": False}},
                                        codes=FX_CODES)
        win.hide_widget()
        dialog.show()
        self.qt_app.processEvents()
        self.assertEqual(set(win.watchlist_tracked_codes), {"fxusdcny"})
        self.assertTrue(win.timer.isActive())
        quote = {"current_price": 7.123456, "date": "2026-11-12", "time": "14:00:00"}
        win.quotes.accept_result((True, {"fxusdcny": quote}, None))
        price = dialog.ui.list_codes.item(0, COL_COST_PRICE)
        self.assertEqual(price.data(_TwoLineMetricDelegate.DISPLAY_ROLE)[:2], ("—", "7.123456"))
        self.assertIn("14:00:00", price.toolTip())
        self.assertIn("暂无持仓", dialog.ui.watchlist_summary_label.text())
        win.quotes.accept_result((True, {}, None))
        self.assertEqual(price.data(_TwoLineMetricDelegate.DISPLAY_ROLE)[:2], ("—", "—"))
        self.assertIn("未更新", price.toolTip())
        dialog.close()
        self.assertFalse(win.timer.isActive())

    def test_close_and_unrelated_edit_preserve_unknown_symbols_precision_and_pages(self):
        from stockwidget.data.quotes import _sina_code
        saved = {
            "usaapl": {"market": "us", "code": "aapl", "name": "苹果", "type": "美",
                       "cost": 123.45678, "shares": 1.23456789, "timezone": "America/New_York"},
            "usabc": {"market": "us", "code": "abc", "name": "旧名", "type": "美"},
        }
        dialog, window = self._make_dialog(saved, codes={})
        before = window.current_config()["watchlist"]
        changed = Mock()
        dialog.watchlist_editor.watchlist_changed.connect(changed)
        dialog.show()
        window.quotes.float_page = 2
        dialog.close()
        changed.assert_not_called()
        self.assertEqual(window.quotes.float_page, 2)
        self.assertEqual(window.watchlist, before)
        window.set_codes_list({"usabcd": {"market": "us", "code": "abcd", "name": "近似", "type": "美"}})
        dialog.refresh_code_search()
        dialog.ui.list_codes.item(1, COL_CHECK).setCheckState(Qt.Unchecked)
        self.assertEqual(window.watchlist["usaapl"], before["usaapl"])
        self.assertEqual(_sina_code(window.watchlist["usaapl"]), "gb_aapl")
        self.assertEqual(window.watchlist["usabc"], {**before["usabc"], "checked": False})

    def test_delayed_exact_match_hydrates_blanks_without_resetting_edited_values(self):
        dialog, window = self._make_dialog({"sh600519": {"cost": 123.456789}}, codes={})
        window.set_codes_list(CODES)
        dialog.refresh_code_search()
        self.assertEqual(window.watchlist["sh600519"]["market"], "sh")
        self.assertIn("贵州茅台", dialog.ui.list_codes.item(0, COL_SECURITY).text())
        dialog.ui.list_codes.item(0, COL_HOLDING).setText("0.00000123")
        self.assertEqual(window.watchlist["sh600519"]["cost"], 123.456789)
        self.assertEqual(window.watchlist["sh600519"]["shares"], 0.00000123)

    def test_clear_watchlist_closes_editor_without_restoring_entries(self):
        dialog, window = self._make_dialog({"sh600519": {"checked": False, "cost": 100}})
        editor = self._start_code_editor(dialog)
        editor.setText("sh501001")
        changes = Mock()
        window.set_on_change(changes)
        before = window.current_config()
        self.confirm_clear(dialog.ui.btn_clear_watchlist)
        self.qt_app.processEvents()
        self.assertEqual(window.watchlist, {})
        self.assertEqual(dialog.ui.list_codes.rowCount(), 0)
        self.assertFalse(dialog.ui.btn_del.isEnabled())
        self.assertFalse(dialog.ui.btn_top.isEnabled())
        self.assertFalse(dialog.watchlist_editor.add_code_panel.isVisible())
        self.assertEqual(window.current_config(), {**before, "watchlist": {}})
        changes.assert_called_once()

    def test_clear_holdings_clears_shares_and_cost_while_preserving_watchlist_and_checks(self):
        watchlist = {
            "sh600519": {"checked": True, "cost": 1500.0, "shares": 100},
            "sz000001": {"checked": False, "cost": 12.5, "shares": 500},
        }
        dialog, window = self._make_dialog(watchlist, codes=CODES)
        dialog.show()
        self.qt_app.processEvents()
        dialog.watchlist_editor.set_quotes({
            "sh600519": {"current_price": 1600.0, "prev_close": 1550.0},
            "sz000001": {"current_price": 13.0, "prev_close": 12.8},
        })
        self.qt_app.processEvents()
        self.assertIn("总市值", dialog.ui.watchlist_summary_label.text())

        # 打开未完成快速添加行后点击“清空持仓信息”，仅清零持仓与成本并移除临时空行。
        dialog.watchlist_editor._start_quick_add()
        self.qt_app.processEvents()
        self.confirm_clear(dialog.ui.btn_clear_holdings)
        self.qt_app.processEvents()

        self.assertEqual(list(window.watchlist), ["sh600519", "sz000001"])
        self.assertTrue(window.watchlist["sh600519"]["checked"])
        self.assertFalse(window.watchlist["sz000001"]["checked"])
        for key in ("sh600519", "sz000001"):
            self.assertIsNone(window.watchlist[key]["shares"])
            self.assertIsNone(window.watchlist[key]["cost"])
        self.assertEqual(dialog.ui.list_codes.rowCount(), 2)
        for row in range(2):
            self.assertEqual(dialog.ui.list_codes.item(row, COL_HOLDING).text(), "")
            self.assertEqual(dialog.ui.list_codes.item(row, COL_COST_PRICE).text(), "")
        self.assertIn("暂无持仓", dialog.ui.watchlist_summary_label.text())

    def test_drop_preserves_dragged_row_selection(self):
        for target in (0, 1):
            with self.subTest(target=target):
                with patch.object(QuotePresenter, "refresh"):
                    dialog, _window = self._make_dialog({
                        "sh600519": {"checked": True},
                        "sh000001": {"checked": True},
                    })
                dialog.show()
                self.qt_app.processEvents()
                table = dialog.watchlist_editor.list_codes
                table.setCurrentCell(0, 1)
                dragged = table.item(0, 1)
                event = Mock()
                event.source.return_value = table
                event.position.return_value.toPoint.return_value = table.visualItemRect(table.item(target, 1)).center()
                dialog.watchlist_editor._handle_drop(event)
                event.setDropAction.assert_called_once_with(Qt.MoveAction)
                self.qt_app.processEvents()
                self.assertIs(table.currentItem(), dragged)
                self.assertIn(dragged, table.selectedItems())
                self.assertEqual(table.currentRow(), target)
                self.assertEqual(table.rowCount(), 2)
                self.assertTrue(table.hasFocus())
                self.assertTrue(dialog.watchlist_editor.btn_del.isEnabled())
                self.assertEqual(dialog.watchlist_editor.btn_top.isEnabled(), target > 0)

    def test_delete_button_disabled_without_watchlist_selection(self):
        watchlist = {
            "sh600519": {
                "checked": True,
                "name": "贵州茅台",
                "type": "沪",
                "market": "sh",
                "code": "600519",
            },
            "sh000001": {
                "checked": True,
                "name": "上证指数",
                "type": "指",
                "market": "sh",
                "code": "000001",
            },
        }
        dialog, _window = self._make_dialog(watchlist)

        self.assertFalse(dialog.watchlist_editor.btn_del.isEnabled())
        self.assertFalse(dialog.watchlist_editor.btn_top.isEnabled())

        dialog.watchlist_editor.list_codes.setCurrentCell(1, 1)
        self.qt_app.processEvents()
        self.assertTrue(dialog.watchlist_editor.btn_del.isEnabled())
        self.assertTrue(dialog.watchlist_editor.btn_top.isEnabled())

        # 点击空白处后取消选中，删除与置顶按钮均禁用
        dialog.watchlist_editor.list_codes.setCurrentCell(-1, -1)
        self.qt_app.processEvents()
        self.assertFalse(dialog.watchlist_editor.btn_del.isEnabled())
        self.assertFalse(dialog.watchlist_editor.btn_top.isEnabled())

    def test_quick_editor_searches_all_security_types(self):
        dialog, _window = self._make_dialog()
        editor = self._start_code_editor(dialog)

        self.assertEqual(editor.placeholderText(), SEARCH_PLACEHOLDER)
        self.assertEqual(editor.toolTip(), "")
        expected = {
            "茅台": "sh600519",
            "财通": "sh501001",
            "上证": "sh000001",
            "铝合金": "ad0",
        }
        for query, key in expected.items():
            dialog.watchlist_editor._update_suggestions(editor, query)
            self.assertEqual(
                dialog.watchlist_editor.suggestion_model.item(0).data(ENTRY_ROLE)["key"], key
            )

    def test_empty_hint_is_visible_and_does_not_block_double_click(self):
        dialog, _window = self._make_dialog()
        dialog.show()
        self.qt_app.processEvents()

        hint = dialog.watchlist_editor.empty_watchlist_hint
        self.assertEqual(hint.text(), "双击空白处添加条目")
        self.assertFalse(hint.isHidden())
        QTest.mouseDClick(
            dialog.watchlist_editor.list_codes.viewport(),
            Qt.MouseButton.LeftButton,
            pos=QPoint(20, 80),
        )
        self.qt_app.processEvents()

        self.assertEqual(dialog.watchlist_editor.list_codes.rowCount(), 1)
        self.assertTrue(hint.isHidden())
        self.assertIsNotNone(dialog.watchlist_editor.list_codes.findChild(CodeSearchEditor))

    def test_add_button_opens_panel_without_creating_a_row(self):
        dialog, _window = self._make_dialog()
        dialog.move(20, 20)
        dialog.show()
        self.qt_app.processEvents()

        dialog.watchlist_editor.btn_add.click()
        self.qt_app.processEvents()

        panel = dialog.watchlist_editor.add_code_panel
        self.assertEqual(dialog.watchlist_editor.list_codes.rowCount(), 0)
        self.assertTrue(panel.isVisible())
        self.assertEqual(panel.search_input.placeholderText(), SEARCH_PLACEHOLDER)
        self.assertEqual(panel.search_input.toolTip(), "")
        self.assertEqual(
            [box.text() for box in panel.category_filters.option_checkboxes.values()],
            ["股票", "基金", "指数", "期货", "汇率"],
        )
        self.assertEqual(
            [box.text() for box in panel.region_filters.option_checkboxes.values()],
            ["沪", "深", "京", "港", "美", "其他"],
        )
        button_bottom = dialog.watchlist_editor.btn_add.mapToGlobal(
            QPoint(0, dialog.watchlist_editor.btn_add.height())
        ).y()
        available = dialog.watchlist_editor.btn_add.screen().availableGeometry()
        if button_bottom + 2 + panel.height() <= available.bottom() + 1:
            self.assertGreaterEqual(panel.y(), button_bottom)
        else:
            self.assertGreaterEqual(panel.y(), available.top())
            if panel.height() <= available.height():
                self.assertLessEqual(panel.geometry().bottom(), available.bottom())

    def test_add_panel_remains_readable_when_switching_color_modes(self):
        dialog, window = self._make_dialog()
        dialog.show()
        dialog.watchlist_editor.btn_add.click()
        panel = dialog.watchlist_editor.add_code_panel
        for mode in ("light", "dark", "light"):
            with self.subTest(mode=mode):
                window.set_view_options(color_mode=mode)
                self.qt_app.processEvents()
                for control, foreground, background in (
                    (panel.page_label, QPalette.WindowText, QPalette.Window),
                    (panel.search_input, QPalette.Text, QPalette.Base),
                    (panel.result_list, QPalette.Text, QPalette.Base),
                ):
                    palette = control.palette()
                    text = palette.color(foreground).lightness()
                    fill_color = palette.color(background)
                    if fill_color.alpha() == 0:
                        fill_color = panel.palette().color(QPalette.Window)
                    fill = fill_color.lightness()
                    self.assertEqual(text > fill, mode == "dark", control.objectName())
                    self.assertGreater(abs(text - fill), 128, control.objectName())

    def test_top_button_moves_selected_row_to_top_and_persists_order(self):
        watchlist = {
            "sh600519": {
                "checked": True,
                "cost": 123,
                "name": "贵州茅台",
                "type": "沪",
                "market": "sh",
                "code": "600519",
            },
            "sh501001": {
                "checked": False,
                "cost": 12.5,
                "name": "财通精选混合LOF",
                "type": "基",
                "market": "sh",
                "code": "501001",
            },
            "sh000001": {
                "checked": True,
                "name": "上证指数",
                "type": "指",
                "market": "sh",
                "code": "000001",
            },
        }
        dialog, window = self._make_dialog(watchlist)

        # 没有选中条目时按钮禁用
        self.assertFalse(dialog.watchlist_editor.btn_top.isEnabled())

        dialog.watchlist_editor.list_codes.setCurrentCell(2, 1)
        self.assertTrue(dialog.watchlist_editor.btn_top.isEnabled())

        dialog.watchlist_editor.btn_top.click()

        self.assertEqual(
            dialog.watchlist_editor.list_codes.item(0, 1).data(Qt.ItemDataRole.UserRole),
            "sh000001",
        )
        self.assertEqual(
            dialog.watchlist_editor.list_codes.item(1, 1).data(Qt.ItemDataRole.UserRole),
            "sh600519",
        )
        self.assertEqual(
            list(window.watchlist), ["sh000001", "sh600519", "sh501001"]
        )
        # 置顶后当前行回到顶部，按钮随之禁用
        self.assertEqual(dialog.watchlist_editor.list_codes.currentRow(), 0)
        self.assertFalse(dialog.watchlist_editor.btn_top.isEnabled())

        # 已在顶部的行再点置顶不产生变化
        dialog.watchlist_editor._top_code()
        self.assertEqual(
            list(window.watchlist), ["sh000001", "sh600519", "sh501001"]
        )

    def test_opening_panel_cancels_unfinished_quick_add_row(self):
        dialog, _window = self._make_dialog()
        self._start_code_editor(dialog)
        self.assertEqual(dialog.watchlist_editor.list_codes.rowCount(), 1)

        dialog.watchlist_editor._show_add_code_panel()
        self.qt_app.processEvents()

        self.assertEqual(dialog.watchlist_editor.list_codes.rowCount(), 0)
        self.assertTrue(dialog.watchlist_editor.add_code_panel.isVisible())
        self.assertFalse(dialog.watchlist_editor.empty_watchlist_hint.isHidden())

    def test_filter_select_all_checkbox_uses_three_states(self):
        dialog, _window = self._make_dialog()
        filters = dialog.watchlist_editor.add_code_panel.category_filters
        fund = filters.option_checkboxes["fund"]

        fund.setChecked(False)
        self.assertEqual(
            filters.all_checkbox.checkState(), Qt.CheckState.PartiallyChecked
        )
        filters.all_checkbox.click()
        self.assertEqual(filters.all_checkbox.checkState(), Qt.CheckState.Checked)
        self.assertTrue(all(box.isChecked() for box in filters.option_checkboxes.values()))
        filters.all_checkbox.click()
        self.assertEqual(filters.all_checkbox.checkState(), Qt.CheckState.Unchecked)
        self.assertFalse(any(box.isChecked() for box in filters.option_checkboxes.values()))

    def test_panel_paginates_ten_results_and_resets_after_filter_change(self):
        codes = {
            f"sh{code:06d}": {
                "code": f"{code:06d}",
                "market": "sh",
                "name": f"测试股票{code}",
                "type": "沪",
            }
            for code in range(21)
        }
        dialog, _window = self._make_dialog(codes=codes)
        panel = dialog.watchlist_editor.add_code_panel
        dialog.watchlist_editor._show_add_code_panel()

        self.assertEqual(panel.current_result.total, 21)
        self.assertEqual(panel.current_result.page_count, 3)
        self.assertEqual(panel.result_model.rowCount(), PAGE_SIZE)
        self.qt_app.processEvents()
        self.assertEqual(
            panel.result_list.viewport().height(), PAGE_SIZE * RESULT_ROW_HEIGHT
        )
        self.assertEqual(
            [panel.result_list.sizeHintForRow(row) for row in range(PAGE_SIZE)],
            [RESULT_ROW_HEIGHT] * PAGE_SIZE,
        )
        self.assertEqual(
            panel.result_list.visualRect(
                panel.result_model.index(PAGE_SIZE - 1, 0)
            ).bottom(),
            panel.result_list.viewport().rect().bottom(),
        )
        panel.next_button.click()
        self.assertEqual(panel.current_result.page, 2)
        self.assertEqual(panel.result_model.rowCount(), PAGE_SIZE)

        panel.category_filters.option_checkboxes["stock"].setChecked(False)
        self.assertEqual(panel.current_result.page, 0)
        self.assertEqual(panel.current_result.total, 0)
        self.assertEqual(panel.result_model.rowCount(), 0)

    def test_panel_adds_complete_entry_and_marks_it_added(self):
        dialog, window = self._make_dialog()
        save_callback = Mock()
        window.set_on_change(save_callback)
        dialog.watchlist_editor._show_add_code_panel()
        panel = dialog.watchlist_editor.add_code_panel

        panel._activate_index(panel.result_model.index(0, 0))

        self.assertEqual(dialog.watchlist_editor.list_codes.rowCount(), 1)
        self.assertIn("sh600519", window.watchlist)
        self.assertEqual(window.watchlist["sh600519"]["market"], "sh")
        self.assertEqual(window.watchlist["sh600519"]["code"], "600519")
        self.assertTrue(window.watchlist["sh600519"]["checked"])
        self.assertEqual(save_callback.call_count, 1)
        self.assertTrue(panel.result_model.item(0).data(ADDED_ROLE))
        self.assertFalse(
            panel.result_model.item(0).flags() & Qt.ItemFlag.ItemIsEnabled
        )
        self.assertEqual(panel.result_model.item(0).text(), "沪/600519/贵州茅台")

    def test_panel_adds_new_entry_at_start_of_watchlist(self):
        watchlist = {
            "sh501001": {
                "checked": False,
                "cost": 12.5,
                "name": "财通精选混合LOF",
                "type": "基",
                "market": "sh",
                "code": "501001",
            }
        }
        dialog, window = self._make_dialog(watchlist)
        dialog.watchlist_editor._show_add_code_panel()
        panel = dialog.watchlist_editor.add_code_panel

        panel._activate_index(panel.result_model.index(0, 0))

        self.assertEqual(
            dialog.watchlist_editor.list_codes.item(0, 1).data(Qt.ItemDataRole.UserRole),
            "sh600519",
        )
        self.assertEqual(
            dialog.watchlist_editor.list_codes.item(1, 1).data(Qt.ItemDataRole.UserRole),
            "sh501001",
        )
        self.assertEqual(list(window.watchlist), ["sh600519", "sh501001"])
        self.assertFalse(window.watchlist["sh501001"]["checked"])
        self.assertEqual(window.watchlist["sh501001"]["cost"], 12.5)

    def test_added_result_has_prefix_and_cannot_be_selected(self):
        watchlist = {
            "sh600519": {
                "checked": True,
                "cost": 123,
                "name": "贵州茅台",
                "type": "沪",
                "market": "sh",
                "code": "600519",
            }
        }
        dialog, _window = self._make_dialog(watchlist)
        editor = self._start_code_editor(dialog)

        dialog.watchlist_editor._update_suggestions(editor, "茅台")
        item = dialog.watchlist_editor.suggestion_model.item(0)
        self.assertEqual(item.text(), "（已添加）沪/600519/贵州茅台")
        self.assertTrue(item.data(ADDED_ROLE))
        self.assertFalse(item.flags() & Qt.ItemFlag.ItemIsEnabled)
        self.assertFalse(item.flags() & Qt.ItemFlag.ItemIsSelectable)

        completion_index = editor._code_completer.completionModel().index(0, 0)
        self.assertFalse(dialog.watchlist_editor._apply_suggestion(editor, completion_index))
        self.assertIsNone(editor.property("_selected_entry"))
        self.assertFalse(editor._code_completer.popup().currentIndex().isValid())

    def test_completer_popup_uses_rounded_settings_style_and_follows_theme(self):
        dialog, window = self._make_dialog()
        dialog.show()
        self.qt_app.processEvents()
        with patch("stockwidget.ui.controls.style.is_cocoa", return_value=False):
            editor = self._start_code_editor(dialog)
            popup = editor._code_completer.popup()
            self.assertTrue(popup.windowFlags() & Qt.WindowType.FramelessWindowHint)
            self.assertTrue(popup.windowFlags() & Qt.WindowType.NoDropShadowWindowHint)
            self.assertTrue(popup.testAttribute(Qt.WidgetAttribute.WA_TranslucentBackground))

            for mode in ("light", "dark"):
                window.set_view_options(color_mode=mode)
                dialog.watchlist_editor._update_suggestions(editor, "60")
                self.qt_app.processEvents()
                self.assertTrue(popup.isVisible())
                margins = popup.contentsMargins()
                expected_rows = min(
                    dialog.watchlist_editor.suggestion_model.rowCount(),
                    editor._code_completer.maxVisibleItems(),
                )
                self.assertEqual(
                    popup.height(),
                    expected_rows * RESULT_ROW_HEIGHT + margins.top() + margins.bottom(),
                )
                image = popup.grab().toImage()
                for x in (0, image.width() - 1):
                    for y in (0, image.height() - 1):
                        self.assertEqual(image.pixelColor(x, y).alpha(), 0)
                bg = image.pixelColor(image.width() // 2, round(3 * image.devicePixelRatio()))
                self.assertGreater(bg.alpha(), 230)
                self.assertEqual(bg.lightness() < 128, mode == "dark")

    def test_add_code_panel_filter_clicks_keep_panel_open_and_search_focus(self):
        dialog, _window = self._make_dialog()
        dialog.show()
        self.qt_app.processEvents()
        dialog.ui.btn_add.click()
        self.qt_app.processEvents()
        panel = dialog.watchlist_editor.add_code_panel
        self.assertTrue(panel.isVisible())
        panel.search_input.setFocus()
        self.qt_app.processEvents()
        for row in (panel.category_filters, panel.region_filters):
            for checkbox in (row.all_checkbox, *row.option_checkboxes.values()):
                self.assertEqual(checkbox.focusPolicy(), Qt.FocusPolicy.TabFocus)
        stock_cb = panel.category_filters.option_checkboxes["stock"]
        sh_cb = panel.region_filters.option_checkboxes["sh"]
        QTest.mouseClick(stock_cb, Qt.MouseButton.LeftButton)
        QTest.mouseClick(sh_cb, Qt.MouseButton.LeftButton)
        self.qt_app.processEvents()
        self.assertTrue(panel.isVisible())
        self.assertFalse(stock_cb.isChecked())
        self.assertFalse(sh_cb.isChecked())
        self.assertTrue(panel.search_input.hasFocus())

    def test_duplicate_manual_commit_preserves_original_row(self):
        watchlist = {
            "sh600519": {
                "checked": True,
                "cost": 123,
                "name": "贵州茅台",
                "type": "沪",
                "market": "sh",
                "code": "600519",
            }
        }
        dialog, _window = self._make_dialog(watchlist)
        editor = self._start_code_editor(dialog)
        editor.setText("600519")

        dialog.watchlist_editor.list_codes.itemDelegateForColumn(1)._commit_editor(editor)

        self.assertEqual(dialog.watchlist_editor.list_codes.rowCount(), 1)
        self.assertEqual(
            dialog.watchlist_editor.list_codes.item(0, 1).data(Qt.ItemDataRole.UserRole),
            "sh600519",
        )
        self.assertEqual(dialog.watchlist_editor.list_codes.item(0, COL_COST_PRICE).text(), "123")

    def test_popup_uses_table_width_and_expands_for_long_result(self):
        codes = {**CODES, "longname": {**CODES["longname"], "name": "特别长证券名称" * 12}}
        dialog, _window = self._make_dialog(codes=codes)
        dialog.show()
        self.qt_app.processEvents()
        editor = self._start_code_editor(dialog)
        base_width = (
            dialog.watchlist_editor.list_codes.columnWidth(1)
            + dialog.watchlist_editor.list_codes.columnWidth(2)
        )

        dialog.watchlist_editor._update_suggestions(editor, "茅台")
        popup = editor._code_completer.popup()
        available_width = editor.screen().availableGeometry().width()
        self.assertEqual(popup.width(), min(base_width, available_width))

        dialog.watchlist_editor._update_suggestions(editor, "特别长证券名称")
        if available_width > base_width:
            self.assertGreater(popup.width(), base_width)
        else:
            self.assertEqual(popup.width(), available_width)
        self.assertLessEqual(popup.width(), available_width)

    def test_row_selection_spans_all_columns_and_keeps_cost_editable(self):
        dialog, window = self._make_dialog({"sh600519": {"checked": True, "cost": 15},
                                            "sh000001": {"checked": True}})
        dialog.show()
        table = dialog.ui.list_codes
        self.assertFalse(table.showGrid())
        for mode in ("light", "dark"):
            window.set_view_options(color_mode=mode)
            table.setCurrentCell(0, 1)
            self.qt_app.processEvents()
            rendered = table.viewport().grab().toImage()
            scale = rendered.devicePixelRatio()

            def sample(column, row):
                cell = table.visualRect(table.model().index(row, column))
                return rendered.pixelColor(round((cell.x() + 10) * scale), round((cell.top() + 6) * scale))

            for column in range(1, table.columnCount()):
                self.assertEqual(sample(0, 0), sample(column, 0))
            self.assertNotEqual(sample(0, 0), sample(0, 1))
        self.assertFalse(table.item(1, COL_HOLDING).flags() & Qt.ItemIsEditable)
        self.assertFalse(table.item(1, COL_COST_PRICE).flags() & Qt.ItemIsEditable)
        for ro_col in (COL_TOTAL_PNL, COL_DAILY_PNL, COL_WEIGHT):
            self.assertFalse(table.item(0, ro_col).flags() & Qt.ItemIsEditable)
        table.editItem(table.item(0, COL_COST_PRICE))
        self.qt_app.processEvents()
        editor = table.indexWidget(table.model().index(0, COL_COST_PRICE))
        self.assertIsNotNone(editor)
        editor.selectAll()
        QTest.keyClicks(editor, "12.5")
        QTest.keyClick(editor, Qt.Key_Return)
        self.qt_app.processEvents()
        self.assertEqual(window.watchlist["sh600519"]["cost"], 12.5)

        table.editItem(table.item(0, COL_HOLDING))
        self.qt_app.processEvents()
        shares_editor = table.indexWidget(table.model().index(0, COL_HOLDING))
        self.assertIsNotNone(shares_editor)
        # 就地编辑时，代理须跳过底层文字绘制且编辑器居中留在行内，不与旧文字或选中框重叠
        from PySide6.QtWidgets import QStyleOptionViewItem
        from stockwidget.ui.watchlist.editor import _WatchlistDelegate

        opt = QStyleOptionViewItem()
        opt.widget = table
        self.assertTrue(_WatchlistDelegate._is_editing_index(opt, table.model().index(0, COL_HOLDING)))
        cell_rect = table.visualRect(table.model().index(0, COL_HOLDING))
        self.assertGreater(shares_editor.geometry().top(), cell_rect.top() + 2)
        self.assertLess(shares_editor.geometry().bottom(), cell_rect.bottom() - 2)
        QTest.keyClicks(shares_editor, "250.5")
        QTest.keyClick(shares_editor, Qt.Key_Return)
        self.qt_app.processEvents()
        self.assertEqual(window.watchlist["sh600519"]["shares"], 250.5)

        # 证券列就地编辑同样跳过底层双行名称/代码绘制并居中留在行内
        table.editItem(table.item(0, COL_SECURITY))
        self.qt_app.processEvents()
        sec_editor = table.indexWidget(table.model().index(0, COL_SECURITY))
        self.assertIsNotNone(sec_editor)
        self.assertTrue(_WatchlistDelegate._is_editing_index(opt, table.model().index(0, COL_SECURITY)))
        sec_rect = table.visualRect(table.model().index(0, COL_SECURITY))
        self.assertGreater(sec_editor.geometry().top(), sec_rect.top() + 2)
        self.assertLess(sec_editor.geometry().bottom(), sec_rect.bottom() - 2)
        QTest.keyClick(sec_editor, Qt.Key_Escape)
        self.qt_app.processEvents()

    def test_holdings_columns_two_line_values_current_price_rule_and_currency_summary(self):
        codes = {
            **CODES,
            "sz000001": {"code": "000001", "market": "sz", "name": "平安银行", "type": "深"},
            "hk00700": {"code": "00700", "market": "hk", "name": "腾讯控股", "type": "港"},
            "gb_aapl": {"code": "aapl", "market": "us", "name": "苹果", "type": "美"},
        }
        watchlist = {
            "sh600519": {"checked": True, "cost": 100.0, "shares": 100},
            "sz000001": {"checked": True, "cost": 12.0, "shares": None},
            "sh501001": {"checked": True, "cost": None, "shares": 1000},
            "hk00700": {"checked": True, "cost": 300.0, "shares": 10},
            "gb_aapl": {"checked": False, "cost": 200.0, "shares": 2.5},
        }
        dialog, window = self._make_dialog(watchlist, codes=codes)
        dialog.show()
        self.qt_app.processEvents()
        table = dialog.ui.list_codes
        headers = [table.horizontalHeaderItem(c).text() for c in range(table.columnCount())]
        self.assertEqual(headers, ["显示", "证券", "持仓/市值", "成本/现价", "持仓盈亏", "今日盈亏", "持仓占比"])
        self.assertEqual(dialog.ui.watchlist_scroll.horizontalScrollBar().maximum(), 0)
        self.assertEqual(table.horizontalScrollBar().maximum(), 0)

        dialog.watchlist_editor.set_quotes({
            "sh600519": {"current_price": 120.0, "prev_close": 110.0},
            "sz000001": {"current_price": 15.0, "prev_close": 14.0},
            "sh501001": {"current_price": 3.0, "prev_close": 2.5},
            "hk00700": {"current_price": 280.0, "prev_close": 290.0},
            "gb_aapl": {"current_price": 220.0, "prev_close": 200.0},
            "fxusdcny": {"current_price": 7},
            "fxhkdcny": {"current_price": .9},
        })
        self.qt_app.processEvents()

        # 持仓 > 0 且有成本：成本下方显示现价，显示市值/累计盈亏/当日盈亏/全币种持仓占比
        role = _TwoLineMetricDelegate.DISPLAY_ROLE
        self.assertEqual(table.item(0, COL_HOLDING).data(role)[:2], ("100", "12,000.00"))
        self.assertEqual(table.item(0, COL_COST_PRICE).data(role)[:2], ("100", "120.00"))
        self.assertEqual(table.item(0, COL_TOTAL_PNL).data(role), ("+2,000.00", "+20.00%", "up", "up"))
        self.assertEqual(table.item(0, COL_DAILY_PNL).data(role), ("+1,000.00", "+9.09%", "up", "up"))
        self.assertEqual(table.item(0, COL_WEIGHT).data(role)[0], f"{12000 / 21370:.2%}")

        # 仅有成本（shares=None）：显示成本/现价、累计盈亏百分比与今日涨跌幅
        self.assertEqual(table.item(1, COL_HOLDING).data(role)[:2], ("—", ""))
        self.assertEqual(table.item(1, COL_COST_PRICE).data(role)[:2], ("12", "15.00"))
        self.assertEqual(table.item(1, COL_TOTAL_PNL).data(role), ("—", "+25.00%", "muted", "up"))
        self.assertEqual(table.item(1, COL_DAILY_PNL).data(role), ("—", "+7.14%", "muted", "up"))
        self.assertEqual(table.item(1, COL_WEIGHT).data(role)[0], "—")

        # 仅有持仓数量（cost=None）：显示持仓/市值、—/现价、今日盈亏及全币种持仓占比
        self.assertEqual(table.item(2, COL_HOLDING).data(role)[:2], ("1,000", "3,000.00"))
        self.assertEqual(table.item(2, COL_COST_PRICE).data(role)[:2], ("—", "3.000"))
        self.assertEqual(table.item(2, COL_TOTAL_PNL).data(role)[:2], ("—", ""))
        self.assertEqual(table.item(2, COL_DAILY_PNL).data(role), ("+500.00", "+20.00%", "up", "up"))
        self.assertEqual(table.item(2, COL_WEIGHT).data(role)[0], f"{3000 / 21370:.2%}")

        # 港股与美股折合人民币计算权重，保留各币种汇总
        self.assertEqual(table.item(3, COL_WEIGHT).data(role)[0], f"{2520 / 21370:.2%}")
        self.assertEqual(table.item(4, COL_COST_PRICE).data(role)[:2], ("200", "220.000"))
        self.assertEqual(table.item(4, COL_WEIGHT).data(role)[0], f"{3850 / 21370:.2%}")
        summary = dialog.ui.watchlist_summary_label.text()
        self.assertIn("人民币", summary)
        self.assertIn("折合人民币", summary)
        self.assertIn("21,370.00", summary)
        self.assertIn("港币", summary)
        self.assertIn("美元", summary)
        self.assertIn("+2,000.00", summary)
        self.assertIn("-200.00", summary)
        self.assertIn("+50.00", summary)

        # 清零持仓且清空成本后，现价隐藏且盈亏与占比全部归空
        table.item(0, COL_HOLDING).setText("0")
        self.qt_app.processEvents()
        self.assertIsNone(window.watchlist["sh600519"]["shares"])
        # 仍保留成本 100 时继续显示现价与盈亏百分比
        self.assertEqual(table.item(0, COL_COST_PRICE).data(role)[:2], ("100", "120.00"))
        self.assertEqual(table.item(0, COL_TOTAL_PNL).data(role), ("—", "+20.00%", "muted", "up"))
        self.assertEqual(table.item(0, COL_WEIGHT).data(role)[0], "—")
        table.item(0, COL_COST_PRICE).setText("")
        self.qt_app.processEvents()
        self.assertEqual(table.item(0, COL_COST_PRICE).data(role)[:2], ("—", ""))
        self.assertEqual(table.item(0, COL_TOTAL_PNL).data(role)[:2], ("—", ""))
        self.assertEqual(table.item(0, COL_DAILY_PNL).data(role)[:2], ("—", ""))

    def test_unchecked_held_stocks_piggyback_on_float_and_poll_when_hidden(self):
        codes = {
            **CODES,
            "sz000001": {"code": "000001", "market": "sz", "name": "平安银行", "type": "深"},
        }
        watchlist = {
            "sh600519": {"checked": True, "cost": 100.0, "shares": 10},
            "sz000001": {"checked": False, "cost": 10.0, "shares": 100},
            "sh501001": {"checked": False, "cost": 1.0, "shares": None},
            "sh000001": {"checked": False, "cost": None, "shares": None},
        }
        dialog, window = self._make_dialog(watchlist, codes=codes)
        window.show()
        self.qt_app.processEvents()
        self.assertTrue(window.timer.isActive())

        requested = []

        def fake_fetch(req_codes, **_kwargs):
            requested.append(set(req_codes))
            return True, {}, None

        def run_sync_refresh():
            def start_thread(target, args=(), daemon=True):
                thread = Mock()
                thread.is_alive.return_value = False
                thread.start.side_effect = lambda: target(*args)
                return thread

            with (
                patch("stockwidget.ui.floating.presenter.fetch_quote_result", side_effect=fake_fetch),
                patch("stockwidget.ui.floating.presenter.threading.Thread", side_effect=start_thread),
            ):
                _REAL_PRESENTER_REFRESH(window.quotes)

        # 1. 设置未打开时，不拉取未勾选的持仓股（不提前拉取）
        run_sync_refresh()
        self.assertEqual(requested[-1], {"sh600519"})

        # 2. 浮窗显示时打开设置-自选列表：不触发单独/提前拉取
        with patch.object(window.quotes, "refresh") as extra_refresh:
            dialog.show()
            self.qt_app.processEvents()
            extra_refresh.assert_not_called()
        self.assertTrue(window.watchlist_page_visible)

        # 3. 跟随主浮窗下一次定时刷新，同一请求合并拉取未勾选的持仓/设成本股，不拉取既无持仓又无成本的未勾选股
        run_sync_refresh()
        self.assertEqual(requested[-1], {"sh600519", "sz000001", "sh501001"})

        # 4. 收到合并数据后，未勾选持仓股更新自选列表但绝不泄露到主浮窗
        quote_a = {
            "name": "贵州茅台", "current_price": 120.0, "prev_close": 110.0,
            "opening_price": 112.0, "high_price": 122.0, "low_price": 111.0,
            "deals_vol": 100, "deals_amt": 10000,
            "purchaser_price": [119.0] * 5, "seller_price": [120.0] * 5,
            "purchaser_vol": [10] * 5, "seller_vol": [10] * 5,
            "date": "2026/09/30", "time": "14:00:00",
        }
        quote_b = {**quote_a, "name": "平安银行", "current_price": 12.0, "prev_close": 11.0}
        window.quotes.accept_result((True, {"sh600519": quote_a, "sz000001": quote_b}, None,
                                     window.quotes._quote_generation))
        self.qt_app.processEvents()
        self.assertEqual(window.quotes._last_keys, ["sh600519"])
        self.assertEqual(window.model.rowCount(), 1)
        role = _TwoLineMetricDelegate.DISPLAY_ROLE
        self.assertEqual(dialog.ui.list_codes.item(1, COL_COST_PRICE).data(role)[:2], ("10", "12.00"))
        self.assertEqual(dialog.ui.list_codes.item(1, COL_TOTAL_PNL).data(role)[:2], ("+200.00", "+20.00%"))

        # 5. 切离自选页后，不再拉取未勾选持仓股并清理自选行情缓存
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
        self.qt_app.processEvents()
        self.assertFalse(window.watchlist_page_visible)
        self.assertEqual(window.quotes._watchlist_quotes, {})
        run_sync_refresh()
        self.assertEqual(requested[-1], {"sh600519"})

        # 6. 浮窗隐藏时，切回自选列表按刷新频率自主拉取全部持仓股，切离或关闭设置后停止定时器
        dialog.hide()
        window.hide_widget()
        self.qt_app.processEvents()
        self.assertFalse(window.timer.isActive())

        with patch.object(window.quotes, "refresh") as auto_poll:
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.watchlist)
            dialog.show()
            self.qt_app.processEvents()
            self.assertTrue(window.timer.isActive())
            auto_poll.assert_called_once()

        run_sync_refresh()
        self.assertEqual(requested[-1], {"sh600519", "sz000001", "sh501001"})
        window.quotes.accept_result((True, {"sh600519": quote_a, "sz000001": quote_b}, None,
                                     window.quotes._quote_generation))
        self.qt_app.processEvents()
        self.assertEqual(dialog.ui.list_codes.item(1, COL_COST_PRICE).data(role)[:2], ("10", "12.00"))

        dialog.close()
        self.qt_app.processEvents()
        self.assertFalse(window.watchlist_page_visible)
        self.assertFalse(window.timer.isActive())

    def test_multiple_watchlist_rows_render_centered_checked_indicators(self):
        dialog, _window = self._make_dialog()
        dialog.show()
        self.qt_app.processEvents()
        for key, code, market, kind, name in (
            ("sh600519", "600519", "sh", "沪", "贵州茅台"),
            ("sz000001", "000001", "sz", "深", "平安银行"),
            ("hk00700", "00700", "hk", "港", "腾讯控股"),
        ):
            dialog.watchlist_editor._add_entry_from_panel(
                {"key": key, "code": code, "market": market, "type": kind, "name": name}
            )
        self.qt_app.processEvents()

        table = dialog.watchlist_editor.list_codes
        delegate = table.itemDelegateForColumn(0)
        pixmap = table.viewport().grab()
        image = pixmap.toImage()
        dpr = pixmap.devicePixelRatio()

        for row in range(3):
            index = table.model().index(row, 0)
            cell = table.visualRect(index)
            check_rect = delegate._centered_check_rect(cell)
            self.assertEqual(check_rect.center(), cell.center())

            bg = image.pixelColor(round((cell.left() + 2) * dpr), round((cell.top() + 2) * dpr))
            non_bg_pixels = 0
            for dx in range(-4, 5):
                for dy in range(-4, 5):
                    px = round((check_rect.center().x() + dx) * dpr)
                    py = round((check_rect.center().y() + dy) * dpr)
                    if image.pixelColor(px, py) != bg:
                        non_bg_pixels += 1
            self.assertGreater(non_bg_pixels, 15, f"Row {row} checkbox indicator was not rendered at center")

        row1_cell = table.visualRect(table.model().index(1, 0))
        row2_cell = table.visualRect(table.model().index(2, 0))
        QTest.mouseClick(table.viewport(), Qt.MouseButton.LeftButton, pos=row1_cell.center())
        self.qt_app.processEvents()
        self.assertEqual(table.item(1, 0).checkState(), Qt.CheckState.Unchecked)
        QTest.mouseClick(table.viewport(), Qt.MouseButton.LeftButton, pos=row2_cell.center())
        self.qt_app.processEvents()
        self.assertEqual(table.item(2, 0).checkState(), Qt.CheckState.Unchecked)
        QTest.mouseClick(table.viewport(), Qt.MouseButton.LeftButton, pos=row1_cell.center())
        self.qt_app.processEvents()
        self.assertEqual(table.item(1, 0).checkState(), Qt.CheckState.Checked)

    def test_live_quote_refresh_does_not_revert_or_interrupt_inplace_editing(self):
        watchlist = {
            "sh600519": {"checked": True, "cost": 100.0, "shares": 100},
            "sh501001": {"checked": True, "cost": 1.0, "shares": 200},
        }
        dialog, window = self._make_dialog(watchlist, codes=CODES)
        dialog.show()
        self.qt_app.processEvents()
        table = dialog.ui.list_codes
        role = _TwoLineMetricDelegate.DISPLAY_ROLE

        def quote_payload(price_a: float, price_b: float):
            return {
                "sh600519": {"current_price": price_a, "prev_close": 100.0},
                "sh501001": {"current_price": price_b, "prev_close": 1.0},
            }

        dialog.watchlist_editor.set_quotes(quote_payload(110.0, 1.1))
        self.qt_app.processEvents()

        # 1. 编辑持仓数量期间收到 2 秒行情刷新：输入内容、光标位置与编辑态不得被打断，其他行仍正常刷新。
        table.setCurrentCell(0, COL_HOLDING)
        table.editItem(table.item(0, COL_HOLDING))
        self.qt_app.processEvents()
        editor = next(w for w in table.viewport().findChildren(QLineEdit) if w.isVisible())
        editor.setText("250")
        editor.setCursorPosition(3)
        dialog.watchlist_editor.set_quotes(quote_payload(125.0, 1.2))
        self.qt_app.processEvents()
        self.assertTrue(editor.isVisible())
        self.assertEqual(editor.text(), "250")
        self.assertEqual(editor.selectedText(), "")
        self.assertEqual(editor.cursorPosition(), 3)
        self.assertEqual(table.item(1, COL_COST_PRICE).data(role)[:2], ("1", "1.200"))
        QTest.keyClick(editor, Qt.Key.Key_Return)
        self.qt_app.processEvents()
        self.assertEqual(window.watchlist["sh600519"]["shares"], 250)

        # 2. 编辑成本价期间收到行情刷新同样保留未提交输入。
        table.setCurrentCell(0, COL_COST_PRICE)
        table.editItem(table.item(0, COL_COST_PRICE))
        self.qt_app.processEvents()
        cost_editor = next(w for w in table.viewport().findChildren(QLineEdit) if w.isVisible())
        cost_editor.setText("115.5")
        cost_editor.setCursorPosition(5)
        dialog.watchlist_editor.set_quotes(quote_payload(130.0, 1.25))
        self.qt_app.processEvents()
        self.assertTrue(cost_editor.isVisible())
        self.assertEqual(cost_editor.text(), "115.5")
        self.assertEqual(cost_editor.selectedText(), "")
        QTest.keyClick(cost_editor, Qt.Key.Key_Return)
        self.qt_app.processEvents()
        self.assertEqual(window.watchlist["sh600519"]["cost"], 115.5)

        # 3. 编辑证券搜索框期间收到行情刷新也不打断输入。
        table.setCurrentCell(0, COL_SECURITY)
        table.editItem(table.item(0, COL_SECURITY))
        self.qt_app.processEvents()
        code_editor = next(w for w in table.viewport().findChildren(QLineEdit) if w.isVisible())
        code_editor.setText("600")
        code_editor.setCursorPosition(3)
        dialog.watchlist_editor.set_quotes(quote_payload(132.0, 1.3))
        self.qt_app.processEvents()
        self.assertTrue(code_editor.isVisible())
        self.assertEqual(code_editor.text(), "600")
        QTest.keyClick(code_editor, Qt.Key.Key_Escape)
        self.qt_app.processEvents()

    def test_selected_row_has_no_cell_vertical_bars_and_rounded_borders_have_no_corner_seams(self):
        from PySide6.QtGui import QColor

        watchlist = {
            "sh600519": {"checked": True, "cost": 100.0, "shares": 100},
        }
        dialog, window = self._make_dialog(watchlist, codes=CODES)
        dialog.show()
        self.qt_app.processEvents()
        table = dialog.ui.list_codes
        summary = dialog.ui.watchlist_summary_bar

        for mode, expected_border in (("light", QColor("#e0e0e0")), ("dark", QColor("#454548"))):
            with self.subTest(mode=mode):
                window.set_view_options(color_mode=mode)
                table.selectRow(0)
                self.qt_app.processEvents()

                # 1. 选中行内各单元格左边缘不得出现系统样式绘制的高饱和强调色竖条。
                vp_img = table.viewport().grab().toImage()
                dpr = vp_img.devicePixelRatio()
                for col in range(COL_HOLDING, COL_WEIGHT + 1):
                    rect = table.visualRect(table.model().index(0, col))
                    cy = int(round(rect.center().y() * dpr))
                    # 对比单元格左侧 x+1..x+6 像素与单元格空白区背景色，不应出现高对比强调色竖线。
                    sample_bg = vp_img.pixelColor(int(round((rect.left() + 14) * dpr)), cy)
                    for dx in range(1, 7):
                        px = vp_img.pixelColor(int(round((rect.left() + dx) * dpr)), cy)
                        diff = (
                            abs(px.red() - sample_bg.red())
                            + abs(px.green() - sample_bg.green())
                            + abs(px.blue() - sample_bg.blue())
                        )
                        self.assertLessEqual(diff, 6, f"{mode} col={col} dx={dx} px={px.name()} bg={sample_bg.name()}")

                # 2. 列表与持仓汇总区的圆角边框使用不透明色，角部过渡像素不得比直边更暗/更亮（无拼接点）。
                for name, widget, radius in (
                    ("list_codes", table, 12),
                    ("watchlist_summary_bar", summary, 10),
                ):
                    img = widget.grab().toImage()
                    edge_c = img.pixelColor(int(round(20 * dpr)), 0)
                    self.assertEqual(edge_c.name(), expected_border.name(), f"{mode} {name}")
                    # 仅扫描左上角圆角外环（顶切点、45° 弧顶、左切点），避开内部文字区域。
                    band = int(round((radius + 4) * dpr))
                    strip = max(2, int(round(3 * dpr)))
                    for y in range(band):
                        for x in range(band):
                            in_arc_band = (
                                y < strip
                                or x < strip
                                or (x < int(round(radius * 0.7 * dpr)) and y < int(round(radius * 0.7 * dpr)))
                            )
                            if not in_arc_band:
                                continue
                            c = img.pixelColor(x, y)
                            if mode == "light":
                                self.assertGreaterEqual(
                                    c.lightness(), expected_border.lightness() - 1,
                                    f"light corner seam in {name} at ({x},{y}): {c.name()}",
                                )
                            else:
                                self.assertLessEqual(
                                    c.lightness(), expected_border.lightness() + 1,
                                    f"dark corner seam in {name} at ({x},{y}): {c.name()}",
                                )
