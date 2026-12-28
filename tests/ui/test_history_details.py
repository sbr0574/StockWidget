"""Resizable chart geometry, detachment, and accepted live quote presentation."""

from contextlib import closing
from dataclasses import replace
import sqlite3
import threading
from datetime import datetime, timedelta, timezone
from unittest.mock import PropertyMock, patch

from PySide6.QtCore import QEvent, QPoint, QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFontMetrics, QMouseEvent, QPainter, QTextDocument
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMenu

from stockwidget.core.quote_presentation import COLOR_ROLE_DOWN, COLOR_ROLE_NEUTRAL, COLOR_ROLE_UP
from stockwidget.data.bars import Bar, BarResult
from stockwidget.data.bar_cache import BarCache
from stockwidget.data.bars import quote_moving_average, quote_volume_ratio
from stockwidget.platform.capabilities import macos_liquid_glass_supported
from stockwidget.ui.controls.history_chart import HistoryChart, MA_COLORS
from stockwidget.ui.controls.history_details import (
    BASIC_EXTRA_COLUMN, BASIC_LEFT_COLUMN, BASIC_QUOTE_METRICS, BASIC_RIGHT_COLUMN,
    CORE_EXTENDED_METRICS, EXTENDED_QUOTE_METRICS,
)
from stockwidget.ui.controls.quote_view import DEFAULT_DOWN_COLOR, DEFAULT_UP_COLOR
from stockwidget.ui.controls.style import accent_color
from tests.data.test_bars import sample_bars
from tests.ui.test_history import HistoryTestCase


class HistoryDetailsTests(HistoryTestCase):
    def test_popup_keeps_its_latest_opacity_after_sync_is_turned_off(self):
        _, window = self.make_window(chart_enabled=True, chart_sync_opacity=False, chart_bg_blur=False,
                                     chart_bg_alpha_pct=35, chart_opacity_pct=45)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        self.assertEqual(popup.palette().window().color().alpha(), round(35 * 2.55))
        self.assertAlmostEqual(popup.windowOpacity(), .45, delta=1/255)
        window.set_bg_alpha_percent(80)
        window.set_window_opacity_percent(65)
        self.assertEqual(popup.palette().window().color().alpha(), round(35 * 2.55))
        window.set_view_options(chart_sync_opacity=True)
        self.assertEqual(popup.palette().window().color(), window.bg)
        self.assertEqual(popup.windowOpacity(), window.windowOpacity())
        popup.pin_button.setChecked(True)
        window.position_controller.set_locating(True)
        window.set_window_opacity_percent(55)
        self.assertEqual(window.windowOpacity(), 1)
        self.assertAlmostEqual(popup.windowOpacity(), .55, delta=1/255)
        window.position_controller.set_locating(False)
        window.set_view_options(chart_sync_opacity=False)
        window.set_bg_alpha_percent(45)
        window.set_window_opacity_percent(60)
        self.assertEqual(popup.palette().window().color().alpha(), round(80 * 2.55))
        self.assertAlmostEqual(popup.windowOpacity(), .55, delta=1/255)

    def test_auction_unmatched_volume_appears_at_second_level_without_a_price(self):
        _, window = self.make_window(chart_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        book, instrument = window.history.dialog.order_book, window.history.instrument
        for side, row in (("purchaser", 6), ("seller", 3)):
            quote = {"purchaser_price": [10, 0, 0, 0, 0], "seller_price": [10, 0, 0, 0, 0],
                     "purchaser_vol": [1000, 0, 0, 0, 0], "seller_vol": [1000, 0, 0, 0, 0], "prev_close": 9}
            quote[f"{side}_vol"][1] = 600
            book.set_quote(instrument, quote, "cn", "red", "green")
            self.assertEqual(book.rows[row][1:3], ("—", "6"))
            self.assertAlmostEqual(book.buy_fraction, (1600 if side == "purchaser" else 1000) / 2600)
            quote["seller_price"][0] = 10.1
            book.set_quote(instrument, quote, "cn", "red", "green")
            self.assertEqual(book.rows[row][2], "—")

    def test_minute_volume_bars_have_uniform_gaps_of_at_most_one_physical_pixel(self):
        from itertools import groupby
        from math import ceil, floor
        bars = []
        for opening in (datetime(2026, 9, 30, 9, 31), datetime(2026, 9, 30, 13, 1)):
            bars.extend(Bar((opening + timedelta(minutes=i)).isoformat(" "), 10, 10, 10, 10, 100, 1000)
                        for i in range(120))
        chart = HistoryChart()
        chart.neutral_color = QColor("magenta")
        for view in ("intraday", "five_day"):
            chart.set_data(bars, view, {"market": "sh", "type": "沪"}, reference_price=10)
            for width in (410, 999, 1047):
                chart.resize(width, 300)
                image = chart.grab().toImage()
                ratio = image.devicePixelRatio()
                plot = chart._volume_plot
                y = round(plot.center().y() * ratio)
                pixels = [image.pixelColor(x, y) == QColor("magenta")
                          for x in range(ceil(plot.left() * ratio), floor(plot.right() * ratio))]
                runs = [(colored, len(list(run))) for colored, run in groupby(pixels)]
                gaps = [size for colored, size in runs[1:-1] if not colored]
                self.assertTrue(any(pixels))
                self.assertLessEqual(max(gaps, default=0), 1)
                self.assertLessEqual(len(set(gaps)), 1)
        chart.deleteLater()

    def test_popup_tracks_float_appearance(self):
        _, window = self.make_window(chart_enabled=True, chart_sync_opacity=True, fg="#c4d8eb",
                                     bg={"r": 12, "g": 23, "b": 34, "a": 220})
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        for foreground, alpha in (("#c4d8eb", 220), ("#ebbd83", 140)):
            window.set_fg_color(QColor(foreground))
            window.set_bg_alpha_percent(round(alpha / 2.55))
            self.app.processEvents()
            for width in (310, 520):
                popup.resize(width, popup.height())
                self.app.processEvents()
                self.assertEqual(popup.ui.chart_readout.styleSheet(), "")
                self.assertEqual(popup.ui.chart_readout.palette().windowText().color(), window.fg)
            for control in (popup.title, popup.chart, popup.close_button, popup.volume_button,
                            popup.order_book_button, popup.details_button, popup.quote_header,
                            popup.extended_details, popup.ui.chart_readout):
                self.assertEqual(control.palette().windowText().color(), window.fg)
            self.assertEqual(popup.palette().window().color(), window.bg)
            for pinned in (False, True):
                popup.pin_button.setChecked(pinned)
                self.app.processEvents()
                image = popup.grab().toImage()
                width, height = image.width(), image.height()
                self.assertEqual(image.pixelColor(0, 0).alpha(), 0)
                for x, y in ((width // 2, 2), (width // 2, height - 3),
                             (2, height // 2), (width - 3, height // 2)):
                    self.assertEqual(image.pixelColor(x, y).alpha(), window.bg.alpha())
            for period, color in zip((5, 10, 20, 30, 60), MA_COLORS):
                control = getattr(popup.ui, f"cb_ma{period}")
                self.assertEqual(control.palette().buttonText().color(), window.fg)
                self.assertEqual(control.subtext_color(), QColor(color))

    def test_intraday_scale_uses_session_extremes_and_readout_uses_direction_colors(self):
        chart = HistoryChart()
        chart.up_color, chart.down_color, chart.neutral_color = map(QColor, ("red", "green", "gray"))
        bars = tuple(Bar(f"2026-09-30 09:{31 + i}:00", price, price, price, price, 100, price * 100)
                     for i, price in enumerate((9, 10, 11)))
        chart.set_data(bars, "intraday", {"market": "sh", "type": "沪"}, reference_price=10,
                       session_range=(8, 11))
        self.assertEqual(chart.price_range(), (8, 12))
        for i, expected in enumerate(("green", "gray", "red")):
            document = QTextDocument()
            document.setHtml(chart.readout_text(i, rich=True))
            self.assertEqual(document.find(f"{bars[i].close:.2f}").charFormat().foreground().color(), QColor(expected))
            self.assertEqual(document.find("价格").charFormat().foreground().style(), Qt.NoBrush)
        chart.set_data(bars, "intraday", {"market": "sh", "type": "沪"}, reference_price=10,
                       session_range=(9, 15))
        self.assertEqual(chart.price_range(), (5, 15))
        chart.deleteLater()

    def test_window_routed_shrinking_keeps_all_eight_gestures_over_child_controls(self):
        _, window = self.make_window(chart_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        for x_side, y_side in ((0, -1), (0, 1), (-1, 0), (1, 0), (-1, -1), (1, -1), (-1, 1), (1, 1)):
            with self.subTest(x=x_side, y=y_side):
                popup.resize(600, 450)
                popup.move(self.app.primaryScreen().availableGeometry().topLeft() + QPoint(40, 40))
                self.app.processEvents()
                original = popup.geometry()
                start = QPoint(2 if x_side < 0 else popup.width() - 3 if x_side > 0 else popup.width() // 2,
                               2 if y_side < 0 else popup.height() - 3 if y_side > 0 else popup.height() // 2)
                finish = start + QPoint(-40 * x_side, -40 * y_side)
                global_finish = popup.mapToGlobal(finish)
                QTest.mousePress(popup.windowHandle(), Qt.LeftButton, pos=start)
                QTest.mouseMove(popup.windowHandle(), finish)
                self.app.processEvents()
                QTest.mouseRelease(popup.windowHandle(), Qt.LeftButton, pos=popup.mapFromGlobal(global_finish))
                self.app.processEvents()
                expected = [original.width() - 40 * bool(x_side), original.height() - 40 * bool(y_side)]
                self.assertEqual([popup.width(), popup.height()], expected)
                self.assertEqual(window.current_config()["chart_popup_size"], expected)
                self.assertIsNone(popup._gesture)

    def test_dragging_title_keeps_size_and_position_across_view_and_quote_refresh(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        popup.move(self.app.primaryScreen().availableGeometry().topLeft() + QPoint(20, 20))
        original = popup.geometry()
        start = popup.title.mapTo(popup, popup.title.rect().center())
        QTest.mouseMove(popup.windowHandle(), start)
        self.assertEqual(popup.title.cursor().shape(), Qt.ArrowCursor)
        finish_global = popup.mapToGlobal(start + QPoint(55, 35))
        QTest.mousePress(popup.windowHandle(), Qt.LeftButton, pos=start)
        QTest.mouseMove(popup.windowHandle(), start + QPoint(55, 35))
        QTest.mouseRelease(popup.windowHandle(), Qt.LeftButton, pos=popup.mapFromGlobal(finish_global))
        self.app.processEvents()
        self.assertEqual(popup.pos(), original.topLeft() + QPoint(55, 35))
        self.assertEqual(popup.size(), original.size())
        geometry = popup.geometry()
        popup.set_view("daily")
        self.wait_ready(window)
        history._quotes_updated()
        self.assertEqual(popup.geometry(), geometry)
        popup.pin_button.setChecked(True)
        start = popup.title.mapTo(popup, popup.title.rect().center())
        QTest.mousePress(popup.windowHandle(), Qt.LeftButton, pos=start)
        QTest.mouseMove(popup.windowHandle(), start + QPoint(30, 10))
        QTest.keyClick(popup, Qt.Key_Escape)
        QTest.mouseRelease(popup.windowHandle(), Qt.LeftButton, pos=popup.mapFromGlobal(geometry.center()))
        self.assertEqual(popup.geometry(), geometry)
        self.assertTrue(popup.isVisible())

    def test_only_book_footer_and_blank_area_move_and_double_click_hides_both_windows(self):
        _, window = self.make_window(chart_order_book_enabled=True)
        for pinned in (False, True):
            for region in ("chart", "order_book", "chart_readout", "margin"):
                with self.subTest(pinned=pinned, region=region):
                    window.set_widget_visible(True)
                    window.history.open_row("float", 0)
                    self.wait_ready(window)
                    popup = window.history.dialog
                    popup.pin_button.setChecked(pinned)
                    bounds = popup.screen().availableGeometry()
                    popup.move(bounds.topLeft())
                    if region == "margin":
                        start = QPoint(7, popup.height() // 2)
                        self.assertIsNone(popup.childAt(start))
                    else:
                        child = getattr(popup.ui, region)
                        self.assertTrue(child.isVisible())
                        start = child.mapTo(popup, child.rect().center())
                    original = popup.geometry()
                    offset = QPoint(max(0, min(35, bounds.width() - original.width())),
                                    max(0, min(25, bounds.height() - original.height())))
                    handle = popup.windowHandle()
                    QTest.mousePress(handle, Qt.LeftButton, pos=start)
                    QTest.mouseMove(handle, start + offset)
                    QTest.mouseRelease(handle, Qt.LeftButton, pos=start)
                    self.assertEqual(popup.geometry(), original if region == "chart" else original.translated(offset))
                    QTest.mouseDClick(handle, Qt.LeftButton, pos=start)
                    self.assertFalse(popup.isVisible())
                    self.assertFalse(window.widget_visible)
                    self.assertFalse(window.isVisible())

    def test_chart_buttons_keep_their_own_gestures(self):
        _, window = self.make_window()
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        for pinned in (False, True):
            for button in (popup.pin_button, popup.volume_button, popup.order_book_button,
                           popup.details_button, popup.ui.btn_previous, popup.ui.btn_next,
                           popup.view_buttons["intraday"]):
                with self.subTest(pinned=pinned, button=button.objectName()):
                    popup.pin_button.setChecked(pinned)
                    original = popup.geometry()
                    start = button.mapTo(popup, button.rect().center())
                    finish = popup.chart.mapTo(popup, popup.chart.rect().center())
                    handle = popup.windowHandle()
                    QTest.mousePress(handle, Qt.LeftButton, pos=start)
                    QTest.mouseMove(handle, finish)
                    QTest.mouseRelease(handle, Qt.LeftButton, pos=finish)
                    self.assertEqual(popup.geometry(), original)
                    QTest.mouseDClick(handle, Qt.LeftButton, pos=start)
                    self.assertTrue(popup.isVisible())
                    self.assertTrue(window.widget_visible)
                    self.assertEqual(popup.geometry(), original)

    def _open_chart_menu(self, popup):
        point = popup.chart.mapTo(popup, popup.chart.rect().bottomRight() - QPoint(8, 8))
        handle = popup.windowHandle()
        QTest.mouseMove(handle, point)
        QTest.mouseClick(handle, Qt.RightButton, pos=point)
        self.app.processEvents()
        menu = QApplication.activePopupWidget()
        self.assertIsInstance(menu, QMenu)
        self.assertIs(menu.parentWidget(), popup)
        return menu

    def _choose_chart_menu_action(self, menu, label):
        action = next(action for action in menu.actions() if action.text() == label)
        QTest.mouseClick(menu.windowHandle(), Qt.LeftButton, pos=menu.actionGeometry(action).center())
        self.app.processEvents()
        self.assertIsNone(QApplication.activePopupWidget())

    def test_chart_context_menu_uses_shared_actions(self):
        _, window = self.make_window()
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        with patch.object(window, "_open_settings_cb") as open_settings:
            menu = self._open_chart_menu(popup)
            self.assertEqual(
                ["---" if action.isSeparator() else action.text() for action in menu.actions()],
                ["固定", "大盘总览", "显示数据", "成交量", "五档", "均线",
                 "---", "背景样式", "设置",
                 "---", "关闭图表", "隐藏浮窗"],
            )
            self.assertFalse(menu.toolTipsVisible())
            self._choose_chart_menu_action(menu, "设置")
            open_settings.assert_called_once_with()
        self.assertTrue(popup.isVisible())

        # Toggling details, volume, order book, average, and overview from context menu stays in sync.
        self._choose_chart_menu_action(self._open_chart_menu(popup), "显示数据")
        self.assertTrue(popup.details_button.isChecked())
        self.assertTrue(window.current_config()["chart_details_enabled"])
        self.assertFalse(popup.quote_header.isHidden())
        self._choose_chart_menu_action(self._open_chart_menu(popup), "显示数据")
        self.assertFalse(popup.details_button.isChecked())
        self.assertFalse(window.current_config()["chart_details_enabled"])
        self.assertTrue(popup.quote_header.isHidden())

        self._choose_chart_menu_action(self._open_chart_menu(popup), "成交量")
        self.assertFalse(popup.volume_button.isChecked())
        self.assertFalse(window.current_config()["chart_volume_enabled"])
        self._choose_chart_menu_action(self._open_chart_menu(popup), "成交量")
        self.assertTrue(popup.volume_button.isChecked())

        self._choose_chart_menu_action(self._open_chart_menu(popup), "均线")
        self.assertFalse(popup.chart.show_average)
        self.assertFalse(window.current_config()["chart_average_enabled"])
        self._choose_chart_menu_action(self._open_chart_menu(popup), "均线")
        self.assertTrue(popup.chart.show_average)
        self.assertTrue(window.current_config()["chart_average_enabled"])

        self._choose_chart_menu_action(self._open_chart_menu(popup), "五档")
        self.assertTrue(popup.order_book_button.isChecked())
        self.assertTrue(window.current_config()["chart_order_book_enabled"])
        self._choose_chart_menu_action(self._open_chart_menu(popup), "五档")
        self.assertFalse(popup.order_book_button.isChecked())

        self._choose_chart_menu_action(self._open_chart_menu(popup), "大盘总览")
        self.assertTrue(popup.overview_mode)
        self.assertTrue(popup.overview_button.isChecked())
        menu = self._open_chart_menu(popup)
        self.assertIn("涨跌分布", [action.text() for action in menu.actions()])
        avg_action = next(action for action in menu.actions() if action.text() == "均线")
        details_action = next(action for action in menu.actions() if action.text() == "显示数据")
        self.assertFalse(avg_action.isEnabled())
        self.assertFalse(details_action.isEnabled())
        self._choose_chart_menu_action(menu, "大盘总览")
        self.assertFalse(popup.overview_mode)

        menu = self._open_chart_menu(popup)
        pin = next(action for action in menu.actions() if action.text() == "固定")
        self.assertTrue(pin.isCheckable())
        self.assertFalse(pin.isChecked())
        self._choose_chart_menu_action(menu, "固定")
        self.assertTrue(popup.pin_button.isChecked())
        self.assertTrue(window.current_config()["chart_popup_pinned"])

        menu = self._open_chart_menu(popup)
        self.assertTrue(next(action for action in menu.actions() if action.text() == "固定").isChecked())
        self._choose_chart_menu_action(menu, "固定")
        self.assertFalse(popup.pin_button.isChecked())
        self.assertTrue(popup.isVisible())
        self._choose_chart_menu_action(self._open_chart_menu(popup), "固定")

        self._choose_chart_menu_action(self._open_chart_menu(popup), "关闭图表")
        self.assertFalse(popup.isVisible())
        self.assertTrue(window.isVisible())
        history.open_row("float", 0)
        self.wait_ready(window)
        self.assertTrue(popup.pin_button.isChecked())

        self._choose_chart_menu_action(self._open_chart_menu(history.dialog), "隐藏浮窗")
        self.assertFalse(history.dialog.isVisible())
        self.assertFalse(window.widget_visible)
        self.assertFalse(window.isVisible())

    def test_chart_opacity_presets_work_in_an_unpinned_submenu_and_can_restore_sync(self):
        _, window = self.make_window(opacity_pct=60, chart_sync_opacity=True, chart_bg_alpha_pct=35)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog

        def open_opacity_menu():
            menu = self._open_chart_menu(popup)
            action = next(item for item in menu.actions() if item.text() == "背景样式")
            menu.setActiveAction(action)
            QTest.keyClick(menu.windowHandle(), Qt.Key_Right)
            self.app.processEvents()
            self.assertIs(QApplication.activePopupWidget(), action.menu())
            return action.menu()

        submenu = open_opacity_menu()
        effects = ["液态玻璃", "背景模糊"] if macos_liquid_glass_supported() else ["背景模糊"]
        self.assertEqual([action.text() for action in submenu.actions() if not action.isSeparator()],
                         ["同步主浮窗", "20%", "40%", "60%", "80%", "100%", *effects])
        self.assertTrue(submenu.actions()[0].isChecked())
        self._choose_chart_menu_action(submenu, "20%")
        self.assertTrue(popup.isVisible())
        self.assertFalse(window.view_options.chart_sync_opacity)
        self.assertFalse(window.view_options.chart_bg_blur)
        self.assertEqual(window.view_options.chart_bg_alpha_pct, 75)
        self.assertAlmostEqual(popup.windowOpacity(), .2, delta=1/255)
        self._choose_chart_menu_action(open_opacity_menu(), "同步主浮窗")
        self.assertTrue(window.view_options.chart_sync_opacity)
        self.assertAlmostEqual(popup.windowOpacity(), .6, delta=1/255)
        self.assertEqual(window.view_options.chart_opacity_pct, 60)

    def test_chart_context_menu_escape_and_outside_click_respect_pinning(self):
        _, window = self.make_window()
        bounds = window.screen().availableGeometry()
        window.move(bounds.topLeft() + QPoint(10, 10))
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        popup.move(bounds.right() - popup.width() + 1, bounds.top())
        outside = QPoint(4, 4)
        position = window.mapToGlobal(outside)
        self.assertFalse(popup.rect().contains(popup.mapFromGlobal(position)))
        for pinned in (True, False):
            with self.subTest(pinned=pinned):
                popup.pin_button.setChecked(pinned)
                menu = self._open_chart_menu(popup)
                QTest.keyClick(menu.windowHandle(), Qt.Key_Escape)
                self.app.processEvents()
                self.assertIsNone(QApplication.activePopupWidget())
                self.assertTrue(popup.isVisible())

                menu = self._open_chart_menu(popup)
                self.assertFalse(menu.rect().contains(menu.mapFromGlobal(position)))
                QTest.mouseClick(window.windowHandle(), Qt.LeftButton, pos=outside)
                self.app.processEvents()
                self.assertIsNone(QApplication.activePopupWidget())
                self.assertEqual(popup.isVisible(), pinned)
                self.assertTrue(window.isVisible())

    def test_three_views_share_minimum_and_one_saved_popup_size_for_each_depth_preference(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        minima = []
        for book in (False, True):
            window.set_view_options(chart_order_book_enabled=book)
            self.app.processEvents()
            popup.resize(1, 1)
            self.app.processEvents()
            popup.save_size()
            minimum, geometry = popup.minimumSize(), popup.geometry()
            saved = window.current_config()["chart_popup_size"]
            for view in ("daily", "five_day", "intraday", "five_day", "daily"):
                popup.set_view(view)
                self.wait_ready(window)
                self.assertEqual(popup.minimumSize(), minimum)
                self.assertEqual(popup.geometry(), geometry)
                self.assertEqual(window.current_config()["chart_popup_size"], saved)
            minima.append(minimum)
        self.assertGreater(minima[1].width(), minima[0].width())
        self.assertGreater(minima[1].height(), minima[0].height())

    def test_title_drag_is_unbounded_until_the_mouse_is_released(self):
        _, window = self.make_window(chart_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        bounds = self.app.primaryScreen().availableGeometry()
        popup.move(bounds.topLeft() + QPoint(20, 20))
        start = popup.title.mapTo(popup, popup.title.rect().center())
        # Stay on this screen's horizontal span: Windows can expose logical
        # gaps between scaled monitors that QTest can't target as real points.
        wanted = QPoint(bounds.left() + 20, bounds.top() - 50)
        finish = start + wanted - popup.pos()
        finish_global = popup.mapToGlobal(finish)
        QTest.mousePress(popup.windowHandle(), Qt.LeftButton, pos=start)
        QTest.mouseMove(popup.windowHandle(), finish)
        self.app.processEvents()
        self.assertEqual(popup.pos(), wanted)
        QTest.mouseRelease(popup.windowHandle(), Qt.LeftButton, pos=popup.mapFromGlobal(finish_global))
        self.app.processEvents()
        self.assertTrue(bounds.contains(popup.geometry()))

    def test_depth_layout_expansion_does_not_replace_the_user_size(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        popup.resize(1, 1)
        self.app.processEvents()
        popup.save_size()
        preferred = list(window.current_config()["chart_popup_size"])
        window.set_view_options(chart_order_book_enabled=True)
        self.app.processEvents()
        self.assertGreater(popup.height(), preferred[1])
        self.assertEqual(window.current_config()["chart_popup_size"], preferred)
        popup.set_view("daily")
        self.wait_ready(window)
        popup.close()
        history.open_row("float", 0)
        self.wait_ready(window)
        window.set_view_options(chart_order_book_enabled=False)
        self.app.processEvents()
        self.assertEqual([popup.width(), popup.height()], preferred)
        self.assertEqual(window.current_config()["chart_popup_size"], preferred)

    def test_navigation_cycles_checked_canonical_order_and_keeps_popup_view_and_size(self):
        _, window = self.make_window(chart_enabled=True, float_paging_enabled=True, float_max_rows=1)
        for entry in window.watchlist.values():
            entry["name"] = "同名标的"
        window.quotes.set_sort("现价", Qt.DescendingOrder)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        popup.details_button.click()
        popup.set_view("daily")
        self.wait_ready(window)
        geometry = popup.geometry()
        self.assertEqual(popup.ui.btn_previous.accessibleName(), "上一只自选")
        self.assertEqual(popup.ui.btn_next.accessibleName(), "下一只自选")
        self.assertEqual(popup.close_button.accessibleName(), "关闭图表")
        self.assertEqual(popup.title.toolTip(), "")
        popup.set_title("同名标的" * 20)
        self.assertEqual(popup.title.toolTip(), popup.windowTitle())
        popup.set_title("同名标的")
        self.assertEqual(popup.title.toolTip(), "")
        self.assertLess(popup.ui.btn_next.mapTo(popup, popup.ui.btn_next.rect().topRight()).x(),
                        popup.title.mapTo(popup, QPoint()).x())
        for button, code in ((popup.ui.btn_next, "600000"), (popup.ui.btn_previous, "600006"),
                             (popup.ui.btn_previous, "600005"), (popup.ui.btn_next, "600006")):
            button.click()
            self.wait_ready(window)
            self.assertEqual(history.instrument["code"], code)
            self.assertIs(history.dialog, popup)
            self.assertEqual(popup.geometry(), geometry)
            self.assertEqual(popup.view, "daily")
            self.assertEqual(popup.quote_header.code_text, "SH" + code)

        # Single checked stock disables both prev/next buttons.
        single = {key: {**entry, "checked": key == "sh600006"} for key, entry in window.watchlist.items()}
        window.set_watchlist(single)
        self.app.processEvents()
        self.assertFalse(popup.ui.btn_previous.isEnabled())
        self.assertFalse(popup.ui.btn_next.isEnabled())

    def test_twenty_header_values_split_basic_and_extended_overlay_and_share_live_quotes(self):
        _, window = self.make_window(chart_enabled=True)
        clock = [window.history.cache.clock()]
        window.history.cache.clock = lambda: clock[0]
        details = {"annual_profit": 2_000_000, "ttm_profit": 4_000_000, "annualized_profit": 5_000_000,
                   "book_value_per_share": 8, "total_shares": 1000000, "float_shares": 500000}
        with patch("stockwidget.ui.floating.presenter.request_quote_details",
                   return_value=(details, {"inside_volume": 50, "outside_volume": 50})) as request:
            history = window.history
            history.open_row("float", 0)
            self.wait_ready(window)
            popup = history.dialog
            # Default off: basic data bar hidden, extended overlay hidden, no detail fetch issued.
            self.assertFalse(popup.details_button.isChecked())
            self.assertTrue(popup.quote_header.isHidden())
            self.assertTrue(popup.extended_details.isHidden())
            self.assertEqual(request.call_count, 0)

            # Turning on 显示数据 shows basic bar above chart and fetches details + daily volume ratio.
            popup.details_button.click()
            self.wait_ready(window)
            self.wait_until(lambda: not window.quotes._detail_busy)
            self.assertFalse(popup.quote_header.isHidden())
            self.assertTrue(popup.extended_details.isHidden())
            self.assertEqual(request.call_count, 1)
            self.assertLess(popup.quote_header.geometry().bottom(), popup.ui.toolbar.geometry().top())

            header = popup.quote_header
            overlay = popup.extended_details
            self.assertEqual([key for key, _ in BASIC_LEFT_COLUMN], ["成交量", "成交额", "总市值"])
            self.assertEqual([key for key, _ in BASIC_RIGHT_COLUMN], ["市盈（TTM）", "换手率", "量比"])
            self.assertEqual([cap for _, cap in BASIC_RIGHT_COLUMN], ["市盈TTM", "换手", "量比"])
            self.assertEqual([key for key, _ in BASIC_EXTRA_COLUMN], ["最高价", "最低价", "开盘价"])
            self.assertEqual(len(BASIC_QUOTE_METRICS) + len(EXTENDED_QUOTE_METRICS), 20)
            self.assertEqual(len({key for key, _ in BASIC_QUOTE_METRICS} | {key for key, _ in EXTENDED_QUOTE_METRICS}), 20)
            self.assertEqual(len(BASIC_QUOTE_METRICS) + len(BASIC_EXTRA_COLUMN) + len(CORE_EXTENDED_METRICS), 20)
            self.assertEqual(header.metric_text("市盈（TTM）"), "2.50")
            self.assertEqual(header.metric_text("市盈（静）"), "5.00")
            self.assertEqual(header.metric_text("市净率"), "1.25")
            self.assertEqual(header.metric_text("总股本"), "100.00万")
            self.assertEqual(header.metric_text("流通股"), "50.00万")
            self.assertEqual(header.metric_text("市盈（动）"), "2.00")
            self.assertEqual(overlay.metric_text("市盈（TTM）"), "2.50")
            self.assertNotIn("每股收益", header.metric_data)

            # Security code is not rendered in the basic data bar.
            drawn_header_texts = []
            orig_draw_text = QPainter.drawText

            def record_header_text(painter, *args):
                if args and isinstance(args[-1], str):
                    drawn_header_texts.append(args[-1])
                return orig_draw_text(painter, *args)

            with patch.object(QPainter, "drawText", record_header_text):
                header.grab()
            self.assertNotIn(header.code_text, drawn_header_texts)

            # Left price area is non-interactive; only clicking the right metrics columns toggles extended data.
            left_pt = QPoint(12, header.height() // 2)
            right_pt = header.metrics_rect().center().toPoint()
            self.assertFalse(header.is_interactive_pos(left_pt))
            self.assertTrue(header.is_interactive_pos(right_pt))
            header._sync_hover_state(left_pt)
            self.assertEqual(header.cursor().shape(), Qt.ArrowCursor)
            self.assertEqual(header.toolTip(), "")
            rest_img = header.grab().toImage()
            header._sync_hover_state(right_pt)
            self.assertEqual(header.cursor().shape(), Qt.PointingHandCursor)
            self.assertEqual(header.toolTip(), "")
            hover_img = header.grab().toImage()
            self.assertNotEqual(rest_img, hover_img)
            header._sync_hover_state(None)

            # Chart axis font is slightly smaller than the widget's default font.
            self.assertLess(popup.chart._axis_font().pointSizeF() or popup.chart._axis_font().pixelSize(),
                            popup.chart.font().pointSizeF() or popup.chart.font().pixelSize())

            before_size, before_min = popup.size(), popup.minimumSize()
            QTest.mouseClick(header, Qt.LeftButton, pos=left_pt)
            self.app.processEvents()
            self.assertFalse(overlay.isVisible())
            self.assertFalse(header.expanded)

            QTest.mouseClick(header, Qt.LeftButton, pos=right_pt)
            self.app.processEvents()
            self.assertTrue(overlay.isVisible())
            self.assertTrue(header.expanded)
            self.assertEqual(popup.size(), before_size)
            self.assertEqual(popup.minimumSize(), before_min)
            self.assertTrue(popup.rect().contains(overlay.geometry()))
            metrics_box = header.metrics_rect()
            self.assertEqual(overlay.geometry().left(), header.geometry().left() + round(metrics_box.left()))
            self.assertEqual(overlay.geometry().width(), round(metrics_box.width()))
            self.assertEqual(overlay.column_count(), 3 if header.shows_ohl_column() else 2)
            self.assertGreater(overlay.geometry().top(), header.geometry().bottom())
            self.assertTrue(overlay.geometry().intersects(popup.chart.geometry())
                            or overlay.geometry().intersects(popup.ui.toolbar.geometry()))

            # Clicking left price area while extended overlay is visible does not interact or collapse it.
            QTest.mouseClick(header, Qt.LeftButton, pos=left_pt)
            self.app.processEvents()
            self.assertTrue(overlay.isVisible())

            # Fixed right-column width: resizing only expands the left-to-right gap until a 3rd OHL column fits.
            specs = header._column_specs()
            min_w = popup.minimumWidth()
            popup.resize(min_w, max(popup.minimumHeight(), 340))
            self.app.processEvents()
            if not header.shows_ohl_column():
                box_min = header.metrics_rect()
                self.assertEqual(len(header.visible_columns()), 2)
                self.assertEqual(len(overlay.active_metrics()), 14)
                mid_w = min(popup.maximumWidth(), int(specs["threshold_3col"] + 16) - 6)
                if mid_w > min_w:
                    popup.resize(mid_w, popup.height())
                    self.app.processEvents()
                    box_mid = header.metrics_rect()
                    self.assertFalse(header.shows_ohl_column())
                    self.assertAlmostEqual(box_mid.width(), box_min.width(), delta=0.5)
                    self.assertGreater(box_mid.left(), box_min.left())

            wide_3col_a = max(460, int(specs["threshold_3col"] + 24))
            wide_3col_b = min(popup.maximumWidth(), wide_3col_a + 100)
            popup.resize(wide_3col_a, max(popup.minimumHeight(), 340))
            self.app.processEvents()
            self.assertTrue(header.shows_ohl_column())
            self.assertEqual([col[0] for col in header.visible_columns()],
                             [BASIC_EXTRA_COLUMN, BASIC_LEFT_COLUMN, BASIC_RIGHT_COLUMN])
            self.assertEqual(len(overlay.active_metrics()), 11)
            self.assertEqual(len(overlay.active_metrics()) + sum(len(col[0]) for col in header.visible_columns()), 20)
            box_3a = header.metrics_rect()
            if wide_3col_b > wide_3col_a:
                popup.resize(wide_3col_b, popup.height())
                self.app.processEvents()
                box_3b = header.metrics_rect()
                self.assertAlmostEqual(box_3b.width(), box_3a.width(), delta=0.5)
                self.assertGreater(box_3b.left(), box_3a.left())

            # Responsive overlay matches the upper 2-column or 3-column metrics area in both themes.
            for theme in ("light", "dark"):
                window.set_view_options(color_mode=theme)
                for width in (popup.minimumWidth(), 460, 580):
                    popup.resize(width, max(popup.minimumHeight(), 340))
                    self.app.processEvents()
                    expected_cols = 3 if header.shows_ohl_column() else 2
                    box = header.metrics_rect()
                    self.assertEqual(overlay.column_count(), expected_cols)
                    self.assertEqual(overlay.geometry().width(), round(box.width()))
                    self.assertEqual(overlay.geometry().left(), header.geometry().left() + round(box.left()))
                    self.assertTrue(popup.rect().contains(header.geometry()))
                    self.assertTrue(popup.rect().contains(overlay.geometry()))
                    self.assertFalse(popup.grab().isNull())

            # Dragging on basic data moves popup without toggling extended overlay.
            bounds = popup.screen().availableGeometry()
            popup.move(bounds.topLeft() + QPoint(20, 20))
            original_pos = popup.pos()
            drag_start = header.mapTo(popup, header.metrics_rect().center().toPoint())
            handle = popup.windowHandle()
            QTest.mousePress(handle, Qt.LeftButton, pos=drag_start)
            QTest.mouseMove(handle, drag_start + QPoint(30, 20))
            QTest.mouseRelease(handle, Qt.LeftButton, pos=drag_start)
            self.app.processEvents()
            self.assertEqual(popup.pos(), original_pos + QPoint(30, 20))
            self.assertTrue(overlay.isVisible())

            # Escape collapses extended overlay before closing popup.
            QTest.keyClick(popup, Qt.Key_Escape)
            self.app.processEvents()
            self.assertFalse(overlay.isVisible())
            self.assertTrue(popup.isVisible())

            # Click right metrics to open, click chart to collapse.
            QTest.mouseClick(header, Qt.LeftButton, pos=header.metrics_rect().center().toPoint())
            self.app.processEvents()
            self.assertTrue(overlay.isVisible())
            QTest.mouseClick(popup.chart, Qt.LeftButton, pos=popup.chart.rect().bottomRight() - QPoint(6, 6))
            self.app.processEvents()
            self.assertFalse(overlay.isVisible())

            # Live quote update refreshes both basic and extended values and respects detail throttle.
            quote = window.quotes._latest_quotes["sh600000"]
            window.quotes._refresh_details()
            self.assertEqual(request.call_count, 1)
            clock[0] += timedelta(seconds=5)
            data = {**window.quotes._latest_quotes, "sh600000": {**quote, "current_price": 12, "time": "10:00:01"}}
            window.quotes.accept_result((True, data, None))
            self.assertEqual(header.metric_text("市盈（TTM）"), "3.00")
            self.assertEqual(overlay.metric_text("市盈（TTM）"), "3.00")
            self.assertEqual(header.metric_text("总市值"), "1200.00万")
            self.wait_until(lambda: not window.quotes._detail_busy)
            self.assertEqual(request.call_count, 2)
            self.assertEqual(request.call_args.args[1], details)

            # Entering overview auto-hides basic & extended details and clears detail subscription.
            QTest.mouseClick(header, Qt.LeftButton, pos=header.metrics_rect().center().toPoint())
            self.app.processEvents()
            self.assertTrue(overlay.isVisible())
            popup.overview_button.click()
            self.app.processEvents()
            self.assertTrue(header.isHidden())
            self.assertTrue(overlay.isHidden())
            self.assertFalse(popup.details_button.isEnabled())
            self.assertIsNone(window.quotes._detail_instrument)
            popup.overview_button.click()
            self.wait_ready(window)
            self.assertFalse(header.isHidden())
            self.assertTrue(overlay.isHidden())
            self.assertTrue(popup.details_button.isEnabled())

    def test_crosshair_axis_badges_render_rounded_and_sync_native_callback(self):
        from stockwidget.ui.controls.history_chart import render_crosshair_badge_image

        # QWidget.grab 只能取到 Qt 层。先检查普通绘制，再单独检查原生材质的标签回调。
        _, window = self.make_window(chart_enabled=True, chart_bg_blur=False)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        chart = popup.chart
        chart.resize(420, 240)
        chart.grab()  # Compute plot geometry.
        center = chart._plot.center()
        QTest.mouseMove(popup.windowHandle(), chart.mapTo(popup, center.toPoint()))
        self.app.processEvents()
        img = chart.grab().toImage()
        self.assertGreaterEqual(len(chart._last_crosshair_badges), 3)
        keys = [entry[0] for entry in chart._last_crosshair_badges]
        self.assertIn("cursor_left", keys)
        self.assertIn("time_bottom", keys)
        # Verify flat mode draws rounded corners (corner pixel of time badge differs from interior fill).
        time_entry = next(entry for entry in chart._last_crosshair_badges if entry[0] == "time_bottom")
        t_rect = time_entry[1]
        ratio = img.devicePixelRatio()
        corner = img.pixelColor(round(t_rect.left() * ratio), round(t_rect.top() * ratio))
        interior = img.pixelColor(round((t_rect.left() + 6) * ratio), round((t_rect.top() + 3) * ratio))
        self.assertNotEqual(corner, interior)

        # Native badge callback receives rounded badge descriptors and clears on leave.
        captured = []
        chart.set_native_crosshair_badges(True, captured.append)
        chart.grab()
        self.assertTrue(captured)
        self.assertGreaterEqual(len(captured[-1]), 3)
        badge_key, badge_rect, badge_text, badge_border, badge_font, badge_fg = captured[-1][0]
        pill_img = render_crosshair_badge_image(
            badge_rect, badge_text, badge_font, badge_fg, 2.0, border=badge_border, surface_mode="glass", dark=True
        )
        self.assertFalse(pill_img.isNull())
        self.assertEqual(pill_img.pixelColor(0, 0).alpha(), 0)
        QApplication.sendEvent(chart, QEvent(QEvent.Type.Leave))
        self.app.processEvents()
        self.assertEqual(captured[-1], ())
        chart.set_native_crosshair_badges(False, captured.append)

    def test_crosshair_replaces_intersecting_axis_text_until_pointer_leaves(self):
        _, window = self.make_window(chart_enabled=True, chart_bg_blur=False)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        chart = window.history.dialog.chart
        chart.set_native_crosshair_badges(True, lambda badges: None)
        draw_text = QPainter.drawText

        def ticks():
            rendered = []

            def record(painter, *args):
                if args and isinstance(args[0], QRectF):
                    rendered.append((QRectF(args[0]), args[-1]))
                return draw_text(painter, *args)

            with patch.object(QPainter, "drawText", record):
                chart.grab()
            return rendered

        chart.set_pointer(None)
        original = ticks()
        chart.set_pointer(chart._plot.topLeft() + QPointF(1, 3))
        remaining = ticks()
        reserved = [item[1] for item in chart._last_crosshair_badges]
        self.assertEqual(len(reserved), 3)
        self.assertGreaterEqual(len(original) - len(remaining), 3)
        self.assertTrue(remaining)
        self.assertFalse(any(rect.intersects(badge) for rect, _ in remaining for badge in reserved))
        QApplication.sendEvent(chart, QEvent(QEvent.Leave))
        self.assertEqual(ticks(), original)

    def test_feature_toggles_anchor_top_right_and_clamp_only_at_screen_edges(self):
        _, window = self.make_window(chart_enabled=True, chart_order_book_enabled=False, chart_details_enabled=False)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        bounds = popup.screen().availableGeometry()
        popup.resize(1, 1)
        self.app.processEvents()
        popup.save_size()
        base_min = popup.minimumSize()

        # Position away from left/bottom edges so leftward/downward expansion fits without clamping.
        popup.move(bounds.right() - base_min.width() - 40, bounds.top() + 40)
        self.app.processEvents()
        anchor = popup.geometry().topRight()
        btn_before = popup.order_book_button.mapToGlobal(popup.order_book_button.rect().center())

        # Enabling order book expands left & down while keeping top-right corner and buttons fixed.
        popup.order_book_button.click()
        self.app.processEvents()
        self.assertGreater(popup.width(), base_min.width())
        self.assertGreater(popup.height(), base_min.height())
        self.assertEqual(popup.geometry().topRight(), anchor)
        self.assertEqual(popup.order_book_button.mapToGlobal(popup.order_book_button.rect().center()), btn_before)

        # Disabling order book shrinks back right & up, keeping top-right corner fixed.
        popup.order_book_button.click()
        self.app.processEvents()
        self.assertEqual(popup.size(), base_min)
        self.assertEqual(popup.geometry().topRight(), anchor)
        self.assertEqual(popup.order_book_button.mapToGlobal(popup.order_book_button.rect().center()), btn_before)

        # Enabling details expands down only, keeping top-right corner and details button fixed.
        details_before = popup.details_button.mapToGlobal(popup.details_button.rect().center())
        popup.details_button.click()
        self.app.processEvents()
        self.assertEqual(popup.width(), base_min.width())
        self.assertGreater(popup.height(), base_min.height())
        self.assertEqual(popup.geometry().topRight(), anchor)
        self.assertEqual(popup.details_button.mapToGlobal(popup.details_button.rect().center()), details_before)

        # Disabling details shrinks back up with top-right fixed.
        popup.details_button.click()
        self.app.processEvents()
        self.assertEqual(popup.size(), base_min)
        self.assertEqual(popup.geometry().topRight(), anchor)

        # Near the left edge, expanding order book clamps inside screen instead of moving off-screen.
        popup.move(bounds.left() + 10, bounds.top() + 40)
        self.app.processEvents()
        popup.order_book_button.click()
        self.app.processEvents()
        self.assertTrue(bounds.contains(popup.geometry()))
        self.assertEqual(popup.geometry().left(), bounds.left())
        popup.order_book_button.click()
        self.app.processEvents()

        # Near the bottom edge, expanding details clamps inside screen instead of clipping below bottom.
        popup.move(bounds.right() - base_min.width() - 40, bounds.bottom() - base_min.height() + 1)
        self.app.processEvents()
        popup.details_button.click()
        self.app.processEvents()
        self.assertTrue(bounds.contains(popup.geometry()))
        self.assertEqual(popup.geometry().bottom(), bounds.bottom())

    def test_daily_detail_cache_and_selection_close_reject_late_activity(self):
        _, window = self.make_window(chart_enabled=True)
        presenter = window.quotes
        first, second = list(window.checked_codes.values())[:2]
        cache = window.history.cache
        clock = [cache.clock()]
        cache.clock = lambda: clock[0]
        saved_at, cache_generation = clock[0].timestamp(), cache.generation
        values = {"annual_profit": 2_000_000}
        with patch.object(presenter, "_detail_worker") as worker:
            presenter.set_detail_instrument(first)
            self.wait_until(lambda: worker.call_count == 1)
            generation = presenter._detail_generation
            presenter._accept_details((generation, first, "2026-09-30", values, {"inside_volume": 50}, saved_at, cache_generation))
            key = presenter._detail_key(first)
            clock[0] += timedelta(hours=2)
            presenter._refresh_details()
            self.wait_until(lambda: worker.call_count == 2)
            self.assertEqual(worker.call_args.args[3], values)
            presenter._accept_details((generation, first, "2026-09-30", values, {}, saved_at, cache_generation))
            self.assertEqual(presenter._fundamentals[key][1], saved_at)
            clock[0] += timedelta(days=1)
            presenter._refresh_details()
            self.wait_until(lambda: worker.call_count == 3)
            self.assertIsNone(worker.call_args.args[3])
            presenter.set_detail_instrument(second)
            presenter._accept_details((generation, first, "2026-09-30", {"annual_profit": 999}, {"inside_volume": 999}, saved_at, cache_generation))
            self.wait_until(lambda: worker.call_count == 4)
            self.assertEqual(presenter._fundamentals[key][0], values)
            self.assertNotIn("inside_volume", presenter.details_for(second))
            generation = presenter._detail_generation
            presenter.set_detail_instrument(None)
            presenter._accept_details((generation, second, "2026-09-30", {"annual_profit": 3}, {"inside_volume": 3}, saved_at, cache_generation))
            self.assertNotIn(presenter._detail_key(second), presenter._fundamentals)

    def test_activity_rejects_other_dates_and_older_provider_snapshots(self):
        _, window = self.make_window(chart_enabled=True)
        presenter, cache = window.quotes, window.history.cache
        instrument = next(iter(window.checked_codes.values()))
        with patch.object(presenter, "_detail_worker"):
            presenter.set_detail_instrument(instrument)
            stamp = cache.clock().timestamp()

            def accept(activity):
                presenter._accept_details((presenter._detail_generation, instrument, "2026-09-30",
                                           {}, activity, stamp, cache.generation))

            accept({"activity_date": "2026-09-29", "activity_timestamp": stamp - 86400, "inside_volume": 1000})
            self.assertNotIn("inside_volume", presenter.details_for(instrument))
            current = {"activity_date": "2026-09-30", "activity_timestamp": stamp,
                       "inside_volume": 1000, "outside_volume": 2000, "activity_volume": 3100}
            accept(current)
            self.assertEqual(presenter.details_for(instrument), current)
            accept({**current, "activity_timestamp": stamp - 1, "inside_volume": 9999})
            self.assertEqual(presenter.details_for(instrument), current)
            self.assertEqual(presenter.quote_for(instrument)["deals_vol"], 100)

    def test_financial_cache_uses_worker_and_keeps_live_values_when_database_is_busy(self):
        _, window = self.make_window(chart_enabled=True)
        presenter, cache = window.quotes, window.history.cache
        instrument = next(iter(window.checked_codes.values()))
        details = {"annual_profit": 100}
        workers = []
        actual_write = cache.write_fundamentals

        def write(*args, **kwargs):
            workers.append(threading.get_ident())
            return actual_write(*args, **kwargs)

        with (closing(sqlite3.connect(cache.database)) as db,
              patch("stockwidget.ui.floating.presenter.request_quote_details", return_value=(details, {})),
              patch.object(cache, "write_fundamentals", side_effect=write)):
            db.execute("BEGIN EXCLUSIVE")
            presenter.set_detail_instrument(instrument)
            self.wait_until(lambda: not presenter._detail_busy)
            self.assertEqual(presenter.details_for(instrument), details)
            self.assertEqual(len(workers), 1)
            self.assertNotEqual(workers[0], threading.get_ident())
        self.assertIsNone(cache.read_fundamentals(instrument))

    def test_late_financial_response_after_close_or_clear_never_writes_cache(self):
        _, window = self.make_window(chart_enabled=True)
        presenter, cache = window.quotes, window.history.cache
        instrument = next(iter(window.checked_codes.values()))
        for action in (lambda: presenter.set_detail_instrument(None), window.history.clear_cache):
            entered, resume = threading.Event(), threading.Event()
            self.addCleanup(resume.set)

            def delayed(*_, **kwargs):
                entered.set()
                resume.wait(3)
                return {"annual_profit": 100}, {}

            with patch("stockwidget.ui.floating.presenter.request_quote_details", side_effect=delayed):
                presenter.set_detail_instrument(instrument)
                self.assertTrue(entered.wait(2))
                action()
                resume.set()
                self.wait_until(lambda: not presenter._detail_busy)
                self.assertFalse(cache.database.exists())
                self.assertFalse(presenter.details_for(instrument))

    def test_reopening_reuses_daily_disk_financials_and_clearing_rejects_inflight_writes(self):
        _, window = self.make_window(chart_enabled=True)
        presenter, cache = window.quotes, window.history.cache
        instrument = next(iter(window.checked_codes.values()))
        details = {"annual_profit": 2_000_000, "total_shares": 1_000_000}
        with patch("stockwidget.ui.floating.presenter.request_quote_details", return_value=(details, {})) as request:
            presenter.set_detail_instrument(instrument)
            self.wait_until(lambda: not presenter._detail_busy)
            self.assertIsNone(request.call_args.args[1])
            presenter.clear_details()
            restarted = BarCache(cache.directory, clock=cache.clock)
            window.history.cache = restarted
            presenter.set_detail_instrument(instrument)
            self.wait_until(lambda: not presenter._detail_busy)
            self.assertEqual(request.call_args.args[1], details)
            self.assertEqual(request.call_count, 2)
        with patch.object(presenter, "_detail_worker") as worker:
            presenter._refresh_details()
            self.assertFalse(worker.called)
            restarted.clock = lambda: cache.clock() + timedelta(seconds=30)
            presenter._refresh_details()
            self.wait_until(lambda: worker.called)
            generation, cache_generation = presenter._detail_generation, restarted.generation
            self.assertTrue(window.history.clear_cache())
            presenter._accept_details((generation, instrument, "2026-09-30", details, {},
                                       restarted.clock().timestamp(), cache_generation))
            self.assertFalse(restarted.database.exists())
            self.assertFalse(presenter.details_for(instrument))

    def test_hover_readout_and_crosshair_leave_restore_latest_without_tooltip(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        popup.resize(560, 380)
        self.app.processEvents()
        chart = popup.chart
        latest = chart.bars[-1]
        selected = next(i for i, bar in enumerate(chart.bars) if bar.time.endswith("09:40:00"))
        bars = list(chart.bars)
        bars[selected] = replace(bars[selected], close=10.25, volume=300, amount=3000)
        chart.set_data(bars, "intraday", history.instrument, reference_price=9, now=history.cache.clock())
        self.app.processEvents()
        geometry = (popup.geometry(), chart.geometry(), popup.ui.chart_readout.geometry())
        baseline = chart.grab().toImage()
        point = QPointF(chart._plot.left() + chart._plot.width() * (chart._positions[selected] + .5) / len(chart._time_axis),
                        chart._plot.top() + chart._plot.height() * .31)
        event = QMouseEvent(QEvent.MouseMove, point, QPointF(chart.mapToGlobal(point.toPoint())), Qt.NoButton, Qt.NoButton, Qt.NoModifier)
        with patch("PySide6.QtWidgets.QToolTip.showText") as tooltip:
            self.app.sendEvent(chart, event)
            self.app.processEvents()
            tooltip.assert_not_called()
        self.assertEqual(chart._hover, selected)
        self.assertEqual((popup.geometry(), chart.geometry(), popup.ui.chart_readout.geometry()), geometry)
        document = QTextDocument()
        document.setHtml(popup.ui.chart_readout.text())
        self.assertEqual(document.toPlainText(), "价格 10.25 (+13.89%)  均 10.00  量 3")
        hovered = chart.grab().toImage()
        scale = hovered.devicePixelRatio()
        x, y = round(point.x() * scale), round(point.y() * scale)
        self.assertTrue(any(hovered.pixelColor(px, y) != baseline.pixelColor(px, y)
                            for px in range(round(chart._plot.left() * scale), round(chart._plot.right() * scale))))
        self.assertTrue(any(hovered.pixelColor(x, py) != baseline.pixelColor(x, py)
                            for py in range(round(chart._plot.top() * scale), round(chart._plot.bottom() * scale))))
        self.app.sendEvent(chart, QEvent(QEvent.Leave))
        document.setHtml(popup.ui.chart_readout.text())
        self.assertIn(f"价格 {chart._price(latest.close)}", document.toPlainText())
        self.assertIsNone(chart._cursor_pos)
        popup.set_view("daily")
        self.wait_ready(window)
        readout = popup.ui.chart_readout.text().splitlines()
        self.assertEqual(len(readout), 1)
        self.assertIn("量 ", readout[0])
        self.assertNotIn("均", "".join(readout))
        self.assertNotIn("MA5", readout[0])
        self.assertEqual(popup.ui.chart_readout.height(),
                         max(popup.status.height(), QFontMetrics(chart.axis_font(popup.font())).height() + 2))
        expected_latest_ma = chart.ma_values()
        for period in (5, 10, 20, 30, 60):
            self.assertEqual(getattr(popup.ui, f"cb_ma{period}").subtext(), expected_latest_ma[period])
        chart.grab()
        point = chart._plot.center()
        event = QMouseEvent(QEvent.MouseMove, point, QPointF(chart.mapToGlobal(point.toPoint())), Qt.NoButton, Qt.NoButton, Qt.NoModifier)
        self.app.sendEvent(chart, event)
        expected_hover_ma = chart.ma_values(chart._hover)
        for period in (5, 10, 20, 30, 60):
            self.assertEqual(getattr(popup.ui, f"cb_ma{period}").subtext(), expected_hover_ma[period])
        image = chart.grab().toImage()
        scale = image.devicePixelRatio()
        # Daily candles have only a left price scale, so no cropped percentage
        # badge may spill into the narrow right margin.
        self.assertEqual(image.pixelColor(round((chart.width() - 4) * scale), round(point.y() * scale)), chart.palette().base().color())

    def test_ratio_and_trade_direction_colors_follow_global_up_down_colors(self):
        _, window = self.make_window(chart_enabled=True, chart_details_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        header, overlay = popup.quote_header, popup.extended_details
        instrument = window.history.instrument
        quote = window.quotes.quote_for(instrument)
        text_color = header.palette().text().color()
        for ratio, expected_role, expected_color in (
            (2, COLOR_ROLE_UP, QColor("blue")),
            (.5, COLOR_ROLE_DOWN, QColor("orange")),
            (1, COLOR_ROLE_NEUTRAL, None),
        ):
            header.set_quote(instrument, quote, "cn", "blue", "orange", ratio,
                             {"inside_volume": 50, "outside_volume": 50})
            overlay.set_data(header.metric_data, "blue", "orange", neutral_color=window.neutral_color)
            self.assertEqual(overlay.metric_role("外盘"), COLOR_ROLE_UP)
            self.assertEqual(overlay.metric_role("内盘"), COLOR_ROLE_DOWN)
            self.assertEqual(overlay._role_color(overlay.metric_role("外盘"), text_color), QColor("blue"))
            self.assertEqual(overlay._role_color(overlay.metric_role("内盘"), text_color), QColor("orange"))
            self.assertEqual(header.metric_role("量比"), expected_role)
            if expected_color:
                self.assertEqual(header._role_color(header.metric_role("量比"), text_color), expected_color)
            else:
                self.assertNotIn(header._role_color(header.metric_role("量比"), text_color),
                                 (QColor("blue"), QColor("orange")))

    def test_zero_center_and_five_session_dates_are_centered_under_their_columns(self):
        from shiboken6 import delete
        chart = HistoryChart()
        try:
            chart.resize(740, 420)
            days = ("2026-10-22", "2026-10-23", "2026-10-26", "2026-10-27", "2026-10-28")
            bars = tuple(Bar(day + " " + time, 10, 12, 9, 11, 100, 1100)
                         for day in days for time in ("09:31:00", "09:32:00", "15:00:00"))
            chart.set_data(bars[-3:], "intraday", {"market": "sh", "type": "沪"}, reference_price=10,
                           now=datetime(2026, 10, 28, 2, tzinfo=timezone.utc))
            chart.grab()
            self.assertAlmostEqual(chart._reference_y, chart._plot.center().y())
            chart.set_data(bars, "five_day", {"market": "sh", "type": "沪"}, reference_price=10)
            chart.grab()
            labels = chart._time_labels()
            self.assertEqual([label for rect, label in labels], [day[5:] for day in days])
            for i, (rect, label) in enumerate(labels):
                self.assertAlmostEqual(rect.center().x(), chart._plot.left() + chart._plot.width() * (i + .5) / 5)
            point = QPointF(chart._plot.left() + chart._plot.width() * (chart._positions[0] + .5) / len(chart._time_axis),
                            chart._plot.center().y())
            event = QMouseEvent(QEvent.MouseMove, point, QPointF(chart.mapToGlobal(point.toPoint())),
                                Qt.NoButton, Qt.NoButton, Qt.NoModifier)
            self.app.sendEvent(chart, event)
            texts = []

            class Recorder(QPainter):
                def drawText(self, *args):
                    texts.append(args[-1])
                    return super().drawText(*args)

            with patch("stockwidget.ui.controls.history_chart.QPainter", Recorder):
                chart.grab()
            self.assertIn("10-22 09:35", texts)
            self.assertEqual(chart.readout_text(), "价格 11.00 (+10.00%)  均 11.00  量 2")
        finally:
            delete(chart)

    def test_panel_buttons_use_pin_highlight_for_selected_view_and_details_render(self):
        _, window = self.make_window(chart_enabled=True, chart_details_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        popup.pin_button.setChecked(True)
        popup.set_extended_details_visible(True)

        def top_pixel(button, y):
            image = button.grab().toImage()
            return image.pixelColor(image.width() // 2, round(y * image.devicePixelRatio()))

        for theme in ("light", "dark"):
            window.set_view_options(color_mode=theme)
            pin_outline = top_pixel(popup.pin_button, 1)
            self.assertEqual(pin_outline, accent_color())
            for selected in popup.view_buttons:
                popup.set_view(selected)
                self.wait_ready(window)
                for view, button in popup.view_buttons.items():
                    self.assertEqual(top_pixel(button, 1) == pin_outline, view == selected)
            close = top_pixel(popup.close_button, 3)
            self.assertGreater(close.red(), close.green())
            for button in (popup.volume_button, popup.order_book_button, popup.details_button,
                           popup.overview_button, popup.pin_button, popup.close_button):
                self.assertEqual(button.width(), button.height())
            self.assertFalse(popup.quote_header.grab().isNull())
            self.assertFalse(popup.extended_details.grab().isNull())

    def test_compact_toolbar_and_daily_ma_controls_save_preferences_without_refetch(self):
        settings, window = self.make_window(chart_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        popup.resize(300, 210)
        self.app.processEvents()
        self.assertEqual(popup.size(), popup.minimumSize())
        self.assertLess(popup.height(), 260)
        for button in popup.view_buttons.values():
            self.assertLessEqual(button.width(), button.fontMetrics().horizontalAdvance(button.text()) + 24)
        for control in popup.view_buttons.values():
            point = control.mapTo(popup, control.rect().bottomRight())
            self.assertTrue(popup.rect().contains(point))
            self.assertEqual(control.toolTip(), "")
        for button, tip in (
            (popup.ui.btn_previous, ""),
            (popup.ui.btn_next, ""),
            (popup.volume_button, "成交量"),
            (popup.order_book_button, "五档"),
            (popup.details_button, "显示数据"),
            (popup.overview_button, "大盘总览"),
            (popup.pin_button, "固定图表"),
            (popup.close_button, ""),
        ):
            self.assertTrue(button.isVisible())
            self.assertEqual(button.toolTip(), tip)
            self.assertTrue(popup.rect().contains(button.mapTo(popup, button.rect().bottomRight())))
        self.assertTrue(popup.ui.ma_row.isHidden())
        popup.set_view("daily")
        self.wait_ready(window)
        self.assertTrue(popup.ui.ma_row.isVisible())
        self.assertFalse(popup.order_book_button.isEnabled())
        calls = window.history.cache.get.call_count
        expected_ma = popup.chart.ma_values()
        axis_font = popup.chart.axis_font(popup.font())
        for period, color in zip((5, 10, 20, 30, 60), MA_COLORS):
            control = getattr(popup.ui, f"cb_ma{period}")
            self.assertTrue(control.isCheckable())
            self.assertEqual(control.subtext(), expected_ma[period])
            self.assertEqual(control.palette().buttonText().color(), popup.palette().buttonText().color())
            self.assertEqual(control.subtext_color(), QColor(color))
            self.assertEqual(control.font(), axis_font)
            self.assertEqual(control._subtext_font(), axis_font)
            self.assertIsNotNone(control.indicator_dot_rect())
        # Checked MA buttons render the colored dot before MAxx without an accent outer border.
        cb_ma5 = popup.ui.cb_ma5
        ma5_img = cb_ma5.grab().toImage()
        dpr = cb_ma5.devicePixelRatioF() or 1.0
        dot_center = cb_ma5.indicator_dot_rect().center()
        dot_px = ma5_img.pixelColor(round(dot_center.x() * dpr), round(dot_center.y() * dpr))
        expected_ma5 = QColor(MA_COLORS[0])
        self.assertLess(abs(dot_px.red() - expected_ma5.red()), 25)
        self.assertLess(abs(dot_px.green() - expected_ma5.green()), 25)
        self.assertLess(abs(dot_px.blue() - expected_ma5.blue()), 25)
        from stockwidget.ui.controls.style import accent_color
        self.assertNotEqual(ma5_img.pixelColor(ma5_img.width() // 2, 0), accent_color())
        self.assertNotEqual(ma5_img.pixelColor(ma5_img.width() // 2, 1), accent_color())
        # Clicking the MA value area below the label toggles the button as one unit.
        cb_ma60 = popup.ui.cb_ma60
        self.assertTrue(cb_ma60.isChecked())
        QTest.mouseClick(cb_ma60, Qt.LeftButton, pos=cb_ma60._subtext_rect().center())
        self.assertFalse(cb_ma60.isChecked())
        self.assertIsNone(cb_ma60.indicator_dot_rect())
        self.assertNotIn(60, popup.chart.periods)
        self.assertEqual(cb_ma60.subtext(), expected_ma[60])
        self.assertEqual(cb_ma60.palette().buttonText().color(), popup.palette().buttonText().color())
        self.assertEqual(cb_ma60.subtext_color(), QColor(MA_COLORS[4]))
        # Footer readout font matches the chart axis font across intraday, 5-day, and daily views.
        popup.resize(max(popup.width(), 560), max(popup.height(), 360))
        self.qt_app.processEvents()
        for view in ("daily", "intraday", "five_day"):
            popup.set_view(view)
            self.wait_ready(window)
            self.assertEqual(popup.ui.chart_readout.font(), popup.chart.axis_font(popup.font()))
        popup.set_view("daily")
        self.wait_ready(window)
        popup.ui.cb_ma60.setChecked(False)
        popup.set_average_enabled(False)
        self.assertTrue(popup.ui.ma_row.isHidden())
        self.assertEqual(popup.chart.periods, set())
        popup.set_average_enabled(True)
        self.assertEqual(popup.chart.periods, {5, 10, 20, 30})
        self.assertTrue(popup.ui.ma_row.isVisible())
        for period, color in zip((5, 10, 20, 30, 60), MA_COLORS):
            control = getattr(popup.ui, f"cb_ma{period}")
            self.assertEqual(control.palette().buttonText().color(), popup.palette().buttonText().color())
            self.assertEqual(control.subtext_color(), QColor(color))
            self.assertEqual(control.subtext(), expected_ma[period])
        popup.volume_button.setChecked(False)
        self.assertFalse(window.current_config()["chart_volume_enabled"])
        self.assertEqual(window.history.cache.get.call_count, calls)
        self.assertEqual(popup.order_book.toolTip(), "")
        self.assertFalse(hasattr(settings.ui, "cb_chart_ma5"))

    def test_escape_cancels_a_border_resize_then_closes_popup(self):
        _, window = self.make_window(chart_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        original = popup.geometry()
        start = QPoint(2, 2)
        QTest.mousePress(popup, Qt.LeftButton, pos=start)
        QTest.mouseMove(popup, start - QPoint(20, 20))
        self.assertNotEqual(popup.geometry(), original)
        QTest.keyClick(popup, Qt.Key_Escape)
        self.assertTrue(popup.isVisible())
        self.assertEqual(popup.geometry(), original)
        QTest.mouseRelease(popup, Qt.LeftButton, pos=start)
        QTest.keyClick(popup, Qt.Key_Escape)
        self.assertFalse(popup.isVisible())

    def test_drag_resize_remembers_popup_size_and_quotes_do_not_reset_geometry(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        before = popup.size()
        corner = QPoint(popup.width() - 3, popup.height() - 3)
        QTest.mousePress(popup, Qt.LeftButton, pos=corner)
        QTest.mouseMove(popup, corner + QPoint(55, 45))
        QTest.mouseRelease(popup, Qt.LeftButton, pos=corner + QPoint(55, 45))
        self.assertEqual(popup.width(), before.width() + 55)
        self.assertEqual(popup.height(), before.height() + 45)
        saved = [popup.width(), popup.height()]
        self.assertEqual(window.current_config()["chart_popup_size"], saved)
        geometry = popup.geometry()
        history._quotes_updated()
        self.assertEqual(popup.geometry(), geometry)
        popup.close()
        history.open_row("float", 1)
        self.assertEqual([history.dialog.width(), history.dialog.height()], saved)

    def test_sizes_are_bounded_and_order_book_fits_at_minimum_size(self):
        dialog, window = self.make_window(chart_enabled=True, chart_popup_size=[16000, 16000])
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        bounds = self.app.primaryScreen().availableGeometry()
        self.assertTrue(bounds.contains(popup.geometry()))
        popup.resize(1, 1)
        self.assertEqual(popup.size(), popup.minimumSize())
        popup.order_book_button.setChecked(True)
        self.app.processEvents()
        self.assertFalse(popup.order_book.isHidden())
        self.assertTrue(popup.rect().contains(popup.order_book.geometry()))
        self.assertGreaterEqual((popup.order_book.height() - 12) / 11, popup.order_book.fontMetrics().height())
        self.assertTrue(popup.rect().contains(popup.chart.geometry()))
        # Left toolbar + chart + readout span the exact same vertical range as the right order book.
        self.assertEqual(popup.ui.toolbar.geometry().top(), popup.order_book.geometry().top())
        self.assertEqual(popup.ui.chart_readout.geometry().bottom(), popup.order_book.geometry().bottom())
        self.assertLess(popup.ui.toolbar.geometry().bottom(), popup.chart.geometry().top())
        self.assertLess(popup.chart.geometry().bottom(), popup.ui.chart_readout.geometry().top())
        self.assertLess(popup.ui.toolbar.geometry().right(), popup.order_book.geometry().left())
        self.assertLess(popup.chart.geometry().right(), popup.order_book.geometry().left())
        self.assertLess(popup.ui.chart_readout.geometry().right(), popup.order_book.geometry().left())
        self.assertLess(popup.minimumHeight(), 300)
        self.assertGreaterEqual(popup.chart.width(), 200)
        popup.details_button.setChecked(True)
        self.app.processEvents()
        self.assertTrue(popup.rect().contains(popup.quote_header.geometry()))
        self.assertLess(popup.quote_header.geometry().bottom(), popup.order_book.geometry().top())
        self.assertEqual(popup.ui.toolbar.geometry().top(), popup.order_book.geometry().top())
        popup.set_view("five_day")
        self.wait_ready(window)
        self.assertTrue(popup.order_book.isHidden())
        popup.set_view("daily")
        self.wait_ready(window)
        self.assertTrue(popup.order_book.isHidden())
        popup.set_view("intraday")
        self.wait_ready(window)
        self.assertFalse(popup.order_book.isHidden())
        self.assertTrue(window.current_config()["chart_order_book_enabled"])

    def test_details_toggle_keeps_inflight_result_and_uses_one_worker(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        with patch.object(history, "_start") as start:
            history.open_row("float", 0)
            request = start.call_args.args[0]
            history._busy = True
            popup = history.dialog
            popup.details_button.click()
            self.assertTrue(popup.isVisible())
            self.assertFalse(popup.quote_header.isHidden())
            start.assert_called_once()
            self.assertEqual(history._generation, request[0])
            history._accept((*request, BarResult(sample_bars(), "sina")))
            self.assertTrue(popup.chart.bars)
            self.assertEqual(start.call_count, 2)  # Existing worker finishes before daily details bootstrap.
            popup.close()
            self.assertFalse(popup.isVisible())

    def test_quote_header_and_depth_refresh_without_new_quote_requests(self):
        _, window = self.make_window(chart_enabled=True, chart_order_book_enabled=True, chart_details_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        self.assertFalse(popup.quote_header.isHidden())
        values = dict(window.quotes._latest_quotes)
        values["sh600000"] = {**values["sh600000"], "time": "10:00:01", "current_price": 12,
                              "high_price": 13, "deals_vol": 6000, "deals_amt": 66000,
                              "purchaser_price": [11.9, 11.8, 11.7, 11.6, 11.5],
                              "purchaser_vol": [100, 200, 300, 400, 500],
                              "seller_price": [12.1, 12.2, 12.3, 12.4, 12.5],
                              "seller_vol": [200, 400, 600, 800, 1000]}
        with patch("stockwidget.ui.floating.presenter.fetch_quote_result") as request:
            window.quotes.accept_result((True, values, None))
            self.app.processEvents()
            request.assert_not_called()
        header, overlay, book = popup.quote_header, popup.extended_details, popup.order_book
        self.assertIn("标的0", popup.title.text())
        self.assertEqual(header.metric_text("现价"), "12.00")
        self.assertEqual(header.metric_text("涨跌"), "+3.00")
        self.assertEqual(header.metric_text("涨幅"), "+33.33%")
        self.assertEqual(header.metric_text("最高价"), "13.00")
        self.assertEqual(header.metric_text("最低价"), "8.00")
        self.assertEqual(header.metric_text("开盘价"), "10.00")
        self.assertEqual(overlay.metric_text("成交量"), "60")
        self.assertEqual(overlay.metric_text("均价"), "11.00")
        self.assertNotEqual(header.metric_text("量比"), "—")
        self.assertEqual([row[0] for row in book.rows], ["卖5", "卖4", "卖3", "卖2", "卖1", "买1", "买2", "买3", "买4", "买5"])
        self.assertEqual(book.rows[0][1:3], ("12.50", "10"))
        self.assertEqual(book.rows[5][1:3], ("11.90", "1"))
        self.assertAlmostEqual(book.buy_fraction, 1 / 3)
        daily = history._series_for(history.instrument, "daily")
        daily.result = replace(daily.result, stale=True)
        history._update_details()
        self.assertEqual(header.metric_text("量比"), "—")
        values["sh600000"] = {**values["sh600000"], "time": "10:00:02", "current_price": 0,
                              "purchaser_price": [11] * 5, "seller_price": [11] * 5}
        window.quotes.accept_result((True, values, None))
        self.assertEqual(header.metric_text("现价"), "11.00")
        self.assertEqual(header.metric_text("涨跌"), "+2.00")

    def test_indicator_uses_fixed_buy_red_sell_green_and_missing_quotes_clear_depth(self):
        _, window = self.make_window(chart_enabled=True, chart_order_book_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        book = window.history.dialog.order_book
        instrument = window.history.instrument
        quote = {"purchaser_price": [10] * 5, "seller_price": [11] * 5,
                 "purchaser_vol": [100] * 5, "seller_vol": [300] * 5, "prev_close": 10}
        book.set_quote(instrument, quote, "cn", QColor("blue"), QColor("yellow"))
        image = book.grab().toImage()
        y = round(6 + (book.height() - 12) / 11 * 5.5)
        scale = image.devicePixelRatio()
        self.assertEqual(image.pixelColor(round(15 * scale), round(y * scale)), DEFAULT_UP_COLOR)
        self.assertEqual(image.pixelColor(round((book.width() - 15) * scale), round(y * scale)), DEFAULT_DOWN_COLOR)
        self.assertAlmostEqual(book.buy_fraction, .25)
        self.assertNotIn("%", book.toolTip())
        book.set_quote({**instrument, "market": "hk", "type": "指"}, quote, "cn", "red", "green")
        self.assertFalse(book.breadth_mode)
        self.assertIsNone(book.buy_fraction)
        self.assertEqual(len(book.rows), 10)
        self.assertTrue(all(row[1:3] == ("—", "—") for row in book.rows))
        book.set_quote(instrument, None, "cn", "red", "green")
        self.assertIsNone(book.buy_fraction)
        self.assertTrue(all(row[1:3] == ("—", "—") for row in book.rows))

    def test_minute_crosshair_switches_between_pointer_and_actual_price_without_moving_popup(self):
        _, window = self.make_window(chart_enabled=True, chart_sync_opacity=False, chart_bg_blur=False,
                                     chart_bg_alpha_pct=35, bg={"r": 12, "g": 23, "b": 34, "a": 90},
                                     fg="#ffffff")
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        popup.resize(520, 340)
        self.app.processEvents()
        chart = popup.chart
        selected = next(i for i, bar in enumerate(chart.bars) if bar.time.endswith("09:40:00"))
        bars = list(chart.bars)
        bars[selected] = replace(bars[selected], close=11.0, volume=300, amount=3300)
        for view in ("intraday", "five_day"):
            with self.subTest(view=view):
                chart.set_data(bars, view, window.history.instrument, reference_price=10,
                               now=window.history.cache.clock())
                self.app.processEvents()
                chart.grab()
                low, high = chart.price_range()
                target = next(i for i, bar in enumerate(chart.bars) if abs(bar.close - 11.0) < 1e-6)
                step = chart._plot.width() / len(chart._time_axis)
                x = chart._plot.left() + step * (chart._positions[target] + .5)
                tracked_y = chart._plot.bottom() - (11.0 - low) / (high - low) * chart._plot.height()
                cursor_y = tracked_y + 4
                point = QPointF(x, cursor_y)
                event = QMouseEvent(QEvent.MouseMove, point, QPointF(chart.mapToGlobal(point.toPoint())),
                                    Qt.NoButton, Qt.NoButton, Qt.NoModifier)
                self.app.sendEvent(chart, event)
                self.app.processEvents()

                drawn_lines = []
                orig_draw_line = QPainter.drawLine

                def record_line(painter, *args):
                    if len(args) == 2 and isinstance(args[0], QPointF) and isinstance(args[1], QPointF):
                        if painter.pen().style() == Qt.DashLine:
                            drawn_lines.append((args[0], args[1]))
                    return orig_draw_line(painter, *args)

                def capture(expected_y, expected_key):
                    drawn_lines.clear()
                    with patch.object(QPainter, "drawLine", record_line):
                        image = chart.grab().toImage()
                    badges = {key: (rect, text) for key, rect, text, *_ in chart._last_crosshair_badges}
                    self.assertTrue(any(abs(p1.x() - p2.x()) < .1 for p1, p2 in drawn_lines))
                    horizontal = [p1.y() for p1, p2 in drawn_lines if abs(p1.y() - p2.y()) < .1]
                    self.assertEqual(len(horizontal), 1)
                    self.assertAlmostEqual(horizontal[0], expected_y, delta=.6)
                    self.assertEqual(set(badges), {expected_key + "_left", expected_key + "_right", "time_bottom"})
                    rect, text = badges[expected_key + "_left"]
                    self.assertAlmostEqual(rect.center().y(), expected_y, delta=.6)
                    scale = image.devicePixelRatio()
                    self.assertEqual(image.pixelColor(round((rect.left() + 4) * scale),
                                                      round(rect.center().y() * scale)).alpha(), 255)
                    return text

                before = popup.geometry()
                self.assertNotEqual(capture(cursor_y, "cursor"), "11.00")
                QTest.mousePress(chart, Qt.LeftButton, pos=point.toPoint())
                self.assertEqual(capture(tracked_y, "tracked"), "11.00")
                volume = QPointF(x, chart._volume_plot.center().y()).toPoint()
                QTest.mouseMove(chart, volume)
                self.assertEqual(capture(tracked_y, "tracked"), "11.00")
                missing = chart._plot.center().toPoint()
                QTest.mouseMove(chart, missing)
                self.assertIsNone(chart._hover)
                latest = chart.bars[-1].close
                latest_y = chart._plot.bottom() - (latest - low) / (high - low) * chart._plot.height()
                self.assertEqual(capture(latest_y, "tracked"), chart._price(latest))
                self.assertIn(f"最新 {chart._price(latest)}", popup.ui.chart_readout.text())
                self.assertIn(chart._time_axis[chart._hover_slot][11:16], chart._last_crosshair_badges[-1][2])
                QTest.mouseRelease(chart, Qt.LeftButton, pos=missing)
                capture(missing.y(), "cursor")
                self.assertNotIn("最新", popup.ui.chart_readout.text())
                QTest.mousePress(chart, Qt.LeftButton, pos=missing)
                self.assertEqual(capture(latest_y, "tracked"), chart._price(latest))
                QTest.mouseMove(chart, point.toPoint())
                self.assertEqual(capture(tracked_y, "tracked"), "11.00")
                QTest.mouseRelease(chart, Qt.LeftButton, pos=point.toPoint())
                capture(point.toPoint().y(), "cursor")
                self.assertEqual(popup.geometry(), before)
                QTest.mousePress(chart, Qt.LeftButton, pos=point.toPoint())
                QTest.keyClick(chart, Qt.Key_Escape)
                QTest.mouseRelease(chart, Qt.LeftButton, pos=point.toPoint())
                self.assertTrue(popup.isVisible())
                self.assertFalse(chart._tracking_price)
                self.assertIsNone(popup._gesture)

    def test_daily_crosshair_snaps_vertical_line_to_nearest_candle_center(self):
        _, window = self.make_window(chart_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        popup.set_view("daily")
        self.wait_ready(window)
        popup.resize(520, 340)
        self.app.processEvents()
        chart = popup.chart
        chart.grab()
        step = chart._plot.width() / len(chart._time_axis)
        target = 10
        center_x = chart._daily_centers[target]
        offset_x = center_x - step * .35
        point = QPointF(offset_x, chart._plot.center().y())
        event = QMouseEvent(QEvent.MouseMove, point, QPointF(chart.mapToGlobal(point.toPoint())),
                            Qt.NoButton, Qt.NoButton, Qt.NoModifier)
        self.app.sendEvent(chart, event)
        self.app.processEvents()

        dashed_lines = []
        orig_draw_line = QPainter.drawLine

        def record_line(painter, *args):
            if len(args) == 2 and isinstance(args[0], QPointF) and isinstance(args[1], QPointF):
                if painter.pen().style() == Qt.DashLine:
                    dashed_lines.append((args[0], args[1]))
            return orig_draw_line(painter, *args)

        with patch.object(QPainter, "drawLine", record_line):
            chart.grab()

        vertical_xs = [p1.x() for p1, p2 in dashed_lines if abs(p1.x() - p2.x()) < .1]
        horizontal_ys = [p1.y() for p1, p2 in dashed_lines if abs(p1.y() - p2.y()) < .1]
        self.assertGreaterEqual(len(vertical_xs), 1)
        for x in vertical_xs:
            self.assertAlmostEqual(x, center_x, delta=.1)
            self.assertGreater(abs(x - offset_x), 1.0)
        self.assertEqual(len(horizontal_ys), 1)
        self.assertAlmostEqual(horizontal_ys[0], point.y(), delta=.1)

    def test_daily_candles_and_volume_bars_use_hollow_bullish_style_and_uniform_gaps(self):
        from itertools import groupby

        bars = []
        for i in range(30):
            day = (datetime(2026, 8, 1) + timedelta(days=i)).strftime("%Y-%m-%d")
            if i == 15:
                # Flat bullish doji (open == close) with upper and lower wicks.
                bars.append(Bar(day, 15.0, 17.0, 13.0, 15.0, 1000))
            elif i % 2 == 0:
                # Bullish candle (open < close) with upper and lower wicks.
                bars.append(Bar(day, 12.0, 19.0, 10.0, 17.0, 1000))
            else:
                # Bearish candle (open > close).
                bars.append(Bar(day, 17.0, 19.0, 10.0, 12.0, 1000))

        chart = HistoryChart()
        chart.up_color = QColor("#e53935")
        chart.down_color = QColor("#1e8e3e")
        chart.set_options([], False, True)
        chart.set_data(bars, "daily", {"market": "sh", "type": "沪"})
        try:
            for width in (310, 410, 480, 520, 740, 999):
                with self.subTest(width=width):
                    chart.resize(width, 320)
                    image = chart.grab().toImage()
                    ratio = image.devicePixelRatio()
                    stroke, bar_w, lefts = chart._daily_slot_layout(chart._plot, len(bars), ratio)
                    base_bg = chart.palette().color(chart.palette().ColorRole.Base)
                    # Verify daily volume bar widths and gaps are completely uniform.
                    vol_rect = chart._volume_plot
                    vol_mid_y = round(vol_rect.center().y() * ratio)
                    scan_start = lefts[0]
                    scan_stop = lefts[-1] + bar_w
                    bar_mask = [False] * (scan_stop - scan_start)
                    for idx in range(len(bars)):
                        local_left = lefts[idx] - scan_start
                        for dx in range(bar_w):
                            px_color = image.pixelColor(lefts[idx] + dx, vol_mid_y)
                            expected = chart.up_color if bars[idx].close >= bars[idx].open else chart.down_color
                            if dx < stroke or dx >= bar_w - stroke:
                                self.assertEqual(px_color, expected)
                            elif bars[idx].close >= bars[idx].open and bar_w > 2 * stroke:
                                self.assertEqual(px_color, base_bg)
                            else:
                                self.assertEqual(px_color, expected)
                            bar_mask[local_left + dx] = True
                    # Verify every gap pixel between adjacent daily volume bars is empty and equal length.
                    gaps = []
                    for idx in range(len(bars) - 1):
                        gap_start = lefts[idx] + bar_w
                        gap_end = lefts[idx + 1]
                        gaps.append(gap_end - gap_start)
                        for gx in range(gap_start, gap_end):
                            self.assertEqual(image.pixelColor(gx, vol_mid_y), base_bg)
                    self.assertEqual(len(set(gaps)), 1)
                    self.assertGreater(bar_w, 2 * stroke)
                    self.assertGreater(bar_w, gaps[0])

            # Inspect hollow bullish candle vs solid bearish candle & wick separation on clear canvas.
            chart.resize(620, 360)
            image = chart.grab().toImage()
            ratio = image.devicePixelRatio()
            stroke, bar_w, lefts = chart._daily_slot_layout(chart._plot, len(bars), ratio)
            base_bg = chart.palette().color(chart.palette().ColorRole.Base)
            low, high = chart.price_range()
            y_px = lambda price: round((chart._plot.bottom() - (price - low) / (high - low) * chart._plot.height()) * ratio)
            mid_body_y = y_px(15.5)  # Inside [12, 17] body, clear of the horizontal 50% grid line at 14.5.
            # Bullish bar 0: outline is up_color, interior center (including wick x) is hollow base_bg,
            # while upper wick (between high=19 and close=17) and lower wick (between open=12 and low=10) are up_color.
            wick_x0 = lefts[0] + (bar_w - stroke) // 2
            self.assertEqual(image.pixelColor(lefts[0], mid_body_y), chart.up_color)
            self.assertEqual(image.pixelColor(lefts[0] + bar_w - 1, mid_body_y), chart.up_color)
            self.assertEqual(image.pixelColor(wick_x0, mid_body_y), base_bg)
            self.assertEqual(image.pixelColor(wick_x0, (y_px(19.0) + y_px(17.0)) // 2), chart.up_color)
            self.assertEqual(image.pixelColor(wick_x0, (y_px(12.0) + y_px(10.0)) // 2), chart.up_color)
            # Bearish bar 1: solid down_color interior.
            wick_x1 = lefts[1] + (bar_w - stroke) // 2
            self.assertEqual(image.pixelColor(wick_x1, mid_body_y), chart.down_color)
            # Flat bullish doji bar 15: crisp horizontal bar at open == close == 15.0 plus upper/lower wicks.
            doji_y = y_px(15.0)
            wick_x15 = lefts[15] + (bar_w - stroke) // 2
            self.assertEqual(image.pixelColor(lefts[15], doji_y), chart.up_color)
            self.assertEqual(image.pixelColor(lefts[15] + bar_w - 1, doji_y), chart.up_color)
            self.assertEqual(image.pixelColor(wick_x15, (y_px(17.0) + y_px(15.0)) // 2), chart.up_color)
            self.assertEqual(image.pixelColor(wick_x15, (y_px(15.0) + y_px(13.0)) // 2), chart.up_color)
        finally:
            chart.deleteLater()

    def test_basic_header_draws_no_expand_chevron(self):
        _, window = self.make_window(chart_enabled=True, chart_details_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        header = window.history.dialog.quote_header
        specs = header._column_specs()
        self.assertEqual(specs["pad_l"], specs["pad_r"])
        self.assertNotIn("chevron_w", specs)
        self.assertNotIn("chevron_gap", specs)
        for expanded in (False, True):
            header.set_expanded(expanded)
            image = header.grab().toImage()
            ratio = image.devicePixelRatio()
            metrics_box = header.metrics_rect()
            pad_start = round((metrics_box.right() - specs["pad_r"] + 1.5) * ratio)
            pad_stop = round((metrics_box.right() - 1.0) * ratio)
            mid_y = round(metrics_box.center().y() * ratio)
            # Right padding edge should have uniform background/tint with no chevron stroke.
            samples = {image.pixelColor(x, mid_y).rgba() for x in range(pad_start, max(pad_start + 1, pad_stop))}
            self.assertEqual(len(samples), 1)

    def test_chart_popup_in_window_shortcuts_trigger_all_actions_and_respect_modes(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        popup.activateWindow()
        self.app.processEvents()
        first_code = history.instrument["code"]

        # Stock navigation shortcuts work even when a top button has focus.
        popup.volume_button.setFocus()
        self.app.processEvents()
        QTest.keyClick(popup.volume_button, Qt.Key_Right)
        self.wait_ready(window)
        second_code = history.instrument["code"]
        self.assertNotEqual(second_code, first_code)
        QTest.keyClick(popup, Qt.Key_Left)
        self.wait_ready(window)
        self.assertEqual(history.instrument["code"], first_code)

        # View selection shortcuts (including numpad digits).
        QTest.keyClick(popup, Qt.Key_2)
        self.wait_ready(window)
        self.assertEqual(popup.view, "five_day")
        # Order book button is disabled in 5-day view, so 'B' is ignored.
        QTest.keyClick(popup, Qt.Key_B)
        self.app.processEvents()
        self.assertFalse(popup.order_book_button.isChecked())
        QTest.keyClick(popup, Qt.Key_3, Qt.KeypadModifier)
        self.wait_ready(window)
        self.assertEqual(popup.view, "daily")
        QTest.keyClick(popup, Qt.Key_1)
        self.wait_ready(window)
        self.assertEqual(popup.view, "intraday")

        # Top-right toggles: volume, order_book, details, overview, pin.
        self.assertTrue(popup.volume_button.isChecked())
        QTest.keyClick(popup, Qt.Key_V)
        self.app.processEvents()
        self.assertFalse(popup.volume_button.isChecked())
        QTest.keyClick(popup, Qt.Key_V)
        self.app.processEvents()
        self.assertTrue(popup.volume_button.isChecked())

        QTest.keyClick(popup, Qt.Key_B)
        self.app.processEvents()
        self.assertTrue(popup.order_book_button.isChecked())
        QTest.keyClick(popup, Qt.Key_B)
        self.app.processEvents()
        self.assertFalse(popup.order_book_button.isChecked())

        QTest.keyClick(popup, Qt.Key_D)
        self.app.processEvents()
        self.assertTrue(popup.details_button.isChecked())
        self.assertFalse(popup.quote_header.isHidden())

        QTest.keyClick(popup, Qt.Key_M)
        self.app.processEvents()
        self.assertTrue(popup.overview_mode)
        # In overview mode, stock/view/details shortcuts are ignored while volume & breadth still work.
        QTest.keyClick(popup, Qt.Key_Right)
        QTest.keyClick(popup, Qt.Key_3)
        QTest.keyClick(popup, Qt.Key_D)
        self.app.processEvents()
        self.assertTrue(popup.overview_mode)
        self.assertEqual(history.instrument["code"], first_code)
        self.assertEqual(popup.view, "intraday")
        self.assertTrue(popup.details_button.isChecked())
        QTest.keyClick(popup, Qt.Key_B)
        self.app.processEvents()
        self.assertTrue(popup.order_book_button.isChecked())
        QTest.keyClick(popup, Qt.Key_M)
        self.wait_ready(window)
        self.assertFalse(popup.overview_mode)

        # Custom shortcut edits apply live to an already-open popup.
        window.update_chart_shortcut("volume", "Ctrl+Shift+V")
        self.app.processEvents()
        QTest.keyClick(popup, Qt.Key_V)
        self.app.processEvents()
        self.assertTrue(popup.volume_button.isChecked())
        QTest.keyClick(popup, Qt.Key_V, Qt.ControlModifier | Qt.ShiftModifier)
        self.app.processEvents()
        self.assertFalse(popup.volume_button.isChecked())

        # Pin and close shortcuts (close works even when pinned, unless disabled).
        QTest.keyClick(popup, Qt.Key_P)
        self.app.processEvents()
        self.assertTrue(popup.pin_button.isChecked())
        # Keys sent to the main quote window do not fire chart in-window shortcuts.
        window.activateWindow()
        window.setFocus()
        self.app.processEvents()
        QTest.keyClick(window, Qt.Key_X)
        self.app.processEvents()
        self.assertTrue(popup.isVisible())
        popup.activateWindow()
        self.app.processEvents()
        window.set_chart_shortcut_enabled("close", False)
        self.app.processEvents()
        QTest.keyClick(popup, Qt.Key_X)
        self.app.processEvents()
        self.assertTrue(popup.isVisible())
        window.set_chart_shortcut_enabled("close", True)
        self.app.processEvents()
        QTest.keyClick(popup, Qt.Key_X)
        self.app.processEvents()
        self.assertFalse(popup.isVisible())

    def test_open_chart_hotkey_remembers_last_stock_and_click_overrides(self):
        self.enterContext(patch("stockwidget.ui.floating.widget.hotkeys_supported", return_value=True))
        _, window = self.make_window(chart_enabled=True, hotkey_chart_close_enabled=True)
        self.assertNotIn("hotkey_chart_open", window.current_config())
        callbacks = dict(call.args for call in window._hotkeys.register.call_args_list)
        toggle_chart = callbacks["Ctrl+Alt+X"]
        history = window.history

        # Before any chart was opened, hotkey opens the first checked stock.
        toggle_chart()
        self.wait_ready(window)
        popup = history.dialog
        self.assertTrue(popup.isVisible())
        self.assertEqual(history.instrument["code"], "600000")

        # Navigate to stock 2, close chart with the same toggle hotkey, then reopen -> restores stock 2.
        popup.ui.btn_next.click()
        self.wait_ready(window)
        popup.ui.btn_next.click()
        self.wait_ready(window)
        self.assertEqual(history.instrument["code"], "600002")
        toggle_chart()
        self.app.processEvents()
        self.assertFalse(popup.isVisible())
        self.assertEqual(window.current_config()["chart_last_instrument"], {"market": "sh", "code": "600002"})

        toggle_chart()
        self.wait_ready(window)
        self.assertTrue(popup.isVisible())
        self.assertEqual(history.instrument["code"], "600002")

        # Clicking a different row in the main float opens that clicked row and updates memory.
        popup.close()
        history.open_row("float", 4)
        self.wait_ready(window)
        self.assertEqual(history.instrument["code"], "600004")
        popup.close()

        # Hotkey while already open in overview closes the popup.
        history.open_market_overview()
        self.app.processEvents()
        self.assertTrue(popup.overview_mode)
        toggle_chart()
        self.app.processEvents()
        self.assertFalse(popup.isVisible())
        history.open_market_overview()
        self.app.processEvents()
        self.assertTrue(popup.overview_mode)
        history.open_chart()
        self.wait_ready(window)
        self.assertFalse(popup.overview_mode)
        self.assertEqual(history.instrument["code"], "600004")
        popup.close()

        # Persists last stock across restart, and falls back to first checked if removed.
        saved_cfg = {k: v for k, v in window.current_config().items() if k != "watchlist"}
        _, restarted = self.make_window(**saved_cfg)
        restarted.history.open_chart()
        self.wait_ready(restarted)
        self.assertEqual(restarted.history.instrument["code"], "600004")
        restarted.history.dialog.close()
        restarted.set_watchlist({
            key: {**entry, "checked": key != "sh600004"} for key, entry in restarted.watchlist.items()
        })
        restarted.history.open_chart()
        self.wait_ready(restarted)
        self.assertEqual(restarted.history.instrument["code"], "600000")

    def test_pinned_chart_restores_last_position_and_reopens_with_main_window_across_hide_triggers(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        bounds = self.app.primaryScreen().availableGeometry()
        window.move(bounds.topLeft() + QPoint(20, 20))
        window.show()
        self.app.processEvents()

        # Unpinned: moving, closing, and reopening returns to default adjacent position;
        # hiding and restoring main window does NOT reopen an unpinned chart.
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        default_pos = popup.pos()
        custom_pos = QPoint(bounds.left() + 180, bounds.top() + 140)
        if custom_pos == default_pos:
            custom_pos = QPoint(bounds.left() + 260, bounds.top() + 180)
        popup.move(custom_pos)
        popup.close()
        history.open_row("float", 0)
        self.wait_ready(window)
        self.assertEqual(popup.pos(), default_pos)
        window.hide_widget()
        self.assertFalse(popup.isVisible())
        window.set_widget_visible(True)
        self.app.processEvents()
        self.assertFalse(popup.isVisible())

        # Pinned: remembers last closed position across close/reopen and across restart.
        history.open_row("float", 1)
        self.wait_ready(window)
        popup.pin_button.setChecked(True)
        popup.move(custom_pos)
        popup.close()
        self.assertEqual(window.current_config()["chart_popup_pos"], [custom_pos.x(), custom_pos.y()])

        history.open_chart()
        self.wait_ready(window)
        self.assertEqual(popup.pos(), custom_pos)
        self.assertEqual(history.instrument["code"], "600001")

        # Hide & restore via all triggers while pinned: double-click chart, double-click/hide_widget,
        # global hotkey toggle_win, main context menu "隐藏", and chart context menu "隐藏浮窗".
        def trigger_chart_dclick():
            point = popup.chart.mapTo(popup, popup.chart.rect().center())
            QTest.mouseDClick(popup.windowHandle(), Qt.LeftButton, pos=point)

        def trigger_chart_menu_hide():
            self._choose_chart_menu_action(self._open_chart_menu(popup), "隐藏浮窗")

        def trigger_float_menu_hide():
            menu = window.build_context_menu("float")
            try:
                next(action for action in menu.actions() if action.text() == "隐藏").trigger()
            finally:
                menu.deleteLater()

        for label, hide_fn in (
            ("double_click_chart", trigger_chart_dclick),
            ("hotkey_or_tray_toggle", window.toggle_win),
            ("float_double_click_or_hide", window.hide_widget),
            ("float_context_menu", trigger_float_menu_hide),
            ("chart_context_menu", trigger_chart_menu_hide),
        ):
            with self.subTest(trigger=label):
                self.assertTrue(popup.isVisible())
                self.assertTrue(popup.pin_button.isChecked())
                hide_fn()
                self.app.processEvents()
                self.assertFalse(window.widget_visible)
                self.assertFalse(popup.isVisible())
                window.toggle_win()
                self.wait_ready(window)
                self.assertTrue(window.widget_visible)
                self.assertTrue(popup.isVisible())
                self.assertEqual(popup.pos(), custom_pos)
                self.assertEqual(history.instrument["code"], "600001")

        # Pinned overview mode is also preserved across hide/restore.
        popup.overview_button.click()
        self.app.processEvents()
        self.assertTrue(popup.overview_mode)
        window.toggle_win()
        self.assertFalse(popup.isVisible())
        window.toggle_win()
        self.app.processEvents()
        self.assertTrue(popup.isVisible())
        self.assertTrue(popup.overview_mode)
        self.assertEqual(popup.pos(), custom_pos)
        popup.overview_button.click()
        self.wait_ready(window)

        # Manually closing the pinned chart before hiding main window prevents reopening on restore.
        popup.close()
        self.assertFalse(popup.isVisible())
        window.hide_widget()
        window.set_widget_visible(True)
        self.app.processEvents()
        self.assertFalse(popup.isVisible())

        # Saved pinned position persists across restart and clamps off-screen coordinates cleanly.
        saved_cfg = {k: v for k, v in window.current_config().items() if k != "watchlist"}
        _, restarted = self.make_window(**saved_cfg)
        restarted.history.open_chart()
        self.wait_ready(restarted)
        self.assertEqual(restarted.history.dialog.pos(), custom_pos)
        restarted.history.dialog.close()
        all_areas = [screen.availableGeometry() for screen in QApplication.screens()]
        far_right = max(area.right() for area in all_areas) + 2000
        far_bottom = max(area.bottom() for area in all_areas) + 2000
        _, clamped = self.make_window(**{**saved_cfg, "chart_popup_pos": [far_right, far_bottom]})
        clamped.history.open_chart()
        self.wait_ready(clamped)
        self.assertTrue(any(area.contains(clamped.history.dialog.frameGeometry()) for area in all_areas))


class QuoteHistoryMetricTests(HistoryTestCase):
    def test_mini_charts_and_history_queue_do_not_copy_checked_rows_per_symbol(self):
        _, window = self.make_window(chart_enabled=True, visible_metrics=["name", "kline", "average"],
                                     average_period=5, mini_chart_type="trend")
        presenter = window.quotes
        ordered = list(presenter._ordered_keys)
        with patch.object(type(window), "checked_codes", new_callable=PropertyMock,
                          side_effect=AssertionError("copied the full watchlist")):
            self.assertEqual(list(presenter.history_instruments("intraday")), ordered)
            self.assertEqual(list(presenter.history_instruments("daily")), ordered)
            self.assertEqual(presenter.instrument_at("float", 0), window.watchlist[ordered[0]])
            with patch.object(window.history, "mini_chart_data", return_value=((), 10)) as project:
                presenter._mini_cells([[{}] for _ in ordered], ["迷你图"], ordered)
                self.assertEqual(project.call_count, len(ordered))
                window.view_options.mini_chart_type = "kline"
                presenter._mini_cells([[{}] for _ in ordered], ["迷你图"], ordered)
                self.assertEqual(project.call_count, len(ordered))

    def test_ratio_and_ma_share_daily_download_with_both_surfaces_and_chart(self):
        settings, window = self.make_window(chart_enabled=True, float_paging_enabled=True, float_max_rows=1,
                                             taskbar_enabled=True, taskbar_sync_metrics=False,
                                             taskbar_metrics=["average", "volume_ratio"], taskbar_rows=1,
                                             taskbar_sync_paging=False, taskbar_page_mode="manual")
        window.set_visible_metrics(["name", "average", "volume_ratio"])
        settings.ui.cmb_average_period.setCurrentIndex(settings.ui.cmb_average_period.findData(5))
        history = window.history
        self.wait_until(lambda: history.cache.get.call_count == 1 and not history._busy)
        instrument = window.checked_codes[window.quotes._ordered_keys[0]]
        quote = window.quotes.quote_for(instrument)
        bars = history._series_for(instrument, "daily").result.bars
        mean = quote_moving_average(bars, quote, instrument, 5)
        ratio = quote_volume_ratio(bars, quote, instrument)
        self.assertEqual([window.model.headerData(i, Qt.Horizontal) for i in range(window.model.columnCount())],
                         ["名称", "均值", "量比"])
        self.assertEqual(window.quotes._last_full_rows[0]["均值"], f"{mean:.2f}")
        self.assertEqual(window.quotes._last_full_rows[0]["量比"], f"{ratio:.2f}")
        self.assertEqual([window.taskbar_model.index(0, i).data() for i in range(2)], [f"{mean:.2f}", f"{ratio:.2f}"])
        history.open_row("float", 0)
        self.wait_ready(window)
        history.dialog.set_view("daily")
        self.wait_ready(window)
        self.assertEqual(history.cache.get.call_count, 2)  # One daily and one shared minute request.
        history.dialog.details_button.click()
        self.wait_ready(window)
        self.assertEqual(history.cache.get.call_count, 2)
        self.assertEqual(history.dialog.quote_header.metric_text("量比"), f"{ratio:.2f}")
        settings.ui.cmb_average_period.setCurrentIndex(settings.ui.cmb_average_period.findData(0))
        self.assertEqual(window.current_config()["average_period"], 0)
        self.assertEqual(window.quotes._last_full_rows[0]["均值"], "10.00")
        self.assertEqual(history.cache.get.call_count, 2)

    def test_sorting_derived_metric_loads_all_checked_rows_once_and_updates_live(self):
        _, window = self.make_window(float_paging_enabled=True, float_max_rows=1)
        history = window.history
        window.set_visible_metrics(["name", "average", "volume_ratio"])
        window.set_view_options(average_period=5)
        self.wait_until(lambda: history.cache.get.call_count == 1 and not history._busy)
        window.quotes.set_sort("均值", Qt.DescendingOrder)
        self.wait_until(lambda: history.cache.get.call_count == 7 and not history._busy)
        self.assertEqual(window.quotes.instrument_at("float", 0)["code"], "600006")
        data = dict(window.quotes._latest_quotes)
        data["sh600000"] = {**data["sh600000"], "current_price": 100, "high_price": 100, "time": "10:00:01"}
        window.quotes.accept_result((True, data, None))
        self.app.processEvents()
        self.assertEqual(window.quotes.instrument_at("float", 0)["code"], "600000")
        window.quotes.set_sort("量比", Qt.DescendingOrder)
        self.app.processEvents()
        self.assertEqual(history.cache.get.call_count, 7)
        self.assertTrue(all("量比" in row for row in window.quotes._last_sort_values))

    def test_daily_failure_and_late_result_after_clear_do_not_fabricate_values(self):
        _, window = self.make_window(float_paging_enabled=True, float_max_rows=1)
        history = window.history
        history.cache.get.side_effect = None
        history.cache.get.return_value = BarResult(message="下载失败")
        window.set_visible_metrics(["average", "volume_ratio"])
        window.set_view_options(average_period=60)
        self.wait_until(lambda: history.cache.get.call_count == 1 and not history._busy)
        self.assertEqual(window.quotes._last_full_rows[0]["均值"], "-")
        self.assertEqual(window.quotes._last_full_rows[0]["量比"], "-")
        data = dict(window.quotes._latest_quotes)
        window.quotes.accept_result((True, data, None))
        self.app.processEvents()
        self.assertEqual(history.cache.get.call_count, 1)
        with patch.object(history, "_start") as start:
            history.clear_cache()
            history._refresh_background()
            request = start.call_args.args[0]
            history._busy = True
            history.clear_cache()
            history._accept((*request, BarResult(sample_bars(), "sina")))
            self.assertFalse(history._series)
            self.assertEqual(window.quotes._last_full_rows[0]["均值"], "-")

    def test_chart_quote_header_keeps_only_price_bold(self):
        _, window = self.make_window(chart_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        dialog = window.history.dialog
        header_fonts = dialog.quote_header._fonts()
        self.assertTrue(header_fonts["price"].bold())
        self.assertFalse(header_fonts["change"].bold())
        self.assertFalse(header_fonts["caption"].bold())
        self.assertFalse(header_fonts["value"].bold())
        detail_fonts = dialog.extended_details._fonts()
        self.assertFalse(detail_fonts["caption"].bold())
        self.assertFalse(detail_fonts["value"].bold())
