"""K-line period controls and reuse of the underlying daily history."""

from dataclasses import replace
from unittest.mock import Mock, patch

from PySide6.QtCore import QPoint, QPointF, Qt
from PySide6.QtGui import QColor, QWheelEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from stockwidget.core.candles import CandleViewport, aggregate_candles
from stockwidget.data.bar_cache import BarCache
from stockwidget.data.bars import DAILY_HISTORY, BarResult, merge_quote
from stockwidget.ui.menus import build_history_menu
from tests.data.test_bars import sample_bars
from tests.ui.test_history import HistoryTestCase


class CandleViewTests(HistoryTestCase):
    def test_navigation_extends_table_history_once_then_reopens_from_disk(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        instrument, dialog = history.instrument, history.dialog
        days = tuple(bar for bar in sample_bars(260) if bar.time < "2026-09-30")
        quote = window.quotes.quote_for(instrument)
        expected = merge_quote(days, instrument, "daily", quote)
        fetch = Mock(side_effect=lambda inst, view, **opts:
                     BarResult(days if opts.get("expanded") else days[-DAILY_HISTORY:]))
        cache = history.cache = BarCache(history.cache.directory, clock=history.cache.clock, fetcher=fetch)
        series = history._series_for(instrument, "daily")
        series.set_history(cache.get(instrument, "daily"), "2026-09-30", cache.clock())
        dialog.set_view("daily")
        self.wait_ready(window)
        self.assertEqual(len(dialog.chart.viewport.source), DAILY_HISTORY + 1)  # 含最新报价
        self.assertEqual(fetch.call_count, 1)
        menu = build_history_menu(dialog)
        next(action for action in menu.actions() if action.text() == "K 线拖动缩放").trigger()
        self.wait_ready(window)
        self.assertEqual(fetch.call_count, 2)
        self.assertTrue(fetch.call_args.kwargs["expanded"])
        self.assertEqual(dialog.chart.viewport.source, expected)
        self.wheel(dialog.chart, -5)
        self.drag(dialog.chart, 70)
        before = dialog.chart.bars
        self.assertLess(before[-1].time, days[-1].time)
        quote = dict(quote, current_price=11, time="10:01:00")
        expected = merge_quote(days, instrument, "daily", quote)
        window.quotes.accept_result((True, {**window.quotes.watchlist_quotes(), "sh600000": quote}, None))
        self.assertEqual(dialog.chart.viewport.source[-1].close, 11)
        self.assertEqual(dialog.chart.bars, before)
        dialog.navigation_button.click()
        self.wheel(dialog.chart, 3)
        self.assertEqual(dialog.chart.bars, before)
        dialog.navigation_button.click()
        self.wait_ready(window)
        self.assertEqual(dialog.chart.bars, before)
        dialog.close()
        history._series.clear()
        history._recent_daily.clear()
        history.cache = BarCache(cache.directory, clock=cache.clock, fetcher=fetch)
        history._open(instrument)
        self.wait_ready(window)
        self.assertTrue(history._series_for(instrument, "daily").result.cached)
        self.assertEqual(dialog.chart.viewport.source, expected)
        self.assertEqual(fetch.call_count, 2)

    def test_scrolling_through_instruments_bounds_memory_and_restores_older_history_from_disk(self):
        _, window = self.make_window(chart_enabled=True, chart_navigation_enabled=True)
        history = window.history
        daily = sample_bars(1350)
        fetcher = Mock(return_value=BarResult(daily, "sina", expanded=True))
        disk = BarCache(history.cache.directory, clock=history.cache.clock, fetcher=fetcher)
        history.open_row("float", 0)
        self.wait_ready(window)
        history.cache = disk
        with patch("stockwidget.ui.history._RECENT_DAILY_LIMIT", 2):
            history.dialog.set_view("weekly")
            self.wait_ready(window)
            first = history._series_for(history.instrument, "weekly")
            full = history.dialog.chart.viewport.source
            self.assertGreater(len(full), DAILY_HISTORY)
            for _ in range(3):
                history._navigate(1)
                self.wait_ready(window)
            self.assertEqual(len(history._recent_daily), 2)
            self.assertEqual(first.result.bars, daily[-DAILY_HISTORY:])
            self.assertFalse(first.result.expanded)
            self.assertLess(len(first.bars_for_view("weekly")), len(full))
            history._open(first.instrument)
            self.wait_ready(window)
            self.assertEqual(history.dialog.chart.viewport.source, full)
            self.assertTrue(first.result.cached)
            self.assertEqual(fetcher.call_count, 4)
            self.assertTrue(history.clear_cache())
            self.assertFalse(history._recent_daily)
            self.assertFalse(disk.database.exists())

    def open_candles(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        history.cache.get.side_effect = None
        history.cache.get.return_value = BarResult(sample_bars(2450))
        dialog = history.dialog
        dialog.set_view("daily")
        self.wait_ready(window)
        return window, dialog

    def test_period_buttons_and_shortcuts_share_daily_bars_and_warm_up_averages(self):
        window, dialog = self.open_candles()
        history = window.history
        calls = history.cache.get.call_count
        self.assertTrue(history.cache.get.call_args.kwargs["expanded"])
        source = history._series_for(history.instrument, "daily")
        for view in ("weekly", "monthly", "daily"):
            QTest.mouseClick(dialog.view_buttons[view], Qt.LeftButton)
            self.wait_ready(window)
            self.assertIs(history._series_for(history.instrument, view), source)
            expected = aggregate_candles(source.result.bars, view)
            self.assertEqual(dialog.chart.bars, expected[-30:])
            self.assertAlmostEqual(dialog.chart.averages[60][0], sum(b.close for b in expected[-89:-29]) / 60)
            self.assertFalse(dialog.ui.ma_row.isHidden())
            self.assertFalse(dialog.chart.grab().isNull())
        for name in ("weekly", "monthly"):
            dialog._trigger_chart_shortcut(name)
            self.assertEqual(dialog.view, name)
        dialog.close()
        history.open_row("float", 0)
        self.wait_ready(window)
        self.assertEqual(history.cache.get.call_count, calls)

    def test_dense_candles_reuse_pixels_only_for_hover_and_repaint_on_data_or_style_change(self):
        _, dialog = self.open_candles()
        chart = dialog.chart
        dialog.navigation_button.click()
        self.wheel(chart, -40)
        chart.grab()
        layer = chart._candle_layer
        self.assertIsNotNone(layer)
        with patch.object(chart, "_paint_series", wraps=chart._paint_series) as paint:
            for x, expected in ((chart._plot.left(), 0), (chart._plot.right(), len(chart.bars) - 1)):
                chart._cursor_pos = QPointF(x, chart._plot.center().y())
                chart._locate_cursor()
                self.assertEqual(chart._hover, expected)
                chart.grab()
                self.assertIn(chart.bars[expected].time, chart._last_crosshair_badges[-1][2])
                self.assertIs(layer, chart._candle_layer)
            paint.assert_not_called()
            chart.up_color = QColor("magenta")
            chart.grab()
            self.assertIsNot(layer, chart._candle_layer)
            bars = (*chart.bars[:-1], replace(chart.bars[-1], high=9999))
            chart.set_data(bars, "daily", chart.instrument)
            chart.grab()
            self.assertEqual(paint.call_count, 2)
            self.assertGreater(chart.price_range()[1], 9999)
        chart.reset_viewport()
        chart.grab()
        self.assertIsNone(chart._candle_layer)

    def test_live_tail_outside_view_keeps_layer_but_revised_ma_history_invalidates_it(self):
        _, dialog = self.open_candles()
        chart = dialog.chart
        dialog.navigation_button.click()
        self.wheel(chart, -12)
        chart.viewport.move(100)
        chart._update_viewport()
        chart.grab()
        layer = chart._candle_layer
        self.assertIsNotNone(layer)
        first_average = chart.averages[60][0]
        bars = list(chart.viewport.source)
        bars[-1] = replace(bars[-1], close=777)
        chart.set_data(bars, "daily", chart.instrument)
        chart.grab()
        self.assertIs(layer, chart._candle_layer)
        self.assertEqual(chart.viewport.source[-1].close, 777)
        bars[99] = replace(bars[99], close=bars[99].close + 60)
        chart.set_data(bars, "daily", chart.instrument)
        chart.grab()
        self.assertIsNot(layer, chart._candle_layer)
        self.assertAlmostEqual(chart.averages[60][0], first_average + 1)
        chart.reset_viewport()
        self.assertEqual(chart.bars[-1].close, 777)

    @staticmethod
    def wheel(chart, steps, *, pixels=0):
        pos = chart._plot.center()
        event = QWheelEvent(pos, chart.mapToGlobal(pos), QPoint(0, pixels), QPoint(0, steps * 120),
                            Qt.NoButton, Qt.NoModifier, Qt.NoScrollPhase, False)
        QApplication.sendEvent(chart, event)
        QApplication.processEvents()

    @staticmethod
    def drag(chart, distance, *, cancel=False):
        start = chart._plot.center().toPoint()
        end = start + QPoint(distance, 0)
        QTest.mousePress(chart, Qt.LeftButton, pos=start)
        QTest.mouseMove(chart, end)
        if cancel:
            QTest.keyClick(chart, Qt.Key_Escape)
        QTest.mouseRelease(chart, Qt.LeftButton, pos=end)
        QApplication.processEvents()

    def test_navigation_button_and_menu_swap_drag_destination_without_downloads(self):
        window, dialog = self.open_candles()
        dialog.resize(dialog.minimumSize())
        dialog.move(25, 25)
        chart = dialog.chart
        chart.grab()
        calls = window.history.cache.get.call_count
        original = chart.bars
        self.assertFalse(dialog.navigation_button.isChecked())
        before = dialog.pos()
        self.wheel(chart, -2)
        self.drag(chart, 40)
        self.assertNotEqual(dialog.pos(), before)
        self.assertEqual(chart.bars, original)
        dialog.navigation_button.click()
        self.assertTrue(window.current_config()["chart_navigation_enabled"])
        before = dialog.pos()
        self.wheel(chart, -3)
        self.assertGreater(len(chart.bars), 30)
        self.assertEqual(chart.bars[-1], original[-1])
        self.drag(chart, 80)
        self.assertLess(chart.bars[-1].time, original[-1].time)
        self.assertEqual(dialog.pos(), before)
        panned = chart.bars
        self.drag(chart, 60, cancel=True)
        self.assertEqual(chart.bars, panned)
        self.assertFalse(chart.panning)
        self.assertTrue(dialog.isVisible())
        self.assertIn(panned[0].time, dialog.status.text())
        self.assertIn(panned[-1].time, dialog.status.text())
        self.assertIn(str(len(chart.viewport.source)), dialog.status.text())
        offset = chart.viewport.start
        self.assertAlmostEqual(chart.averages[60][0], sum(
            bar.close for bar in chart.viewport.source[offset - 59:offset + 1]) / 60)
        window.history.reload()
        self.assertEqual(chart.bars, panned)
        self.wheel(chart, 0, pixels=40)
        self.assertLess(len(chart.bars), len(panned))
        self.assertIn(panned[len(panned) // 2], chart.bars)
        QTest.mouseDClick(chart, Qt.LeftButton, pos=chart._plot.center().toPoint())
        self.assertTrue(dialog.isVisible())
        self.assertEqual(chart.bars, original)
        menu = build_history_menu(dialog)
        action = next(action for action in menu.actions() if action.text() == "K 线拖动缩放")
        self.assertTrue(action.isChecked())
        action.trigger()
        self.assertFalse(dialog.navigation_button.isChecked())
        self.assertFalse(window.current_config()["chart_navigation_enabled"])
        self.drag(chart, -40)
        self.assertNotEqual(dialog.pos(), before)
        self.assertEqual(chart.bars, original)
        self.assertEqual(window.history.cache.get.call_count, calls)

    def test_offline_range_keeps_warning_visible_at_minimum_width_and_clears_on_success(self):
        window, dialog = self.open_candles()
        dialog.navigation_button.click()
        dialog.resize(dialog.minimumSize())
        history = window.history
        series = history._series_for(history.instrument, "daily")
        result = series.result
        series.result = replace(result, stale=True, cached=True, message="新浪历史行情请求超时")
        history._render(series, "daily")
        self.wheel(dialog.chart, -5)
        self.assertIn("缓存（更新失败）", dialog.status.text())
        self.assertIn("新浪历史行情请求超时", dialog.status.toolTip())
        self.assertIn(result.bars[0].time, dialog.status.toolTip())
        self.assertIn(dialog.chart.bars[-1].time, dialog.status.toolTip())
        series.result = result
        history._render(series, "daily")
        self.assertNotIn("更新失败", dialog.status.text())
        self.assertNotIn("请求超时", dialog.status.toolTip())

    def test_period_bounds_and_status_text_are_visible_at_minimum_size(self):
        window, dialog = self.open_candles()
        dialog.navigation_button.click()
        dialog.resize(dialog.minimumSize())
        for view in ("weekly", "monthly"):
            dialog.set_view(view)
            self.wait_ready(window)
            dialog.grab()
            chart = dialog.chart
            self.wheel(chart, -40)
            self.assertEqual(chart.bars, chart.viewport.source)
            self.assertIsNone(chart.averages[60][0])
            self.wheel(chart, 40)
            self.assertEqual(len(chart.bars), 5)
            self.drag(chart, 50)
            self.assertTrue(dialog.status.isVisible())
            self.assertTrue(dialog.rect().contains(dialog.navigation_button.mapTo(dialog, QPoint(0, 0))))
            image = dialog.status.grab().toImage()
            background = image.pixelColor(0, 0)
            self.assertTrue(any(abs(image.pixelColor(x, y).lightness() - background.lightness()) > 60
                                for x in range(image.width()) for y in range(image.height())))
        dialog.set_view("intraday")
        self.wait_ready(window)
        self.assertFalse(dialog.navigation_button.isEnabled())
        before = dialog.pos()
        self.drag(dialog.chart, 40)
        self.assertNotEqual(dialog.pos(), before)

    def test_viewport_anchor_follows_new_bars_only_at_latest_and_clamps_to_data(self):
        viewport = CandleViewport()
        data = sample_bars(126)
        viewport.load(data[10:-2])
        viewport.load(data[10:-1])
        self.assertEqual(viewport.stop, len(data) - 11)
        viewport.move(17)
        anchor = viewport.anchor
        viewport.load((*data[:-1], replace(data[-1], close=600)))
        self.assertEqual(viewport.anchor, anchor)
        self.assertEqual(viewport.start, 27)
        viewport.move(-500)
        self.assertEqual(viewport.start, 0)
        viewport.move(500)
        self.assertEqual(viewport.stop, len(data))
        viewport.load(data[:3])
        viewport.zoom(6, .5)
        self.assertEqual((viewport.start, viewport.stop), (0, 3))
