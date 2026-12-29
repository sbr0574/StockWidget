"""K-line period controls and reuse of the underlying daily history."""

from dataclasses import replace
from unittest.mock import Mock, patch

from PySide6.QtCore import QEvent, QPoint, QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QHelpEvent, QWheelEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QToolTip

from stockwidget.core.candles import CandleViewport, aggregate_candles
from stockwidget.data.bar_cache import BarCache
from stockwidget.data.bars import DAILY_HISTORY, BarResult, merge_quote
from stockwidget.ui.controls.history_chart import HistoryChart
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
        self.assertEqual(fetch.call_count, 1)
        self.assertEqual(len(dialog.chart.viewport.source), DAILY_HISTORY + 1)
        self.wheel(dialog.chart, -5)
        self.wait_ready(window)
        self.assertEqual(fetch.call_count, 2)
        self.assertTrue(fetch.call_args.kwargs["expanded"])
        self.assertEqual(dialog.chart.viewport.source, expected)
        self.drag(dialog.chart, 70)
        before = dialog.chart.bars
        self.assertLess(before[-1].time, days[-1].time)
        quote = dict(quote, current_price=11, time="10:01:00")
        expected = merge_quote(days, instrument, "daily", quote)
        window.quotes.accept_result((True, {**window.quotes.watchlist_quotes(), "sh600000": quote}, None))
        self.assertEqual(dialog.chart.viewport.source[-1].close, 11)
        self.assertEqual(dialog.chart.bars, before)
        history.reload()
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
        self.assertEqual(dialog.chart.bars, expected[-30:])
        self.assertEqual(fetch.call_count, 2)

    def test_scrolling_through_instruments_bounds_memory_and_restores_older_history_from_disk(self):
        _, window = self.make_window(chart_enabled=True)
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

    def test_delayed_expansion_honors_zoom_and_does_not_shift_an_active_drag(self):
        _, dialog = self.open_candles()
        chart = dialog.chart
        source = chart.viewport.source
        chart.set_data(source[-100:], "daily", chart.instrument)
        self.wheel(chart, -40)
        self.assertEqual(chart.bars, source[-100:])
        chart.set_data(source, "daily", chart.instrument)
        self.assertEqual(chart.bars, source)
        self.assertTrue(chart.reset_button.isVisible())
        chart.reset_button.click()
        self.assertTrue(chart.reset_button.isHidden())
        self.assertEqual(chart.bars, source[-30:])
        chart.set_data(source[-100:], "daily", chart.instrument)
        chart.grab()
        chart.begin_pan()
        chart.pan_by(60)
        dragged = chart.bars
        self.assertLess(dragged[-1].time, source[-1].time)
        chart.set_data(source, "daily", chart.instrument)
        chart.pan_by(60)
        self.assertEqual(chart.bars, dragged)
        chart.end_pan(restore=True)
        self.assertEqual(chart.bars, source[-30:])
        self.assertTrue(chart.reset_button.isHidden())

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
            chart = dialog.chart
            chart.set_pointer(chart._plot.center())
            chart.grab()
            stamp = chart.bars[chart._hover].time
            self.assertEqual(chart._last_crosshair_badges[-1][2], stamp[:7] if view == "monthly" else stamp[:10])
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

    def test_candles_always_pan_and_zoom_without_controls_footer_or_downloads(self):
        window, dialog = self.open_candles()
        dialog.resize(dialog.minimumSize())
        dialog.move(dialog.screen().availableGeometry().topLeft() + QPoint(25, 25))
        self.app.processEvents()
        chart = dialog.chart
        chart.grab()
        calls = window.history.cache.get.call_count
        original = chart.bars
        self.assertTrue(chart.navigable)
        self.assertFalse(hasattr(dialog.ui, "navigation_button"))
        self.assertNotIn("chart_navigation_enabled", window.current_config())
        menu = build_history_menu(dialog)
        self.assertNotIn("K 线拖动缩放", [action.text() for action in menu.actions()])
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
        self.assertTrue(dialog.status.isHidden())
        self.assertEqual((dialog.status.text(), dialog.status.toolTip()), ("", ""))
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
        self.assertTrue(chart.reset_button.isHidden())
        start = dialog.title.rect().center()
        end = start + QPoint(40, 0)
        QTest.mousePress(dialog.title, Qt.LeftButton, pos=start)
        QTest.mouseMove(dialog.title, end)
        QTest.mouseRelease(dialog.title, Qt.LeftButton, pos=end)
        QApplication.processEvents()
        self.assertNotEqual(dialog.pos(), before)
        self.assertEqual(chart.bars, original)
        self.assertEqual(window.history.cache.get.call_count, calls)

    def test_icon_resets_pan_and_zoom_in_each_candle_view_without_refetching(self):
        window, dialog = self.open_candles()
        chart = dialog.chart
        button = chart.reset_button
        self.assertEqual((button.text(), button.toolTip()), ("", ""))
        self.assertIn("重置", button.accessibleName())
        self.assertFalse(button.icon().isNull())
        calls = window.history.cache.get.call_count
        for view in ("daily", "weekly", "monthly"):
            with self.subTest(view=view):
                dialog.set_view(view)
                self.wait_ready(window)
                dialog.resize(dialog.minimumSize())
                self.app.processEvents()
                chart.grab()
                original = chart.bars
                right = chart._plot.right()
                self.assertTrue(button.isHidden())
                self.assertGreater(chart._daily_centers[-1], button.x())
                self.drag(chart, 55)
                self.assertTrue(button.isVisible())
                self.assertLess(chart.bars[-1].time, original[-1].time)
                chart.grab()
                # 回看不同价位时左侧刻度宽度会变化，按钮不应挤动绘图区右边界。
                self.assertEqual(chart._plot.right(), right)
                self.assertGreater(chart._daily_centers[-1], button.x())
                self.assertTrue(chart._plot.contains(QRectF(button.geometry())))
                self.assertLess(chart._plot.right() - button.geometry().right(), 10)
                self.assertLess(button.y() - chart._plot.top(), 10)
                dialog.resize(550, 390)
                self.app.processEvents()
                chart.grab()
                self.assertLess(chart._plot.right() - button.geometry().right(), 10)
                geometry = dialog.geometry(), chart.geometry()
                for operation in ("pan", "zoom"):
                    if operation == "zoom":
                        self.wheel(chart, -3)
                        self.assertGreater(len(chart.bars), 30)
                    self.assertTrue(button.isVisible())
                    chart.grab()
                    self.assertAlmostEqual(chart._daily_centers[0] - chart._plot.left(),
                                           chart._plot.right() - chart._daily_centers[-1], delta=2)
                    pos = button.mapTo(dialog, button.rect().center())
                    self.assertIs(dialog.childAt(pos), button)
                    QTest.mouseClick(dialog.windowHandle(), Qt.LeftButton, pos=pos)
                    self.app.processEvents()
                    self.assertEqual(chart.bars, original)
                    self.assertTrue(button.isHidden())
                    self.assertIsNone(dialog._gesture)
                    self.assertFalse(chart.panning)
                    self.assertTrue(dialog.isVisible())
                    self.assertEqual((dialog.geometry(), chart.geometry()), geometry)
        self.assertEqual(window.history.cache.get.call_count, calls)

    def test_zoomed_out_candles_distribute_rounding_across_the_plot(self):
        for width, count, ratio in ((260, 38, 1), (517, 59, 1), (800, 143, 1.25), (309, 92, 2)):
            with self.subTest(width=width, count=count, ratio=ratio):
                plot = QRectF(44, 10, width, 70)
                stroke, bar_width, lefts = HistoryChart._daily_slot_layout(plot, count, ratio)
                self.assertEqual(lefts[0], round(plot.left() * ratio) + stroke)
                self.assertEqual(lefts[-1] + bar_width, round(plot.right() * ratio) - stroke)
                gaps = [b - a - bar_width for a, b in zip(lefts, lefts[1:])]
                self.assertGreater(min(gaps), 0)
                self.assertLessEqual(max(gaps) - min(gaps), 1)

    def test_candles_show_through_reset_button_at_minimum_size(self):
        _, dialog = self.open_candles()
        dialog.resize(dialog.minimumSize())
        self.app.processEvents()
        chart = dialog.chart
        chart.set_options([], False, True)
        chart.down_color = QColor("#00cc44")
        bars = tuple(replace(bar, open=11, high=11, low=9, close=9, volume=10000)
                     for bar in chart.viewport.source[-60:])
        chart.set_data(bars, "daily", chart.instrument)
        self.wheel(chart, -3)
        chart.set_pointer(None)
        button = chart.reset_button
        self.assertTrue(button.isVisible())
        # 对照相同区域排除柱间空隙和圆角，箭头周围仍应透出大部分 K 线实体。
        area = button.geometry().adjusted(4, 4, -4, -4)

        def candle_pixels():
            image = chart.grab(area).toImage()
            pixels = (image.pixelColor(x, y) for x in range(image.width()) for y in range(image.height()))
            return sum(color.green() - color.red() > 100 for color in pixels)

        through_button = candle_pixels()
        button.hide()
        uncovered = candle_pixels()
        self.assertGreater(uncovered, 0)
        self.assertGreater(through_button, uncovered / 2)

    def test_reset_icon_only_appears_for_a_changed_visible_range(self):
        window, dialog = self.open_candles()
        chart = dialog.chart
        chart.grab()
        self.drag(chart, 60, cancel=True)
        self.assertTrue(chart.reset_button.isHidden())
        self.drag(chart, 60)
        self.assertTrue(chart.reset_button.isVisible())
        self.drag(chart, -150)
        self.assertTrue(chart.reset_button.isHidden())
        chart.set_data(chart.bars[-3:], "daily", chart.instrument)
        self.wheel(chart, -3)
        self.assertTrue(chart.reset_button.isHidden())
        dialog.set_view("weekly")
        self.wait_ready(window)
        self.wheel(chart, 2)
        self.assertTrue(chart.reset_button.isVisible())
        for view in ("intraday", "five_day", "monthly"):
            dialog.set_view(view)
            self.wait_ready(window)
            self.assertTrue(chart.reset_button.isHidden())

    def test_closing_resets_each_candle_view_without_losing_period_or_cached_history(self):
        window, dialog = self.open_candles()
        chart = dialog.chart
        history = window.history
        for view, close in (("daily", lambda: QTest.mouseClick(dialog.close_button, Qt.LeftButton)),
                            ("weekly", lambda: QTest.keyClick(dialog, Qt.Key_Escape)),
                            ("monthly", history.close_popup)):
            with self.subTest(view=view):
                dialog.set_view(view)
                self.wait_ready(window)
                calls = history.cache.get.call_count
                source = chart.viewport.source
                self.wheel(chart, -3)
                self.drag(chart, 55)
                self.wheel(chart, 0, pixels=20)
                self.assertTrue(chart.reset_button.isVisible())
                self.assertLess(chart.bars[-1].time, source[-1].time)
                close()
                self.assertFalse(dialog.isVisible())
                self.assertEqual(chart.bars, source[-30:])
                self.assertFalse(chart.browsing_history)
                history.open_row("float", 0)
                self.wait_ready(window)
                self.assertEqual(dialog.view, view)
                self.assertEqual(chart.viewport.source, source)
                self.assertTrue(chart.reset_button.isHidden())
                self.wheel(chart, 0, pixels=20)
                self.assertEqual(chart.bars, source[-30:])
                self.assertEqual(history.cache.get.call_count, calls)

    def test_overview_hides_chart_temporarily_but_closing_it_resets_candles(self):
        window, dialog = self.open_candles()
        chart = dialog.chart
        self.wheel(chart, -3)
        before = chart.bars
        dialog.overview_button.click()
        self.assertTrue(chart.isHidden())
        dialog.overview_button.click()
        self.wait_ready(window)
        self.assertEqual(chart.bars, before)
        dialog.overview_button.click()
        dialog.close()
        window.history.open_row("float", 0)
        self.wait_ready(window)
        self.assertEqual(chart.bars, before[-30:])
        self.assertTrue(chart.reset_button.isHidden())

    def test_offline_warning_visible_at_minimum_width_and_clears_on_success(self):
        window, dialog = self.open_candles()
        dialog.resize(dialog.minimumSize())
        history = window.history
        series = history._series_for(history.instrument, "daily")
        result = series.result
        self.app.processEvents()
        geometry = dialog.geometry(), dialog.chart.geometry()
        series.result = replace(result, stale=True, cached=True, message="新浪历史行情请求超时")
        history._render(series, "daily")
        self.wheel(dialog.chart, -5)
        self.assertEqual((dialog.geometry(), dialog.chart.geometry()), geometry)
        status = dialog.status
        self.assertTrue(status.isVisible())
        self.assertEqual(status.text(), "")
        self.assertIn("缓存", status.toolTip())
        self.assertIn("新浪历史行情请求超时", status.toolTip())
        self.assertEqual(status.accessibleDescription(), status.toolTip())
        self.assertFalse(dialog.ui.chart_readout.geometry().intersects(status.geometry()))
        self.assertEqual(status.geometry().bottomRight(), dialog.rect().bottomRight() - QPoint(8, 8))
        image = status.grab().toImage()
        yellow = sum(1 for x in range(image.width()) for y in range(image.height())
                     if (color := image.pixelColor(x, y)).red() > 230 and color.green() > 170 and color.blue() < 100)
        self.assertGreater(yellow, 35 * image.devicePixelRatio() ** 2)
        pos = status.rect().center()
        self.app.sendEvent(status, QHelpEvent(QEvent.ToolTip, pos, status.mapToGlobal(pos)))
        self.assertEqual(QToolTip.text(), status.toolTip())
        QToolTip.hideText()
        with patch.object(QToolTip, "showText") as show:
            QTest.mouseClick(status, Qt.LeftButton)
            show.assert_called_once_with(status.mapToGlobal(pos), status.toolTip(), status)
        self.assertTrue(dialog.isVisible())
        series.result = result
        history._render(series, "daily")
        self.assertTrue(status.isHidden())
        self.assertEqual((status.accessibleDescription(), status.toolTip()), ("", ""))

    def test_warning_stays_in_corner_with_order_book_and_hides_in_overview(self):
        _, window = self.make_window(chart_enabled=True, chart_order_book_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        dialog = history.dialog
        dialog.resize(dialog.minimumSize())
        self.app.processEvents()
        size = dialog.size()
        dialog.set_status("历史更新失败", stale=True)
        self.app.processEvents()
        corner = dialog.status.geometry()
        self.assertEqual(dialog.size(), size)
        self.assertEqual(corner.bottomRight(), dialog.rect().bottomRight() - QPoint(8, 8))
        self.assertGreater(corner.top(), dialog.order_book.geometry().bottom())
        self.assertGreaterEqual(dialog.order_book.height(), dialog.order_book.minimumHeight())
        dialog.set_overview_mode(True)
        self.assertTrue(dialog.status.isHidden())
        dialog.set_overview_mode(False)
        self.assertTrue(dialog.status.isVisible())
        dialog.set_order_book(False)
        self.app.processEvents()
        self.assertFalse(dialog.status.geometry().intersects(dialog.ui.chart_readout.geometry()))

    def test_all_periods_are_navigable_at_minimum_size_and_minutes_never_move_window(self):
        window, dialog = self.open_candles()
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
            self.assertTrue(chart.navigable)
            self.assertLess(chart.bars[-1].time, chart.viewport.source[-1].time)
            self.assertTrue(dialog.status.isHidden())
            self.assertEqual(dialog.status.toolTip(), "")
        dialog.set_view("intraday")
        self.wait_ready(window)
        self.assertFalse(dialog.chart.navigable)
        before = dialog.pos()
        self.drag(dialog.chart, 40)
        self.assertEqual(dialog.pos(), before)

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
