"""Mini chart projection and shared asynchronous history behavior."""

from datetime import datetime, timedelta, timezone
import tempfile
import threading
import time
from unittest.mock import Mock

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont, QFontMetrics

from stockwidget.core.quote_presentation import MiniChartCell
from stockwidget.data.bar_cache import BarCache
from stockwidget.data.bars import Bar, BarResult
from stockwidget.data.quotes import _new_entry
from stockwidget.ui.floating.taskbar import render_taskbar
from tests.support import SettingsTestCase


class MiniChartTests(SettingsTestCase):
    def make_window(self, quote_time="09:32:00", **options):
        codes = {f"sh{600000 + i}": {"code": str(600000 + i), "market": "sh", "type": "沪", "name": f"股{i}"}
                 for i in range(7)}
        dialog, window = self._make_dialog(
            codes=codes, watchlist={key: {**value, "checked": True} for key, value in codes.items()},
            visible_metrics=["name", "kline", "price", "change_pct"], **options)
        history = window.history
        history.cache = BarCache(self.enterContext(tempfile.TemporaryDirectory()))
        history.cache.clock = lambda: datetime(2026, 9, 30, 1, 32, tzinfo=timezone.utc)
        start = datetime(2026, 9, 30, 9, 31)
        minutes = tuple(Bar((start + timedelta(minutes=i)).isoformat(" "), 100, 102, 98, 100 + i, 1)
                        for i in range(2))
        history.cache.get = Mock(side_effect=lambda instrument, view, **kwargs: BarResult(minutes, "sina"))
        data = {key: _new_entry(value["name"], 100, 100, 101 + i, 103 + i, 98 - i, 100, 10000,
                               [0] * 5, [0] * 5, [0] * 5, [0] * 5, "2026-09-30", quote_time)
                for i, (key, value) in enumerate(codes.items())}
        window.quotes.accept_result((True, data, None))
        window.show()
        return dialog, window

    def wait_until(self, predicate):
        deadline = time.monotonic() + 3
        while not predicate() and time.monotonic() < deadline:
            self.app.processEvents()
            time.sleep(.005)
        self.assertTrue(predicate())

    def ready(self, history, calls):
        self.wait_until(lambda: history.cache.get.call_count >= calls and not history._busy)
        self.app.processEvents()

    @staticmethod
    def charts(model):
        column = model._headers.index("迷你图")
        return [model.index(row, column).data(Qt.UserRole) for row in range(model.rowCount())]

    def test_amplitude_limits_follow_visible_page_matrix_columns_and_numeric_sort(self):
        _, window = self.make_window(
            mini_chart_type="amplitude",
            float_layout_mode="matrix",
            float_matrix_rows=2,
            float_matrix_cols=2,
            float_matrix_order="col_major",
        )
        items = window.card_view._rows
        header_col = window.card_view._headers.index("迷你图")
        cells = [item[header_col] for item in items]
        self.assertEqual(len(cells), 4)
        # col_major 2x2: col 0 = indices 0,1 ((-3, 4)), col 1 = indices 2,3 ((-5, 6))
        for cell, expected in ((cells[0], (-3, 4)), (cells[1], (-3, 4)), (cells[2], (-5, 6)), (cells[3], (-5, 6))):
            self.assertIsInstance(cell, MiniChartCell)
            for actual, limit in zip(cell.limits, expected):
                self.assertAlmostEqual(actual, limit)
        window.quotes.change_page("float", 1)
        items = window.card_view._rows
        cells = [item[header_col] for item in items]
        self.assertEqual(len(cells), 3)
        self.assertAlmostEqual(cells[0].limits[0], -7)
        self.assertAlmostEqual(cells[1].limits[1], 8)
        self.assertAlmostEqual(cells[2].limits[0], -8)
        window.quotes.set_sort("涨幅", Qt.DescendingOrder)
        self.assertEqual(window.quotes.float_page, 0)
        self.assertEqual(window.quotes.instrument_at("float", 0)["code"], "600006")
        cells = [item[header_col] for item in window.card_view._rows]
        self.assertAlmostEqual(cells[0].limits[0], -8)
        self.assertAlmostEqual(cells[2].limits[0], -6)
        self.assertEqual(window.history.cache.get.call_count, 0)

    def test_mini_trend_bootstrap_shares_popup_and_live_updates_without_polling(self):
        _, window = self.make_window(chart_enabled=True, float_paging_enabled=True, float_max_rows=1)
        window.set_view_options(mini_chart_type="trend")
        self.ready(window.history, 1)
        self.assertEqual(len(self.charts(window.model)[0].points), 2)
        window.history.open_row("float", 0)
        self.app.processEvents()
        self.assertEqual(window.history.cache.get.call_count, 1)
        data = dict(window.quotes._latest_quotes)
        key = next(iter(data))
        data[key] = {**data[key], "current_price": 102.5, "high_price": 103, "time": "09:32:20"}
        window.quotes.accept_result((True, data, None))
        self.app.processEvents()
        self.assertEqual(self.charts(window.model)[0].points[-1][1], 102.5)
        self.assertEqual(window.history.dialog.chart.bars[-1].close, 102.5)
        self.assertEqual(window.history.cache.get.call_count, 1)
        window.quotes.change_page("float", 1)
        self.ready(window.history, 2)
        self.assertEqual(window.history.cache.get.call_args.args[0]["code"], "600001")

    def test_clear_and_hide_reject_late_minute_bootstrap(self):
        for action in ("clear", "hide"):
            with self.subTest(action=action):
                _, window = self.make_window(float_paging_enabled=True, float_max_rows=1)
                history = window.history
                release = threading.Event()
                started = threading.Event()
                fetch = history.cache.get.side_effect

                def delayed(*args, **kwargs):
                    started.set()
                    release.wait(3)
                    return fetch(*args, **kwargs)

                history.cache.get.side_effect = delayed
                window.set_view_options(mini_chart_type="trend")
                self.wait_until(started.is_set)
                if action == "clear":
                    history.clear_cache()
                else:
                    window.hide_widget()
                release.set()
                self.wait_until(lambda: not history._busy)
                self.assertTrue(all(not series.result.bars for series in history._series.values()))
                self.assertIsNone(history.dialog)

    def test_watchlist_change_ignores_old_trend_and_reuses_new_bootstrap_for_popup(self):
        _, window = self.make_window(chart_enabled=True, float_paging_enabled=True, float_max_rows=1)
        history = window.history
        window.set_view_options(mini_chart_type="trend")
        self.ready(history, 1)
        points = self.charts(window.model)[0].points
        self.assertTrue(points)
        window.set_watchlist({key: {**value, "name": "更新后的名称"} for key, value in window.watchlist.items()})
        self.assertEqual(self.charts(window.model)[0].points, points)
        self.assertEqual(history.cache.get.call_count, 1)
        # 移除第一只证券才会改变当前页的身份，不能把第一只的走势沿用到第二只。
        window.set_watchlist({key: value for key, value in window.watchlist.items() if key != "sh600000"})
        self.assertEqual(self.charts(window.model)[0].points, ())
        data = {key: _new_entry("新源", 100, 100, 106, 108, 98, 1, 100,
                         [0] * 5, [0] * 5, [0] * 5, [0] * 5, "2026-09-30", "09:32:00")
                for key in window.checked_codes}
        window.quotes.accept_result((True, data, None))
        self.ready(history, 2)
        self.assertEqual(history.cache.get.call_args.args[0]["code"], "600001")
        self.assertEqual(history.cache.get.call_args.args[1], "five_day")
        self.assertEqual(self.charts(window.model)[0].points[-1][1], 106)
        window.history.open_row("float", 0)
        self.app.processEvents()
        self.assertEqual(history.cache.get.call_count, 2)

    def test_visible_fallback_float_requests_trends_with_taskbar_only_display_mode(self):
        _, window = self.make_window(taskbar_enabled=True, taskbar_sync_metrics=False, taskbar_metrics=["name", "price"],
                                     float_paging_enabled=True, float_max_rows=1)
        window.display_mode = "taskbar"
        window.hide()
        window.set_view_options(mini_chart_type="trend")
        self.app.processEvents()
        self.assertEqual(window.history.cache.get.call_count, 0)
        window.show()  # Native embedding failed and the float was shown.
        self.ready(window.history, 1)
        self.assertEqual(window.display_mode, "taskbar")
        self.assertTrue(self.charts(window.model)[0].points)

    def test_previous_session_trend_uses_that_sessions_reference_before_open(self):
        _, window = self.make_window(quote_time="09:25:00", float_paging_enabled=True, float_max_rows=1)
        history = window.history
        history.cache.clock = lambda: datetime(2026, 9, 30, 1, 25, tzinfo=timezone.utc)
        history.cache.get.side_effect = None
        history.cache.get.return_value = BarResult((Bar("2026-09-28 15:00:00", 80, 80, 80, 80),
                                                    Bar("2026-09-29 15:00:00", 95, 100, 95, 100)), "sina")
        data = {key: {**quote, "opening_price": 0, "time": "09:25:00"}
                for key, quote in window.quotes._latest_quotes.items()}
        window.quotes.accept_result((True, data, None))
        window.set_view_options(mini_chart_type="trend")
        self.ready(history, 1)
        chart = self.charts(window.model)[0]
        self.assertEqual(chart.reference, 80)
        self.assertEqual(chart.points[-1][1], 100)

    def test_mini_repair_preserves_open_popups_five_day_view(self):
        _, window = self.make_window(chart_enabled=True, float_paging_enabled=True, float_max_rows=1)
        window.set_view_options(mini_chart_type="trend")
        history = window.history
        self.ready(history, 1)
        history.open_row("float", 0)
        history.dialog.set_view("five_day")
        series = history._series_for(history.instrument, "five_day")
        series.repair_needed = True
        series.retry_after = 0
        history._refresh_background()
        self.ready(history, 2)
        self.assertEqual(history.dialog.view, "five_day")
        self.assertEqual(history.dialog.chart.view, "five_day")

    def test_taskbar_keeps_ten_character_width_and_single_column_amplitude_ranges(self):
        _, window = self.make_window(mini_chart_type="amplitude", taskbar_sync_metrics=False,
                                     taskbar_metrics=["kline"], taskbar_sync_paging=False, taskbar_rows=2)
        cells = self.charts(window.taskbar_model)
        self.assertEqual(len(cells), 2)
        self.assertAlmostEqual(cells[0].limits[0], -3)
        self.assertAlmostEqual(cells[0].limits, cells[1].limits)
        font, *_ = window.get_taskbar_appearance()
        font = QFont(font)
        from stockwidget.core.view_options import taskbar_font_pixels
        for dpi in (96, 144, 192):
            height = round(44 * dpi / 96)
            font.setPixelSize(taskbar_font_pixels(height, dpi, 2, window.view_options.taskbar_font_size))
            image = render_taskbar(window, height, dpi=dpi, max_width=80)
            expected = QFontMetrics(font).horizontalAdvance("0" * 10)
            self.assertEqual(image.width(), expected)

    def test_accept_result_projects_once_and_coalesces_drag_deferred_history_reproject(self):
        from unittest.mock import patch
        _, window = self.make_window(chart_enabled=True, float_paging_enabled=True, float_max_rows=2)
        window.set_view_options(mini_chart_type="trend")
        self.ready(window.history, 2)
        data = dict(window.quotes._latest_quotes)
        key = next(iter(data))
        data[key] = {**data[key], "current_price": 104.5, "high_price": 105, "time": "09:32:30"}
        original_project = window.quotes.project_rows
        calls = []

        def counted(*args, **kwargs):
            calls.append(1)
            return original_project(*args, **kwargs)

        with patch.object(window.quotes, "project_rows", side_effect=counted):
            window.quotes.accept_result((True, data, None))
        self.assertEqual(len(calls), 1)
        self.assertEqual(self.charts(window.model)[0].points[-1][1], 104.5)

        # While dragging the main window, background history completion defers reproject until release.
        window.begin_drag(window.pos())
        window.move_drag(window.pos() + window.rect().center())
        self.assertTrue(window._dragging)
        calls.clear()
        with patch.object(window.quotes, "project_rows", side_effect=counted):
            updated = (Bar("2026-09-30 09:31:00", 100, 102, 98, 100, 1),
                       Bar("2026-09-30 09:32:00", 100, 106, 98, 105.5, 1))
            window.history._accept((window.history._generation, window.checked_codes[key], "intraday",
                                    "2026-09-30", False, BarResult(updated, "sina")))
            self.assertEqual(len(calls), 0)
            window.finish_drag()
            self.assertEqual(len(calls), 1)

    def test_history_chart_incremental_updates_match_full_set_data_and_move_skips_same_screen_limits(self):
        from unittest.mock import patch
        from stockwidget.ui.controls.history_chart import HistoryChart
        _, window = self.make_window(chart_enabled=True, float_paging_enabled=True, float_max_rows=1)
        inst = window.checked_codes["sh600000"]
        now = datetime(2026, 9, 30, 1, 40, tzinfo=timezone.utc)
        base = [
            Bar("2026-09-29 14:59:00", 99, 100, 98, 99.5, 50, 4975),
            Bar("2026-09-29 15:00:00", 99.5, 100, 99, 100, 60, 6000),
            Bar("2026-09-30 09:30:00", 100, 100, 100, 100, 0, 0),
            Bar("2026-09-30 09:31:00", 100, 101, 99.5, 100.5, 100, 10050),
            Bar("2026-09-30 09:32:00", 100.5, 101.5, 100, 101, 80, 8080),
        ]
        for view in ("intraday", "five_day"):
            inc = HistoryChart()
            init_bars = tuple(base[2:] if view == "intraday" else base)
            inc.set_data(init_bars, view, inst, reference_price=100.0, now=now)
            steps = (
                (*init_bars[:-1], Bar("2026-09-30 09:32:00", 100.5, 102, 100, 101.8, 120, 12180)),
                (*init_bars[:-1], Bar("2026-09-30 09:32:00", 100.5, 102, 100, 101.8, 120, 12180),
                 Bar("2026-09-30 09:33:00", 101.8, 102.5, 101.5, 102.2, 90, 9198)),
                (*init_bars[:-1], Bar("2026-09-30 09:32:00", 100.5, 102, 100, 101.8, 120, 12180),
                 Bar("2026-09-30 09:33:00", 101.8, 102.5, 101.5, 102.2, 90, 9198),
                 Bar("2026-09-30 09:36:00", 102.2, 103, 102, 102.8, 70, 7196)),
            )
            for bars in steps:
                inc.set_data(bars, view, inst, reference_price=100.0, now=now)
                ref = HistoryChart()
                ref.set_data(bars, view, inst, reference_price=100.0, now=now)
                self.assertEqual(inc.bars, ref.bars)
                self.assertEqual(inc.minute_averages, ref.minute_averages)
                self.assertEqual(inc.volume_directions, ref.volume_directions)
                self.assertEqual(inc._time_axis, ref._time_axis)
                self.assertEqual(inc._positions, ref._positions)
                self.assertEqual(inc._indices, ref._indices)
                self.assertEqual(inc.readout_text(), ref.readout_text())

        # Same-screen move of HistoryDialog must not re-run update_size_limits on every pixel.
        window.history.open_row("float", 0)
        self.ready(window.history, 1)
        popup = window.history.dialog
        with patch.object(popup, "update_size_limits", wraps=popup.update_size_limits) as limits:
            popup.move(popup.x() + 10, popup.y() + 10)
            popup.move(popup.x() + 10, popup.y() + 10)
            self.app.processEvents()
            self.assertEqual(limits.call_count, 0)

    def test_menubar_independent_metrics_trigger_history_reproject(self):
        _, window = self.make_window(
            mini_chart_type="trend",
            menubar_enabled=True,
            menubar_sync_metrics=False,
            menubar_metrics=["name", "kline"],
        )
        window.set_metric_visible("kline", False)
        self.assertTrue(window.history._table_needs_history_view("intraday"))
        self.assertFalse(window.history._table_needs_history_view("daily"))
        window.set_view_options(menubar_metrics=["name", "volume_ratio"])
        self.assertFalse(window.history._table_needs_history_view("intraday"))
        self.assertTrue(window.history._table_needs_history_view("daily"))
