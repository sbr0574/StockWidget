"""K-line period controls and reuse of the underlying daily history."""

from PySide6.QtCore import Qt
from PySide6.QtTest import QTest

from stockwidget.core.candles import aggregate_candles
from stockwidget.data.bars import BarResult
from tests.data.test_bars import sample_bars
from tests.ui.test_history import HistoryTestCase


class CandleViewTests(HistoryTestCase):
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
