"""汇率仅展示适用的行情，切换品种不覆盖股票图表偏好。"""

from unittest.mock import patch

from stockwidget.core.exchange_rates import FX_CODES
from stockwidget.data.quotes import _new_entry
from stockwidget.ui.menus import build_history_menu
from tests.ui.test_history import HistoryTestCase


class ForeignExchangeChartTests(HistoryTestCase):
    def test_fx_header_readout_and_navigation_preserve_stock_controls(self):
        _, window = self.make_window(chart_enabled=True, chart_order_book_enabled=True,
                                     chart_details_enabled=True, chart_volume_enabled=True)
        history = window.history
        pair = "fxusdcny"
        stock = "sh600000"
        quote = _new_entry("美元兑人民币", 7.15, 7.13, 7.1253, 7.16, 7.10, 0, 0,
                           *([[0] * 5] * 4), "2026-09-30", "10:00:00")
        data = {pair: quote, stock: window.quotes.quote_for(window.watchlist[stock])}
        with patch.object(window.quotes, "refresh"):
            window.set_watchlist({stock: window.watchlist[stock], pair: dict(FX_CODES[pair], checked=True)})
            window.quotes.accept_result((True, data, None))
            history._open(window.watchlist[stock])
            self.wait_ready(window)
            dialog = history.dialog
            dialog.toggle_extended_details()
            self.assertTrue(dialog.extended_details_visible)
            history._navigate(1)
            self.wait_ready(window)
            self.assertFalse(dialog.extended_details_visible)
            self.assertFalse(history.needs_quote_details())
            self.assertTrue(dialog.quote_header.isVisible())
            self.assertFalse(dialog.order_book.isVisible())
            self.assertFalse(dialog.chart.show_volume)
            for action in build_history_menu(dialog).actions():
                if action.text() in ("成交量", "五档"):
                    self.assertFalse(action.isEnabled())
            header = dialog.quote_header
            self.assertFalse(header.is_interactive_pos(header.metrics_rect().center()))
            self.assertEqual(header.metric_text("时间"), "10:00:00")
            self.assertEqual(header.metric_text("现价"), "7.125300")
            for width in (400, 720):
                self.assertEqual([k for col, _ in header.visible_columns(width) for k, _ in col],
                                 ["最高价", "最低价", "开盘价", "昨收", "振幅", "时间"])
            for view in ("intraday", "five_day", "daily", "weekly", "monthly", "intraday"):
                dialog.set_view(view)
                self.wait_ready(window)
                chart = dialog.chart
                self.assertTrue(chart.bars)
                self.assertFalse(chart.grab().isNull())
                self.assertNotIn("量", chart.readout_text())
                self.assertNotIn("量", chart.readout_text(rich=True))
                self.assertNotIn("量", chart.readout_size_sample())
            dialog._trigger_chart_shortcut("order_book")
            dialog._trigger_chart_shortcut("volume")
            history._navigate(-1)
            self.wait_ready(window)
            self.assertTrue(dialog.order_book.isVisible())
            self.assertTrue(dialog.chart.show_volume)
            self.assertTrue(header.is_interactive_pos(header.metrics_rect().center()))
            self.assertIn("量", dialog.chart.readout_text())
