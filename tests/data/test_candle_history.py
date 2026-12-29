"""Trading-period aggregation, long daily downloads and the shared disk cache."""

from contextlib import closing
from dataclasses import replace
from datetime import datetime, timedelta, timezone
import sqlite3
import tempfile
import unittest
from unittest.mock import Mock, patch

from stockwidget.core.candles import Bar, aggregate_candles
from stockwidget.data.bar_cache import BarCache
from stockwidget.data.bars import BarResult, DAILY_BATCH, HistorySeries, fetch_bars
from tests.data.test_bars import A_SHARE, sample_bars
from tests.data.test_sina_history import DAILY


class CandleTests(unittest.TestCase):
    days = (
        Bar("2025-12-29", 10, 11, 9, 11, 2, 20),
        Bar("2025-12-31", 11, 13, 10, 12, 1, 12),
        Bar("2026-01-02", 12, 12, 7, 8, 3, 27),
        Bar("2026-01-05", 9, 14, 8, 13, 4),
    )

    def test_week_crosses_year_and_month_uses_real_first_and_last_trades(self):
        weekly = aggregate_candles(self.days, "weekly")
        self.assertEqual(weekly[0], Bar("2026-01-02", 10, 13, 7, 8, 6, 59, period_start="2025-12-29"))
        self.assertEqual(weekly[1].period_start, "2026-01-05")
        monthly = aggregate_candles(self.days, "monthly")
        self.assertEqual(monthly[-1], Bar("2026-01-05", 12, 14, 7, 13, 7, period_start="2026-01-02"))
        self.assertEqual(len(monthly), 2)
        self.assertEqual(aggregate_candles((), "monthly"), ())

    def test_live_update_replaces_partial_period_and_refresh_revises_old_prices(self):
        series = HistorySeries(A_SHARE, "weekly")
        now = datetime(2026, 1, 5, tzinfo=timezone.utc)
        series.set_history(BarResult(self.days, expanded=True), "2026-01-05", now)
        for view in ("weekly", "monthly"):
            self.assertEqual(series.bars_for_view(view), aggregate_candles(self.days, view))
        for date, volume in (("2026-01-05", 5), ("2026-01-06", 3), ("2026-01-12", 8)):
            series.update_quote({"date": date, "time": "14:00:00", "current_price": 14,
                                 "opening_price": 9, "high_price": 15, "low_price": 8, "deals_vol": volume})
        self.assertEqual(series.view, "daily")
        self.assertEqual(series.bars_for_view("monthly")[-1].volume, 19)
        for view in ("weekly", "monthly"):
            self.assertEqual(series.bars_for_view(view), aggregate_candles(series.result.bars, view))
        series.set_history(BarResult((replace(self.days[0], high=25),)), "2026-01-12", now)
        self.assertEqual(series.bars_for_view("weekly")[0].high, 25)
        self.assertTrue(series.result.expanded)

    @patch("stockwidget.data.bars.requests.get")
    def test_cn_daily_archive_or_fixed_json_batch(self, get):
        get.return_value.text = DAILY
        result = fetch_bars(A_SHARE, "daily", expanded=True)
        self.assertTrue(result.expanded)
        self.assertIn("sh600519/hisdata_klc2/klc_kl.js", get.call_args.args[0])
        self.assertEqual(len(result.bars), 2)
        get.side_effect = [Mock(status_code=404), Mock(text='[["2026-01-05",9,14,8,13,4]]')]
        self.assertEqual(fetch_bars(A_SHARE, "daily", expanded=True).bars, self.days[-1:])
        self.assertEqual(get.call_args.kwargs["params"]["datalen"], DAILY_BATCH)


class ExtendedCacheTests(unittest.TestCase):
    def setUp(self):
        self.directory = self.enterContext(tempfile.TemporaryDirectory())
        self.now = datetime(2026, 9, 30, 2, tzinfo=timezone.utc)
        self.bars = sample_bars(640)
        self.fetch = Mock(return_value=BarResult(self.bars))
        self.cache = BarCache(self.directory, clock=lambda: self.now, fetcher=self.fetch)

    def test_extend_legacy_entry_once_and_share_it_after_restart(self):
        self.fetch.return_value = BarResult(self.bars[-100:])
        self.cache.get(A_SHARE, "daily")
        with closing(sqlite3.connect(self.cache.database)) as db, db:
            db.execute("ALTER TABLE entries DROP COLUMN expanded")
        self.fetch.return_value = BarResult(self.bars[:-1])
        self.assertEqual(self.cache.get(A_SHARE, "weekly").bars, aggregate_candles(self.bars, "weekly"))
        self.fetch.assert_called_with(A_SHARE, "daily", expanded=True)
        restarted = BarCache(self.directory, clock=lambda: self.now, fetcher=self.fetch)
        self.assertEqual(restarted.get(A_SHARE, "monthly").bars, aggregate_candles(self.bars, "monthly"))
        self.assertEqual(restarted.get(A_SHARE, "daily", expanded=True).bars, self.bars)
        self.assertEqual(restarted.get(A_SHARE, "daily").bars, self.bars[-100:])
        self.assertEqual(self.fetch.call_count, 2)
        self.assertEqual(len({restarted.key(A_SHARE, v) for v in ("daily", "weekly", "monthly")}), 1)

    def test_new_day_updates_tail_without_deleting_or_refetching_archive(self):
        self.cache.get(A_SHARE, "weekly")
        self.now += timedelta(days=1)
        changed = replace(self.bars[-1], high=999)
        self.fetch.return_value = BarResult((changed,))
        self.cache.get(A_SHARE, "daily")
        self.fetch.assert_called_with(A_SHARE, "daily")
        updated = self.cache.get(A_SHARE, "daily", expanded=True)
        self.assertEqual(updated.bars, (*self.bars[:-1], changed))
        self.assertEqual(self.fetch.call_count, 2)
        self.now += timedelta(days=1)
        self.fetch.return_value = BarResult(message="暂不可用")
        self.assertTrue(self.cache.get(A_SHARE, "monthly").stale)
        self.assertEqual(self.cache.get(A_SHARE, "daily", expanded=True).bars, updated.bars)
        self.assertEqual(self.fetch.call_count, 3)
        self.assertTrue(self.cache.clear())
        self.assertFalse(self.cache.get(A_SHARE, "weekly").bars)
        self.assertEqual(self.fetch.call_count, 4)
