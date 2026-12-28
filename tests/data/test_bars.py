"""Sina history parsing, full-window MAs and cache boundaries."""

from dataclasses import replace
from datetime import datetime, timedelta, timezone
import sqlite3
from pathlib import Path
import tempfile
import threading
import unittest
from unittest.mock import Mock, patch

import requests

from stockwidget.core.config_store import history_cache_dir
from stockwidget.data.bar_cache import BarCache, cache_state
from stockwidget.data.bars import (
    Bar, BarResult, DAILY_HISTORY, HistorySeries, fetch_bars, history_day, intraday_average,
    intraday_timeline, market_now, merge_quote, mini_trend_points, minute_gaps, moving_average,
    _parse_us_minutes, five_minute_bars, parse_sina, request_sina_bars, select_bars, volume_directions,
)


A_SHARE = {"market": "sh", "code": "600519", "type": "沪"}


def sample_bars(count=100):
    day = datetime(2026, 1, 1)
    dates = []
    while len(dates) < count:
        if day.weekday() < 5:
            dates.append(day.strftime("%Y-%m-%d"))
        day += timedelta(days=1)
    return tuple(Bar(date, i + 1, i + 2, i + .5, i + 1, 100) for i, date in enumerate(dates))


class HistoryTests(unittest.TestCase):
    def test_sina_fields_sort_deduplicate_and_ignore_bad_rows(self):
        text = '=[{"day":"2026-09-30 09:31","o":10,"h":12,"l":9,"c":11,"v":123,"a":456},' \
               '{"day":"2026-09-30 09:30","o":10,"h":11,"l":9,"c":10,"v":1},' \
               '{"day":"2026-09-30 09:31","o":11,"h":12,"l":10,"c":11,"v":123,"a":456},' \
               '{"day":"bad","o":10,"h":12,"l":9,"c":11},' \
               '{"day":"2026-09-30 09:33","o":10,"h":NaN,"l":9,"c":11}]'
        bars = parse_sina(text)
        self.assertEqual(len(bars), 2)
        self.assertEqual(bars[1], Bar("2026-09-30 09:31:00", 11, 12, 10, 11, 123, 456))
        self.assertEqual(parse_sina("null"), ())
        self.assertIsNone(parse_sina('[{"day":"2026-09-30","o":10,"h":12,"l":9,"c":11}]', daily=True)[0].average)

    def test_sina_jsonp_dictionary_and_futures_array(self):
        text = 'var foo=([{day:"2026-09-30 09:31:00",open:"10",high:"12",low:"9",close:"11",volume:"5"}]);'
        result = parse_sina(text)
        self.assertEqual(result[0].close, 11)
        self.assertEqual(result[0].volume, 5)
        self.assertIsNone(result[0].amount)
        futures = parse_sina('=([["2026-09-30",10,12,9,11,123,777,888]]);')
        self.assertEqual(futures[0].volume, 123)
        short_keys = parse_sina('[{"d":"2026-09-30","o":10,"h":12,"l":9,"c":11,"v":7}]')
        self.assertEqual(short_keys[0].close, 11)
        self.assertEqual(parse_sina("null"), ())
        with self.assertRaises(ValueError):
            parse_sina('[__import__("os")]')

    def test_sina_daily_time_labels_normalize_before_live_candle_update(self):
        text = '=[{"day":"2026-09-30 15:00:00","open":10,"high":12,"low":9,"close":11,"volume":100}]'
        bars = parse_sina(text, daily=True)
        self.assertEqual(bars[0].time, "2026-09-30")
        quote = {"date": "2026-09-30", "time": "10:00:00", "opening_price": 10,
                 "current_price": 12, "high_price": 12, "low_price": 9, "deals_vol": 120}
        live = merge_quote(bars, A_SHARE, "daily", quote)
        self.assertEqual(len(live), 1)
        self.assertEqual(live[0].close, 12)
        self.assertEqual(parse_sina(text)[0].time, "2026-09-30 15:00:00")

    def test_us_clock_dst_and_sina_exchange_minutes(self):
        instrument = {"market": "us", "code": "aapl"}
        for utc, hour in ((datetime(2026, 7, 1, 14, tzinfo=timezone.utc), 10),
                          (datetime(2026, 1, 2, 15, tzinfo=timezone.utc), 10)):
            self.assertEqual(market_now(instrument, utc).hour, hour)
        bar = _parse_us_minutes('=(" 2026-07-01,15:59:00,123,10,10,9");')[0]
        self.assertEqual(bar.time, "2026-07-01 15:59:00")
        self.assertEqual((bar.open, bar.high, bar.low), (10, 10, 10))

    def test_minute_selection_and_futures_night_session(self):
        bars = tuple(Bar(f"2026-09-{day:02d} 10:00:00", 10, 10, 10, 10) for day in range(20, 30))
        self.assertEqual(len(select_bars(bars, "five_day", A_SHARE)), 5)
        self.assertEqual(len(select_bars(bars, "intraday", A_SHARE)), 1)
        future = {"market": "", "code": "au0", "type": "期"}
        night = (Bar("2026-09-28 21:00:00", 10, 10, 10, 10),
                 Bar("2026-09-29 02:00:00", 10, 10, 10, 10),
                 Bar("2026-09-29 10:00:00", 10, 10, 10, 10))
        self.assertEqual(select_bars(night, "intraday", future), night)

    def test_volume_direction_uses_minute_prices_resets_sessions_and_keeps_daily_candles(self):
        bars = (Bar("2026-09-29 14:58:00", 10, 11, 10, 11),
                Bar("2026-09-29 14:59:00", 9, 10, 9, 10),
                Bar("2026-09-29 15:00:00", 10, 10, 10, 10),
                Bar("2026-09-30 09:31:00", 8, 8, 8, 8),
                Bar("2026-09-30 09:32:00", 7, 9, 7, 9))
        for view in ("intraday", "five_day"):
            self.assertEqual(volume_directions(bars, view, A_SHARE), [1, -1, -1, 0, 1])
        self.assertEqual(volume_directions(bars, "daily", A_SHARE), [1, 1, 1, 1, 1])
        future = {"market": "sh", "code": "au0", "type": "期"}
        night = tuple(replace(bar, time=stamp) for bar, stamp in zip(bars[:3], (
            "2026-09-29 23:59:00", "2026-09-30 00:00:00", "2026-09-30 09:00:00")))
        self.assertEqual(volume_directions(night, "five_day", future), [1, -1, -1])

    def test_ma60_uses_history_before_visible_30_candles(self):
        bars = sample_bars()
        averages = moving_average(bars, 60)
        self.assertTrue(all(value is None for value in averages[:59]))
        self.assertEqual(averages[59], 30.5)
        self.assertEqual(averages[-30], 41.5)
        self.assertEqual(averages[-1], 70.5)
        self.assertEqual(moving_average(bars[:4], 5), [None] * 4)
        with self.assertRaises(ValueError):
            moving_average(bars, 0)

    def test_sina_intraday_average_uses_cumulative_turnover_and_resets_each_day(self):
        bars = parse_sina('=[{"day":"2026-09-29 09:31:00","o":10,"h":11,"l":9,"c":10,"v":100,"a":1000},'
                          '{"day":"2026-09-29 09:32:00","o":20,"h":21,"l":19,"c":20,"v":300,"a":6000},'
                          '{"day":"2026-09-30 09:31:00","o":30,"h":31,"l":29,"c":30,"v":200,"a":6000}]')
        self.assertEqual(intraday_average(bars, A_SHARE), [10, 17.5, 30])
        self.assertTrue(all(bar.average is None for bar in bars))

    def test_intraday_average_preserves_supplied_values_and_handles_missing_turnover(self):
        bars = (Bar("2026-09-29 23:59:00", 10, 10, 10, 10, 100),
                Bar("2026-09-30 00:00:00", 20, 20, 20, 20, 300),
                Bar("2026-09-30 09:00:00", 30, 30, 30, 30, 0))
        futures = {"market": "", "code": "au0", "type": "期"}
        # Night and morning are one futures session; turnover includes a multiplier.
        multiplied = tuple(replace(bar, amount=bar.volume * bar.close * 100) for bar in bars)
        self.assertEqual(intraday_average(multiplied, futures), [10, 17.5, 17.5])
        supplied = (replace(bars[0], time="2026-09-30 09:31:00", average=12),
                    replace(bars[1], time="2026-09-30 09:32:00", average=18))
        self.assertEqual(intraday_average(supplied, A_SHARE), [12, 18])
        missing = tuple(replace(bar, average=None) for bar in supplied)
        self.assertEqual(intraday_average(missing, A_SHARE), [10, 17.5])
        self.assertEqual(intraday_average((replace(missing[0], volume=0),), A_SHARE), [10])

    def test_sina_history_and_safe_empty_state(self):
        bars = sample_bars()
        with patch("stockwidget.data.bars.request_sina_bars", return_value=bars) as sina:
            result = fetch_bars(A_SHARE, "daily")
        self.assertEqual(result.bars, bars)
        sina.assert_called_once_with(A_SHARE, "daily")
        with patch("stockwidget.data.bars.request_sina_bars", side_effect=requests.Timeout("secret URL")):
            result = fetch_bars(A_SHARE, "daily")
        self.assertIn("超时", result.message)
        self.assertNotIn("secret", result.message)
        with patch("stockwidget.data.bars.request_sina_bars", return_value=()):
            result = fetch_bars(A_SHARE, "daily")
        self.assertFalse(result.bars)
        self.assertIn("暂无可用历史数据", result.message)

    def test_short_five_day_window_reports_actual_available_days(self):
        short = tuple(Bar(f"2026-09-{day} 10:00:00", 10, 10, 10, 10) for day in range(27, 30))
        with patch("stockwidget.data.bars.request_sina_bars", return_value=short) as sina:
            result = fetch_bars(A_SHARE, "five_day")
        self.assertEqual(result.bars, short)
        self.assertIn("3 个交易日", result.message)
        sina.assert_called_once_with(A_SHARE, "five_day")

    def test_history_disconnect_remains_a_safe_failure(self):
        with patch("stockwidget.data.bars.requests.get", side_effect=requests.ConnectionError()) as get:
            result = fetch_bars(A_SHARE, "daily")
        self.assertFalse(result.bars)
        self.assertIn("新浪", result.message)
        self.assertEqual(get.call_count, 1)
        self.assertIn("sina", get.call_args.args[0])

    def test_sina_failure_and_short_window_do_not_invent_data(self):
        short = tuple(Bar(f"2026-09-{day} 10:00:00", 10, 10, 10, 10) for day in range(27, 30))
        for response in ((), short, requests.ConnectionError()):
            with self.subTest(response=response), patch(
                "stockwidget.data.bars.request_sina_bars",
                **({"side_effect": response} if isinstance(response, Exception) else {"return_value": response})
            ) as sina:
                result = fetch_bars(A_SHARE, "five_day")
            sina.assert_called_once()
            if response == short:
                self.assertEqual(result.bars, short)
                self.assertIn("3 个交易日", result.message)
            else:
                self.assertFalse(result.bars)

    @patch("stockwidget.data.bars.requests.get")
    def test_request_parameters_and_asset_compatibility(self, get):
        get.return_value.text = '=[{"day":"2026-09-30 15:00:00","open":10,"high":12,"low":9,"close":11}]'
        for instrument in (A_SHARE, {"market":"sz","code":"399001","type":"指"},
                           {"market":"bj","code":"920000","type":"京"},
                           {"market":"sh","code":"au0","type":"期"}):
            self.assertEqual(request_sina_bars(instrument, "daily")[-1].time, "2026-09-30")
            self.assertIn("sina", get.call_args.args[0])
        self.assertEqual(get.call_args.kwargs["params"]["symbol"], "AU0")
        request_sina_bars(A_SHARE, "daily")
        self.assertEqual(get.call_args.kwargs["params"]["datalen"], DAILY_HISTORY)


class CacheTests(unittest.TestCase):
    def setUp(self):
        self.tmp = self.enterContext(tempfile.TemporaryDirectory())
        self.now = datetime(2026, 9, 30, 2, tzinfo=timezone.utc)  # 10:00 Beijing.
        self.fetch = Mock(return_value=BarResult(sample_bars(), "sina"))
        self.cache = BarCache(self.tmp, clock=lambda: self.now, fetcher=self.fetch)

    def test_cache_path_and_keys_separate_markets_and_views(self):
        with patch("stockwidget.core.config_store.config_paths", return_value=self.tmp):
            self.assertEqual(history_cache_dir(), str(Path(self.tmp) / "cache"))
        key = self.cache.key(A_SHARE, "intraday")
        self.assertEqual(key, self.cache.key(A_SHARE, "five_day"))
        for inst, view in (({**A_SHARE,"market":"sz"},"intraday"), (A_SHARE,"daily")):
            self.assertNotEqual(key, self.cache.key(inst, view))

    def test_old_version_cache_is_not_reused_or_migrated(self):
        old = BarResult(sample_bars(), "retired")
        payload = {"saved_at":self.now.timestamp(), "stamp":"old", "active":False,
                   "day":"2026-09-30", "source":old.source}
        self.assertTrue(self.cache._write("old-version-key", payload, old.bars))
        result = self.cache.get(A_SHARE, "daily")
        self.assertFalse(result.cached)
        self.assertEqual(result.source, "sina")
        self.fetch.assert_called_once_with(A_SHARE, "daily")
        self.assertTrue(self.cache.get(A_SHARE, "daily").cached)

    def test_shared_minutes_hit_then_expire_during_trading(self):
        bars = tuple(Bar(f"2026-09-{day} 10:00:00", 10, 10, 10, 10) for day in range(24, 30))
        self.fetch.return_value = BarResult(bars, "sina")
        self.cache.get(A_SHARE, "intraday")
        self.assertEqual(self.fetch.call_args.args[1], "five_day")
        result = self.cache.get(A_SHARE, "five_day")
        self.assertTrue(result.cached)
        self.assertEqual(len(result.bars), 5)
        self.assertEqual(self.fetch.call_count, 1)
        self.now += timedelta(seconds=61)
        self.cache.get(A_SHARE, "intraday")
        self.assertEqual(self.fetch.call_count, 2)

    def test_daily_download_once_per_exchange_day_even_after_close(self):
        self.cache.get(A_SHARE, "daily")
        self.now += timedelta(seconds=61)
        self.assertTrue(self.cache.get(A_SHARE, "daily").cached)
        self.now += timedelta(seconds=240)
        self.cache.get(A_SHARE, "daily")
        self.assertEqual(self.fetch.call_count, 1)
        self.now = datetime(2026, 9, 30, 8, tzinfo=timezone.utc)
        self.assertTrue(self.cache.get(A_SHARE, "daily").cached)
        self.now += timedelta(hours=2)
        self.assertTrue(self.cache.get(A_SHARE, "daily").cached)
        self.now += timedelta(days=1)
        self.assertFalse(self.cache.get(A_SHARE, "daily").cached)
        self.assertEqual(self.fetch.call_count, 2)

    def test_failed_refresh_preserves_stale_data_and_corruption_recovers(self):
        self.cache.get(A_SHARE, "daily")
        self.now += timedelta(days=1)
        self.fetch.return_value = BarResult(message="暂无可用历史数据")
        result = self.cache.get(A_SHARE, "daily")
        self.assertTrue(result.stale)
        self.assertEqual(len(result.bars), 100)
        db = sqlite3.connect(self.cache.database)
        try:
            self.assertEqual(db.execute("SELECT COUNT(*) FROM bars").fetchone()[0], 100)
        finally:
            db.close()
        self.cache.get(A_SHARE, "daily")
        self.assertEqual(self.fetch.call_count, 2)  # Five-minute outage backoff.
        self.cache.database.write_bytes(b"broken SQLite cache")
        self.fetch.return_value = BarResult(sample_bars(), "sina")
        self.assertTrue(self.cache.get(A_SHARE, "daily").bars)

    def test_negative_cache_recovers_and_disk_failure_is_nonfatal(self):
        self.fetch.return_value = BarResult(message="暂无可用历史数据")
        self.cache.get(A_SHARE, "daily")
        self.assertTrue(self.cache.get(A_SHARE, "daily").cached)
        self.assertEqual(self.fetch.call_count, 1)
        self.now += timedelta(minutes=6)
        self.fetch.return_value = BarResult(sample_bars(), "sina")
        with patch("stockwidget.data.bar_cache.sqlite3.connect", side_effect=sqlite3.OperationalError("Disk unavailable")):
            self.assertTrue(self.cache.get(A_SHARE, "daily").bars)

    def test_sqlite_roundtrip_preserves_precision_nulls_and_separate_series(self):
        precise = Bar("2026-09-30", 1234.567890123456, 1235.678901234567,
                      1233.456789012345, 1234.678901234567, 123456789.5, None, None)
        instruments = (A_SHARE, {**A_SHARE,"market":"sz"})
        for instrument in instruments:
            self.fetch.return_value = BarResult((precise,), "sina")
            self.cache.get(instrument, "daily")
        restarted = BarCache(self.tmp, clock=lambda: self.now, fetcher=Mock(side_effect=AssertionError("Cache miss")))
        for instrument in instruments:
            with self.subTest(market=instrument["market"]):
                result = restarted.get(instrument, "daily")
                self.assertTrue(result.cached)
                self.assertEqual(result.bars, (precise,))
        self.assertEqual(list(Path(self.tmp).glob("*.json")), [])

    def test_failed_sqlite_transaction_keeps_previous_complete_entry(self):
        self.cache.get(A_SHARE, "daily")
        db = sqlite3.connect(self.cache.database)
        try:
            db.execute("CREATE TRIGGER fail_write BEFORE INSERT ON bars BEGIN SELECT RAISE(ABORT, 'disk failure'); END")
        finally:
            db.close()
        original_day = self.now
        self.now += timedelta(days=1)
        new = (Bar("2026-10-01", 10, 11, 9, 10),)
        self.fetch.return_value = BarResult(new, "sina")
        self.assertEqual(self.cache.get(A_SHARE, "daily").bars, new)
        restarted = BarCache(self.tmp, clock=lambda: original_day, fetcher=Mock(side_effect=AssertionError("Cache miss")))
        self.assertEqual(restarted.get(A_SHARE, "daily").bars, sample_bars())

    def test_clear_removes_history_only_and_late_download_cannot_restore_it(self):
        self.cache.get(A_SHARE, "daily")
        legacy = Path(self.tmp) / ("a" * 64 + ".json")
        legacy.write_text("{}", encoding="utf-8")
        unrelated = Path(self.tmp) / "config.json"
        unrelated.write_text("{}", encoding="utf-8")
        started, release = threading.Event(), threading.Event()
        def download(*_args):
            started.set()
            release.wait(3)
            return BarResult(sample_bars(), "sina")
        self.cache.fetcher = download
        old_generation = self.cache.generation
        worker = threading.Thread(target=lambda: self.cache.get(A_SHARE, "five_day"))
        worker.start()
        try:
            self.assertTrue(started.wait(2))
            self.assertTrue(self.cache.clear())
            self.assertTrue(worker.is_alive())  # Clear doesn't wait for the network.
            release.set()
            worker.join(2)
            self.assertFalse(worker.is_alive())
            self.assertFalse(self.cache.database.exists())
            self.assertFalse(legacy.exists())
            self.assertTrue(unrelated.exists())
            self.cache.fetcher = Mock(return_value=BarResult(sample_bars(), "sina"))
            self.cache.get(A_SHARE, "daily", generation=old_generation)
            self.cache.fetcher.assert_not_called()  # A worker queued before clear.
            self.assertTrue(self.cache.get(A_SHARE, "daily").bars)
            self.assertTrue(self.cache.database.exists())
        finally:
            release.set()
            worker.join(3)

    def test_locked_database_is_preserved_and_clear_failure_is_reported(self):
        self.cache.get(A_SHARE, "daily")
        before = self.cache.database.read_bytes()
        with patch("stockwidget.data.bar_cache.sqlite3.connect", side_effect=sqlite3.OperationalError("database is locked")):
            self.assertTrue(self.cache.get(A_SHARE, "daily").bars)
        self.assertEqual(self.cache.database.read_bytes(), before)
        with patch.object(self.cache, "_remove_database", side_effect=PermissionError("in use")):
            self.assertFalse(self.cache.clear())
        self.assertTrue(self.cache.database.exists())

    def test_cache_size_and_clear_share_legacy_and_database_file_scope(self):
        paths = [self.cache.database, Path(self.tmp) / "history.sqlite3-journal",
                 Path(self.tmp) / ("b" * 64 + ".json"), Path(self.tmp) / ("a" * 64 + ".tmp")]
        for path in paths:
            path.write_bytes(b"data")
        private = Path(self.tmp) / "archive.tmp"
        private.write_bytes(b"private")
        self.assertEqual(self.cache.size_bytes(), 16)
        self.assertTrue(self.cache.clear())
        self.assertEqual(self.cache.size_bytes(), 0)
        self.assertTrue(all(not p.exists() for p in paths))
        self.assertEqual(private.read_bytes(), b"private")

    def test_linked_sidecar_prevents_sqlite_open_and_partial_removal(self):
        self.cache.get(A_SHARE, "daily")
        before = self.cache.database.read_bytes()
        private = Path(self.tmp) / "private"
        private.write_bytes(b"keep")
        link = Path(self.tmp) / "history.sqlite3-journal"
        try:
            link.symlink_to(private)
        except OSError:
            self.skipTest("此环境不支持创建符号链接")
        with self.assertRaises(OSError):
            self.cache._connect()
        self.assertFalse(self.cache.clear())
        self.assertTrue(link.is_symlink())
        self.assertEqual(private.read_bytes(), b"keep")
        self.assertEqual(self.cache.database.read_bytes(), before)

    def test_us_and_futures_trading_windows(self):
        us = {"market": "us", "code": "aapl"}
        self.assertTrue(cache_state(us, datetime(2026, 7, 1, 14, tzinfo=timezone.utc))[1])
        self.assertFalse(cache_state(us, datetime(2026, 7, 1, 22, tzinfo=timezone.utc))[1])
        futures = {"market": "", "code": "au0", "type": "期"}
        self.assertTrue(cache_state(futures, datetime(2026, 9, 28, 14, tzinfo=timezone.utc))[1])
        self.assertTrue(cache_state(futures, datetime(2026, 9, 28, 17, tzinfo=timezone.utc))[1])

    def test_minute_cache_accumulates_short_sina_windows(self):
        short = lambda days: tuple(Bar(f"2026-09-{day} 10:00:00", 10, 10, 10, 10) for day in days)
        self.fetch.return_value = BarResult(short(range(24, 27)), "sina", "接口仅返回 3 个交易日")
        self.cache.get(A_SHARE, "five_day")
        self.now += timedelta(minutes=2)
        self.fetch.return_value = BarResult(short(range(27, 30)), "sina", "接口仅返回 3 个交易日")
        result = self.cache.get(A_SHARE, "five_day")
        self.assertEqual(len(result.bars), 5)
        self.assertEqual(result.message, "")
        self.now += timedelta(minutes=2)
        self.cache.get(A_SHARE, "five_day")
        self.assertEqual(len(self.cache.get(A_SHARE, "five_day").bars), 5)

    def test_missing_minutes_repair_bypasses_ttl_but_preserves_failure_backoff(self):
        self.cache.get(A_SHARE, "five_day")
        self.cache.get(A_SHARE, "five_day", repair=True)
        self.assertEqual(self.fetch.call_count, 2)
        self.fetch.return_value = BarResult(message="暂无可用历史数据")
        self.assertTrue(self.cache.get(A_SHARE, "five_day", repair=True).stale)
        self.cache.get(A_SHARE, "five_day", repair=True)
        self.assertEqual(self.fetch.call_count, 3)



class IntradayTimelineTests(unittest.TestCase):
    def test_five_minute_display_aggregates_ohlc_quantities_and_preserves_cumulative_average(self):
        start = datetime(2026, 9, 30, 9, 31)
        bars = tuple(Bar((start + timedelta(minutes=i)).isoformat(" "), 10 + i, 11 + i, 9 + i,
                         10 + i, 100, (10 + i) * 100) for i in range(12))
        result = five_minute_bars(bars, A_SHARE)
        self.assertEqual([bar.time[11:16] for bar in result], ["09:35", "09:40", "09:45"])
        self.assertEqual(result[0], Bar("2026-09-30 09:35:00", 10, 15, 9, 14, 500, 6000, 12))
        self.assertEqual([bar.volume for bar in result], [500, 500, 200])
        self.assertEqual(result[-1].average, 15.5)
        self.assertEqual(len(bars), 12)
        index = {**A_SHARE, "type": "指"}
        self.assertEqual(five_minute_bars(bars, index)[-1].average, 15.5)
        self.assertIsNone(five_minute_bars((replace(bars[0], amount=None), bars[1]), A_SHARE)[0].amount)

    def test_five_minute_buckets_keep_breaks_days_and_overnight_closing_minutes(self):
        stamps = ("2026-09-29 11:29:00", "2026-09-29 11:30:00", "2026-09-29 13:00:00",
                  "2026-09-29 13:01:00", "2026-09-30 09:31:00")
        bars = tuple(Bar(stamp, 10, 11, 9, 10, 100) for stamp in stamps)
        result = five_minute_bars(bars, A_SHARE)
        self.assertEqual([bar.time for bar in result], ["2026-09-29 11:30:00", "2026-09-29 13:05:00", "2026-09-30 09:35:00"])
        self.assertEqual([bar.volume for bar in result], [200, 200, 100])
        night = tuple(Bar(stamp, 10, 11, 9, 10, 100) for stamp in ("2026-09-25 23:59:00", "2026-09-26 00:00:00"))
        self.assertEqual(len(five_minute_bars(night, {"code": "au0", "type": "期"})), 1)

    def setUp(self):
        self.now = datetime(2026, 9, 30, 2, tzinfo=timezone.utc)

    def test_mini_trend_uses_five_minute_closes_and_keeps_latest_unfinished_bucket(self):
        start = datetime(2026, 9, 30, 9, 30)
        bars = tuple(Bar((start + timedelta(minutes=i)).isoformat(" "), 100, 110, 100, 101 + i)
                     for i in range(8))
        points = mini_trend_points(bars, A_SHARE, self.now)
        self.assertEqual([price for _, price in points], [100, 105, 108])
        self.assertEqual(points[0][0], 0)
        self.assertTrue(all(a[0] < b[0] for a, b in zip(points, points[1:])))
        self.assertLess(points[-1][0], .05)  # Still near opening on a complete day's axis.
        later = (*bars[:-1], replace(bars[-1], close=109))
        self.assertEqual(mini_trend_points(later, A_SHARE, self.now)[:-1], points[:-1])
        self.assertEqual(mini_trend_points(later, A_SHARE, self.now)[-1][1], 109)
        self.assertEqual(len(bars), 8)  # Detailed chart input remains minute resolution.

    def test_mini_trend_does_not_invent_samples_across_breaks_or_midnight(self):
        for instrument, times in (
            (A_SHARE, ("2026-09-30 11:29:00", "2026-09-30 11:30:00", "2026-09-30 13:00:00")),
            ({"market": "", "code": "au0", "type": "期"},
             ("2026-09-29 23:59:00", "2026-09-30 00:00:00", "2026-09-30 00:01:00")),
            ({"market": "gb"}, ("2026-09-29 09:31:00", "2026-09-29 09:32:00", "2026-09-29 09:39:00")),
        ):
            with self.subTest(instrument=instrument):
                bars = tuple(Bar(stamp, 100, 103, 100, 100 + i) for i, stamp in enumerate(times))
                points = mini_trend_points(bars, instrument, self.now)
                expected = [100, 101, 102] if instrument == A_SHARE else [100, 102] if not instrument["market"] else [101, 102]
                self.assertEqual([price for _, price in points], expected)
                self.assertTrue(all(a[0] < b[0] for a, b in zip(points, points[1:])))
        self.assertEqual(mini_trend_points((), A_SHARE, self.now), ())

    def test_intraday_timeline_uses_exchange_close_and_skips_breaks_and_past_days(self):
        for instrument, stamp, now, opening, closing in (
                (A_SHARE, "2026-09-30 10:00:00", self.now, "09:30", "15:00"),
                ({"market": "hk"}, "2026-09-30 10:00:00", self.now, "09:30", "16:00"),
                ({"market": "us"}, "2026-07-01 10:00:00", datetime(2026, 7, 1, 14, tzinfo=timezone.utc), "09:30", "16:00"),
                ({"market": "us"}, "2026-01-05 10:00:00", datetime(2026, 1, 5, 15, tzinfo=timezone.utc), "09:30", "16:00")):
            with self.subTest(instrument=instrument, stamp=stamp):
                bars = (Bar(stamp, 10, 10, 10, 10),)
                timeline = intraday_timeline(bars, instrument, now)
                self.assertEqual((timeline[0][11:16], timeline[-1][11:16]), (opening, closing))
                self.assertIn(stamp, timeline)
                self.assertEqual(intraday_timeline(bars, instrument, now + timedelta(days=1)), ())
                if instrument.get("market") in {"sh", "hk"}:
                    self.assertFalse(any("12:30" in time for time in timeline))
        self.assertEqual(intraday_timeline((Bar("2026-09-30 10:00:00", 10, 10, 10, 10),), {"market": "gb"}, self.now), ())

    def test_futures_timeline_keeps_observed_night_and_extends_to_day_close(self):
        night = Bar("2026-09-25 21:30:00", 10, 10, 10, 10)  # Friday night belongs to Monday.
        for product, night_close in (("au", "02:30"), ("cu", "01:00"), ("rb", "23:00")):
            with self.subTest(product=product):
                instrument = {"market": "sh", "type": "期", "code": product + "0"}
                timeline = intraday_timeline((night,), instrument, datetime(2026, 9, 25, 14, tzinfo=timezone.utc))
                self.assertTrue(timeline[-1].endswith("2026-09-28 15:00:00"))
                self.assertTrue(any(stamp[11:16] == night_close for stamp in timeline))
                self.assertFalse(any(stamp.startswith("2026-09-27") for stamp in timeline))
                day_only = (replace(night, time="2026-09-28 10:00:00"),)
                self.assertTrue(intraday_timeline(day_only, instrument, datetime(2026, 9, 28, 2, tzinfo=timezone.utc))[0].endswith("09:00:00"))


class LiveHistoryTests(unittest.TestCase):
    def setUp(self):
        self.now = datetime(2026, 9, 30, 1, 31, tzinfo=timezone.utc)
        self.quote = {"date": "2026-09-30", "time": "09:30:10", "current_price": 11,
                      "opening_price": 10, "high_price": 12, "low_price": 9,
                      "deals_vol": 120, "deals_amt": 1320}
        self.minute = Bar("2026-09-30 09:31:00", 10, 11, 9, 10, 100, 1000, 10)

    def test_opening_price_is_preserved_before_first_completed_minute_and_when_endpoint_omits_it(self):
        for instrument, quote_time, expected_stamp in (
                (A_SHARE, {"date": "2026-09-30", "time": "09:30:20"}, "2026-09-30 09:30:00"),
                ({"market": "hk", "type": "港"}, {"date": "2026-09-30", "time": "09:30:20"}, "2026-09-30 09:30:00"),
                ({"market": "us", "type": "美"}, {"date": "2026-07-01", "time": "21:30:20"}, "2026-07-01 09:30:00")):
            with self.subTest(instrument=instrument):
                quote = {**self.quote, **quote_time}
                bars = merge_quote((), instrument, "intraday", quote, gaps=True)
                domestic = instrument.get("market") == "sh"
                expected_live = Bar(expected_stamp.replace("09:30", "09:31") if domestic else expected_stamp,
                                    10, 11, 10, 11, 120, 1320, 11)
                self.assertEqual(bars, ((Bar(expected_stamp, 10, 10, 10, 10, 0, 0), expected_live)
                                        if domestic else (expected_live,)))
                later_clock = datetime.fromisoformat(f"{quote['date']} {quote['time']}") + timedelta(minutes=1)
                quote = {**quote, "date": later_clock.strftime("%Y-%m-%d"), "time": later_clock.strftime("%H:%M:%S")}
                downloaded = replace(expected_live, time=expected_stamp.replace("09:30", "09:31"))
                supplemented = merge_quote((downloaded,), instrument, "intraday", quote)
                self.assertEqual(supplemented[0], Bar(expected_stamp, 10, 10, 10, 10, 0, 0))
                self.assertEqual(supplemented[-1].volume, 0 if domestic else downloaded.volume)
                self.assertIn(downloaded, supplemented)
                # Correct an old/current first minute without replacing its observed close or volume.
                old = replace(expected_live, time=expected_stamp, open=11, high=11, low=11)
                corrected = merge_quote((old, downloaded), instrument, "intraday", quote)[0]
                self.assertEqual((corrected.open, corrected.high, corrected.low, corrected.close, corrected.volume),
                                 (10, 11, 10, 11, 120))
        for invalid in ({"time": "09:29:59"}, {"opening_price": 0}, {"date": "2026-10-03"}):
            self.assertEqual(merge_quote((), A_SHARE, "intraday", {**self.quote, **invalid}), ())
        future = {"market": "", "code": "au0", "type": "期"}
        self.assertEqual(len(merge_quote((), future, "intraday", {**self.quote, "time": "21:31:20"})), 1)

    def test_index_turnover_is_not_an_average_in_index_points(self):
        for market, code, price in (("sh", "000001", 3842), ("sz", "399001", 12887), ("sz", "399006", 3135)):
            with self.subTest(code=code):
                instrument = {"market": market, "code": code, "type": "指"}
                # Old caches can contain a component-price average near 15.
                minute = replace(self.minute, open=price, high=price, low=price, close=price, average=15)
                quote = {**self.quote, "opening_price": price, "current_price": price,
                         "deals_vol": 100, "deals_amt": 1500}
                self.assertIsNone(merge_quote((minute,), instrument, "intraday", quote)[-1].average)
                payload = f'=[{{"day":"2026-09-30 09:31","o":{price},"h":{price},"l":{price},"c":{price},"v":1,"a":1500}}]'
                self.assertIsNone(parse_sina(payload)[0].average)
                later = replace(minute, time="2026-09-30 09:32:00", close=price + 2, volume=300)
                self.assertEqual(intraday_average((minute, later), instrument), [price, price + 1])

    def test_zero_change_uses_latest_session_previous_close_without_guessing(self):
        cases = ((A_SHARE, "2026-09-29 15:00:00"),
                 ({"market": "hk", "code": "00700", "type": "港"}, "2026-09-29 16:00:00"),
                 ({"market": "us", "code": "aapl", "type": "美"}, "2026-09-29 15:59:00"))
        for instrument, previous_time in cases:
            with self.subTest(market=instrument["market"]):
                previous = replace(self.minute, time=previous_time, close=9)
                # Five-day reference belongs to its newest day, not the first day's open.
                first = replace(self.minute, time="2026-09-28 09:31:00", open=7, close=7)
                series = HistorySeries(instrument, "five_day")
                series.set_history(BarResult((first, previous, self.minute), "sina"), "2026-09-30", self.now)
                self.assertEqual(series.reference_price, 9)
        series = HistorySeries(A_SHARE, "intraday")
        previous = replace(self.minute, time="2026-09-29 15:00:00", close=9)
        series.set_history(BarResult((previous, self.minute), "sina"), "2026-09-30", self.now)
        series.update_quote({**self.quote, "prev_close": 8.5})
        self.assertEqual(series.reference_price, 8.5)
        series.update_quote({**self.quote, "time": "09:30:00", "prev_close": 5})
        self.assertEqual(series.reference_price, 8.5)  # Rejected old quote cannot change zero.
        for previous_close in (0, float("nan"), float("inf")):
            series.update_quote({**self.quote, "prev_close": previous_close})
            self.assertEqual(series.reference_price, 9)
        for bars in ((self.minute,), (replace(previous, time="2026-09-29 09:31:00"), self.minute), ()):
            with self.subTest(bars=bars):
                series = HistorySeries(A_SHARE, "five_day")
                series.set_history(BarResult(bars, "sina"), "2026-09-30", self.now)
                self.assertIsNone(series.reference_price)

    def test_current_minute_updates_then_appends_between_reconciliations(self):
        series = HistorySeries(A_SHARE, "intraday")
        series.update_quote(self.quote)
        self.assertTrue(series.needs_download(self.now))
        series.set_history(BarResult((self.minute,), "sina"), "2026-09-30", self.now)
        self.assertEqual(series.result.bars[-1], Bar(self.minute.time, 10, 11, 9, 11, 120, 1320, 11))
        for second, price, volume in ((20, 12, 130), (30, 10.5, 140)):
            series.update_quote({**self.quote, "time": f"09:30:{second}", "current_price": price,
                                 "deals_vol": volume, "deals_amt": volume * 11})
        self.assertEqual(len(series.result.bars), 2)
        self.assertEqual((series.result.bars[-1].close, series.result.bars[-1].high), (10.5, 12))
        series.update_quote({**self.quote, "time": "09:31:01", "current_price": 12, "deals_vol": 150, "deals_amt": 1650})
        self.assertEqual(len(series.result.bars), 3)
        self.assertEqual(series.result.bars[-1].volume, 10)
        self.assertEqual(series.result.bars[-1].average, 11)
        self.assertTrue(series.needs_download(self.now + timedelta(minutes=10)))

    def test_preopening_quote_cannot_supply_a_different_sessions_reference(self):
        previous = Bar("2026-09-28 15:00:00", 8, 8, 8, 8)
        plotted = Bar("2026-09-29 09:31:00", 9, 9, 9, 9)
        series = HistorySeries(A_SHARE, "intraday")
        series.set_history(BarResult((previous, plotted), "sina"), "2026-09-30", self.now)
        series.update_quote({**self.quote, "time": "09:20:00", "opening_price": 0, "prev_close": 9})
        self.assertEqual(series.reference_price, 8)
        self.assertEqual(series.reference_price_for(series.result.bars), 8)
        self.assertIsNone(series.reference_price_for((plotted,)))

    def test_live_bootstrap_reference_uses_accepted_quote_without_mutating_history(self):
        series = HistorySeries(A_SHARE, "intraday")
        quote = {**self.quote, "time": "09:30:20", "prev_close": 9}
        series.update_quote(quote)
        bars = merge_quote(series.result.bars, A_SHARE, "intraday", quote)
        self.assertEqual(series.reference_price_for(bars), 9)
        self.assertEqual(series.result.bars, ())
        self.assertIsNone(series.reference_price)
        self.assertIsNone(series.reference_price_for((replace(bars[0], time="2026-09-29 09:30:00"),)))

    def test_missing_minute_requests_repair_and_does_not_invent_its_volume(self):
        series = HistorySeries(A_SHARE, "five_day")
        series.set_history(BarResult((self.minute,), "sina"), "2026-09-30", self.now)
        series.update_quote({**self.quote, "time": "09:32:01", "deals_vol": 180})
        self.assertTrue(series.needs_download(self.now + timedelta(minutes=2)))
        self.assertEqual(series.result.bars[-1].volume, 0)
        series.update_quote({**self.quote, "time": "09:32:20", "deals_vol": 190})
        self.assertEqual(series.result.bars[-1].volume, 10)
        series.set_history(BarResult((self.minute,), "sina"), "2026-09-30", self.now + timedelta(minutes=2))
        self.assertFalse(series.needs_download(self.now + timedelta(minutes=3)))
        self.assertTrue(series.needs_download(self.now + timedelta(minutes=8)))
        missing = Bar("2026-09-30 09:32:00", 11, 11, 11, 11, 60, 660, 11)
        series.set_history(BarResult((self.minute, missing), "sina"), "2026-09-30", self.now + timedelta(minutes=8))
        self.assertFalse(series.repair_needed)
        self.assertEqual(series.result.bars[-1].volume, 30)

    def test_lunch_break_is_not_missing_data_but_an_actual_hole_is(self):
        start = datetime(2026, 9, 30, 9, 31)
        bars = tuple(Bar((start + timedelta(minutes=i)).isoformat(" "), 10, 10, 10, 10) for i in range(120))
        current = datetime(2026, 9, 30, 13)
        self.assertFalse(minute_gaps(bars, A_SHARE, current))
        self.assertTrue(minute_gaps(bars[:-2], A_SHARE, current))

    def test_daily_candle_updates_cumulative_ohlc_and_refreshes_next_day(self):
        series = HistorySeries(A_SHARE, "daily")
        bars = (Bar("2026-09-29", 9, 10, 8, 9, 100), Bar("2026-09-30", 10, 11, 9, 10, 100))
        series.set_history(BarResult(bars, "sina"), "2026-09-30", self.now)
        series.update_quote(self.quote)
        self.assertEqual(series.result.bars[-1], Bar("2026-09-30", 10, 12, 9, 11, 120, 1320))
        self.assertFalse(series.needs_download(self.now + timedelta(hours=6)))
        series.update_quote({**self.quote, "date": "2026-10-01", "current_price": 12, "opening_price": 11})
        self.assertEqual(len(series.result.bars), 3)
        self.assertEqual(series.result.bars[-1].time, "2026-10-01")
        self.assertTrue(series.needs_download(self.now + timedelta(days=1)))

    def test_unknown_invalid_and_out_of_order_quotes_preserve_data(self):
        series = HistorySeries(A_SHARE, "intraday")
        series.set_history(BarResult((self.minute,), "sina"), "2026-09-30", self.now)
        series.update_quote(self.quote)
        bars = series.result.bars
        for change in ({"date": "", "time": ""}, {"current_price": 0}, {"opening_price": 0},
                       {"current_price": float("nan")}, {"time": "09:30:09"}):
            series.update_quote({**self.quote, **change})
            self.assertEqual(series.result.bars, bars)

    def test_us_clock_and_futures_night_use_the_exchange_trading_day(self):
        us = {"market": "us", "code": "aapl", "type": "美"}
        quote = {**self.quote, "date": "2026-07-02", "time": "03:59:30"}
        self.assertEqual(merge_quote((), us, "daily", quote)[-1].time, "2026-07-01")
        self.assertEqual(merge_quote((), us, "five_day", quote)[-1].time, "2026-07-01 15:59:00")
        future = {"market": "", "code": "au0", "type": "期"}
        quote = {**self.quote, "date": "2026-09-30", "time": "21:01:00"}
        self.assertEqual(merge_quote((), future, "daily", quote)[-1].time, "2026-10-01")
        self.assertFalse(minute_gaps((), future, datetime(2026, 9, 30, 21, 1)))
        self.assertEqual(history_day(future, datetime(2026, 9, 30, 13, 1, tzinfo=timezone.utc)), "2026-10-01")
        midnight = (Bar("2026-09-30 23:59:00", 10, 10, 10, 10),
                    Bar("2026-10-01 00:00:00", 10, 10, 10, 10))
        self.assertFalse(minute_gaps(midnight, future, datetime(2026, 10, 1, 0, 1)))
        self.assertTrue(minute_gaps(midnight[:1], future, datetime(2026, 10, 1, 0, 1)))

    def test_live_and_sina_history_volumes_use_the_same_unit(self):
        bars = parse_sina('[{"day":"2026-09-30 09:31:00","o":10,"h":12,"l":9,"c":11,"v":100}]')
        quote = {**self.quote, "deals_vol": 100}
        result = merge_quote(bars, A_SHARE, "intraday", quote)
        self.assertEqual(result[-1].volume, 100)

    def test_failed_repairs_keep_minutes_already_observed_live(self):
        series = HistorySeries(A_SHARE, "five_day")
        series.set_history(BarResult((self.minute,), "sina"), "2026-09-30", self.now)
        series.update_quote({**self.quote, "time": "09:32:10"})
        series.update_quote({**self.quote, "time": "09:34:10", "current_price": 12})
        series.set_history(BarResult((self.minute,), "sina", "更新失败", cached=True, stale=True),
                           "2026-09-30", self.now)
        self.assertEqual([bar.time[11:16] for bar in series.result.bars], ["09:30", "09:31", "09:33", "09:35"])
        self.assertEqual(series.result.bars[-1].close, 12)
        series.set_history(BarResult(message="处理失败"), "2026-09-30", self.now)
        self.assertEqual(len(series.result.bars), 4)
        self.assertTrue(series.result.stale)
        series.set_history(BarResult((self.minute,), "sina"), "2026-09-30", self.now)
        self.assertIn("09:33", [bar.time[11:16] for bar in series.result.bars])

    def test_repair_keeps_the_current_minute_extrema_observed_during_download(self):
        series = HistorySeries(A_SHARE, "intraday")
        series.set_history(BarResult((self.minute,), "sina"), "2026-09-30", self.now)
        series.update_quote({**self.quote, "current_price": 12})
        series.update_quote({**self.quote, "time": "09:30:20", "current_price": 10})
        series.set_history(BarResult((self.minute,), "sina"), "2026-09-30", self.now)
        self.assertEqual((series.result.bars[-1].high, series.result.bars[-1].close), (12, 10))

    def test_empty_history_retries_after_backoff_even_if_a_live_candle_exists(self):
        series = HistorySeries(A_SHARE, "daily")
        series.update_quote(self.quote)
        series.set_history(BarResult(message="暂无可用历史数据"), "2026-09-30", self.now)
        self.assertTrue(series.result.bars)
        self.assertFalse(series.needs_download(self.now + timedelta(minutes=4)))
        self.assertTrue(series.needs_download(self.now + timedelta(minutes=6)))


class LiveMinuteVolumeTests(unittest.TestCase):
    quote = {"date": "2026-09-30", "time": "09:32:20", "current_price": 10,
             "opening_price": 10, "deals_vol": 190, "deals_amt": 1900}
    bars = (Bar("2026-09-30 09:31:00", 10, 10, 10, 10, 100, 1000),
            Bar("2026-09-30 09:32:00", 10, 10, 10, 10, 50, 500),
            Bar("2026-09-30 09:33:00", 10, 10, 10, 10, 20, 200))

    def test_domestic_partial_candle_uses_its_end_label_and_preserves_completed_volumes(self):
        for market in ("sh", "sz", "bj"):
            with self.subTest(market=market):
                bars = merge_quote(self.bars, {**A_SHARE, "market": market}, "intraday", self.quote)
                self.assertEqual(bars[-1].time, "2026-09-30 09:33:00")
                self.assertEqual((bars[-1].volume, bars[-1].amount), (40, 400))
                self.assertEqual(bars[-3:-1], self.bars[:2])
                self.assertEqual(sum(bar.volume for bar in bars), self.quote["deals_vol"])

    def test_crossing_a_minute_does_not_add_new_trades_to_the_previous_candle(self):
        quote = {**self.quote, "time": "09:32:03", "deals_vol": 160, "deals_amt": 1600}
        bars = merge_quote(self.bars[:2], A_SHARE, "intraday", quote)
        self.assertEqual(bars[-2], self.bars[1])
        self.assertEqual((bars[-1].time, bars[-1].volume), ("2026-09-30 09:33:00", 10))

    def test_opening_closing_and_exact_minute_ticks_stay_in_the_correct_interval(self):
        for clock, end in (("09:30:00", "09:31"), ("09:30:57", "09:31"),
                           ("09:31:00", "09:31"), ("09:31:03", "09:32"),
                           ("11:30:03", "11:30"), ("13:00:00", "13:01"), ("15:00:03", "15:00")):
            with self.subTest(clock=clock):
                bars = merge_quote((), A_SHARE, "intraday", {**self.quote, "time": clock})
                self.assertEqual(bars[-1].time[11:16], end)

    def test_live_minutes_are_periodically_reconciled_without_polling_unchanged_quotes(self):
        now = datetime(2026, 9, 30, 1, 32, 20, tzinfo=timezone.utc)
        series = HistorySeries(A_SHARE, "intraday")
        series.update_quote(self.quote)
        series.set_history(BarResult(self.bars), "2026-09-30", now)
        series.update_quote({**self.quote, "time": "09:32:50", "deals_vol": 210})
        self.assertFalse(series.needs_download(now + timedelta(seconds=59)))
        self.assertTrue(series.needs_download(now + timedelta(seconds=60)))
        completed = replace(self.bars[1], volume=60, amount=600)
        partial = replace(self.bars[2], volume=50, amount=500)
        series.set_history(BarResult((self.bars[0], completed, partial)), "2026-09-30", now + timedelta(seconds=60))
        self.assertEqual(series.result.bars[-2], completed)
        self.assertEqual(series.result.bars[-1].volume, 50)
        self.assertFalse(series.needs_download(now + timedelta(minutes=5)))

    def test_daily_candle_keeps_the_quote_date_near_midnight(self):
        result = merge_quote((), A_SHARE, "daily", {**self.quote, "time": "23:59:59"})
        self.assertEqual(result[-1].time, "2026-09-30")

    def test_index_quote_totals_cannot_inflate_historical_minute_or_daily_volume(self):
        instrument = {"market": "sz", "code": "399001", "type": "指"}
        quote = {**self.quote, "deals_vol": 25000, "deals_amt": 250000}
        result = merge_quote(self.bars, instrument, "intraday", quote)
        self.assertEqual((result[-1].volume, result[-1].amount), (20, 200))
        appended = merge_quote(self.bars, instrument, "intraday", {**quote, "time": "09:33:03"})
        self.assertEqual((appended[-1].volume, appended[-1].amount), (0, None))
        daily = replace(self.bars[0], time="2026-09-30")
        result = merge_quote((daily,), instrument, "daily", quote)
        self.assertEqual((result[-1].volume, result[-1].amount), (100, 1000))
        self.assertEqual(result[-1].close, quote["current_price"])

    def test_index_daily_volume_is_reconciled_at_a_lower_frequency(self):
        now = datetime(2026, 9, 30, 1, 32, 20, tzinfo=timezone.utc)
        instrument = {"market": "sz", "code": "399001", "type": "指"}
        series = HistorySeries(instrument, "daily")
        series.update_quote(self.quote)
        series.set_history(BarResult((replace(self.bars[0], time="2026-09-30"),)), "2026-09-30", now)
        series.update_quote({**self.quote, "time": "09:33:20"})
        self.assertFalse(series.needs_download(now + timedelta(minutes=4)))
        self.assertTrue(series.needs_download(now + timedelta(minutes=5)))

    def test_incremental_series_matches_full_merge_and_mini_trend_across_buckets_and_weekends(self):
        now = datetime(2026, 9, 30, 1, 36, tzinfo=timezone.utc)
        prev_day = (Bar("2026-09-29 14:59:00", 9.8, 9.9, 9.7, 9.85, 50, 492.5),
                    Bar("2026-09-29 15:00:00", 9.85, 10.0, 9.8, 10.0, 60, 600.0))
        today_init = (Bar("2026-09-30 09:30:00", 10.0, 10.0, 10.0, 10.0, 0, 0),
                      Bar("2026-09-30 09:31:00", 10.0, 10.2, 9.9, 10.1, 100, 1010.0),
                      Bar("2026-09-30 09:32:00", 10.1, 10.3, 10.0, 10.2, 80, 816.0))
        initial = prev_day + today_init
        series = HistorySeries(A_SHARE, "intraday")
        series.set_history(BarResult(initial, "sina"), "2026-09-30", now)
        ref_bars = initial
        prev_quote = None
        ticks = (
            ("09:32:10", 10.25, 210, 2150.0),
            ("09:32:45", 10.35, 240, 2460.0),
            ("09:33:15", 10.40, 260, 2670.0),
            ("09:34:20", 10.30, 290, 2980.0),
            ("09:35:05", 10.50, 320, 3300.0),
            ("09:35:50", 10.55, 350, 3620.0),
        )
        for clock_str, price, vol, amt in ticks:
            quote = {"date": "2026-09-30", "time": clock_str, "opening_price": 10.0,
                     "prev_close": 10.0, "current_price": price, "deals_vol": vol, "deals_amt": amt}
            series.update_quote(quote)
            ref_bars = merge_quote(ref_bars, A_SHARE, "five_day", quote, prev_quote)
            prev_quote = quote
            self.assertEqual(series.result.bars, ref_bars)
            self.assertEqual(series.intraday_bars(), select_bars(ref_bars, "intraday", A_SHARE))
            self.assertEqual(series.previous_bars_before("2026-09-30"), prev_day)
            points, ref_price = series.mini_trend(now)
            self.assertEqual(ref_price, 10.0)
            self.assertEqual(points, mini_trend_points(select_bars(ref_bars, "intraday", A_SHARE), A_SHARE, now))
        # On a weekend, intraday_timeline is empty and mini_trend must not reuse the weekday timeline.
        weekend = datetime(2026, 10, 3, 2, 0, tzinfo=timezone.utc)
        weekend_points, _ = series.mini_trend(weekend)
        self.assertEqual(weekend_points, mini_trend_points(select_bars(ref_bars, "intraday", A_SHARE), A_SHARE, weekend))
