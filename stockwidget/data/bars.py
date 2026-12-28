"""Lightweight, unadjusted history adapters. No Qt or optional data libraries.

Minute timestamps are normalized to the instrument's exchange wall clock.
Missing prices are rejected rather than turned into zero-price candles.
"""

from bisect import bisect_left, bisect_right
from dataclasses import dataclass, replace
from datetime import datetime, timedelta, timezone
from functools import lru_cache
import json
import math
import re
from zoneinfo import ZoneInfo

import requests

from stockwidget.data.network_errors import report_request_error
from stockwidget.data.quotes import _sina_code, _SINA_HEADERS, request_quote
from stockwidget.core.candles import Bar, CANDLE_VIEWS, CandlePeriods, aggregate_candles
from stockwidget.core.prices import effective_quote_prices
from stockwidget.core.window_rules import quote_timestamp
from stockwidget.diagnostics import log_error


MA_PERIODS = (5, 10, 20, 30, 60)
DAILY_HISTORY = 100  # Small batch for table metrics and incremental cache updates.
DAILY_BATCH = 1970  # Sina's CN JSON endpoint returns no bars at 2000.


@dataclass(frozen=True)
class BarResult:
    bars: tuple[Bar, ...] = ()
    source: str = "sina"
    message: str = ""
    cached: bool = False
    stale: bool = False
    expanded: bool = False


@lru_cache(maxsize=16)
def _zone_info(zone: str) -> ZoneInfo:
    return ZoneInfo(zone)


def _is_futures(instrument) -> bool:
    return instrument.get("type") == "期" or not instrument.get("market")


def _format_date(dt: datetime) -> str:
    return f"{dt.year:04d}-{dt.month:02d}-{dt.day:02d}"


def _format_timestamp(dt: datetime) -> str:
    return f"{dt.year:04d}-{dt.month:02d}-{dt.day:02d} {dt.hour:02d}:{dt.minute:02d}:{dt.second:02d}"


def _format_minute_key(dt: datetime) -> str:
    return f"{dt.year:04d}-{dt.month:02d}-{dt.day:02d} {dt.hour:02d}:{dt.minute:02d}:00"


@lru_cache(maxsize=256)
def _futures_trading_date(date_part: str, night: bool) -> str:
    date = datetime.fromisoformat(date_part)
    if night:
        date += timedelta(days=1)
    while date.weekday() >= 5:
        date += timedelta(days=1)
    return _format_date(date)


def _stamp_trading_date(stamp: str, futures: bool) -> str:
    if len(stamp) >= 10 and stamp[4] == "-" and stamp[7] == "-":
        date_part = stamp[:10]
        if not futures:
            return date_part
        if len(stamp) == 10:
            return _futures_trading_date(date_part, False)
        if len(stamp) >= 13 and stamp[10] in (" ", "T") and stamp[11:13].isdigit():
            return _futures_trading_date(date_part, int(stamp[11:13]) >= 20)
    date = datetime.fromisoformat(stamp)
    if futures:
        if date.hour >= 20:
            date += timedelta(days=1)
        while date.weekday() >= 5:
            date += timedelta(days=1)
    return _format_date(date)


def _minute_key_str(stamp: str) -> str:
    if len(stamp) == 19 and stamp[10] == " " and stamp[13] == ":" and stamp[16] == ":":
        return stamp if stamp[17:19] == "00" else stamp[:16] + ":00"
    if len(stamp) >= 16 and stamp[4] == "-" and stamp[7] == "-" and stamp[10] in (" ", "T") and stamp[13] == ":":
        return f"{stamp[:10]} {stamp[11:16]}:00"
    return _format_minute_key(datetime.fromisoformat(stamp))


def market_now(instrument, now=None):
    now = now or datetime.now(timezone.utc)
    if now.tzinfo is None:
        now = now.replace(tzinfo=timezone.utc)
    market = instrument.get("market")
    zone = ("America/New_York" if market == "us" else
            instrument.get("timezone", "Asia/Shanghai")
            if market == "gb" else "Asia/Shanghai")
    return now.astimezone(_zone_info(zone))


def history_day(instrument, now):
    """One bootstrap per exchange day, including the next futures night day."""
    local = market_now(instrument, now)
    if _is_futures(instrument):
        return _futures_trading_date(_format_date(local), local.hour >= 20)
    day = local.date()
    while day.weekday() >= 5:
        day -= timedelta(days=1)
    return day.isoformat()


def quote_clock(quote, instrument):
    if instrument.get("market") == "gb" and not instrument.get("timezone"):
        return None  # Unknown exchange clock must not create a guessed daily candle.
    stamp = quote_timestamp(quote)
    if stamp is None:
        return None
    return market_now(instrument, datetime.fromtimestamp(stamp, timezone.utc)).replace(tzinfo=None)


def _minute_sessions(instrument):
    market = instrument.get("market")
    if instrument.get("type") == "期" or not market:
        return ((0, 150), (540, 615), (630, 690), (810, 900), (1260, 1440))
    if market == "us":
        return ((570, 960),)
    if market == "hk":
        return ((570, 720), (780, 960))
    if market in {"sh", "sz", "bj"}:
        return ((570, 690), (780, 900))
    return ((0, 1440),)  # Unknown exchange: retain its observed clock.


def _quote_minute(current, instrument):
    minute = current.replace(second=0, microsecond=0)
    if instrument.get("market") in {"sh", "sz", "bj"} and instrument.get("type") != "期":
        # Sina's domestic one-minute candles use the interval's end time.
        clock = current.hour * 60 + current.minute
        sessions = _minute_sessions(instrument)
        if clock not in {end for _, end in sessions} and (
                current != minute or clock in {start for start, _ in sessions}):
            minute += timedelta(minutes=1)
    return minute


def quote_volume_ratio(bars, quote, instrument):
    """Domestic regular-session volume pace against five completed daily bars.

    Sina's basic quote has no volume-ratio field. Keep this calculation tied to
    its quote clock and cached daily history; never substitute turnover rate.
    """
    if not quote or instrument.get("market") not in {"sh", "sz", "bj"} or instrument.get("type") in {"期", "指"}:
        return None
    current = quote_clock(quote, instrument)
    if current is None or current.weekday() >= 5:
        return None
    minute = current.hour * 60 + current.minute + current.second / 60
    elapsed = sum(max(0, min(minute, end) - start) for start, end in _minute_sessions(instrument))
    if elapsed <= 0 or not quote.get("opening_price"):
        return None
    # History is sorted and unique by session. Do not scan decades of cached
    # prices on every quote just to display five completed daily volumes.
    end = bisect_left(bars, current.date().isoformat(), key=lambda bar: bar.time)
    previous = bars[max(0, end - 5):end]
    total = sum(bar.volume for bar in previous)
    volume = _number(quote.get("deals_vol"), 0)
    if len(previous) != 5 or any(len(bar.time) != 10 for bar in previous) or total <= 0 or volume <= 0:
        return None
    return volume / elapsed / (total / 5 / 240)


def quote_moving_average(bars, quote, instrument, period):
    """Use the same unadjusted daily closes and live daily supplement as charts."""
    if period not in MA_PERIODS or not bars:
        return None
    current = quote_clock(quote, instrument) if quote else None
    if current:
        end = bisect_right(bars, current.date().isoformat(), key=lambda bar: bar.time[:10])
        bars = bars[max(0, end - period):end]
        bars = merge_quote(bars, instrument, "daily", quote)
    return sum(bar.close for bar in bars[-period:]) / period if len(bars) >= period else None


def minute_gaps(bars, instrument, current):
    """Detect missing completed minutes; lunch/overnight breaks aren't gaps.

    Providers may omit the opening 09:30/21:00 point. Accept their first full
    minute, and never infer previous night availability for a futures product.
    """
    futures = _is_futures(instrument)
    day = _futures_trading_date(_format_date(current), current.hour >= 20) if futures else _format_date(current)
    observed = {datetime.fromisoformat(bar.time).replace(second=0, microsecond=0)
                for bar in bars if len(bar.time) > 10 and _stamp_trading_date(bar.time, futures) == day}
    if observed:
        last = max(observed)
        if last.date() < current.date() and last.hour >= 21 and current.hour < 3:
            candidate = last + timedelta(minutes=1)
            while candidate < current:
                if candidate not in observed:
                    return True
                candidate += timedelta(minutes=1)
    dates = {current.date(), *(stamp.date() for stamp in observed)}
    sessions = _minute_sessions(instrument)
    is_global = instrument.get("market") in {"gb", "fx"}
    for date in dates:
        midnight = datetime.combine(date, datetime.min.time())
        date_str = date.isoformat()
        for start, end in sessions:
            # Night end times vary: inspect the current night segment rather
            # than assuming every product traded until 02:30 the night before.
            segment = midnight + timedelta(minutes=start)
            stop = midnight + timedelta(minutes=end)
            if not (segment <= current <= stop):
                if start == 0 or start >= 1260:
                    continue
                if stop > current:
                    continue
            if is_global:
                segment = min(observed, default=current) - timedelta(minutes=1)
            candidate = segment + timedelta(minutes=1)
            limit = min(current, stop)
            while candidate < limit:
                cand_day = (_futures_trading_date(_format_date(candidate), candidate.hour >= 20)
                            if futures else date_str)
                if cand_day == day and candidate not in observed:
                    return True
                candidate += timedelta(minutes=1)
    return False


def merge_quote(bars, instrument, view, quote, previous=None, *, gaps=False):
    """Supplement a minute/current-day candle using accepted raw quotes.

    Volume in this schema is shares (contracts for futures), like live quotes.
    A missing span must not be assigned wholesale to the newest minute.
    """
    current = quote_clock(quote, instrument)
    price, _ = effective_quote_prices(quote, allow_previous=False)
    opening = _number(quote.get("opening_price"), 0)
    if current is None or not price or not opening:
        return tuple(bars)
    daily = view == "daily"
    futures = _is_futures(instrument)
    minute_clock = current.replace(second=0, microsecond=0) if daily else _quote_minute(current, instrument)
    stamp = _format_timestamp(minute_clock)
    day = _stamp_trading_date(stamp, futures)
    key = day if daily else stamp
    if bars and key < bars[-1].time:
        return tuple(bars)  # Stale/out-of-order quotes cannot roll back history.
    total_volume = max(0, _number(quote.get("deals_vol"), 0))
    total_amount = max(0, _number(quote.get("deals_amt"), 0))
    old = bars[-1] if bars and bars[-1].time == key else None
    index = instrument.get("type") == "指"
    if daily:
        high = max(price, opening, _number(quote.get("high_price"), price))
        low = min(price, opening, _number(quote.get("low_price"), price) or price)
        if old:
            high, low = max(high, old.high), min(low, old.low)
            total_volume = max(total_volume, old.volume)
        volume, amount = total_volume, total_amount or None
        if index:
            volume, amount = old.volume if old else 0, old.amount if old else None
        bar = Bar(key, opening, high, low, price, volume, amount)
    else:
        minute = current.hour * 60 + current.minute
        if current.weekday() >= 5 and not (futures and current.weekday() == 5 and minute <= 150):
            return tuple(bars)
        if not any(start <= minute <= end for start, end in _minute_sessions(instrument)):
            return tuple(bars)
        # Minute endpoints commonly begin at 09:31. The accepted quote still
        # supplies the actual 09:30 opening price, even before that first bar
        # arrives. Keep it without inventing a minute's volume or extrema.
        opening_stamp = (f"{_format_date(current)} 09:30:00"
                         if not futures and instrument.get("market") in {"sh", "sz", "bj", "hk", "us"}
                         else None)
        if opening_stamp and key >= opening_stamp:
            opening_bar = next((bar for bar in bars if bar.time == opening_stamp), None)
            if opening_bar:
                corrected = replace(opening_bar, open=opening, high=max(opening_bar.high, opening),
                                    low=min(opening_bar.low, opening))
                bars = tuple(corrected if bar.time == opening_stamp else bar for bar in bars)
                old = corrected if key == opening_stamp else old
            elif key > opening_stamp:
                bars = tuple(sorted((*bars, Bar(opening_stamp, opening, opening, opening, opening, 0, 0)),
                                    key=lambda bar: bar.time))
        prefix = [bar for bar in bars if bar.time < key and _stamp_trading_date(bar.time, futures) == day]
        old_volume, old_amount = (old.volume, old.amount or 0) if old else (0, 0)
        previous_clock = quote_clock(previous, instrument) if previous else None
        same_minute = previous_clock and _quote_minute(previous_clock, instrument) == _quote_minute(current, instrument)
        first_stamp = (_format_timestamp(_quote_minute(datetime.fromisoformat(opening_stamp), instrument))
                       if opening_stamp else None)
        first_minute = key == first_stamp
        volume = (max(old_volume, total_volume - sum(bar.volume for bar in prefix)) if not gaps or first_minute
                  else old_volume + (max(0, total_volume - _number(previous.get("deals_vol"), 0)) if same_minute else 0))
        amount = None
        if total_amount:
            if (not gaps or first_minute) and all(bar.amount is not None for bar in prefix):
                amount = max(old_amount, total_amount - sum(bar.amount for bar in prefix))
            elif same_minute:
                amount = old_amount + max(0, total_amount - _number(previous.get("deals_amt"), 0))
        # Index quote totals can cover a wider market than its K-line history.
        if index:
            volume, amount = old_volume, old.amount if old else None
        average = total_amount / total_volume if total_volume and total_amount and instrument.get("type") not in {"期", "指"} else None
        bar_open = opening if first_minute else old.open if old else price
        bar = Bar(key, bar_open, max(old.high if old else bar_open, price),
                  min(old.low if old else bar_open, price), price, volume, amount,
                  None if index else average or (old.average if old else None))
    merged = (*bars[:-1], bar) if old else (*bars, bar)
    return select_bars(merged, "daily" if daily else "five_day", instrument)


class HistorySeries:
    """Historical bootstrap plus live observations, without a polling timer."""
    def __init__(self, instrument, view):
        self.instrument = dict(instrument)
        self.view = "daily" if view in CANDLE_VIEWS else "five_day"
        self._periods = CandlePeriods()
        self.result = BarResult()
        self.loaded_day = None
        self.repair_needed = False
        self.retry_after = 0
        self._quote = None
        self._quote_clock = None
        self._history_quote_clock = None
        self.refresh_seconds = 60 if self.view != "daily" else 300 if instrument.get("type") == "指" else 0
        self._futures = _is_futures(self.instrument)
        self._sessions = _minute_sessions(self.instrument)
        self._indexed_bars = None
        self._session_day = None
        self._day_start = 0
        self._prev_bars = ()
        self._prefix_vol = 0.0
        self._prefix_amt = None
        self._prev_day_close = None
        self._opening_stamp = None
        self._first_stamp = None
        self._opening_price_synced = None
        self._checked_gap_minute = None
        self._mini_cache = None
        self.version = 0

    def _rebuild_session_index(self):
        bars = self.result.bars
        self._indexed_bars = bars
        self._mini_cache = None
        self._checked_gap_minute = None
        self._opening_price_synced = None
        self._opening_stamp = None
        self._first_stamp = None
        if not bars or self.view == "daily":
            self._session_day = _stamp_trading_date(bars[-1].time, self._futures) if bars else None
            self._day_start = 0
            self._prev_bars = ()
            self._prefix_vol = 0.0
            self._prefix_amt = None
            self._prev_day_close = self._compute_prev_day_close(bars, self._session_day)
            return
        day = _stamp_trading_date(bars[-1].time, self._futures)
        self._session_day = day
        start = len(bars) - 1
        while start > 0 and _stamp_trading_date(bars[start - 1].time, self._futures) == day:
            start -= 1
        self._day_start = start
        self._prev_bars = bars[:start]
        prefix = bars[start:-1]
        self._prefix_vol = sum(bar.volume for bar in prefix)
        self._prefix_amt = (sum(bar.amount for bar in prefix)
                            if all(bar.amount is not None for bar in prefix) else None)
        self._prev_day_close = self._compute_prev_day_close(bars, day)
        market = self.instrument.get("market")
        if not self._futures and market in {"sh", "sz", "bj", "hk", "us"}:
            opening_stamp = f"{day} 09:30:00"
            self._opening_stamp = opening_stamp
            self._first_stamp = _format_timestamp(_quote_minute(datetime.fromisoformat(opening_stamp), self.instrument))
            for bar in bars[start:]:
                if bar.time == opening_stamp:
                    self._opening_price_synced = bar.open
                    break
                if bar.time > opening_stamp:
                    break

    def _compute_prev_day_close(self, bars, day):
        if not bars or not day:
            return None
        previous = next((bar for bar in reversed(bars)
                         if _stamp_trading_date(bar.time, self._futures) < day), None)
        if previous and previous.close > 0:
            if len(previous.time) == 10:
                return previous.close
            market = self.instrument.get("market")
            closing = 960 if market in {"us", "hk"} else 900 if market in {"sh", "sz", "bj"} else None
            if not self._futures and closing and len(previous.time) >= 16:
                hm = int(previous.time[11:13]) * 60 + int(previous.time[14:16])
                if hm in {closing - 1, closing}:
                    return previous.close
        return None

    def _ensure_index(self):
        if self._indexed_bars is not self.result.bars:
            self._rebuild_session_index()

    def intraday_bars(self):
        """Current trading day's bars in O(1) once indexed."""
        bars = self.result.bars
        if not bars:
            return ()
        if self.view == "daily":
            return bars[-1:]
        self._ensure_index()
        return bars[self._day_start:]

    def previous_bars_before(self, today_date: str | None):
        """Return bars preceding today_date with stable tuple identity during live trading."""
        bars = self.result.bars
        if not bars or self.view == "daily":
            return bars
        self._ensure_index()
        if today_date and self._session_day == today_date:
            return self._prev_bars
        return bars

    def bars_for_view(self, view):
        if view in CANDLE_VIEWS:
            return self._periods.bars(self.result.bars, view)
        if view == "intraday":
            return self.intraday_bars()
        if view == "five_day" and self.view != "daily":
            return self.result.bars
        return select_bars(self.result.bars, view, self.instrument)

    def compact_daily(self):
        """退出近期图表后只保留指标和均线预热所需的日线，完整历史仍在 SQLite 中。"""
        if self.view != "daily" or len(self.result.bars) <= DAILY_HISTORY:
            return
        self.result = replace(self.result, bars=self.result.bars[-DAILY_HISTORY:], expanded=False)
        self._periods = CandlePeriods()
        self._rebuild_session_index()
        self.version += 1

    def mini_trend(self, now):
        """Cached (points, reference) for the current trading day; updates in O(1) on live ticks."""
        bars = self.result.bars
        if not bars:
            return (), None
        self._ensure_index()
        ref = self.reference_price
        local = market_now(self.instrument, now)
        day_key = (history_day(self.instrument, now), _format_date(local), local.weekday() >= 5)
        cached = self._mini_cache
        if cached is not None and cached[0] is bars and cached[1] == day_key:
            return cached[2], ref
        day_bars = bars[self._day_start:] if self.view != "daily" else select_bars(bars, "intraday", self.instrument)
        timeline, slots = _intraday_timeline_with_slots(day_bars, self.instrument, now)
        points = _mini_trend_points_from_slots(day_bars, self.instrument, timeline, slots)
        self._mini_cache = (bars, day_key, points, len(timeline), slots)
        return points, ref

    @property
    def reference_price(self):
        """Latest plotted session's previous close, never a guessed opening."""
        bars = self.result.bars
        if not bars:
            return None
        self._ensure_index()
        day = self._session_day
        clock = self._quote_clock
        if clock is not None:
            clock_day = _futures_trading_date(_format_date(clock), clock.hour >= 20) if self._futures else _format_date(clock)
            if clock_day == day:
                previous = _number(self._quote.get("prev_close"), 0)
                if previous > 0:
                    return previous
        return self._prev_day_close

    def reference_price_for(self, bars):
        """Resolve the same session baseline for cached or live bootstrap bars."""
        if not bars:
            return None
        if bars is self.result.bars:
            return self.reference_price
        day = _stamp_trading_date(bars[-1].time, self._futures)
        clock = self._quote_clock
        if clock is not None:
            clock_day = _futures_trading_date(_format_date(clock), clock.hour >= 20) if self._futures else _format_date(clock)
            if clock_day == day:
                previous = _number(self._quote.get("prev_close"), 0)
                if previous > 0:
                    return previous
        return self._compute_prev_day_close(bars, day)

    def needs_download(self, now, *, expanded=False):
        if self.loaded_day is not None and self.loaded_day != history_day(self.instrument, now):
            return True
        if expanded and not self.result.expanded and not self.repair_needed:
            return True
        if now.timestamp() < self.retry_after:
            return False
        current = self._quote_clock
        return (self.loaded_day != history_day(self.instrument, now)
                or not self.result.bars or self.repair_needed
                or (self.refresh_seconds > 0 and current is not None and current != self._history_quote_clock))

    def set_history(self, result, day, now):
        self._periods = CandlePeriods()
        if not result.bars and self.result.bars:
            result = replace(result, bars=self.result.bars, source=self.result.source, cached=True, stale=True)
        elif self.result.bars:
            # Repairs must keep minutes observed live while the endpoint was
            # delayed/offline. Fresh downloaded candles correct sampled OHLC.
            first, second = ((result.bars, self.result.bars) if result.stale else (self.result.bars, result.bars))
            merged = {bar.time: bar for bar in (*first, *second)}
            clock = self._quote_clock
            if self.view != "daily" and clock:
                stamp = _format_timestamp(_quote_minute(clock, self.instrument))
                live = next((bar for bar in reversed(self.result.bars) if bar.time == stamp), None)
                if live and stamp in merged:
                    bar = merged[stamp]
                    merged[stamp] = replace(bar, high=max(bar.high, live.high), low=min(bar.low, live.low))
            result = replace(result, bars=select_bars(tuple(sorted(merged.values(), key=lambda bar: bar.time)),
                                                     self.view, self.instrument))
        if self.result.expanded and not result.expanded:
            result = replace(result, expanded=True)
        self.result, self.loaded_day = result, day
        self.repair_needed = result.stale or not result.bars
        self._rebuild_session_index()
        self.version += 1
        latest, self._quote, self._quote_clock = self._quote, None, None
        self._history_quote_clock = quote_clock(latest, self.instrument) if latest else None
        if latest:
            self.update_quote(latest)
        # Empty/short/delayed responses cannot trigger a request on every tick.
        self.retry_after = now.timestamp() + (300 if self.repair_needed else self.refresh_seconds)

    def _try_fast_minute_merge(self, quote, current, minute_clock, price, opening):
        bars = self.result.bars
        if not bars or self._indexed_bars is not bars:
            return None
        stamp = _format_timestamp(minute_clock)
        if stamp < bars[-1].time:
            return bars  # Stale/out-of-order minute; bars unchanged.
        day = _stamp_trading_date(stamp, self._futures)
        if day != self._session_day:
            return None
        minute = current.hour * 60 + current.minute
        if current.weekday() >= 5 and not (self._futures and current.weekday() == 5 and minute <= 150):
            return bars
        if not any(start <= minute <= end for start, end in self._sessions):
            return bars
        opening_stamp = self._opening_stamp
        if opening_stamp is not None:
            if stamp <= opening_stamp or self._opening_price_synced != opening:
                return None
        same_bar = bars[-1].time == stamp
        if same_bar:
            old = bars[-1]
            prefix_vol = self._prefix_vol
            prefix_amt = self._prefix_amt
        else:
            old = None
            prev_last = bars[-1]
            prefix_vol = self._prefix_vol + prev_last.volume
            prefix_amt = (self._prefix_amt + prev_last.amount
                          if self._prefix_amt is not None and prev_last.amount is not None else None)
        total_volume = max(0, _number(quote.get("deals_vol"), 0))
        total_amount = max(0, _number(quote.get("deals_amt"), 0))
        old_volume, old_amount = (old.volume, old.amount or 0) if old else (0, 0)
        same_minute = (self._quote_clock is not None
                       and _quote_minute(self._quote_clock, self.instrument) == minute_clock)
        first_minute = stamp == self._first_stamp
        volume = (max(old_volume, total_volume - prefix_vol) if not self.repair_needed or first_minute
                  else old_volume + (max(0, total_volume - _number(self._quote.get("deals_vol"), 0)) if same_minute else 0))
        amount = None
        if total_amount:
            if (not self.repair_needed or first_minute) and prefix_amt is not None:
                amount = max(old_amount, total_amount - prefix_amt)
            elif same_minute:
                amount = old_amount + max(0, total_amount - _number(self._quote.get("deals_amt"), 0))
        index = self.instrument.get("type") == "指"
        if index:
            volume, amount = old_volume, old.amount if old else None
        average = (total_amount / total_volume
                   if total_volume and total_amount and self.instrument.get("type") not in {"期", "指"} else None)
        bar_open = opening if first_minute else old.open if old else price
        bar = Bar(stamp, bar_open, max(old.high if old else bar_open, price),
                  min(old.low if old else bar_open, price), price, volume, amount,
                  None if index else average or (old.average if old else None))
        if same_bar and bar == old:
            return bars
        merged = (*bars[:-1], bar) if same_bar else (*bars, bar)
        self._indexed_bars = merged
        self._prefix_vol = prefix_vol
        self._prefix_amt = prefix_amt
        # Incrementally update cached mini_trend if present for the same day/timeline.
        if self._mini_cache is not None:
            cached_bars, cached_day_key, cached_points, timeline_len, slots = self._mini_cache
            if (cached_bars is bars and cached_day_key[0] == self._session_day
                    and cached_points and timeline_len > 0 and slots):
                slot = slots.get(bar.time)
                if slot is not None:
                    x = (slot + .5) / timeline_len
                    prev_bar = bars[-1]
                    same_bucket = (prev_bar.time[:14] == bar.time[:14]
                                   and int(prev_bar.time[14:16]) // 5 == int(bar.time[14:16]) // 5)
                    if same_bucket:
                        updated_points = (*cached_points[:-1], (x, bar.close))
                    else:
                        updated_points = (*cached_points, (x, bar.close))
                    self._mini_cache = (merged, cached_day_key, updated_points, timeline_len, slots)
                else:
                    self._mini_cache = None
            else:
                self._mini_cache = None
        return merged

    def update_quote(self, quote):
        if self._quote == quote:
            return
        current = quote_clock(quote, self.instrument)
        previous_clock = self._quote_clock
        price, _ = effective_quote_prices(quote, allow_previous=False)
        opening = _number(quote.get("opening_price"), 0)
        if (current is None or not price or not opening or (previous_clock and current < previous_clock)):
            return
        if self.loaded_day is not None:
            self._ensure_index()
            if self.view != "daily":
                minute_clock = _quote_minute(current, self.instrument)
                if not self.repair_needed:
                    checked = self._checked_gap_minute
                    if checked is None:
                        self.repair_needed |= minute_gaps(self.result.bars, self.instrument, minute_clock)
                        if not self.repair_needed:
                            self._checked_gap_minute = minute_clock
                    elif minute_clock > checked:
                        # Contiguous 1-minute advance with an existing previous bar cannot introduce a gap.
                        contiguous = (
                            minute_clock - checked == timedelta(minutes=1)
                            and bool(self.result.bars)
                            and self.result.bars[-1].time == _format_timestamp(checked)
                        )
                        if not contiguous:
                            self.repair_needed |= minute_gaps(self.result.bars, self.instrument, minute_clock)
                        if not self.repair_needed:
                            self._checked_gap_minute = minute_clock
                merged = self._try_fast_minute_merge(quote, current, minute_clock, price, opening)
                if merged is None:
                    merged = merge_quote(self.result.bars, self.instrument, self.view,
                                         quote, self._quote, gaps=self.repair_needed)
                    if merged is not self.result.bars:
                        self.result = replace(self.result, bars=merged)
                        self._rebuild_session_index()
                        self.version += 1
                elif merged is not self.result.bars:
                    self.result = replace(self.result, bars=merged)
                    self.version += 1
            else:
                merged = merge_quote(self.result.bars, self.instrument, self.view,
                                     quote, self._quote, gaps=self.repair_needed)
                if merged != self.result.bars:
                    self.result = replace(self.result, bars=merged)
                    self._rebuild_session_index()
                    self.version += 1
        self._quote = dict(quote)
        self._quote_clock = current


def _number(value, default=None):
    if value in (None, "", "-", "--"):
        return default
    try:
        value = float(value)
        return value if math.isfinite(value) else default
    except (TypeError, ValueError, OverflowError):
        log_error("历史行情数值格式异常")
        return default


def make_bar(time, opening, high, low, close, volume=0, amount=None, average=None):
    raw = str(time).replace("/", "-")
    parsed = datetime.fromisoformat(raw)
    stamp = _format_timestamp(parsed) if " " in raw or "T" in raw else _format_date(parsed)
    prices = [_number(value) for value in (opening, high, low, close)]
    if any(value is None for value in prices):
        raise ValueError("Missing OHLC")
    opening, high, low, close = prices
    # A minute point may contain a close without separate OHLC observations.
    if close == 0:
        raise ValueError("Missing close")
    opening = opening or close
    high = high or max(opening, close)
    low = low or min(opening, close)
    if high < max(opening, close) or low > min(opening, close) or high < low:
        raise ValueError("Invalid OHLC")
    return Bar(stamp, opening, high, low, close, _number(volume, 0),
               _number(amount), _number(average))


def _ordered(bars):
    return tuple(sorted({bar.time: bar for bar in bars}.values(), key=lambda bar: bar.time))


def parse_sina(text, *, daily=False):
    """Accept JSON/JSONP and legacy bare object keys; never evaluate JavaScript."""
    start, stop = text.find("["), text.rfind("]")
    if start < 0 or stop < start:
        return ()
    body = text[start:stop + 1]
    body = re.sub(r'([{,]\s*)([A-Za-z_][A-Za-z_0-9]*)(\s*:)', r'\1"\2"\3', body)
    rows = json.loads(body)
    bars = []
    for row in rows:
        try:
            if isinstance(row, dict):
                get = lambda full, short: row.get(full, row.get(short))
                bar = make_bar(row.get("day", row.get("date", row.get("d"))),
                               get("open", "o"), get("high", "h"), get("low", "l"),
                               get("close", "c"), get("volume", "v"), get("amount", "a"))
            else:
                bar = make_bar(*row[:6])  # futures: time, open, high, low, close, volume
            if daily:
                bar = replace(bar, time=bar.time[:10])
            bars.append(bar)
        except (ValueError, TypeError, IndexError, AttributeError):
            log_error("新浪历史行情记录解析失败")
            continue
    return _ordered(bars)


def trading_date(bar, instrument):
    return _stamp_trading_date(bar.time, _is_futures(instrument))


def select_bars(bars, view, instrument):
    if view in CANDLE_VIEWS:
        return aggregate_candles(bars, view)
    if not bars:
        return ()
    futures = _is_futures(instrument)
    tagged = [(bar, _stamp_trading_date(bar.time, futures)) for bar in bars]
    dates = sorted({day for _, day in tagged})
    selected = set(dates[-(1 if view == "intraday" else 5):])
    return tuple(bar for bar, day in tagged if day in selected)


@lru_cache(maxsize=64)
def _build_session_timeline(day_str: str, ranges: tuple, night_start: str | None = None, night_duration: int = 0):
    day = datetime.fromisoformat(day_str)
    sessions = []
    if night_start is not None and night_duration > 0:
        night = datetime.fromisoformat(night_start)
        sessions.append((night, night + timedelta(minutes=night_duration)))
    sessions += [(day + timedelta(minutes=start), day + timedelta(minutes=end)) for start, end in ranges]
    times = tuple(_format_timestamp(start + timedelta(minutes=i))
                  for start, end in sessions for i in range(int((end - start).total_seconds() / 60) + 1))
    slots = {stamp: index for index, stamp in enumerate(times)}
    return times, slots


def _intraday_timeline_with_slots(bars, instrument, now=None, *, prechecked_day: str | None = None):
    if not bars:
        return (), {}
    futures = _is_futures(instrument)
    day_str = _stamp_trading_date(bars[-1].time, futures)
    if prechecked_day is not None:
        if day_str != prechecked_day:
            return (), {}
    else:
        now = now or datetime.now(timezone.utc)
        if day_str != history_day(instrument, now):
            return (), {}
    market = instrument.get("market")
    night_start = None
    night_duration = 0
    if futures:
        night_bar = None
        for bar in bars:
            t = bar.time
            if len(t) >= 13 and t[10] in (" ", "T") and t[11:13].isdigit():
                hr = int(t[11:13])
                if hr >= 20 or hr < 3:
                    night_bar = t
                    break
            else:
                stamp = datetime.fromisoformat(t)
                if stamp.hour >= 20 or stamp.hour < 3:
                    night_bar = t
                    break
        if night_bar is not None:
            product = re.match(r"[a-z]+", str(instrument.get("code", "")).lower())
            product = product[0] if product else ""
            # Regular hours: shfe.com.cn/services/calenderandholidays/tradinghours/
            if product in {"au", "ag", "sc"}:
                night_duration = 330
            elif product in {"cu", "bc", "al", "ao", "zn", "pb", "ni", "sn", "ss", "ad"}:
                night_duration = 240
            elif product in {"rb", "hc", "fu", "bu", "ru", "br", "sp", "op", "nr", "lu"}:
                night_duration = 120
            else:
                return (), {}
            night_dt = datetime.fromisoformat(night_bar)
            night_dt = night_dt.replace(hour=21, minute=0, second=0, microsecond=0) - timedelta(days=night_dt.hour < 3)
            night_start = _format_timestamp(night_dt)
        ranges = ((540, 615), (630, 690), (810, 900))
    elif market in {"sh", "sz", "bj", "hk", "us"}:
        if prechecked_day is None:
            local = market_now(instrument, now)
            if day_str != _format_date(local) or local.weekday() >= 5:
                return (), {}
        ranges = _minute_sessions(instrument)
    else:
        return (), {}
    times, slots = _build_session_timeline(day_str, ranges, night_start, night_duration)
    if any(_minute_key_str(bar.time) not in slots for bar in bars):
        return (), {}
    return times, slots


def intraday_timeline(bars, instrument, now=None):
    """Current exchange day's minute slots through close, without fake bars.

    Breaks consume no chart width. Past days/unknown exchanges keep observed
    timestamps; futures include a night session only when it was observed.
    """
    times, _slots = _intraday_timeline_with_slots(bars, instrument, now)
    return times


def _mini_trend_points_from_slots(bars, instrument, timeline, slots):
    count = max(1, len(timeline or bars))
    samples = {}
    for index, bar in enumerate(bars):
        t = bar.time
        if len(t) >= 16 and t[10] in (" ", "T") and t[13] == ":":
            bucket = (t[:14], int(t[14:16]) // 5)
        else:
            stamp = datetime.fromisoformat(t)
            bucket = stamp.replace(minute=stamp.minute // 5 * 5, second=0, microsecond=0)
        samples[bucket] = ((slots.get(t, index) + .5) / count, bar.close)
    points = tuple(samples.values())
    if bars and bars[0].time[11:16] == "09:30" and instrument.get("market") in {"sh", "sz", "bj", "hk", "us"}:
        points = ((0.0, bars[0].open), *points)
    return points


def mini_trend_points(bars, instrument, now=None):
    """Keep the latest close of each five-minute bucket on the full session axis.

    Minute histories remain intact for detailed charts and the shared cache.
    The unfinished bucket follows the latest quote, including across breaks.
    """
    timeline, slots = _intraday_timeline_with_slots(bars, instrument, now)
    return _mini_trend_points_from_slots(bars, instrument, timeline, slots)


def _five_minute_time_fast(stamp: str, opening_starts: frozenset[int]) -> str:
    if len(stamp) >= 16 and stamp[4] == "-" and stamp[7] == "-" and stamp[10] == " " and stamp[13] == ":":
        hour = int(stamp[11:13])
        minute_in_hour = int(stamp[14:16])
        minute = hour * 60 + minute_in_hour
        rem = minute % 5
        extra = 5 - rem if rem or (minute != 0 and minute in opening_starts) else 0
        total_min = minute_in_hour + extra
        if total_min < 60:
            return f"{stamp[:14]}{total_min:02d}:00"
        if hour < 23:
            return f"{stamp[:11]}{hour + 1:02d}:{total_min - 60:02d}:00"
    clock = datetime.fromisoformat(stamp)
    minute = clock.hour * 60 + clock.minute
    opening = minute != 0 and minute in opening_starts
    extra = 5 - minute % 5 if minute % 5 or opening else 0
    return _format_timestamp(clock.replace(second=0, microsecond=0) + timedelta(minutes=extra))


def five_minute_time(stamp, instrument):
    """Right edge of a five-minute interval; breaks never share a bucket."""
    opening_starts = frozenset(start for start, _ in _minute_sessions(instrument) if start != 0)
    return _five_minute_time_fast(stamp, opening_starts)


def five_minute_bars(bars, instrument):
    """Aggregate display bars while retaining the original cumulative mean.

    The shared minute cache stays intact for the intraday view and live merges.
    The last interval may be unfinished; its volume/amount aren't extrapolated.
    """
    groups = {}
    averages = intraday_average(bars, instrument)
    futures = _is_futures(instrument)
    opening_starts = frozenset(start for start, _ in _minute_sessions(instrument) if start != 0)
    for bar, average in zip(bars, averages):
        stamp = _five_minute_time_fast(bar.time, opening_starts)
        key = _stamp_trading_date(bar.time, futures), stamp
        previous = groups.get(key)
        groups[key] = (Bar(stamp, previous.open, max(previous.high, bar.high),
                           min(previous.low, bar.low), bar.close, previous.volume + bar.volume,
                           previous.amount + bar.amount if previous.amount is not None and bar.amount is not None else None,
                           average) if previous else replace(bar, time=stamp, average=average))
    return tuple(groups.values())


def moving_average(bars, period):
    """Compute on full history, with None until a complete window exists."""
    if period <= 0:
        raise ValueError("period must be positive")
    result, total = [], 0.0
    for i, bar in enumerate(bars):
        total += bar.close
        if i >= period:
            total -= bars[i - period].close
        result.append(total / period if i >= period - 1 else None)
    return result


def intraday_average(bars, instrument):
    """Session VWAP, with minute-price estimates where turnover is unavailable.

    Index turnover belongs to its components, so average index points instead.
    Futures turnover can include a contract multiplier; never divide it by lots.
    """
    result = []
    day = None
    index = instrument.get("type") == "指"
    futures = _is_futures(instrument)
    volume = weighted = prices = count = 0
    for bar in bars:
        current_day = _stamp_trading_date(bar.time, futures)
        if current_day != day:
            day = current_day
            volume = weighted = prices = count = 0
        prices += bar.close
        count += 1
        quantity = max(0, bar.volume)
        amount = _number(bar.amount)
        volume += quantity
        weighted += (amount if not futures and amount is not None and amount > 0 and quantity > 0
                     else bar.close * quantity)
        supplied = _number(bar.average)
        if index:
            value = prices / count
        elif supplied is not None and supplied > 0:
            value = supplied
        else:
            value = weighted / volume if volume else prices / count
        result.append(value)
    return result


def volume_directions(bars, view, instrument):
    """Minute volumes follow consecutive prices within the same trading day.

    Flat minutes retain the last direction; an unknown first direction is
    neutral. Daily candles continue to use their own open/close direction.
    """
    if view in CANDLE_VIEWS:
        return [1 if bar.close >= bar.open else -1 for bar in bars]
    result = []
    day = previous = None
    direction = 0
    futures = _is_futures(instrument)
    for bar in bars:
        current_day = _stamp_trading_date(bar.time, futures)
        if current_day != day:
            day, previous, direction = current_day, bar.open, 0
        if bar.close != previous:
            direction = 1 if bar.close > previous else -1
        result.append(direction)
        previous = bar.close
    return result


class _SinaDailyBits:
    """Read the little-endian six-bit stream used by Sina's KLC K2 daily data."""
    def __init__(self, text):
        alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
        self.values = [alphabet.index(char) for char in text]
        self.position = 0

    def read(self, width=1, signed=False):
        if not 0 <= width <= 64 or self.position + width > len(self.values) * 6:
            raise ValueError("Invalid Sina daily bit stream")
        value = 0
        for bit in range(width):
            index, shift = divmod(self.position, 6)
            value |= ((self.values[index] >> shift) & 1) << bit
            self.position += 1
        return value - (1 << width) if signed and width and value & (1 << (width - 1)) else value

    def delta(self):
        sign, value = self.read(), 1
        while self.read():
            value += 1
            if value > 64:
                raise ValueError("Invalid Sina daily delta")
        return value if sign else -value


def decode_sina_daily(text):
    """Decode Sina's K2 OHLC/volume locally, without executing downloaded JS.

    Format reference: Sina finance SDK utils.util, xh5_S_KLC_D, format 3466.
    Only the quoted data assignment is consumed; JavaScript is never evaluated.
    """
    text = re.sub(r"/\*.*?\*/", "", text, flags=re.DOTALL)
    match = re.fullmatch(r'\s*var\s+[\w$]+\s*=\s*"([A-Za-z0-9+/]+)"\s*;?\s*', text)
    if not match:
        raise ValueError("Invalid Sina daily assignment")
    bits = _SinaDailyBits(match.group(1))
    if bits.read(12) != 3466 or bits.read(6) ^ 63:
        raise ValueError("Unsupported Sina daily format")
    state = dict(b_avp=1, b_ph=0, b_phx=0, b_sep=0, wd=62, d=0,
                 p_p=6, p_v=0, p_a=0, p_e=0, p_t=0,
                 l_o=3, l_h=3, l_l=3, l_c=3, l_v=5, l_a=5, l_e=3, l_t=0,
                 u_p=0, u_v=0, u_a=0)

    def precision(value):
        sign = 1 if value >= 0 else -1
        whole, fraction = divmod(abs(value), 3)
        return sign * (whole + (fraction == 1)), sign * (whole + (fraction == 2))

    def scale(value, old, new=0, *, rounding=False):
        old = precision(old) if isinstance(old, int) else old
        new = precision(new)
        value *= 2 ** (new[0] - old[0]) * 5 ** (new[1] - old[1])
        return round(value) if rounding else value

    def date_delta():
        value = bits.read(3)
        if value == 1:
            state["d"] = bits.read(18, True)
            return 0
        return value or bits.read(6)

    rows, previous_amount = [], 0
    for _ in range(100000):
        day_delta, controls = 1, 0
        if bits.read():
            if bits.read():
                if bits.read():
                    controls += 1
                    was_average = state["b_avp"]
                    if bits.read():
                        for flag in ("b_avp", "b_ph", "b_phx"):
                            state[flag] ^= bits.read()
                        was_separate = state["b_sep"]
                        state["b_sep"] ^= bits.read()
                        if bits.read():
                            state["wd"] = bits.read(7) or 62
                        if was_separate != state["b_sep"]:
                            if was_separate:
                                state["u_p"] = state["u_c"]
                            else:
                                for field in "ohlc":
                                    state["u_" + field] = state["u_p"]
                    for field in "pvaet"[:3 + 2 * state["b_ph"]]:
                        if bits.read():
                            old = state["p_" + field]
                            state["p_" + field] += bits.delta()
                            new = state["p_" + field]
                            state["u_" + field] = scale(state.get("u_" + field, 0), old, new, rounding=True)
                            if state["b_sep"] and field == "p":
                                for price in "ohlc":
                                    state["u_" + price] = scale(state["u_" + price], old, new, rounding=True)
                    if not state["b_avp"] and was_average:
                        state["u_a"] = scale(previous_amount, 0, state["p_a"], rounding=True)
                if bits.read():
                    controls += 1
                    for index in range(7 + state["b_ph"] + state["b_phx"]):
                        if bits.read():
                            if index == 6:
                                day_delta = date_delta()
                            else:
                                state["l_" + "ohlcva*et"[index]] += bits.delta()
                if bits.read():
                    controls += 1
                    width = state["l_o"] + (bits.delta() if bits.read() else 0)
                    change = bits.read(3 * width, True)
                    if not state["b_sep"]:
                        state["u_p"] += change
                if not controls:
                    return _ordered(rows)
            elif bits.read():
                if bits.read():
                    if bits.read():
                        day_delta = date_delta()
                    else:
                        state["l_v"] += bits.delta()
                elif state["b_ph"] and bits.read():
                    field = "t" if state["b_phx"] and bits.read() else "e"
                    state["l_" + field] += bits.delta()
                else:
                    state["l_a"] += bits.delta()
            else:
                state["l_" + "ohlc"[bits.read(2)]] += bits.delta()
        values = {}
        for index, field in enumerate("ohlcvaet"[:6 + state["b_ph"] + state["b_phx"]]):
            values[field] = bits.read(3 * state["l_" + field], bool((191 if state["b_sep"] else 185) >> index & 1))
        for _ in range(day_delta):
            state["d"] += 1
            while not state["wd"] & (1 << ((state["d"] % 7 + 10) % 7)):
                state["d"] += 1
        day = _format_date(datetime(1970, 1, 1) + timedelta(days=7657 + state["d"]))
        if state["b_sep"]:
            prices = []
            for field in "ohlc":
                state["u_" + field] += values[field]
                prices.append(scale(state["u_" + field], state["p_p"]))
            implied = sum(state["u_" + field] for field in "ohlc") / 4
        else:
            opening = state["u_p"] + values["o"]
            state["u_p"] = opening + values["c"]
            prices = [scale(value, state["p_p"]) for value in (
                opening, opening + values["h"], opening - values["l"], state["u_p"])]
            implied = opening + (values["h"] - values["l"] + values["c"]) / 4
        state["u_v"] += values["v"]
        if state["b_avp"]:
            price_precision, volume_precision = precision(state["p_p"]), precision(state["p_v"])
            combined = tuple(a + b for a, b in zip(price_precision, volume_precision))
            amount = scale(math.floor(implied * state["u_v"] + .5), combined, state["p_a"], rounding=True)
            previous_amount = scale(amount + values["a"], state["p_a"])
        else:
            state["u_a"] += values["a"]
            previous_amount = scale(state["u_a"], state["p_a"])
        try:
            if any(price <= 0 for price in prices):
                continue
            rows.append(make_bar(day, *prices, scale(state["u_v"], state["p_v"]), previous_amount))
        except (ValueError, TypeError):
            # Old source records can have missing opens or inconsistent OHLC.
            # Keep decoding subsequent deltas; never repair prices by guessing.
            log_error("新浪日线记录解析失败")
            continue
    raise ValueError("Sina daily history exceeds limit")


def _sina_payload(text):
    text = re.sub(r"^\s*/\*.*?\*/\s*", "", text, flags=re.DOTALL).strip()
    if not text.startswith(("[", "{", '"', "null")):
        match = re.search(r'(?:=|\()\s*([\[{"]|null\b)', text)
        if not match:
            raise ValueError("Invalid Sina history response")
        text = text[match.start(1):]
    value, end = json.JSONDecoder().raw_decode(text)
    if text[end:].strip().strip(");").strip():
        raise ValueError("Invalid Sina history suffix")
    return value


def _parse_us_minutes(text):
    payload = _sina_payload(text)
    if not isinstance(payload, str):
        raise ValueError("Invalid Sina US minutes")
    bars = []
    for session in payload.split():
        day = None
        for index, row in enumerate(session.split(";")):
            fields = row.split(",")
            if index == 0:
                day, fields = fields[0], fields[1:]
                datetime.strptime(day, "%Y-%m-%d")
            if len(fields) < 4 or not re.fullmatch(r"\d{2}:\d{2}:\d{2}", fields[0]):
                raise ValueError("Invalid Sina US minute row")
            price, volume, average = _number(fields[3]), _number(fields[1]), _number(fields[2])
            bars.append(make_bar(day + " " + fields[0], price, price, price, price, volume,
                                 average=average if average and average > 0 else None))
    return _ordered(bars)


def _parse_fx_daily(text):
    payload = _sina_payload(text)
    if not isinstance(payload, str):
        return ()
    bars = []
    for item in payload.split("|"):
        try:
            day, opening, low, high, close = item.split(",")[:5]
            bars.append(make_bar(day, opening, high, low, close))
        except ValueError:
            continue
    return _ordered(bars)


def _cn_daily_archive(symbol):
    """K2 is a single unadjusted archive. Some instruments only have JSON bars."""
    if not re.fullmatch(r"(?:sh|sz|bj)\d{6}", symbol):
        return ()
    url = f"https://finance.sina.com.cn/realstock/company/{symbol}/hisdata_klc2/klc_kl.js"
    response = requests.get(url, headers=_SINA_HEADERS, timeout=5)
    try:
        if response.status_code in {404, 410}:
            return ()
        response.raise_for_status()
        try:
            return decode_sina_daily(response.text)
        except (ValueError, IndexError, OverflowError):
            return ()
    finally:
        response.close()


def request_sina_bars(instrument, view, *, expanded=False):
    market, code = instrument.get("market", ""), str(instrument.get("code", ""))
    daily = view == "daily"
    futures = instrument.get("type") == "期" or not market
    if futures:
        method = "getDailyKLine" if daily else "getFewMinLine"
        url = "https://stock2.finance.sina.com.cn/futures/api/jsonp.php/=/InnerFuturesNewService." + method
        params = {"symbol": code.upper(), "type": market_now(instrument).strftime("%Y_%m_%d") if daily else "1"}
    elif market == "fx":
        method = "getDayKLine" if daily else "getMinKline"
        url = "https://vip.stock.finance.sina.com.cn/forex/api/jsonp.php/=/NewForexService." + method
        params = {"symbol": _sina_code(instrument)}
        if not daily:
            params.update(scale=1, datalen=7200)
    elif market in {"sh", "sz", "bj"}:
        if daily and expanded:
            archive = _cn_daily_archive(_sina_code(instrument))
            if archive:
                return archive
        url = "https://quotes.sina.cn/cn/api/jsonp_v2.php/=/CN_MarketDataService.getKLineData"
        params = {"symbol": _sina_code(instrument), "scale": 240 if daily else 1,
                  "ma": "no", "datalen": DAILY_HISTORY if daily and not expanded else DAILY_BATCH}
    elif market in {"hk", "us"} and daily:
        symbol = code.upper().replace("_", ".")
        if market == "us" and instrument.get("type") == "指":
            symbol = "." + symbol.lstrip(".")
        url = (f"https://finance.sina.com.cn/stock/hkstock/{symbol}/klc2_kl.js" if market == "hk"
               else f"https://finance.sina.com.cn/staticdata/us/{symbol}")
        params = {}
    elif market == "us":
        symbol = code.upper().replace("_", ".")
        if instrument.get("type") == "指":
            symbol = "." + symbol.lstrip(".")
        url = "https://stock.finance.sina.com.cn/usstock/api/jsonp_v2.php/=/US_MinlineNService.getMinline"
        params = {"symbol": symbol, "day": 5}
    elif market == "hk":
        url = "https://stock.finance.sina.com.cn/hkstock/api/openapi.php/HK_StockService.getHKMinline"
        params = {"symbol": code.upper(), "callback": "sw"}
    elif market == "gb" and daily:
        url = "https://gi.finance.sina.com.cn/hq/daily"
        params = {"symbol": code.upper(), "num": 1000 if expanded else DAILY_HISTORY}
    else:
        return ()
    response = requests.get(url, params=params, headers=_SINA_HEADERS, timeout=5)
    try:
        response.raise_for_status()
        text = response.text
    finally:
        response.close()
    if market == "fx" and daily:
        bars = _parse_fx_daily(text)
    elif market in {"hk", "us"} and daily:
        bars = decode_sina_daily(text)
    elif market == "us":
        bars = _parse_us_minutes(text)
    elif market == "hk":
        payload = _sina_payload(text)
        result = payload["result"]
        if result.get("status", {}).get("code") != 0 or not isinstance(result.get("data"), list):
            raise ValueError("Invalid Sina HK minutes")
        quote = request_quote({"hk" + code.lower(): instrument}).get("hk" + code.lower(), {})
        day = str(quote.get("date", "")).replace("/", "-")
        datetime.strptime(day, "%Y-%m-%d")
        bars = _ordered(make_bar(day + " " + row["m"], *([row["p"]] * 4), row["v"], row.get("a"),
                                 row.get("avg_p")) for row in result["data"])
    elif market == "gb":
        payload = _sina_payload(text)
        bars = parse_sina(json.dumps(payload["result"]["data"]), daily=True)
    else:
        bars = parse_sina(text, daily=daily)
    return select_bars(bars, view, instrument)


def fetch_bars(instrument, view, *, expanded=False):
    if view not in {"intraday", "five_day", "daily"}:
        raise ValueError("Unknown history view")
    if instrument.get("market") == "gb" and view != "daily":
        return BarResult(message="新浪暂未提供该指数的分钟历史")
    try:
        bars = (request_sina_bars(instrument, view, expanded=True) if expanded
                else request_sina_bars(instrument, view))
        if bars:
            full = view == "daily" and (expanded or _is_futures(instrument)
                                        or instrument.get("market") in {"us", "hk", "fx"})
            message = ""
            if view == "five_day":
                dates = {trading_date(bar, instrument) for bar in bars}
                if len(dates) < 5:
                    message = f"接口仅返回 {len(dates)} 个交易日"
            return BarResult(tuple(bars), "sina", message, expanded=full)
    except requests.RequestException as error:
        return BarResult(message="暂无可用历史数据 · 新浪：" + report_request_error("新浪历史行情", error))
    except (ValueError, TypeError, KeyError, AttributeError, IndexError, OverflowError):
        log_error("新浪历史行情解析失败")
        return BarResult(message="暂无可用历史数据 · 新浪：历史数据格式不可用")
    return BarResult(message="暂无可用历史数据")
