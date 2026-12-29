"""按交易所给出的日线合成更长周期，不填充休市日或缺失的交易日。"""

from bisect import bisect_right
from dataclasses import dataclass
from datetime import date
from itertools import groupby


CANDLE_VIEWS = ("daily", "weekly", "monthly")


@dataclass(frozen=True, slots=True)
class Bar:
    time: str
    open: float
    high: float
    low: float
    close: float
    volume: float = 0
    amount: float | None = None
    average: float | None = None
    period_start: str = ""


def _key(bar, view):
    if view == "weekly":
        return date.fromisoformat(bar.time[:10]).isocalendar()[:2]
    return bar.time[:7]


def _combine(rows):
    return Bar(
        time=rows[-1].time, open=rows[0].open, close=rows[-1].close,
        high=max(bar.high for bar in rows), low=min(bar.low for bar in rows),
        volume=sum(bar.volume for bar in rows),
        amount=sum(bar.amount for bar in rows) if all(bar.amount is not None for bar in rows) else None,
        period_start=rows[0].time,
    )


def aggregate_candles(days, view):
    """输入为按交易日升序的日 K，时间戳取该周或月已有的最后一个交易日。"""
    if view == "daily":
        return tuple(days)
    if view not in ("weekly", "monthly"):
        raise ValueError("Unknown candle period")
    return tuple(_combine(tuple(rows)) for _, rows in groupby(days, key=lambda bar: _key(bar, view)))


class CandlePeriods:
    """每次历史下载后重建，实时报价只更新末周或末月。"""

    def __init__(self):
        self._periods = {}

    def bars(self, days, view):
        if view == "daily" or not days:
            return days
        previous = self._periods.get(view)
        if previous is None:
            bars = aggregate_candles(days, view)
        else:
            last, length, bars = previous
            if last is days[-1]:
                return bars
            start = length - 1
            while start and days[start - 1].time >= bars[-1].period_start:
                start -= 1
            bars = (*bars[:-1], *aggregate_candles(days[start:], view))
        self._periods[view] = days[-1], len(days), bars
        return bars


class CandleViewport:
    """An index range over real candles, following the tail only while at the right edge."""

    DEFAULT_LENGTH = 30

    def __init__(self):
        self.source = ()
        self.reset()

    def reset(self):
        self.length = self.DEFAULT_LENGTH
        self.start = max(0, len(self.source) - self.length)

    @property
    def at_default(self):
        return self.stop == len(self.source) and self.count == min(self.DEFAULT_LENGTH, len(self.source))

    @property
    def stop(self):
        return min(len(self.source), self.start + self.length)

    @property
    def count(self):
        return self.stop - self.start

    @property
    def anchor(self):
        if self.stop < len(self.source):
            return self.source[self.stop - 1].time
        return None

    def load(self, bars):
        if bars is not self.source:
            anchor = self.anchor
            self.source = bars
            self.restore(anchor)

    def restore(self, anchor):
        end = len(self.source) if anchor is None else bisect_right(self.source, anchor, key=lambda b: b.time)
        self.start = max(0, end - self.length)

    def move(self, start):
        before = self.start
        self.start = max(0, min(len(self.source) - self.length, start))
        return before != self.start

    def zoom(self, steps, fraction):
        """Positive wheel steps widen candles. Keep the candle under the pointer in place."""
        count = self.count
        if not steps or not count:
            return False
        # 首次缩小可能只拿到了表格的短历史。保留缩放意图，显示仍以实际数据为限。
        self.length = max(5, round(count * .8 ** max(-40, min(40, steps))))
        length = min(len(self.source), self.length)
        if length == count:
            return False
        self.move(self.start + round((count - length) * min(1, max(0, fraction))))
        return True

    def with_warmup(self, period):
        return self.source[max(0, self.start - period + 1):self.stop]
