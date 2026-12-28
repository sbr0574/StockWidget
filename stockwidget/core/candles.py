"""按交易所给出的日线合成更长周期，不填充休市日或缺失的交易日。"""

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
