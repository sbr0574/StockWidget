"""History plotting with QtGui only; no extra charting/runtime dependency."""

from bisect import bisect_left
from dataclasses import replace
import math
from datetime import datetime, timezone

from PySide6.QtCore import QEvent, QPointF, QRectF, QSize, Qt, Signal
from PySide6.QtGui import QColor, QFont, QFontInfo, QFontMetrics, QImage, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import QPushButton, QWidget

from stockwidget.core.candles import CANDLE_VIEWS, CandleViewport
from stockwidget.core.quote_presentation import format_value, price_precision, should_use_english_units, volume_lot_size
from stockwidget.data.bars import (
    Bar, MA_PERIODS, _five_minute_time_fast, _is_futures, _minute_key_str, _minute_sessions,
    _number, _stamp_trading_date, five_minute_bars, history_day, intraday_average,
    intraday_timeline, market_now, moving_average, trading_date, volume_directions,
)
from stockwidget.ui.controls.style import candle_reset_icon


MA_COLORS = ("#e3ac28", "#ba6ee0", "#2a9fd6", "#d97839", "#6fa84c")
VOLUME_GAP = 10
VOLUME_HEIGHT_RATIO = 0.26
CARD_RADIUS = 10.0
CROSSHAIR_BADGE_RADIUS = 5.0
AXIS_FONT_SCALE = 0.85
PLOT_INSET = 10
RESET_SIZE = 22
RESET_GAP = 4


def render_crosshair_badge_image(
    rect: QRectF,
    text: str,
    font: QFont,
    text_color: QColor,
    dpr: float,
    *,
    radius: float = CROSSHAIR_BADGE_RADIUS,
    border: QColor | None = None,
    surface_mode: str = "glass",
    dark: bool = True,
) -> QImage:
    """将十字线坐标标签文字（及普通模糊/重叠态细边）渲染为透明 Retina 位图供原生材质层叠加。"""
    scale = max(1.0, float(dpr or 1.0))
    w = max(1.0, float(rect.width()))
    h = max(1.0, float(rect.height()))
    image = QImage(
        max(1, round(w * scale)),
        max(1, round(h * scale)),
        QImage.Format.Format_ARGB32_Premultiplied,
    )
    image.setDevicePixelRatio(scale)
    image.fill(Qt.GlobalColor.transparent)
    painter = QPainter(image)
    try:
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        painter.setRenderHint(QPainter.RenderHint.TextAntialiasing, True)
        stroke = border
        if stroke is None and surface_mode == "blur":
            stroke = QColor(255, 255, 255, 58) if dark else QColor(0, 0, 0, 44)
        if stroke is not None:
            width = 1.0 / scale
            inset = width / 2.0
            painter.setBrush(Qt.BrushStyle.NoBrush)
            painter.setPen(QPen(stroke, width))
            painter.drawRoundedRect(
                QRectF(0.0, 0.0, w, h).adjusted(inset, inset, -inset, -inset),
                max(0.0, radius - inset),
                max(0.0, radius - inset),
            )
        painter.setFont(font)
        painter.setPen(text_color)
        painter.drawText(QRectF(0.0, 0.0, w, h), Qt.AlignmentFlag.AlignCenter, text)
    finally:
        painter.end()
    return image


class HistoryChart(QWidget):
    readout_changed = Signal(str)
    readout_layout_changed = Signal()
    older_requested = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMinimumSize(400, 280)
        self.setMouseTracking(True)
        self.bars = ()
        self.averages = {}
        self.minute_averages = []
        self.opening_prices = {}
        self.volume_directions = []
        self.periods = set(MA_PERIODS)
        self.show_average = self.show_volume = True
        self.view = "intraday"
        self.instrument = {}
        self.unit_mode = "auto"
        self.reference_price = None
        self.session_range = ()
        self.flat = False
        self.neutral_color = None
        self._loading = False
        self.up_color, self.down_color = QColor("#ff4444"), QColor("#00b060")
        self._hover = None
        self._cursor_pos = None
        self._tracking_price = False
        self._hover_slot = None
        self._plot = QRectF()
        self._volume_plot = QRectF()
        self._reference_y = None
        self._time_axis = ()
        self._positions = ()
        self._indices = {}
        self._day_ranges = ()
        self._daily_centers = ()
        self._candle_layer = None
        self.viewport = CandleViewport()
        self.browsing_history = False
        self._pan = None
        self._wheel_remainder = 0.0
        self._source_minutes = ()
        self._source_day = None
        self._timeline_day = None
        self._timeline_slots = {}
        self._avg_prefix_state = (None, 0, 0, 0, 0)
        self._opening_starts = frozenset()
        self._last_5m_start = 0
        self._last_5m_key = None
        self._last_readout_dims = None
        self._native_crosshair_badges = False
        self._crosshair_badge_callback = None
        self._last_crosshair_badges = ()
        self.reset_button = QPushButton(self)
        self.reset_button.setObjectName("candle_reset")
        self.reset_button.setAccessibleName("重置 K 线视图")
        self.reset_button.setAutoDefault(False)
        self.reset_button.setFocusPolicy(Qt.NoFocus)
        self.reset_button.setAttribute(Qt.WA_NoMousePropagation)
        self.reset_button.setCursor(Qt.PointingHandCursor)
        self.reset_button.setFixedSize(RESET_SIZE, RESET_SIZE)
        self.reset_button.setIconSize(QSize(16, 16))
        self.reset_button.setIcon(candle_reset_icon(self.devicePixelRatioF(), self.palette()))
        self.reset_button.clicked.connect(self.reset_viewport)
        self.reset_button.installEventFilter(self)
        self.reset_button.hide()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        inset = PLOT_INSET + RESET_GAP
        self.reset_button.move(self.width() - RESET_SIZE - inset, inset)

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() in (QEvent.PaletteChange, QEvent.DevicePixelRatioChange):
            self.reset_button.setIcon(candle_reset_icon(self.devicePixelRatioF(), self.palette()))

    def eventFilter(self, obj, event):
        if obj is self.reset_button and event.type() == QEvent.Enter:
            self.set_pointer(None)
        return super().eventFilter(obj, event)

    def set_native_crosshair_badges(self, enabled: bool, callback=None):
        want = bool(enabled) and callback is not None
        prev = self._native_crosshair_badges
        self._native_crosshair_badges = want
        self._crosshair_badge_callback = callback if want else None
        if prev and not want and callback is not None:
            callback(())
        if prev != want:
            self.update()

    def _emit_crosshair_badges(self, badges: tuple):
        self._last_crosshair_badges = badges
        if self._native_crosshair_badges and self._crosshair_badge_callback is not None:
            self._crosshair_badge_callback(badges)

    @staticmethod
    def _step_intraday_average(state, bar, bar_day, *, index: bool, futures: bool):
        day, volume, weighted, prices, count = state
        if bar_day != day:
            day, volume, weighted, prices, count = bar_day, 0, 0, 0, 0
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
        return (day, volume, weighted, prices, count), value

    def _bar_readout_dims(self, bar):
        price_len = len(self._price(bar.high))
        vol_len = len(self._volume(bar.volume))
        change_len = (len(f"{(bar.close / self.reference_price - 1) * 100:+.2f}%")
                      if self.reference_price else 1)
        return price_len, vol_len, change_len

    def _compute_readout_dims(self):
        if not self.bars:
            return (0, 0, 0, self.view, self.reference_price is not None)
        price_len = len(self._price(max(bar.high for bar in self.bars)))
        vol_len = max(len(self._volume(bar.volume)) for bar in self.bars)
        change_len = (max(len(f"{(bar.close / self.reference_price - 1) * 100:+.2f}%") for bar in self.bars)
                      if self.reference_price else 1)
        return (price_len, vol_len, change_len, self.view, self.reference_price is not None)

    def _try_incremental_update(self, minutes, view, instrument, reference, session_range, now):
        if (view in CANDLE_VIEWS or self.view != view or not self.bars or len(minutes) < 2
                or any(self.instrument.get(key) != instrument.get(key) for key in ("market", "code", "type"))):
            return False
        prev = self._source_minutes
        same_len = len(minutes) == len(prev) and minutes[:-1] == prev[:-1]
        append_one = len(minutes) == len(prev) + 1 and minutes[:-1] == prev
        if not (same_len or append_one):
            return False
        futures = _is_futures(instrument)
        last_bar = minutes[-1]
        last_day = _stamp_trading_date(last_bar.time, futures)
        if last_day != self._source_day or _stamp_trading_date(minutes[-2].time, futures) != last_day:
            return False
        if view == "intraday":
            clock_day = history_day(instrument, now or datetime.now(timezone.utc))
            if clock_day != self._timeline_day:
                return False
            slot_key = _minute_key_str(last_bar.time)
            if self._timeline_slots and slot_key not in self._timeline_slots:
                return False
            # Also handle the case where a previously empty timeline could now match (rare).
            if not self._timeline_slots and last_day == clock_day:
                return False
        else:
            stamp5 = _five_minute_time_fast(last_bar.time, self._opening_starts)
            slot_key = _minute_key_str(stamp5)
            if self._timeline_slots and slot_key not in self._timeline_slots:
                return False

        is_index = instrument.get("type") == "指"
        prefix_state = self._avg_prefix_state
        if append_one:
            prefix_state, _ = self._step_intraday_average(
                prefix_state, prev[-1], last_day, index=is_index, futures=futures,
            )
            self._avg_prefix_state = prefix_state
        _after_state, avg = self._step_intraday_average(
            prefix_state, last_bar, last_day, index=is_index, futures=futures,
        )

        if view == "intraday":
            prev_close = minutes[-2].close
            prev_dir = self.volume_directions[-2] if same_len else self.volume_directions[-1]
            direction = 1 if last_bar.close > prev_close else -1 if last_bar.close < prev_close else prev_dir
            self.bars = minutes
            if same_len:
                self.minute_averages[-1] = avg
                self.volume_directions[-1] = direction
                if not self._timeline_slots:
                    self._time_axis = (*self._time_axis[:-1], last_bar.time)
            else:
                self.minute_averages.append(avg)
                self.volume_directions.append(direction)
                if self._timeline_slots:
                    slot = self._timeline_slots[slot_key]
                    self._positions = (*self._positions, slot)
                    self._indices[slot] = len(self.bars) - 1
                else:
                    self._time_axis = (*self._time_axis, last_bar.time)
                    slot = len(self.bars) - 1
                    self._positions = (*self._positions, slot)
                    self._indices[slot] = slot
        else:
            key5 = (last_day, stamp5)
            if key5 == self._last_5m_key:
                bucket = minutes[self._last_5m_start:]
                b0 = bucket[0]
                high = max(b.high for b in bucket)
                low = min(b.low for b in bucket)
                vol = sum(b.volume for b in bucket)
                amt = sum(b.amount for b in bucket) if all(b.amount is not None for b in bucket) else None
                agg = Bar(stamp5, b0.open, high, low, last_bar.close, vol, amt, avg)
                if len(self.bars) >= 2 and _stamp_trading_date(self.bars[-2].time, futures) == last_day:
                    prev_close = self.bars[-2].close
                    prev_dir = self.volume_directions[-2]
                else:
                    prev_close = agg.open
                    prev_dir = 0
                direction = 1 if agg.close > prev_close else -1 if agg.close < prev_close else prev_dir
                self.bars = (*self.bars[:-1], agg)
                self.minute_averages[-1] = avg
                self.volume_directions[-1] = direction
            else:
                agg = replace(last_bar, time=stamp5, average=avg)
                prev_close = self.bars[-1].close
                prev_dir = self.volume_directions[-1]
                direction = 1 if agg.close > prev_close else -1 if agg.close < prev_close else prev_dir
                self.bars = (*self.bars, agg)
                self.minute_averages.append(avg)
                self.volume_directions.append(direction)
                self._last_5m_start = len(minutes) - 1
                self._last_5m_key = key5
                if self._timeline_slots:
                    slot = self._timeline_slots[slot_key]
                    self._positions = (*self._positions, slot)
                    self._indices[slot] = len(self.bars) - 1
                else:
                    self._time_axis = (*self._time_axis, agg.time)
                    slot = len(self.bars) - 1
                    self._positions = (*self._positions, slot)
                    self._indices[slot] = slot

        self.instrument = instrument
        self.reference_price = reference
        self.session_range = session_range
        self._source_minutes = minutes
        self._locate_cursor()
        self._emit_readout()
        p_len, v_len, c_len = self._bar_readout_dims(self.bars[-1])
        prev_dims = self._last_readout_dims
        if (prev_dims is None or prev_dims[3] != view or prev_dims[4] != (reference is not None)
                or p_len > prev_dims[0] or v_len > prev_dims[1] or c_len > prev_dims[2]):
            self._last_readout_dims = (
                max(p_len, prev_dims[0] if prev_dims else 0),
                max(v_len, prev_dims[1] if prev_dims else 0),
                max(c_len, prev_dims[2] if prev_dims else 0),
                view,
                reference is not None,
            )
            self.readout_layout_changed.emit()
        self.update()
        return True

    def set_loading(self, loading: bool):
        loading = bool(loading)
        if self._loading != loading:
            self._loading = loading
            self.update()

    def set_data(self, bars, view, instrument, *, reference_price=None, session_range=(), now=None):
        self._loading = False
        minutes = tuple(bars)
        reference = reference_price if reference_price and math.isfinite(reference_price) and reference_price > 0 else None
        cleaned_range = tuple(price for price in session_range if price and math.isfinite(price) and price > 0)
        if self._try_incremental_update(minutes, view, instrument, reference, cleaned_range, now):
            return
        if self.view != view or any(self.instrument.get(key) != instrument.get(key) for key in ("market", "code", "type")):
            self._cursor_pos = None
            self._tracking_price = False
            self.viewport = CandleViewport()
            self._wheel_remainder = 0.0
            self._pan = None
        if not self.viewport.source or not minutes:
            self.browsing_history = False
        if view in CANDLE_VIEWS:
            # 回看时仍接收末尾报价。只有可见 K 线或计算均线所需的前置数据变化才重绘。
            old, old_start = self.viewport.source, self.viewport.start
            self.viewport.load(minutes)
            self.reset_button.setVisible(not self.viewport.at_default)
            start = self.viewport.start
            if self.panning and start != old_start:
                # 历史在拖动途中补齐时，拖动原点也随前置数据平移。
                origin, anchor, pitch = self._pan
                self._pan = origin + start - old_start, anchor, pitch
            visible = minutes[start:self.viewport.stop]
            warmup = max(MA_PERIODS) - 1
            if (visible and old and self.instrument == instrument and self.bars == visible
                    and old[max(0, old_start - warmup):old_start] == minutes[max(0, start - warmup):start]):
                self.reference_price, self.session_range = reference, cleaned_range
                return
        self._candle_layer = None
        self.view, self.instrument = view, instrument
        self._sync_navigation_cursor()
        futures = _is_futures(instrument)
        self._opening_starts = frozenset(start for start, _ in _minute_sessions(instrument) if start != 0)
        if view in CANDLE_VIEWS:
            self.bars = visible
            self.averages = {period: moving_average(self.viewport.with_warmup(period), period)[-len(self.bars):]
                             for period in MA_PERIODS}
        else:
            self.reset_button.hide()
            self.bars = five_minute_bars(minutes, instrument) if view == "five_day" else minutes
            self.averages = {}
        self.minute_averages = ([bar.average for bar in self.bars] if view == "five_day" else
                                intraday_average(self.bars, instrument) if view not in CANDLE_VIEWS else [])
        self.opening_prices = {}
        if view not in CANDLE_VIEWS:
            first_minutes = {}
            for bar in minutes:
                first_minutes.setdefault(_stamp_trading_date(bar.time, futures), bar)
            prev_bar_day = None
            for i, item in enumerate(self.bars):
                item_day = _stamp_trading_date(item.time, futures)
                first = not i or item_day != prev_bar_day
                prev_bar_day = item_day
                bar = first_minutes[item_day]
                if first and bar.time[11:16] in {"09:30", "09:31", "09:00", "09:01", "21:00", "21:01"}:
                    self.opening_prices[i] = bar.open
        self.volume_directions = volume_directions(self.bars, view, instrument)
        self.reference_price = reference
        self.session_range = cleaned_range
        timeline = intraday_timeline(self.bars, instrument, now) if view == "intraday" else ()
        self._day_ranges = []
        if view == "five_day":
            by_day: dict[str, list] = {}
            for bar in minutes:
                by_day.setdefault(_stamp_trading_date(bar.time, futures), []).append(bar)
            times = []
            local = market_now(instrument, now)
            for day in dict.fromkeys(_stamp_trading_date(bar.time, futures) for bar in self.bars):
                group = tuple(by_day.get(day, ()))
                clock = datetime.fromisoformat(day).replace(hour=12, tzinfo=local.tzinfo)
                slots = intraday_timeline(group, instrument, clock) or tuple(bar.time for bar in group)
                slots = tuple(dict.fromkeys(_five_minute_time_fast(stamp, self._opening_starts) for stamp in slots))
                self._day_ranges.append((len(times), len(times) + len(slots), day))
                times.extend(slots)
            timeline = tuple(times)
        self._time_axis = timeline or tuple(bar.time for bar in self.bars)
        slots = {_minute_key_str(stamp): i for i, stamp in enumerate(timeline)}
        self._timeline_slots = slots
        self._positions = tuple(slots[_minute_key_str(bar.time)]
                                for bar in self.bars) if timeline else tuple(range(len(self.bars)))
        self._indices = {slot: i for i, slot in enumerate(self._positions)}
        self._daily_centers = ()

        # Record incremental state for subsequent live ticks of the same instrument/view.
        self._source_minutes = minutes if view not in CANDLE_VIEWS else ()
        self._source_day = _stamp_trading_date(minutes[-1].time, futures) if (view not in CANDLE_VIEWS and minutes) else None
        self._timeline_day = (history_day(instrument, now or datetime.now(timezone.utc))
                              if view == "intraday" else None)
        self._avg_prefix_state = (None, 0, 0, 0, 0)
        self._last_5m_start = 0
        self._last_5m_key = None
        if view not in CANDLE_VIEWS and minutes:
            last_day = self._source_day
            is_index = instrument.get("type") == "指"
            start = len(minutes) - 1
            while start > 0 and _stamp_trading_date(minutes[start - 1].time, futures) == last_day:
                start -= 1
            state = (None, 0, 0, 0, 0)
            for bar in minutes[start:-1]:
                state, _ = self._step_intraday_average(state, bar, last_day, index=is_index, futures=futures)
            self._avg_prefix_state = state
            if view == "five_day":
                last_stamp5 = _five_minute_time_fast(minutes[-1].time, self._opening_starts)
                self._last_5m_key = (last_day, last_stamp5)
                idx = len(minutes) - 1
                while (idx > start
                       and _five_minute_time_fast(minutes[idx - 1].time, self._opening_starts) == last_stamp5):
                    idx -= 1
                self._last_5m_start = idx

        self._locate_cursor()
        self._emit_readout()
        self._last_readout_dims = None if view in CANDLE_VIEWS else self._compute_readout_dims()
        self.readout_layout_changed.emit()
        self.update()

    def set_periods(self, periods):
        self.periods = set(periods)
        self._emit_readout()
        self.readout_layout_changed.emit()
        self.update()

    def set_options(self, periods, average, volume, unit_mode="auto"):
        self.show_average, self.show_volume = average, volume
        self.unit_mode = unit_mode
        self.set_periods(periods if average else ())

    def _price(self, value):
        precision = price_precision(self.instrument.get("type"), self.instrument.get("market", ""), self.instrument.get("code"))
        return f"{value:.{precision}f}"

    def axis_font(self, base: QFont | None = None) -> QFont:
        source = base if base is not None else self.font()
        font = QFont(source)
        if source.pointSizeF() > 0:
            font.setPointSizeF(max(6.5, source.pointSizeF() * AXIS_FONT_SCALE))
        elif source.pixelSize() > 0:
            font.setPixelSize(max(9, round(source.pixelSize() * AXIS_FONT_SCALE)))
        else:
            px = QFontInfo(source).pixelSize()
            if px > 0:
                font.setPixelSize(max(9, round(px * AXIS_FONT_SCALE)))
        return font

    def _axis_font(self) -> QFont:
        return self.axis_font()

    def _indicator_width(self):
        return max(.65, min(1.5, 1.5 * min(self.width() / 740, self.height() / 420)))

    def _volume(self, value):
        market, security_type = self.instrument.get("market", ""), self.instrument.get("type")
        lot = volume_lot_size(security_type, market)
        unit = "合约" if security_type == "期" and lot != 100 else ""
        return format_value(value, lot, not should_use_english_units(self.unit_mode, market)) + unit

    def _percent(self, price):
        change = (price / self.reference_price - 1) * 100
        return "0%" if abs(change) < .005 else f"{change:+.2f}%"

    def price_range(self):
        if self.view == "intraday" and self.reference_price:
            prices = [price for bar in self.bars for price in (bar.low, bar.high)]
            prices.extend(self.opening_prices.values())
            prices.extend(self.session_range)
            radius = max(abs(price - self.reference_price) for price in prices)
            if not radius:
                radius = 10 ** -price_precision(self.instrument.get("type"), self.instrument.get("market", ""), self.instrument.get("code"))
            return self.reference_price - radius, self.reference_price + radius
        values = [price for bar in self.bars for price in ((bar.low, bar.high) if self.view in CANDLE_VIEWS else (bar.close,))]
        if self.view in CANDLE_VIEWS:
            values += [value for period in self.periods for value in self.averages[period] if value is not None]
        else:
            values += list(self.opening_prices.values())
            if self.show_average:
                values += self.minute_averages
            if self.reference_price:
                values.append(self.reference_price)
        low, high = min(values), max(values)
        padding = max((high - low) * .08, abs(high) * .002, .001)
        if self.view not in CANDLE_VIEWS and self.reference_price:
            radius = max(high - self.reference_price, self.reference_price - low) + padding
            return self.reference_price - radius, self.reference_price + radius
        return (max(0, low - padding) if low > 0 else low - padding), high + padding

    @staticmethod
    def _choose_daily_bar_width(pitch: int, stroke: int) -> int:
        if pitch <= 2:
            return 1
        if pitch == 3:
            return 2
        min_gap = stroke if pitch >= stroke + 3 else 1
        max_width = max(1, pitch - min_gap)
        target = pitch * 0.82
        width = max(1, min(max_width, round(target)))
        if width >= 3 and (width - stroke) % 2 != 0:
            candidates = [candidate for candidate in (width + 1, width - 1) if 1 <= candidate <= max_width]
            if candidates:
                width = min(candidates, key=lambda candidate: (abs(candidate - target), -candidate))
        return width

    @classmethod
    def _daily_slot_layout(cls, plot: QRectF, count: int, ratio: float):
        """Compute uniform physical-pixel bar width and left edges for daily K-line & volume bars."""
        stroke = max(1, round(ratio))
        if count <= 0:
            return stroke, 1, ()
        inner_left = round(plot.left() * ratio) + stroke
        inner_right = round(plot.right() * ratio) - stroke
        inner_w = max(1, inner_right - inner_left)
        if count == 1:
            bar_w = cls._choose_daily_bar_width(inner_w, stroke)
            return stroke, bar_w, (inner_left + (inner_w - bar_w) // 2,)
        if inner_w < count:
            step_px = inner_w / count
            return 1, 1, tuple(inner_left + int(step_px * i) for i in range(count))
        base_pitch, remainder = divmod(inner_w, count)
        # 缩小后若两端各能空出一根 K 线，将取整余量分摊到柱间，柱宽保持一致。
        if base_pitch < 6 or (count > CandleViewport.DEFAULT_LENGTH and remainder >= 2 * base_pitch):
            width = cls._choose_daily_bar_width(base_pitch, stroke)
            return min(stroke, width), width, tuple(
                inner_left + round((inner_w - width) * i / (count - 1)) for i in range(count)
            )
        bar_w, pitch, span = 1, base_pitch, count + (count - 1) * max(0, base_pitch - 1)
        for candidate_pitch in (base_pitch + 1, base_pitch):
            candidate_w = cls._choose_daily_bar_width(candidate_pitch, stroke)
            gap = max(0, candidate_pitch - candidate_w)
            candidate_span = count * candidate_w + (count - 1) * gap
            if candidate_span <= inner_w:
                bar_w, pitch, span = candidate_w, candidate_pitch, candidate_span
                break
        start_left = inner_left + (inner_w - span) // 2
        return stroke, bar_w, tuple(start_left + i * pitch for i in range(count))

    @staticmethod
    def _draw_hollow_rect_px(painter: QPainter, x: int, y: int, width: int, height: int, stroke: int, color: QColor):
        if width <= 2 * stroke or height <= 2 * stroke:
            painter.fillRect(x, y, width, height, color)
            return
        painter.fillRect(x, y, width, stroke, color)
        painter.fillRect(x, y + height - stroke, width, stroke, color)
        painter.fillRect(x, y + stroke, stroke, height - 2 * stroke, color)
        painter.fillRect(x + width - stroke, y + stroke, stroke, height - 2 * stroke, color)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        ratio = self.devicePixelRatioF()
        width, height = math.ceil(self.width() * ratio), math.ceil(self.height() * ratio)
        # 密集 K 线只缓存一张静态底图。十字线和原生坐标标签仍逐帧在上层更新。
        if self.view in CANDLE_VIEWS and len(self.bars) >= 200 and 0 < width * height <= 4_194_304:
            key = (width, height, ratio, self.font().key(), self.palette().cacheKey(), self.flat,
                   self.show_volume, self.unit_mode, frozenset(self.periods), self.up_color.rgba(),
                   self.down_color.rgba(), self.neutral_color.rgba() if self.neutral_color else None)
            if self._candle_layer is None or self._candle_layer[0] != key:
                image = QImage(width, height, QImage.Format_ARGB32_Premultiplied)
                image.setDevicePixelRatio(ratio)
                image.fill(Qt.transparent)
                with QPainter(image) as layer:
                    layer.setRenderHint(QPainter.Antialiasing)
                    geometry = self._paint_series(layer)
                self._candle_layer = (key, image, geometry)
            _, image, geometry = self._candle_layer
            painter.drawImage(0, 0, image)
        else:
            self._candle_layer = None
            geometry = self._paint_series(painter)
        if geometry:
            scales, ticks = geometry
            self._draw_crosshair(painter, *scales)
            # 坐标标签可能由 macOS 原生层绘制。两种绘制方式都为十字线留出整块文字空间。
            reserved = [badge[1].adjusted(-1, -1, 1, 1) for badge in self._last_crosshair_badges]
            painter.setFont(self._axis_font())
            painter.setPen(self.palette().text().color())
            for rect, alignment, text in ticks:
                if not any(rect.intersects(area) for area in reserved):
                    painter.drawText(rect, alignment, text)

    def _paint_series(self, painter):
        palette = self.palette()
        if not self.flat:
            card = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
            painter.setBrush(palette.base())
            painter.setPen(QPen(palette.mid().color(), 1))
            painter.drawRoundedRect(card, CARD_RADIUS, CARD_RADIUS)
            painter.setBrush(Qt.NoBrush)
        self._reference_y = None
        if not self.bars:
            self._daily_centers = ()
            self._emit_crosshair_badges(())
            painter.setPen(palette.text().color())
            painter.drawText(self.rect(), Qt.AlignCenter, "加载中…" if self._loading else "暂无可用历史数据")
            return
        axis_font = self._axis_font()
        axis_metrics = QFontMetrics(axis_font)
        painter.setFont(axis_font)
        low, high = self.price_range()
        reference = self.reference_price if self.view not in CANDLE_VIEWS else None
        max_volume = max(bar.volume for bar in self.bars)
        labels = [self._price(price) for price in (low, high)]
        if self.show_volume:
            labels.append(self._volume(max_volume))
        card_pad = 4 if not self.flat else 0
        left = max(42, max(axis_metrics.horizontalAdvance(label) for label in labels) + 8) + card_pad
        right = (max(axis_metrics.horizontalAdvance(self._percent(price))
                     for price in (low, high, reference)) + 8 if reference else PLOT_INSET) + card_pad
        label_height = axis_metrics.height() + 3
        time_height = axis_metrics.height() + 4
        height = max(1, self.height() - PLOT_INSET - time_height - 6)
        if self.show_volume:
            volume_gap = min(VOLUME_GAP, max(4, height // 8))
            usable = max(2, height - volume_gap)
            volume_height = max(1.0, usable * VOLUME_HEIGHT_RATIO)
            plot_height = max(1.0, usable - volume_height)
        else:
            volume_gap = 0
            volume_height = 0.0
            plot_height = float(height)
        plot = self._plot = QRectF(left, PLOT_INSET, max(1, self.width() - left - right), plot_height)
        volume_rect = self._volume_plot = QRectF(plot.left(), plot.bottom() + volume_gap, plot.width(), volume_height)
        step = plot.width() / len(self._time_axis)
        ratio = self.devicePixelRatioF()
        if self.view in CANDLE_VIEWS:
            daily_stroke, daily_bar_w, daily_lefts = self._daily_slot_layout(plot, len(self._time_axis), ratio)
            self._daily_centers = tuple((slot_left + daily_bar_w / 2.0) / ratio for slot_left in daily_lefts)
            x_at = lambda i: self._daily_centers[self._positions[i]]
        else:
            daily_stroke, daily_bar_w, daily_lefts = 1, 1, ()
            self._daily_centers = ()
            x_at = lambda i: plot.left() + step * (self._positions[i] + .5)
        y_at = lambda price: plot.bottom() - (price - low) / (high - low) * plot.height()
        text_color = palette.text().color()
        grid_color = QColor(text_color)
        grid_color.setAlpha(56 if self.flat else 46)
        frame_color = QColor(text_color)
        frame_color.setAlpha(95 if self.flat else 82)
        reference_y = self._reference_y = y_at(reference) if reference else None
        ticks = []

        def axis_label(price, y):
            ticks.append((QRectF(card_pad, y - label_height / 2, left - card_pad - 8, label_height),
                          Qt.AlignRight | Qt.AlignVCenter, self._price(price)))
            if reference:
                ticks.append((QRectF(plot.right() + 4, y - label_height / 2, right - card_pad - 4, label_height),
                              Qt.AlignLeft | Qt.AlignVCenter, self._percent(price)))

        for i in range(5):
            fraction = i / 4
            y = plot.top() + plot.height() * fraction
            painter.setPen(QPen(frame_color if i in {0, 4} else grid_color, 1))
            painter.drawLine(QPointF(plot.left(), y), QPointF(plot.right(), y))
            if i == 2 and reference:
                continue  # 昨收线单独标注。
            if plot.height() >= 4 * label_height or i in {0, 2, 4}:
                axis_label(high - (high - low) * fraction, y)
        boundaries = ([plot.left() + plot.width() * i / 4 for i in range(5)] if self.view == "intraday" else
                      [plot.left() + step * start for start, stop, day in self._day_ranges] + [plot.right()]
                      if self.view == "five_day" else [plot.left(), plot.right()])
        for idx, x in enumerate(boundaries):
            edge = idx == 0 or idx == len(boundaries) - 1
            painter.setPen(QPen(frame_color if edge else grid_color, 1))
            painter.drawLine(QPointF(x, plot.top()), QPointF(x, plot.bottom()))
        if reference_y is not None:
            zero_color = QColor(text_color)
            zero_color.setAlpha(150)
            painter.setPen(QPen(zero_color, 1))
            painter.drawLine(QPointF(plot.left(), reference_y), QPointF(plot.right(), reference_y))
            axis_label(reference, reference_y)
        if self.view in CANDLE_VIEWS:
            painter.save()
            painter.setRenderHint(QPainter.Antialiasing, False)
            painter.scale(1.0 / ratio, 1.0 / ratio)
            for i, bar in enumerate(self.bars):
                bullish = bar.close >= bar.open
                color = self.up_color if bullish else self.down_color
                left_px = daily_lefts[self._positions[i]]
                wick_x = left_px + (daily_bar_w - daily_stroke) // 2
                high_y = round(y_at(bar.high) * ratio)
                low_y = round(y_at(bar.low) * ratio)
                open_y = round(y_at(bar.open) * ratio)
                close_y = round(y_at(bar.close) * ratio)
                body_top = min(open_y, close_y)
                body_bottom = max(open_y, close_y)
                if body_bottom - body_top < daily_stroke:
                    body_top = round((open_y + close_y) / 2) - daily_stroke // 2
                    body_bottom = body_top + daily_stroke
                if high_y < body_top:
                    painter.fillRect(wick_x, high_y, daily_stroke, body_top - high_y, color)
                if low_y > body_bottom:
                    painter.fillRect(wick_x, body_bottom, daily_stroke, low_y - body_bottom, color)
                body_h = body_bottom - body_top
                if bullish:
                    self._draw_hollow_rect_px(painter, left_px, body_top, daily_bar_w, body_h, daily_stroke, color)
                else:
                    painter.fillRect(left_px, body_top, daily_bar_w, body_h, color)
            painter.restore()
            for period, color in zip(MA_PERIODS, MA_COLORS):
                if period in self.periods:
                    self._line(painter, self.averages[period], x_at, y_at, QColor(color),
                               width=self._indicator_width())
        else:
            dates = [trading_date(bar, self.instrument) for bar in self.bars]
            openings = {}
            for i, price in self.opening_prices.items():
                start = next((start for start, stop, day in self._day_ranges if start <= self._positions[i] < stop), 0)
                x = x_at(i) - step * (1.5 if self.bars[i].time[14:16] in {"01", "31"} else .5)
                openings[i] = QPointF(max(plot.left() + start * step, x), y_at(price))
            self._line(painter, [bar.close for bar in self.bars], x_at, y_at,
                       text_color if self.flat else palette.highlight().color(), dates,
                       openings=openings)
            if self.show_average:
                self._line(painter, self.minute_averages, x_at, y_at, QColor(MA_COLORS[0]), dates,
                           width=self._indicator_width())
        painter.setPen(text_color)
        if self.show_volume:
            painter.setRenderHint(QPainter.Antialiasing, False)
            for idx, x in enumerate(boundaries):
                edge = idx == 0 or idx == len(boundaries) - 1
                painter.setPen(QPen(frame_color if edge else grid_color, 1))
                painter.drawLine(QPointF(x, volume_rect.top()), QPointF(x, volume_rect.bottom()))
            painter.setPen(QPen(frame_color, 1))
            painter.drawLine(volume_rect.topLeft(), volume_rect.topRight())
            painter.drawLine(volume_rect.bottomLeft(), volume_rect.bottomRight())
            scale_volume = max(1, max_volume)
            bottom = round(volume_rect.bottom() * ratio)
            if self.view in CANDLE_VIEWS:
                vol_height_px = max(1, bottom - round(volume_rect.top() * ratio))
                painter.save()
                painter.scale(1.0 / ratio, 1.0 / ratio)
                for i, bar in enumerate(self.bars):
                    if bar.volume <= 0:
                        continue
                    direction = self.volume_directions[i]
                    color = self._direction_color(direction)
                    left_px = daily_lefts[self._positions[i]]
                    height_px = max(daily_stroke, min(vol_height_px, round(bar.volume / scale_volume * vol_height_px)))
                    top_px = bottom - height_px
                    if direction > 0:
                        self._draw_hollow_rect_px(painter, left_px, top_px, daily_bar_w, height_px, daily_stroke, color)
                    else:
                        painter.fillRect(left_px, top_px, daily_bar_w, height_px, color)
                painter.restore()
            else:
                gap = 1 if step * ratio >= 3 else 0
                for i, bar in enumerate(self.bars):
                    direction = self.volume_directions[i]
                    color = self._direction_color(direction)
                    if bar.volume > 0:
                        left_px = round((plot.left() + step * self._positions[i]) * ratio)
                        right_px = round((plot.left() + step * (self._positions[i] + 1)) * ratio)
                        if right_px - left_px <= gap:
                            continue
                        height = max(1, round(bar.volume / scale_volume * volume_rect.height() * ratio))
                        rect = QRectF((left_px + gap) / ratio, (bottom - height) / ratio,
                                      (right_px - left_px - gap) / ratio, height / ratio)
                        painter.fillRect(rect, color)
            ticks.append((QRectF(card_pad, volume_rect.top(), left - card_pad - 8, label_height),
                          Qt.AlignRight, self._volume(max_volume)))
            if volume_rect.height() >= label_height * 2 + 4:
                ticks.append((QRectF(card_pad, volume_rect.bottom() - label_height, left - card_pad - 8, label_height),
                              Qt.AlignRight | Qt.AlignBottom, "0"))
            painter.setRenderHint(QPainter.Antialiasing, True)
        ticks.extend((rect, Qt.AlignCenter, label) for rect, label in self._time_labels())
        return (low, high, max_volume, left, right, label_height), ticks

    def _time_labels(self):
        """Keep both endpoints and omit intermediate ticks that would overlap."""
        if not self.bars:
            return []
        axis_metrics = QFontMetrics(self._axis_font())
        time_height = axis_metrics.height() + 4
        time_top = self.height() - time_height - 2
        times = self._time_axis
        step = self._plot.width() / len(times)
        labels = []
        if self.view == "five_day":
            for start, stop, day in self._day_ranges:
                label = day[5:10]
                width = axis_metrics.horizontalAdvance(label) + 4
                center = self._plot.left() + (start + stop) / 2 * step
                labels.append((QRectF(center - width / 2, time_top, width, time_height), label))
            return labels
        for i in sorted({0, len(times) // 4, len(times) // 2, 3 * len(times) // 4, len(times) - 1}):
            if self.view == "monthly":
                label = times[i][:7]
            elif self.view in CANDLE_VIEWS:
                label = times[i][:10] if times[0][:4] != times[-1][:4] else times[i][5:10]
            else:
                label = times[i][11:16]
            width = axis_metrics.horizontalAdvance(label) + 4
            center = (self._daily_centers[i] if self.view in CANDLE_VIEWS and len(self._daily_centers) == len(times)
                      else self._plot.left() + step * (i + .5))
            x = min(self.width() - width - 8, max(8, center - width / 2))
            labels.append((QRectF(x, time_top, width, time_height), label))
        visible = labels[:1]
        for rect, label in labels[1:-1]:
            if rect.left() >= visible[-1][0].right() + 8 and rect.right() + 8 <= labels[-1][0].left():
                visible.append((rect, label))
        return visible + labels[-1:] if len(labels) > 1 else visible

    @staticmethod
    def _line(painter, values, x_at, y_at, color, dates=None, *, width=1.5, openings=None):
        path, started = QPainterPath(), False
        singletons, segment = [], []
        for i, value in enumerate(values):
            if value is None:
                if len(segment) == 1:
                    singletons.extend(segment)
                segment = []
                started = False
                continue
            if dates and i and dates[i] != dates[i - 1]:
                if len(segment) == 1:
                    singletons.extend(segment)
                segment = []
                started = False
            point = QPointF(x_at(i), y_at(value))
            if started:
                path.lineTo(point)
            else:
                opening = openings.get(i) if openings else None
                path.moveTo(opening if opening is not None else point)
                if opening is not None:
                    path.lineTo(point)
                    segment.append(opening)
                started = True
            segment.append(point)
        if len(segment) == 1:
            singletons.extend(segment)
        painter.setPen(QPen(color, width))
        painter.drawPath(path)
        # A lone observed minute still has a short line stroke, not a separate
        # opening-price marker. Opening and first close share the same path.
        if singletons:
            for point in singletons:
                painter.drawLine(point - QPointF(.75, 0), point + QPointF(.75, 0))

    @property
    def navigable(self):
        return self.view in CANDLE_VIEWS

    @property
    def panning(self):
        return self._pan is not None

    def in_plot(self, pos):
        """价格和成交量共用横轴，刻度、边框和两图之间的留白用于移动浮窗。"""
        return bool(self.bars) and pos is not None and self._plot.left() < pos.x() < self._plot.right() and (
            self._plot.top() < pos.y() < self._plot.bottom()
            or self.show_volume and self._volume_plot.top() < pos.y() < self._volume_plot.bottom()
        )

    def _sync_navigation_cursor(self):
        if self.navigable and (self.panning or self._cursor_pos is not None):
            shape = Qt.ClosedHandCursor if self.panning else Qt.OpenHandCursor
            if self.cursor().shape() != shape:
                self.setCursor(shape)
        elif self.testAttribute(Qt.WA_SetCursor):
            self.unsetCursor()

    def _update_viewport(self):
        self.set_data(self.viewport.source, self.view, self.instrument,
                      reference_price=self.reference_price, session_range=self.session_range)

    def reset_viewport(self):
        self.viewport.reset()
        self.browsing_history = False
        self._wheel_remainder = 0.0
        self._update_viewport()

    def begin_pan(self):
        pitch = self._plot.width() / max(1, self.viewport.count)
        if len(self._daily_centers) > 1:
            pitch = (self._daily_centers[-1] - self._daily_centers[0]) / (len(self._daily_centers) - 1)
        self._pan = self.viewport.start, self.viewport.anchor, max(.001, pitch)
        self._sync_navigation_cursor()

    def _browse_older(self):
        if self.view == "daily" and not self.browsing_history:
            self.browsing_history = True
            self.older_requested.emit()

    def pan_by(self, pixels):
        if pixels > 0:
            self._browse_older()
        start, _, pitch = self._pan
        if self.viewport.move(start - round(pixels / pitch)):
            self._cursor_pos = None
            self._update_viewport()

    def end_pan(self, *, restore=False):
        if self._pan is not None:
            if restore:
                self.viewport.restore(self._pan[1])
                self._update_viewport()
            self._pan = None
            self._sync_navigation_cursor()

    def wheelEvent(self, event):
        if not self.navigable or self.panning or not self.in_plot(event.position()):
            event.ignore()
            return
        # Pixel deltas are continuous on trackpads, angle deltas are 120 units per notch.
        delta = event.pixelDelta().y() / 40 or event.angleDelta().y() / 120
        if not delta:
            event.ignore()
            return
        if self._wheel_remainder * delta < 0:
            self._wheel_remainder = 0
        self._wheel_remainder += delta
        steps = math.trunc(self._wheel_remainder)
        self._wheel_remainder -= steps
        if steps < 0:
            self._browse_older()
        fraction = (event.position().x() - self._plot.left()) / max(1, self._plot.width())
        if self.viewport.zoom(steps, fraction):
            self._cursor_pos = event.position()
            self._update_viewport()
        event.accept()

    def mouseMoveEvent(self, event):
        self.set_pointer(event.position())

    def set_pointer(self, pos, *, track_price=False):
        inside = self.in_plot(pos)
        self._tracking_price = inside and track_price and not self.navigable
        self._cursor_pos = QPointF(pos) if inside else None
        self._sync_navigation_cursor()
        self._locate_cursor()
        self._emit_readout()
        self.update()

    def _locate_cursor(self):
        if self._cursor_pos is None or not self._time_axis or not self._plot.width():
            self._hover_slot = None
        elif self.view in CANDLE_VIEWS and len(self._daily_centers) == len(self._time_axis):
            cursor_x = self._cursor_pos.x()
            centers = self._daily_centers
            slot = bisect_left(centers, cursor_x)
            if slot > 0 and (slot == len(centers) or cursor_x - centers[slot - 1] <= centers[slot] - cursor_x):
                slot -= 1
            self._hover_slot = slot
        else:
            self._hover_slot = min(len(self._time_axis) - 1, max(0, int(
                (self._cursor_pos.x() - self._plot.left()) / self._plot.width() * len(self._time_axis))))
        self._hover = self._indices.get(self._hover_slot)

    def _emit_readout(self):
        text = self.readout_text()
        self.setAccessibleDescription(text)
        self.readout_changed.emit(text)

    def _direction_color(self, direction):
        return (self.up_color if direction > 0 else self.down_color if direction < 0 else
                self.neutral_color if self.neutral_color is not None else self.palette().text().color())

    def readout_text(self, i=None, *, rich=False):
        has_volume = self.instrument.get("market") != "fx"
        missing = i is None and self._hover is None and self._hover_slot is not None
        if not self.bars or (missing and not self._tracking_price):
            empty = "开 —  高 —  低 —  收 —" if self.view in CANDLE_VIEWS else "价格 — (—)  均 —"
            return empty + ("  量 —" if has_volume else "")
        if i is None:
            i = self._hover if self._hover is not None else len(self.bars) - 1
        bar = self.bars[i]
        gap = "&nbsp; " if rich and self.view not in CANDLE_VIEWS else "  "
        volume = f"{gap}量 {self._volume(bar.volume)}" if has_volume else ""
        if self.view not in CANDLE_VIEWS:
            average = self.minute_averages[i]
            change = f"{(bar.close / self.reference_price - 1) * 100:+.2f}%" if self.reference_price else "—"
            price = f"{self._price(bar.close)} ({change})"
            if missing:
                return f"最新 {price}"
            if rich:
                def colored(text, value):
                    color = self._direction_color(value - self.reference_price if self.reference_price else 0)
                    return f'<span style="color:{color.name()}">{text}</span>'
                return ("价格 " + colored(price, bar.close) +
                        "&nbsp; 均 " + colored(self._price(average), average) + volume)
            return f"价格 {price}  均 {self._price(average)}{volume}"
        return (f"开 {self._price(bar.open)}  高 {self._price(bar.high)}  "
                f"低 {self._price(bar.low)}  收 {self._price(bar.close)}{volume}")

    def ma_values(self, i=None):
        if self.view not in CANDLE_VIEWS or not self.bars:
            return {period: "—" for period in MA_PERIODS}
        if i is None:
            if self._cursor_pos is not None and self._hover is None and self._hover_slot is not None:
                return {period: "—" for period in MA_PERIODS}
            i = self._hover if self._hover is not None else len(self.bars) - 1
        values = {}
        for period in MA_PERIODS:
            series = self.averages.get(period, ())
            value = series[i] if 0 <= i < len(series) else None
            values[period] = self._price(value) if value is not None else "—"
        return values

    def readout_size_sample(self):
        """Reserve footer space independently of which minute is hovered."""
        if not self.bars:
            return self.readout_text()
        prices = [bar.high for bar in self.bars]
        prices.extend(value for values in self.averages.values() for value in values if value is not None)
        price = self._price(max(prices))
        volume = ""
        if self.instrument.get("market") != "fx":
            volume = "  量 " + max((self._volume(bar.volume) for bar in self.bars), key=len)
        if self.view not in CANDLE_VIEWS:
            change = max((f"{(bar.close / self.reference_price - 1) * 100:+.2f}%" for bar in self.bars), key=len) if self.reference_price else "—"
            return f"价格 {price} ({change})  均 {price}{volume}"
        return f"开 {price}  高 {price}  低 {price}  收 {price}{volume}"

    def _draw_crosshair(self, painter, low, high, max_volume, left, right, label_height):
        if self._cursor_pos is None or self._hover_slot is None:
            self._emit_crosshair_badges(())
            return
        plot, volume = self._plot, self._volume_plot
        point = self._cursor_pos
        if not (plot.contains(point) or self.show_volume and volume.contains(point)):
            self._emit_crosshair_badges(())
            return
        step = plot.width() / len(self._time_axis)
        slot = self._hover_slot
        y = point.y()
        if self._tracking_price:
            # 缺行情时两轴一起跟踪最新数据，保留鼠标所在时刻以便行情补齐或松开后恢复。
            index = self._hover if self._hover is not None else -1
            slot = self._positions[index]
            crosshair_x = plot.left() + step * (slot + .5)
            price = self.bars[index].close
            y = max(plot.top(), min(plot.bottom(), plot.bottom() - (price - low) / (high - low) * plot.height()))
        else:
            crosshair_x = point.x()
            if self.view in CANDLE_VIEWS:
                crosshair_x = (self._daily_centers[slot] if 0 <= slot < len(self._daily_centers)
                               else plot.left() + step * (slot + .5))
            price = low + (plot.bottom() - y) / plot.height() * (high - low) if plot.contains(point) else None
        color = self.palette().text().color() if self.flat else self.palette().highlight().color()
        painter.setPen(QPen(color, 1, Qt.DashLine))
        painter.drawLine(QPointF(crosshair_x, plot.top()), QPointF(crosshair_x, plot.bottom()))
        if self.show_volume:
            painter.drawLine(QPointF(crosshair_x, volume.top()), QPointF(crosshair_x, volume.bottom()))
        painter.drawLine(QPointF(plot.left(), y), QPointF(plot.right(), y))

        card_pad = 4 if not self.flat else 0
        axis_font = self._axis_font()
        text_fg = QColor(color) if self.flat else QColor(self.palette().highlightedText().color())
        emitted: list[tuple[str, QRectF, str, QColor | None, QFont, QColor]] = []

        def badge(key, rect, text, *, border=None):
            emitted.append((key, QRectF(rect), text, border, axis_font, text_fg))
            if self._native_crosshair_badges:
                return
            painter.save()
            painter.setRenderHint(QPainter.Antialiasing, True)
            if self.flat:
                bg = QColor(self.palette().base().color())
                bg.setAlpha(255)
                outline = border
                if outline is None:
                    outline = QColor(color)
                    outline.setAlpha(56)
                painter.setBrush(bg)
                painter.setPen(QPen(outline, 1.0))
                painter.drawRoundedRect(
                    rect.adjusted(0.5, 0.5, -0.5, -0.5),
                    CROSSHAIR_BADGE_RADIUS,
                    CROSSHAIR_BADGE_RADIUS,
                )
            else:
                bg = QColor(color)
                bg.setAlpha(255)
                painter.setPen(QPen(border, 1.0) if border is not None else Qt.NoPen)
                painter.setBrush(bg)
                painter.drawRoundedRect(rect, CROSSHAIR_BADGE_RADIUS, CROSSHAIR_BADGE_RADIUS)
            painter.restore()
            painter.setFont(axis_font)
            painter.setPen(text_fg)
            painter.drawText(rect, Qt.AlignCenter, text)

        if price is not None:
            key = "tracked" if self._tracking_price else "cursor"
            badge(key + "_left", QRectF(card_pad, y - label_height / 2, left - card_pad - 3, label_height),
                  self._price(price))
            if self.reference_price and self.view not in CANDLE_VIEWS:
                badge(key + "_right", QRectF(plot.right() + 2, y - label_height / 2,
                                             right - card_pad - 2, label_height), self._percent(price))
        else:
            value = (volume.bottom() - point.y()) / volume.height() * max(1, max_volume)
            cursor_left = QRectF(card_pad, point.y() - label_height / 2, left - card_pad - 3, label_height)
            badge("cursor_left", cursor_left, self._volume(value))
        axis_metrics = QFontMetrics(axis_font)
        time_height = axis_metrics.height() + 4
        stamp = self._time_axis[slot]
        if self.view == "intraday":
            label = stamp[11:16]
        elif self.view == "five_day":
            label = stamp[5:16]
        else:
            label = stamp[:7] if self.view == "monthly" else stamp[:10]
        width = axis_metrics.horizontalAdvance(label) + 10
        x = max(card_pad, min(self.width() - card_pad - width, crosshair_x - width / 2))
        badge("time_bottom", QRectF(x, self.height() - time_height - 2, width, time_height), label)
        self._emit_crosshair_badges(tuple(emitted))

    def leaveEvent(self, event):
        self.set_pointer(None)
        self._emit_crosshair_badges(())
        super().leaveEvent(event)

    def hideEvent(self, event):
        self.set_pointer(None)
        self._emit_crosshair_badges(())
        super().hideEvent(event)
