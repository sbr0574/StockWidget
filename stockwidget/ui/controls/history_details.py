"""Live quote details, order book/market breadth, and market overview widgets for the chart popup."""

import math

from PySide6.QtCore import QEvent, QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QFontInfo, QFontMetrics, QImage, QPainter, QPalette, QPen
from PySide6.QtWidgets import QSizePolicy, QWidget

from stockwidget.core.quote_presentation import (
    COLOR_ROLE_DOWN, COLOR_ROLE_NEUTRAL, COLOR_ROLE_UP, MARKET_BREADTH_BUCKETS,
    MARKET_OVERVIEW_INDICES, QuoteDisplayOptions, compute_market_turnover, direction_color_role,
    format_overview_index, format_quote, format_signed_value, format_value, is_cn_index,
    price_precision, quote_detail_values, should_use_english_units, volume_lot_size,
)
from stockwidget.ui.controls.quote_view import DEFAULT_DOWN_COLOR, DEFAULT_UP_COLOR


BASIC_EXTRA_COLUMN = (
    ("最高价", "高"),
    ("最低价", "低"),
    ("开盘价", "开"),
)

BASIC_LEFT_COLUMN = (
    ("成交量", "成交量"),
    ("成交额", "成交额"),
    ("总市值", "总市值"),
)

BASIC_RIGHT_COLUMN = (
    ("市盈（TTM）", "市盈TTM"),
    ("换手率", "换手"),
    ("量比", "量比"),
)

BASIC_QUOTE_METRICS = BASIC_LEFT_COLUMN + BASIC_RIGHT_COLUMN
FX_RIGHT_COLUMN = (("昨收", "昨收"), ("振幅", "振幅"), ("时间", "时间"))

CORE_EXTENDED_METRICS = (
    ("昨收", "昨收"),
    ("均价", "均价"),
    ("振幅", "振幅"),
    ("市盈（静）", "市盈（静）"),
    ("市盈（动）", "市盈（动）"),
    ("市净率", "市净率"),
    ("流通市值", "流通市值"),
    ("总股本", "总股本"),
    ("流通股", "流通股"),
    ("外盘", "外盘"),
    ("内盘", "内盘"),
)

EXTENDED_QUOTE_METRICS = BASIC_EXTRA_COLUMN + CORE_EXTENDED_METRICS
ALL_QUOTE_METRICS = BASIC_QUOTE_METRICS + EXTENDED_QUOTE_METRICS
_ALL_METRIC_KEYS = ("现价", "涨跌", "涨幅", *(key for key, _ in ALL_QUOTE_METRICS))


def _paint_card_surface(painter, rect, palette):
    """Draw a clean rounded card surface with a soft hairline border."""
    card = QRectF(rect).adjusted(0.5, 0.5, -0.5, -0.5)
    painter.save()
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.setBrush(palette.base())
    border = QColor(palette.mid().color())
    painter.setPen(QPen(border, 1))
    painter.drawRoundedRect(card, 10.0, 10.0)
    painter.restore()


def _resolve_role_color(role, text_color, up_color, down_color, neutral_color, palette):
    if role == COLOR_ROLE_UP:
        return up_color
    if role == COLOR_ROLE_DOWN:
        return down_color
    if role == COLOR_ROLE_NEUTRAL:
        if neutral_color is not None:
            return QColor(neutral_color)
        return palette.color(QPalette.PlaceholderText)
    return text_color


def compute_quote_header_data(instrument, quote, unit_mode, volume_ratio=None, details=None):
    """Compute primary quote fields and all 20 detail metrics as (text, color_role) pairs."""
    instrument = instrument or {}
    code_text = f"{instrument.get('market', '').upper()}{instrument.get('code', '').upper()}"
    items = {key: ("—", "") for key in _ALL_METRIC_KEYS}
    if instrument.get("market") == "fx":
        clock = quote.get("time") if quote and not quote.get("stale") else None
        items["时间"] = (clock or "—", "")
    if not quote or quote.get("stale"):
        return code_text, items
    market, kind = instrument.get("market", ""), instrument.get("type")
    precision = price_precision(kind, market, instrument.get("code"))
    formatted, roles, values = format_quote(
        quote, kind, instrument.get("code", ""), market=market,
        options=QuoteDisplayOptions(unit_mode=unit_mode),
    )
    for key in ("现价", "涨跌", "涨幅", "成交额", "成交量", "均价"):
        metric = "均值" if key == "均价" else key
        text = formatted[metric]
        if key == "现价":
            current = values["现价"]
            text = f"{current:.{precision}f}" if current else "—"
        elif key in {"涨跌", "涨幅"} and not quote.get("prev_close"):
            text = "—"
        elif key == "均价" and (not quote.get("deals_amt") or not quote.get("deals_vol") or kind == "期"):
            text = "—"
        role = roles[metric] if text not in {"—", "-"} else ""
        items[key] = (text, role)
    for key, field in (("最高价", "high_price"), ("最低价", "low_price"),
                       ("开盘价", "opening_price"), ("昨收", "prev_close")):
        price = quote.get(field, 0)
        text = f"{price:.{precision}f}" if price else "—"
        role = (direction_color_role(price - quote.get("prev_close", 0))
                if key != "昨收" and price and quote.get("prev_close") else "")
        items[key] = (text, role)
    if volume_ratio is not None:
        items["量比"] = (f"{volume_ratio:.2f}", direction_color_role(volume_ratio - 1))
    numbers = quote_detail_values(quote, instrument, details)
    english = should_use_english_units(unit_mode, market)
    for caption, field in (
        ("内盘", "inside_volume"), ("外盘", "outside_volume"),
        ("换手率", "turnover_rate"), ("振幅", "amplitude"),
        ("市盈（TTM）", "pe_ttm"), ("市盈（静）", "pe_static"),
        ("市盈（动）", "pe_dynamic"), ("市净率", "pb"),
        ("总市值", "market_cap"), ("总股本", "total_shares"),
        ("流通市值", "float_market_cap"), ("流通股", "float_shares"),
    ):
        value = numbers[field]
        if value is None:
            text = "—"
        elif field in {"inside_volume", "outside_volume", "market_cap", "float_market_cap",
                       "total_shares", "float_shares"}:
            lot = volume_lot_size(kind, market) if field in {"inside_volume", "outside_volume"} else 1
            text = format_value(value, lot, not english)
        else:
            text = f"{value:.2f}" + ("%" if field in {"turnover_rate", "amplitude"} else "")
        role = (COLOR_ROLE_DOWN if field == "inside_volume"
                else COLOR_ROLE_UP if field == "outside_volume" else "") if value is not None else ""
        items[caption] = (text, role)
    return code_text, items


class HistoryQuoteHeader(QWidget):
    """Left price/change display (non-interactive) + right fixed-column basic metrics (clickable)."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.flat = True
        self.neutral_color = None
        self.up_color, self.down_color = QColor(DEFAULT_UP_COLOR), QColor(DEFAULT_DOWN_COLOR)
        self.code_text = ""
        self._fx_mode = False
        self.metric_data = {key: ("—", "") for key in _ALL_METRIC_KEYS}
        self.expanded = False
        self._hovered = False
        self.setMouseTracking(True)
        self.setCursor(Qt.ArrowCursor)
        self.setAccessibleName("基础行情数据")
        self.setToolTip("")
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self._sync_size()

    def _fonts(self):
        base = self.font()
        return {
            "price": _scaled_font(base, 1.42, bold=True),
            "change": _scaled_font(base, 0.88, bold=False),
            "caption": _scaled_font(base, 0.84, bold=False),
            "value": _scaled_font(base, 0.86, bold=False),
        }

    def basic_height(self) -> int:
        fonts = self._fonts()
        row_h = max(QFontMetrics(fonts["caption"]).height(), QFontMetrics(fonts["value"]).height())
        left_h = QFontMetrics(fonts["price"]).height() + 2 + QFontMetrics(fonts["change"]).height()
        right_h = row_h * 3 + 4
        return max(54, 10 + max(left_h, right_h))

    def _sync_size(self):
        self.setMinimumWidth(200)
        self.setFixedHeight(self.basic_height())

    def _column_specs(self):
        fonts = self._fonts()
        price_m = QFontMetrics(fonts["price"])
        change_m = QFontMetrics(fonts["change"])
        cap_m = QFontMetrics(fonts["caption"])
        val_m = QFontMetrics(fonts["value"])

        col_ohl_w = (max(cap_m.horizontalAdvance(c) for _, c in BASIC_EXTRA_COLUMN)
                     + 4 + val_m.horizontalAdvance("9999.99"))
        col_left_w = (max(cap_m.horizontalAdvance(c) for _, c in BASIC_LEFT_COLUMN)
                      + 4 + val_m.horizontalAdvance("9999.99亿"))
        col_right_w = (max(cap_m.horizontalAdvance(c) for _, c in BASIC_RIGHT_COLUMN)
                       + 4 + val_m.horizontalAdvance("99.99%"))

        pad_l, pad_r, col_gap = 7.0, 7.0, 8.0
        tile_2col_w = pad_l + col_left_w + col_gap + col_right_w + pad_r
        tile_3col_w = tile_2col_w + col_ohl_w + col_gap
        left_pad = 2.0
        left_reserved = max(price_m.horizontalAdvance("9999.99"),
                            change_m.horizontalAdvance("+99.99 +9.99%"))
        min_gap = 8.0
        threshold_3col = left_pad + left_reserved + min_gap + tile_3col_w
        return {
            "fonts": fonts,
            "col_ohl_w": float(col_ohl_w),
            "col_left_w": float(col_left_w),
            "col_right_w": float(col_right_w),
            "pad_l": pad_l,
            "pad_r": pad_r,
            "col_gap": col_gap,
            "tile_2col_w": float(tile_2col_w),
            "tile_3col_w": float(tile_3col_w),
            "left_pad": left_pad,
            "left_reserved": float(left_reserved),
            "threshold_3col": float(threshold_3col),
        }

    def shows_ohl_column(self, width: int | None = None) -> bool:
        target_w = self.width() if width is None else width
        return self._fx_mode or target_w >= self._column_specs()["threshold_3col"]

    def visible_columns(self, width: int | None = None):
        specs = self._column_specs()
        if self._fx_mode:
            return ((BASIC_EXTRA_COLUMN, specs["col_left_w"]), (FX_RIGHT_COLUMN, specs["col_right_w"]))
        cols = [
            (BASIC_LEFT_COLUMN, specs["col_left_w"]),
            (BASIC_RIGHT_COLUMN, specs["col_right_w"]),
        ]
        if self.shows_ohl_column(width):
            cols.insert(0, (BASIC_EXTRA_COLUMN, specs["col_ohl_w"]))
        return tuple(cols)

    def metrics_rect(self, width: int | None = None, height: int | None = None) -> QRectF:
        w = float(self.width() if width is None else width)
        h = float(self.height() if height is None else height)
        specs = self._column_specs()
        tile_w = specs["tile_3col_w"] if not self._fx_mode and self.shows_ohl_column(int(w)) else specs["tile_2col_w"]
        tile_w = min(tile_w, max(0.0, w))
        return QRectF(max(0.0, w - tile_w), 0.0, tile_w, h)

    def is_interactive_pos(self, local_pos) -> bool:
        return not self._fx_mode and self.metrics_rect().contains(QPointF(local_pos))

    def _sync_hover_state(self, local_pos=None):
        in_metrics = local_pos is not None and self.is_interactive_pos(local_pos)
        target_cursor = Qt.PointingHandCursor if in_metrics else Qt.ArrowCursor
        if self.cursor().shape() != target_cursor:
            self.setCursor(target_cursor)
        if self._hovered != in_metrics:
            self._hovered = in_metrics
            self.update()

    def set_expanded(self, expanded: bool):
        state = bool(expanded)
        if self.expanded != state:
            self.expanded = state
            self.update()

    def set_quote(self, instrument, quote, unit_mode, up, down, volume_ratio=None, details=None):
        self.up_color, self.down_color = QColor(up), QColor(down)
        fx = (instrument or {}).get("market") == "fx"
        if self._fx_mode != fx:
            self._fx_mode = fx
            self._sync_hover_state()
        self.code_text, self.metric_data = compute_quote_header_data(
            instrument, quote, unit_mode, volume_ratio=volume_ratio, details=details,
        )
        self.update()

    def metric_text(self, key: str) -> str:
        return self.metric_data[key][0]

    def metric_role(self, key: str) -> str:
        return self.metric_data[key][1]

    def enterEvent(self, event):
        super().enterEvent(event)
        self._sync_hover_state(event.position())

    def mouseMoveEvent(self, event):
        super().mouseMoveEvent(event)
        self._sync_hover_state(event.position())

    def leaveEvent(self, event):
        super().leaveEvent(event)
        self._sync_hover_state(None)

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() in {QEvent.FontChange, QEvent.DevicePixelRatioChange}:
            self._sync_size()

    def _role_color(self, role, text_color):
        return _resolve_role_color(role, text_color, self.up_color, self.down_color,
                                   self.neutral_color, self.palette())

    def paintEvent(self, event):
        painter = QPainter(self)
        text_color = self.palette().text().color()
        muted = QColor(text_color)
        muted.setAlpha(round(text_color.alpha() * 0.68))

        specs = self._column_specs()
        fonts = specs["fonts"]
        metrics_box = self.metrics_rect()
        if self.width() <= 8 or self.height() <= 8:
            return

        # Left side (non-interactive): Row 1 large price, Row 2 change & change_pct (no code).
        left_x = specs["left_pad"]
        left_avail_w = max(24.0, metrics_box.left() - left_x - 6.0)
        price_text, price_role = self.metric_data["现价"]
        change_text, change_role = self.metric_data["涨跌"]
        pct_text, pct_role = self.metric_data["涨幅"]

        p_font = _fit_font(fonts["price"], price_text, left_avail_w)
        c_font = fonts["change"]
        cm_base = QFontMetrics(c_font)
        change_gap = 5.0
        change_total_w = cm_base.horizontalAdvance(change_text) + change_gap + cm_base.horizontalAdvance(pct_text)
        if change_total_w + 2.0 > left_avail_w and change_total_w > 0:
            c_font = _scaled_font(c_font, max(0.65, max(8.0, left_avail_w - 2.0) / change_total_w), bold=False)
        pm, cm = QFontMetrics(p_font), QFontMetrics(c_font)
        price_h = float(pm.height())
        change_h = float(cm.height())
        left_gap_v = 2.0
        left_top = max(2.0, (self.height() - (price_h + left_gap_v + change_h)) / 2.0)

        painter.setFont(p_font)
        painter.setPen(self._role_color(price_role, text_color))
        painter.drawText(QRectF(left_x, left_top, left_avail_w, price_h),
                         Qt.AlignVCenter | Qt.AlignLeft, price_text)

        row2_y = left_top + price_h + left_gap_v
        painter.setFont(c_font)
        painter.setPen(self._role_color(change_role, text_color))
        cw = float(cm.horizontalAdvance(change_text))
        painter.drawText(QRectF(left_x, row2_y, cw + 1.0, change_h),
                         Qt.AlignVCenter | Qt.AlignLeft, change_text)
        painter.setPen(self._role_color(pct_role, text_color))
        pct_x = left_x + cw + change_gap
        painter.drawText(QRectF(pct_x, row2_y, max(0.0, left_x + left_avail_w - pct_x), change_h),
                         Qt.AlignVCenter | Qt.AlignLeft, pct_text)

        # Right side (interactive): flat at rest (no card/border); subtle tint on hover/expanded to afford clicking.
        if self._hovered or self.expanded:
            fill = QColor(text_color)
            fill.setAlpha(24 if self._hovered else 14)
            painter.save()
            painter.setRenderHint(QPainter.Antialiasing, True)
            painter.setPen(Qt.NoPen)
            painter.setBrush(fill)
            painter.drawRoundedRect(metrics_box, 6.0, 6.0)
            painter.restore()

        cols = self.visible_columns()
        cap_m = QFontMetrics(fonts["caption"])
        val_m = QFontMetrics(fonts["value"])
        inner_top = 5.0
        inner_h = max(12.0, float(self.height()) - 10.0)
        row_gap = 2.0
        row_h = max(8.0, (inner_h - row_gap * 2.0) / 3.0)

        col_gap = specs["col_gap"]
        sep_color = QColor(text_color)
        sep_color.setAlpha(24)

        cx = metrics_box.left() + specs["pad_l"]
        for col_idx, (col_items, col_w) in enumerate(cols):
            if col_idx > 0:
                sep_x = cx - col_gap / 2.0
                painter.setPen(sep_color)
                painter.drawLine(QPointF(sep_x, inner_top + 2.0), QPointF(sep_x, inner_top + inner_h - 2.0))
            for row_idx, (key, caption) in enumerate(col_items):
                cy = inner_top + row_idx * (row_h + row_gap)
                value_text, role = self.metric_data[key]
                painter.setFont(fonts["caption"])
                painter.setPen(muted)
                cap_w = float(cap_m.horizontalAdvance(caption))
                painter.drawText(QRectF(cx, cy, cap_w + 1.0, row_h), Qt.AlignVCenter | Qt.AlignLeft, caption)
                val_x = cx + cap_w + 3.0
                val_w = max(8.0, cx + col_w - val_x)
                painter.setFont(_fit_font(fonts["value"], value_text, max(8.0, val_w - 2.0)))
                painter.setPen(self._role_color(role, text_color))
                painter.drawText(QRectF(val_x, cy, val_w, row_h), Qt.AlignVCenter | Qt.AlignRight, value_text)
            cx += col_w + col_gap


class QuoteExtendedOverlay(QWidget):
    """Floating overlay below HistoryQuoteHeader showing the remaining 11 or 14 quote metrics."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.neutral_color = None
        self.up_color, self.down_color = QColor(DEFAULT_UP_COLOR), QColor(DEFAULT_DOWN_COLOR)
        self.metric_data = {key: ("—", "") for key in _ALL_METRIC_KEYS}
        self._exclude_ohl = False
        self._surface_mode = "none"
        self._surface_dark = True
        self._native_surface = False
        self._corner_radius = 10.0
        self.setAccessibleName("扩展行情数据")
        self.hide()

    def set_surface_material(self, mode: str, *, dark: bool, native: bool = False):
        normalized = mode if mode in ("glass", "blur") else "none"
        radius = 12.0 if (normalized == "glass" and native) else 10.0
        if (
            self._surface_mode != normalized
            or self._surface_dark != bool(dark)
            or self._native_surface != bool(native)
            or self._corner_radius != radius
        ):
            self._surface_mode = normalized
            self._surface_dark = bool(dark)
            self._native_surface = bool(native)
            self._corner_radius = radius
            self.update()

    @property
    def corner_radius(self) -> float:
        return self._corner_radius

    def _fonts(self):
        base = self.font()
        return {
            "caption": _scaled_font(base, 0.84, bold=False),
            "value": _scaled_font(base, 0.86, bold=False),
        }

    def set_exclude_ohl(self, exclude: bool):
        state = bool(exclude)
        if self._exclude_ohl != state:
            self._exclude_ohl = state
            self.update()

    def active_metrics(self):
        return CORE_EXTENDED_METRICS if self._exclude_ohl else EXTENDED_QUOTE_METRICS

    def set_data(self, metric_data, up, down, neutral_color=None, *, exclude_ohl: bool | None = None):
        self.metric_data = dict(metric_data)
        self.up_color, self.down_color = QColor(up), QColor(down)
        self.neutral_color = neutral_color
        if exclude_ohl is not None:
            self._exclude_ohl = bool(exclude_ohl)
        self.update()

    def metric_text(self, key: str) -> str:
        return self.metric_data[key][0]

    def metric_role(self, key: str) -> str:
        return self.metric_data[key][1]

    def column_count(self, width: int | None = None) -> int:
        return 3 if self._exclude_ohl else 2

    def preferred_height(self, width: int) -> int:
        cols = self.column_count(width)
        rows = math.ceil(len(self.active_metrics()) / cols)
        fonts = self._fonts()
        row_h = max(QFontMetrics(fonts["caption"]).height(), QFontMetrics(fonts["value"]).height()) + 2
        return 12 + rows * row_h + max(0, rows - 1) * 3

    def _role_color(self, role, text_color):
        return _resolve_role_color(role, text_color, self.up_color, self.down_color,
                                   self.neutral_color, self.palette())

    def paint_contents(self, painter: QPainter, rect: QRectF, *, draw_border: bool = False):
        text_color = self.palette().text().color()
        muted = QColor(text_color)
        muted.setAlpha(round(text_color.alpha() * 0.68))

        if draw_border:
            dpr = max(1.0, float(self.devicePixelRatioF() or 1.0))
            width = 1.0 / dpr
            inset = width / 2.0
            border = QColor(255, 255, 255, 66) if self._surface_dark else QColor(0, 0, 0, 54)
            painter.save()
            painter.setRenderHint(QPainter.Antialiasing, True)
            painter.setBrush(Qt.NoBrush)
            painter.setPen(QPen(border, width))
            painter.drawRoundedRect(
                rect.adjusted(inset, inset, -inset, -inset),
                max(0.0, self._corner_radius - inset),
                max(0.0, self._corner_radius - inset),
            )
            painter.restore()

        inner = rect.adjusted(7.0, 6.0, -7.0, -6.0)
        if inner.width() <= 8 or inner.height() <= 8:
            return
        metrics = self.active_metrics()
        cols = self.column_count()
        rows = math.ceil(len(metrics) / cols)
        fonts = self._fonts()
        cap_font, val_font = fonts["caption"], fonts["value"]
        cap_m, val_m = QFontMetrics(cap_font), QFontMetrics(val_font)
        row_gap = 3.0
        ideal_row_h = float(max(cap_m.height(), val_m.height()) + 2)
        total_ideal_h = rows * ideal_row_h + max(0, rows - 1) * row_gap
        if total_ideal_h > inner.height() and total_ideal_h > 0:
            v_scale = max(0.68, inner.height() / total_ideal_h)
            cap_font = _scaled_font(cap_font, v_scale, bold=False)
            val_font = _scaled_font(val_font, v_scale, bold=False)
            cap_m = QFontMetrics(cap_font)
            row_gap = max(1.0, row_gap * v_scale)
        row_h = max(8.0, (inner.height() - max(0, rows - 1) * row_gap) / rows)

        col_gap = 8.0
        col_w = max(0.0, (inner.width() - col_gap * (cols - 1)) / cols)

        # Subtle vertical column separators.
        sep_color = QColor(text_color)
        sep_color.setAlpha(24)
        painter.setPen(sep_color)
        for col in range(1, cols):
            sep_x = inner.left() + col * (col_w + col_gap) - col_gap / 2.0
            painter.drawLine(QPointF(sep_x, inner.top() + 2.0), QPointF(sep_x, inner.bottom() - 2.0))

        for index, (key, caption) in enumerate(metrics):
            row, col = divmod(index, cols)
            cx = inner.left() + col * (col_w + col_gap)
            cy = inner.top() + row * (row_h + row_gap)
            value_text, role = self.metric_data[key]
            painter.setFont(cap_font)
            painter.setPen(muted)
            cap_w = float(cap_m.horizontalAdvance(caption))
            painter.drawText(QRectF(cx, cy, cap_w + 1.0, row_h), Qt.AlignVCenter | Qt.AlignLeft, caption)
            val_x = cx + cap_w + 3.0
            val_w = max(8.0, cx + col_w - val_x)
            painter.setFont(_fit_font(val_font, value_text, max(8.0, val_w - 2.0)))
            painter.setPen(self._role_color(role, text_color))
            painter.drawText(QRectF(val_x, cy, val_w, row_h), Qt.AlignVCenter | Qt.AlignRight, value_text)

    def render_overlay_image(self) -> QImage:
        dpr = max(1.0, float(self.devicePixelRatioF() or 1.0))
        w, h = max(1, self.width()), max(1, self.height())
        image = QImage(
            max(1, round(w * dpr)),
            max(1, round(h * dpr)),
            QImage.Format.Format_ARGB32_Premultiplied,
        )
        image.setDevicePixelRatio(dpr)
        image.fill(Qt.GlobalColor.transparent)
        painter = QPainter(image)
        try:
            self.paint_contents(painter, QRectF(0.0, 0.0, float(w), float(h)), draw_border=(self._surface_mode == "blur"))
        finally:
            painter.end()
        return image

    def paintEvent(self, event):
        if self._native_surface:
            return
        painter = QPainter(self)
        text_color = self.palette().text().color()
        # Non-native lifted rounded backdrop synced with dialog theme palette.
        bg = QColor(self.palette().window().color())
        bg.setAlpha(max(242, bg.alpha()))
        tint = QColor(text_color)
        tint.setAlpha(14)
        border = QColor(text_color)
        border.setAlpha(66)
        card = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setPen(Qt.NoPen)
        painter.setBrush(bg)
        painter.drawRoundedRect(card, self._corner_radius, self._corner_radius)
        painter.setBrush(tint)
        painter.setPen(QPen(border, 1.0))
        painter.drawRoundedRect(card, self._corner_radius, self._corner_radius)
        painter.restore()
        self.paint_contents(painter, QRectF(self.rect()))


class OrderBookWidget(QWidget):
    """Five asks, aggregate buy/sell volumes, then five bids — or 11-tier CN market breadth."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedWidth(164)
        self.setMinimumHeight(200)
        self.flat = False
        self.neutral_color = None
        self.breadth_mode = False
        self.rows = ()
        self.buy_fraction = None
        self.breadth_rows = ()
        self.breadth_summary = None
        self.up_color, self.down_color = QColor(DEFAULT_UP_COLOR), QColor(DEFAULT_DOWN_COLOR)
        self.setAccessibleName("五档买卖行情")
        self._sync_size()

    def set_breadth_mode(self, enabled):
        breadth = bool(enabled)
        changed = self.breadth_mode != breadth
        self.breadth_mode = breadth
        self.setAccessibleName("全市场涨跌分布" if breadth else "五档买卖行情")
        if changed:
            self._sync_size()
            self.update()

    def unified_minimum_size(self) -> tuple[int, int]:
        metrics = self.fontMetrics()
        bold_font = self.font()
        bold_font.setBold(True)
        bold_metrics = QFontMetrics(bold_font)
        label_width = max(metrics.horizontalAdvance(label) for label, _ in MARKET_BREADTH_BUCKETS)
        count_width = metrics.horizontalAdvance("9999")
        summary_width = bold_metrics.horizontalAdvance("涨9999 平999 跌9999")
        width = max(164, 20 + label_width + count_width + 12 + 48, 20 + summary_width)
        row_height = max(16, metrics.height() + 1)
        height = max(200, 12 + 4 + row_height * 12)
        return width, height

    def _sync_size(self):
        breadth_width, unified_height = self.unified_minimum_size()
        self.setFixedWidth(breadth_width if self.breadth_mode else 164)
        self.setMinimumHeight(unified_height)

    @property
    def breadth_summary_text(self) -> str:
        if self.breadth_summary is None:
            return "涨— 平— 跌—"
        up, flat, down = self.breadth_summary
        return f"涨{up} 平{flat} 跌{down}"

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() in {QEvent.FontChange, QEvent.DevicePixelRatioChange}:
            self._sync_size()

    def set_quote(self, instrument, quote, unit_mode, up, down, *, market_breadth=None, force_breadth=False):
        quote = quote or {}
        self.up_color, self.down_color = QColor(up), QColor(down)
        self.set_breadth_mode(force_breadth or is_cn_index(instrument))
        if self.breadth_mode:
            self.rows = ()
            self.buy_fraction = None
            buckets = market_breadth.get("buckets") if isinstance(market_breadth, dict) else None
            if isinstance(buckets, (list, tuple)) and len(buckets) == len(MARKET_BREADTH_BUCKETS):
                counts = tuple(max(0, int(value)) for value in buckets)
                peak = max(counts, default=0)
                self.breadth_rows = tuple(
                    (label, str(count), (count / peak) if peak > 0 else 0.0, role)
                    for (label, role), count in zip(MARKET_BREADTH_BUCKETS, counts)
                )
                self.breadth_summary = (
                    int(market_breadth.get("up", sum(counts[:5]))),
                    int(market_breadth.get("flat", counts[5])),
                    int(market_breadth.get("down", sum(counts[6:]))),
                )
            else:
                self.breadth_rows = tuple((label, "—", 0.0, role) for label, role in MARKET_BREADTH_BUCKETS)
                self.breadth_summary = None
            self.update()
            return
        self.breadth_rows = ()
        self.breadth_summary = None
        market, kind = instrument.get("market", ""), instrument.get("type")
        lot = volume_lot_size(kind, market)
        precision = price_precision(kind, market, instrument.get("code"))
        previous = quote.get("prev_close", 0)
        purchase, sale = quote.get("purchaser_price", ()), quote.get("seller_price", ())
        auction = bool(purchase and sale and purchase[0] == sale[0] > 0)
        self.rows = []
        totals = []
        for side, indices, title in (("seller", range(4, -1, -1), "卖"), ("purchaser", range(5), "买")):
            prices = (list(quote.get(f"{side}_price", ())) + [0] * 5)[:5]
            volumes = (list(quote.get(f"{side}_vol", ())) + [0] * 5)[:5]
            if kind == "指":
                prices, volumes = [0] * 5, [0] * 5
            totals.append(sum(max(0, volume) for index, (price, volume) in enumerate(zip(prices, volumes))
                              if price > 0 or (auction and index == 1)))
            for index in indices:
                price, volume = prices[index], volumes[index]
                role = direction_color_role(price - previous) if price > 0 and previous else ""
                quantity = (format_value(volume, lot, not should_use_english_units(unit_mode, market))
                            if (price > 0 or (auction and index == 1)) and volume > 0 else "—")
                self.rows.append((f"{title}{index + 1}", f"{price:.{precision}f}" if price > 0 else "—", quantity, role))
        sell, buy = totals
        self.buy_fraction = buy / (buy + sell) if buy + sell else None
        self.update()

    def _flat_color(self, neutral):
        if self.neutral_color is not None:
            return QColor(self.neutral_color)
        return self.palette().color(QPalette.PlaceholderText)

    def _breadth_geometry(self, metrics):
        margin = 10
        content_width = self.width() - margin * 2
        header_gap = 4
        line = (self.height() - 12 - header_gap) / 12
        label_w = max(metrics.horizontalAdvance(label) for label, _ in MARKET_BREADTH_BUCKETS)
        count_w = max((
            metrics.horizontalAdvance("9999"),
            *(metrics.horizontalAdvance(row[1]) for row in self.breadth_rows),
        ))
        gap = 6
        bar_x = margin + label_w + gap
        bar_max_w = max(8.0, content_width - label_w - count_w - gap * 2)
        count_x = margin + content_width - count_w
        rows_top = 6 + line + header_gap
        bar_h = max(6.0, min(10.0, line * 0.44))
        return {
            "margin": margin,
            "content_width": content_width,
            "header_y": 6.0,
            "header_gap": header_gap,
            "line": line,
            "label_w": label_w,
            "bar_x": bar_x,
            "bar_max_w": bar_max_w,
            "count_x": count_x,
            "count_w": count_w,
            "rows_top": rows_top,
            "bar_h": bar_h,
        }

    def _paint_breadth(self, painter, neutral):
        metrics = painter.fontMetrics()
        geom = self._breadth_geometry(metrics)
        margin, content_width = geom["margin"], geom["content_width"]
        header_y, line, header_gap = geom["header_y"], geom["line"], geom["header_gap"]
        flat_color = self._flat_color(neutral)

        if self.breadth_summary is not None:
            up_value, flat_value, down_value = self.breadth_summary
            segments = (
                (f"涨{up_value}", self.up_color),
                (" ", neutral),
                (f"平{flat_value}", flat_color),
                (" ", neutral),
                (f"跌{down_value}", self.down_color),
            )
        else:
            segments = (
                ("涨—", neutral),
                (" ", neutral),
                ("平—", neutral),
                (" ", neutral),
                ("跌—", neutral),
            )

        base_font = painter.font()
        bold_font = painter.font()
        bold_font.setBold(True)
        bold_metrics = QFontMetrics(bold_font)
        total_w = sum((bold_metrics if idx % 2 == 0 else metrics).horizontalAdvance(text)
                      for idx, (text, _) in enumerate(segments))
        use_bold = total_w <= content_width
        if not use_bold:
            total_w = sum(metrics.horizontalAdvance(text) for text, _ in segments)
        x = margin + max(0.0, (content_width - total_w) / 2)
        for idx, (text, color) in enumerate(segments):
            is_value = use_bold and idx % 2 == 0
            painter.setFont(bold_font if is_value else base_font)
            seg_w = (bold_metrics if is_value else metrics).horizontalAdvance(text)
            painter.setPen(color)
            painter.drawText(QRectF(x, header_y, seg_w + 1, line), Qt.AlignVCenter | Qt.AlignLeft, text)
            x += seg_w
        painter.setFont(base_font)

        divider_y = header_y + line + header_gap / 2
        divider = QColor(neutral)
        divider.setAlpha(46 if not self.flat else 64)
        painter.setPen(divider)
        painter.drawLine(QPointF(margin, divider_y), QPointF(margin + content_width, divider_y))

        painter.setRenderHint(QPainter.Antialiasing, True)
        for index, (label, count_text, fraction, role) in enumerate(self.breadth_rows):
            y = geom["rows_top"] + index * line
            role_color = (
                self.up_color if role == COLOR_ROLE_UP
                else self.down_color if role == COLOR_ROLE_DOWN
                else flat_color
            )
            painter.setPen(neutral)
            painter.drawText(QRectF(margin, y, geom["label_w"] + 1, line), Qt.AlignVCenter | Qt.AlignLeft, label)
            if fraction > 0:
                bar_w = max(2.0, geom["bar_max_w"] * min(1.0, fraction))
                bar_rect = QRectF(geom["bar_x"], y + (line - geom["bar_h"]) / 2, bar_w, geom["bar_h"])
                painter.setPen(Qt.NoPen)
                painter.setBrush(role_color)
                painter.drawRoundedRect(bar_rect, 2.0, 2.0)
            painter.setPen(neutral if count_text == "—" else role_color)
            painter.drawText(QRectF(geom["count_x"], y, geom["count_w"], line),
                             Qt.AlignVCenter | Qt.AlignRight, count_text)

    def paintEvent(self, event):
        painter = QPainter(self)
        neutral = self.palette().text().color()
        if not self.flat:
            _paint_card_surface(painter, self.rect(), self.palette())
        else:
            divider = QColor(neutral)
            divider.setAlpha(60)
            painter.setPen(divider)
            painter.drawLine(QPointF(0.5, 6), QPointF(0.5, self.height() - 6))
        if self.breadth_mode:
            self._paint_breadth(painter, neutral)
            return
        margin, width = 10, self.width() - 20
        line = (self.height() - 12) / 11
        for index, (title, price, quantity, role) in enumerate(self.rows):
            y = 6 + (index + (index >= 5)) * line
            painter.setPen(neutral)
            painter.drawText(QRectF(margin, y, 28, line), Qt.AlignVCenter, title)
            color = (self.up_color if role == COLOR_ROLE_UP else self.down_color if role == COLOR_ROLE_DOWN else
                     self.neutral_color if self.neutral_color is not None else neutral)
            painter.setPen(color)
            painter.drawText(QRectF(margin + 26, y, 57, line), Qt.AlignVCenter | Qt.AlignRight, price)
            painter.setPen(neutral)
            painter.drawText(QRectF(margin + 86, y, width - 86, line), Qt.AlignVCenter | Qt.AlignRight, quantity)
        track = QRectF(margin, 6 + line * 5 + (line - 4) / 2, width, 4)
        painter.fillRect(track, self.palette().mid())
        if self.buy_fraction is not None:
            split = track.width() * self.buy_fraction
            painter.fillRect(QRectF(track.left(), track.top(), split, track.height()), DEFAULT_UP_COLOR)
            painter.fillRect(QRectF(track.left() + split, track.top(), track.width() - split, track.height()), DEFAULT_DOWN_COLOR)


def _scaled_font(base: QFont, factor: float, *, bold: bool = False) -> QFont:
    font = QFont(base)
    font.setBold(bold)
    if base.pointSizeF() > 0:
        font.setPointSizeF(max(6.0, base.pointSizeF() * factor))
    elif base.pixelSize() > 0:
        font.setPixelSize(max(8, round(base.pixelSize() * factor)))
    else:
        px = QFontInfo(base).pixelSize()
        if px > 0:
            font.setPixelSize(max(8, round(px * factor)))
    return font


def _fit_font(font: QFont, text: str, max_width: float) -> QFont:
    metrics = QFontMetrics(font)
    width = metrics.horizontalAdvance(text)
    if width <= max_width or max_width <= 8:
        return font
    return _scaled_font(font, max(0.6, max_width / width), bold=font.bold())


class MarketOverviewWidget(QWidget):
    """Nine CN benchmark index cards (3x3) plus optional full-market turnover summary."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.flat = True
        self.show_turnover = True
        self.neutral_color = None
        self.up_color, self.down_color = QColor(DEFAULT_UP_COLOR), QColor(DEFAULT_DOWN_COLOR)
        self.index_cards = tuple(
            (key, format_overview_index(instrument, None))
            for key, instrument in MARKET_OVERVIEW_INDICES
        )
        self.turnover_values = {"today": None, "yesterday": None, "delta": None, "date": None, "prev_date": None}
        self._turnover_prev_cache = {}
        self.turnover_items = (
            ("今日实时", "—", ""),
            ("昨日总额", "—", ""),
            ("较上日此时", "—", ""),
        )
        self.setAccessibleName("大盘总览")
        self._sync_size()

    def set_show_turnover(self, enabled: bool) -> bool:
        show = bool(enabled)
        if self.show_turnover == show:
            return False
        self.show_turnover = show
        self._sync_size()
        self.update()
        return True

    def _fonts(self):
        base = self.font()
        return {
            "name": _scaled_font(base, 0.94, bold=False),
            "price": _scaled_font(base, 1.08, bold=True),
            "change": _scaled_font(base, 0.86, bold=False),
            "section": _scaled_font(base, 0.86, bold=False),
            "value": _scaled_font(base, 0.96, bold=True),
        }

    def _sync_size(self):
        # Responsive painted surface: stays within the unified popup minimum so
        # entering overview or toggling turnover never forces window resizing.
        self.setMinimumSize(220, 180)

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() in {QEvent.FontChange, QEvent.DevicePixelRatioChange}:
            self._sync_size()

    def set_overview(self, overview_quotes, turnover_bars, unit_mode, up, down):
        self.up_color, self.down_color = QColor(up), QColor(down)
        quotes = overview_quotes or {}
        self.index_cards = tuple(
            (key, format_overview_index(instrument, quotes.get(key)))
            for key, instrument in MARKET_OVERVIEW_INDICES
        )
        turnover = compute_market_turnover(quotes, turnover_bars, prev_cache=self._turnover_prev_cache)
        self.turnover_values = turnover
        unit_cn = not should_use_english_units(unit_mode, "sh")
        today_text = (format_value(turnover["today"], 1, unit_cn=unit_cn)
                      if turnover["today"] is not None else "—")
        yesterday_text = (format_value(turnover["yesterday"], 1, unit_cn=unit_cn)
                          if turnover["yesterday"] is not None else "—")
        delta = turnover["delta"]
        delta_text = format_signed_value(delta, 1, unit_cn=unit_cn) if delta is not None else "—"
        delta_role = direction_color_role(delta) if delta is not None else ""
        self.turnover_items = (
            ("今日实时", today_text, ""),
            ("昨日总额", yesterday_text, ""),
            ("较上日此时", delta_text, delta_role),
        )
        self.update()

    def _role_color(self, role, neutral):
        if role == COLOR_ROLE_UP:
            return self.up_color
        if role == COLOR_ROLE_DOWN:
            return self.down_color
        if role == COLOR_ROLE_NEUTRAL:
            if self.neutral_color is not None:
                return QColor(self.neutral_color)
            return self.palette().color(QPalette.PlaceholderText)
        return neutral

    def _layout_rects(self):
        fonts = self._fonts()
        section_m = QFontMetrics(fonts["section"])
        value_m = QFontMetrics(fonts["value"])
        card_gap = 4.0
        section_gap = 5.0
        width = float(self.width())
        height = float(self.height())
        if self.show_turnover:
            ideal_turnover_h = float(8 + section_m.height() + 2 + section_m.height() + 1 + value_m.height())
            turnover_h = min(ideal_turnover_h, max(38.0, height * 0.28))
            grid_h = max(0.0, height - turnover_h - section_gap)
            turnover_rect = QRectF(0.0, grid_h + section_gap, width, max(0.0, height - grid_h - section_gap))
        else:
            grid_h = height
            turnover_rect = QRectF()
        card_w = max(0.0, (width - card_gap * 2.0) / 3.0)
        card_h = max(0.0, (grid_h - card_gap * 2.0) / 3.0)
        cards = tuple(
            QRectF((idx % 3) * (card_w + card_gap), (idx // 3) * (card_h + card_gap), card_w, card_h)
            for idx in range(len(MARKET_OVERVIEW_INDICES))
        )
        return cards, turnover_rect

    def _paint_tile(self, painter, rect, neutral):
        if not self.flat:
            _paint_card_surface(painter, rect, self.palette())
            return
        card = QRectF(rect).adjusted(0.5, 0.5, -0.5, -0.5)
        fill = QColor(neutral)
        fill.setAlpha(15)
        border = QColor(neutral)
        border.setAlpha(38)
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setBrush(fill)
        painter.setPen(QPen(border, 1.0))
        painter.drawRoundedRect(card, 8.0, 8.0)
        painter.restore()

    def paintEvent(self, event):
        painter = QPainter(self)
        neutral = self.palette().text().color()
        muted = QColor(neutral)
        muted.setAlpha(round(neutral.alpha() * 0.68))
        fonts = self._fonts()
        name_m = QFontMetrics(fonts["name"])
        price_m = QFontMetrics(fonts["price"])
        change_m = QFontMetrics(fonts["change"])
        section_m = QFontMetrics(fonts["section"])
        value_m = QFontMetrics(fonts["value"])

        cards, turnover_rect = self._layout_rects()
        for rect, (_key, item) in zip(cards, self.index_cards):
            self._paint_tile(painter, rect, neutral)
            inner = rect.adjusted(5.0, 3.0, -5.0, -3.0)
            if inner.width() <= 4 or inner.height() <= 4:
                continue
            card_name_font, card_price_font, card_change_font = fonts["name"], fonts["price"], fonts["change"]
            c_name_m, c_price_m, c_change_m = name_m, price_m, change_m
            line_sum = c_name_m.height() + c_price_m.height() + c_change_m.height()
            if line_sum > inner.height() and line_sum > 0:
                v_scale = max(0.68, inner.height() / line_sum)
                card_name_font = _scaled_font(card_name_font, v_scale, bold=card_name_font.bold())
                card_price_font = _scaled_font(card_price_font, v_scale, bold=card_price_font.bold())
                card_change_font = _scaled_font(card_change_font, v_scale, bold=card_change_font.bold())
                c_name_m = QFontMetrics(card_name_font)
                c_price_m = QFontMetrics(card_price_font)
                c_change_m = QFontMetrics(card_change_font)
            name_h = c_name_m.height()
            price_h = c_price_m.height()
            change_h = c_change_m.height()
            slack = max(0.0, inner.height() - (name_h + price_h + change_h))
            y_name = inner.top()
            y_price = inner.top() + name_h + slack * 0.45
            y_change = inner.bottom() - change_h

            painter.setFont(card_name_font)
            painter.setPen(neutral)
            elided_name = c_name_m.elidedText(item["name"], Qt.ElideRight, int(inner.width()))
            painter.drawText(QRectF(inner.left(), y_name, inner.width(), name_h),
                             Qt.AlignVCenter | Qt.AlignLeft, elided_name)

            role_color = self._role_color(item["role"], neutral)
            price_font = _fit_font(card_price_font, item["price"], inner.width())
            painter.setFont(price_font)
            painter.setPen(role_color)
            painter.drawText(QRectF(inner.left(), y_price, inner.width(), price_h),
                             Qt.AlignVCenter | Qt.AlignLeft, item["price"])

            change_font = card_change_font
            combined_w = (c_change_m.horizontalAdvance(item["change"])
                          + c_change_m.horizontalAdvance(item["change_pct"]) + 4)
            if combined_w > inner.width() and inner.width() > 8:
                change_font = _scaled_font(change_font, max(0.60, inner.width() / combined_w))
            painter.setFont(change_font)
            painter.setPen(role_color)
            change_rect = QRectF(inner.left(), y_change, inner.width(), change_h)
            painter.drawText(change_rect, Qt.AlignVCenter | Qt.AlignLeft, item["change"])
            painter.drawText(change_rect, Qt.AlignVCenter | Qt.AlignRight, item["change_pct"])

        if not self.show_turnover or turnover_rect.isEmpty():
            return
        self._paint_tile(painter, turnover_rect, neutral)
        t_inner = turnover_rect.adjusted(7.0, 4.0, -7.0, -4.0)
        if t_inner.width() <= 4 or t_inner.height() <= 4:
            return
        t_sec_font, t_val_font = fonts["section"], fonts["value"]
        t_sec_m, t_val_m = section_m, value_m
        t_sum = t_sec_m.height() * 2 + t_val_m.height() + 3
        if t_sum > t_inner.height() and t_sum > 0:
            t_scale = max(0.68, t_inner.height() / t_sum)
            t_sec_font = _scaled_font(t_sec_font, t_scale, bold=t_sec_font.bold())
            t_val_font = _scaled_font(t_val_font, t_scale, bold=t_val_font.bold())
            t_sec_m = QFontMetrics(t_sec_font)
            t_val_m = QFontMetrics(t_val_font)
        title_h = t_sec_m.height()
        caption_h = t_sec_m.height()
        value_h = t_val_m.height()
        t_slack = max(0.0, t_inner.height() - (title_h + caption_h + value_h))

        painter.setFont(t_sec_font)
        painter.setPen(muted)
        painter.drawText(QRectF(t_inner.left(), t_inner.top(), t_inner.width(), title_h),
                         Qt.AlignVCenter | Qt.AlignLeft, "全市场成交额")

        col_gap = 6.0
        col_w = max(0.0, (t_inner.width() - col_gap * 2.0) / 3.0)
        y_caption = t_inner.top() + title_h + t_slack * 0.6
        y_value = t_inner.bottom() - value_h
        for index, (caption, value_text, role) in enumerate(self.turnover_items):
            cx = t_inner.left() + index * (col_w + col_gap)
            painter.setFont(t_sec_font)
            painter.setPen(muted)
            painter.drawText(QRectF(cx, y_caption, col_w, caption_h),
                             Qt.AlignVCenter | Qt.AlignLeft, caption)
            val_font = _fit_font(t_val_font, value_text, col_w)
            painter.setFont(val_font)
            painter.setPen(self._role_color(role, neutral))
            painter.drawText(QRectF(cx, y_value, col_w, value_h),
                             Qt.AlignVCenter | Qt.AlignLeft, value_text)
