"""Validated view preferences and paging math, independent of Qt."""

from dataclasses import asdict, dataclass, field
import math
import re

from stockwidget.core.quote_presentation import DEFAULT_VISIBLE_METRICS, normalize_visible_metrics


PAGE_MODES = (("first", "只显示前 N 行"), ("manual", "手动翻页"), ("auto", "自动翻页"))
MENUBAR_PAGE_MODES = (("first", "只显示前 N 只"), ("auto", "自动翻页"))
MENUBAR_LINE_MODES = ((1, "单行"), (2, "双行"))
MAX_MENUBAR_ITEMS = 4
BLUR_MODES = (("glass", "液态玻璃"), ("blur", "普通模糊"))
MIN_BG_ALPHA_PCT = 1
MIN_OPACITY_PCT = 10
MIN_FONT_PT = 5
MAX_FONT_PT = 15
MIN_MENUBAR_ITEM_SPACING = 0
MAX_MENUBAR_ITEM_SPACING = 20
DEFAULT_MENUBAR_ITEM_SPACING = 4
TASKBAR_STYLE_KEYS = ("taskbar_color", "taskbar_auto_color", "taskbar_opacity_pct", "taskbar_font_size")
MENUBAR_STYLE_KEYS = (
    "menubar_color", "menubar_auto_color", "menubar_opacity_pct", "menubar_font_size",
    "menubar_show_separator", "menubar_item_spacing",
)
APPEARANCE_OPTION_KEYS = (
    "color_mode", "accent_follow_system", "accent_color",
    "float_bg_blur", "float_blur_mode", "chart_sync_opacity", "chart_bg_blur", "chart_blur_mode",
    "chart_bg_alpha_pct", "chart_opacity_pct",
    *TASKBAR_STYLE_KEYS,
    *MENUBAR_STYLE_KEYS,
)
CHART_SHORTCUT_DEFAULTS = {
    "prev_stock": "Left",
    "next_stock": "Right",
    "intraday": "1",
    "five_day": "2",
    "daily": "3",
    "volume": "V",
    "order_book": "B",
    "details": "D",
    "overview": "M",
    "pin": "P",
    "close": "X",
}


def bounded_int(value, default, low, high):
    try:
        return max(low, min(high, int(value)))
    except (ValueError, TypeError, OverflowError):
        return default


def taskbar_content_height(height, dpi):
    return min(height, round(44 * dpi / 96))


def taskbar_font_pixels(height, dpi, rows, point_size):
    point_size = max(MIN_FONT_PT, min(MAX_FONT_PT, point_size))
    row_height = max(1, (height - 4) // rows)
    return max(7, min(round(point_size * dpi / 72), row_height - 2))


def taskbar_font_point_limit(height, dpi, rows):
    pixels = taskbar_font_pixels(height, dpi, rows, MAX_FONT_PT)
    return max(MIN_FONT_PT, min(MAX_FONT_PT, int(pixels * 72 / dpi + .5)))


def menubar_font_pixels(height, dpr, lines, point_size):
    """计算 macOS 菜单栏文字的物理像素字号（1pt = dpr px）。"""
    dpr = max(1.0, float(dpr))
    lines = 2 if int(lines) >= 2 else 1
    point_size = max(MIN_FONT_PT, min(MAX_FONT_PT, point_size))
    max_px = (max(1, (int(height) - round(2 * dpr)) // 2) if lines == 2
              else max(1, int(height) - round(4 * dpr)))
    return max(7, min(round(point_size * dpr), max_px))


def menubar_font_point_limit(height, dpr, lines):
    """根据菜单栏高度、缩放比和单/双行模式计算最大可选字号（pt）。"""
    dpr = max(1.0, float(dpr))
    pixels = menubar_font_pixels(height, dpr, lines, MAX_FONT_PT)
    return max(MIN_FONT_PT, min(MAX_FONT_PT, int(pixels / dpr + 0.5)))


def menubar_split_metrics(headers, lines):
    """将单只个股的已选指标分配到单行或上下两行，返回 (top_indices, bottom_indices)。"""
    count = len(headers)
    if count <= 1 or int(lines) <= 1:
        return list(range(count)), []
    top_index = headers.index("名称") if "名称" in headers else 0
    return [top_index], [index for index in range(count) if index != top_index]


def split_menubar_metric_ids(metric_ids) -> tuple[list[str], list[str]]:
    """将单行指标 ID 列表拆分为默认双行布局（名称或首项在上行，其余在下行）。"""
    metrics = normalize_visible_metrics(metric_ids)
    if not metrics:
        return [], []
    if len(metrics) == 1:
        return list(metrics), []
    if "name" in metrics:
        return ["name"], [metric for metric in metrics if metric != "name"]
    return [metrics[0]], list(metrics[1:])


def normalize_menubar_metric_rows(top_metrics, bottom_metrics) -> tuple[list[str], list[str]]:
    """规范化菜单栏上下两行指标，确保合法且不重复出现在两行中。"""
    top = normalize_visible_metrics(top_metrics)
    seen = set(top)
    bottom = [metric for metric in normalize_visible_metrics(bottom_metrics) if metric not in seen]
    return top, bottom


@dataclass
class ViewOptions:
    mini_chart_type: str = "kline"
    chart_enabled: bool = True
    float_bg_blur: bool = False
    float_blur_mode: str = "glass"
    chart_sync_opacity: bool = False
    chart_bg_blur: bool = True
    chart_blur_mode: str = "glass"
    chart_bg_alpha_pct: int = 75
    chart_opacity_pct: int = 90
    chart_popup_pinned: bool = False
    chart_popup_size: list[int] = field(default_factory=lambda: [480, 340])
    chart_popup_pos: list[int] | None = None
    chart_last_instrument: dict[str, str] | None = None
    chart_details_enabled: bool = False
    chart_order_book_enabled: bool = False
    chart_ma_periods: list[int] = field(default_factory=lambda: [5, 10, 20, 30, 60])
    chart_average_enabled: bool = True
    chart_volume_enabled: bool = True
    chart_shortcuts: dict[str, str] = field(default_factory=lambda: dict(CHART_SHORTCUT_DEFAULTS))
    chart_shortcuts_enabled: dict[str, bool] = field(
        default_factory=lambda: {key: True for key in CHART_SHORTCUT_DEFAULTS}
    )
    average_period: int = 0
    color_mode: str = "system"
    accent_follow_system: bool = True
    accent_color: str = "#0078d4"
    hide_tray_icon: bool = False
    float_split_enabled: bool = False
    float_split_separator: bool = True
    float_paging_enabled: bool = False
    float_max_rows: int = 3
    float_page_mode: str = "manual"
    float_page_interval: int = 5
    taskbar_rows: int = 3
    taskbar_page_mode: str = "first"
    taskbar_page_interval: int = 5
    taskbar_sync_paging: bool = True
    taskbar_sync_split: bool = True
    taskbar_split_enabled: bool = False
    taskbar_split_separator: bool = True
    taskbar_metrics: list[str] = field(default_factory=lambda: list(DEFAULT_VISIBLE_METRICS))
    taskbar_sync_metrics: bool = True
    taskbar_enabled: bool = False
    taskbar_color: str = "#FFFFFF"
    taskbar_auto_color: bool = True
    taskbar_opacity_pct: int = 50
    taskbar_font_size: int = 8
    taskbar_dual_open: bool = False
    menubar_enabled: bool = False
    menubar_dual_open: bool = False
    menubar_max_items: int = MAX_MENUBAR_ITEMS
    menubar_lines: int = 1
    menubar_page_mode: str = "first"
    menubar_page_interval: int = 5
    menubar_metrics: list[str] = field(default_factory=lambda: list(DEFAULT_VISIBLE_METRICS))
    menubar_top_metrics: list[str] = field(default_factory=lambda: ["name"])
    menubar_bottom_metrics: list[str] = field(
        default_factory=lambda: [metric for metric in DEFAULT_VISIBLE_METRICS if metric != "name"]
    )
    menubar_sync_metrics: bool = True
    menubar_color: str = "#FFFFFF"
    menubar_auto_color: bool = True
    menubar_opacity_pct: int = 100
    menubar_font_size: int = 9
    menubar_show_separator: bool = False
    menubar_item_spacing: int = DEFAULT_MENUBAR_ITEM_SPACING

    @classmethod
    def from_config(cls, cfg, metrics=None):
        defaults = cls()
        result = cls(**{key: cfg.get(key, value) for key, value in asdict(defaults).items()})
        for key, low, high in (
            ("float_max_rows", 1, 20), ("float_page_interval", 1, 60),
            ("taskbar_rows", 1, 4), ("taskbar_page_interval", 1, 3600),
            ("taskbar_font_size", MIN_FONT_PT, MAX_FONT_PT),
            ("taskbar_opacity_pct", MIN_OPACITY_PCT, 100), ("chart_bg_alpha_pct", MIN_BG_ALPHA_PCT, 100),
            ("chart_opacity_pct", MIN_OPACITY_PCT, 100),
            ("menubar_max_items", 1, MAX_MENUBAR_ITEMS),
            ("menubar_lines", 1, 2),
            ("menubar_page_interval", 1, 3600),
            ("menubar_font_size", MIN_FONT_PT, MAX_FONT_PT),
            ("menubar_opacity_pct", MIN_OPACITY_PCT, 100),
            ("menubar_item_spacing", MIN_MENUBAR_ITEM_SPACING, MAX_MENUBAR_ITEM_SPACING),
        ):
            setattr(result, key, bounded_int(getattr(result, key), getattr(defaults, key), low, high))
        for key in ("float_page_mode", "taskbar_page_mode"):
            if getattr(result, key) not in ("first", "manual", "auto"):
                setattr(result, key, getattr(defaults, key))
        if result.menubar_page_mode not in ("first", "auto"):
            result.menubar_page_mode = defaults.menubar_page_mode
        for key in ("float_blur_mode", "chart_blur_mode"):
            if getattr(result, key) not in ("glass", "blur"):
                setattr(result, key, getattr(defaults, key))
        if result.color_mode not in ("system", "light", "dark"):
            result.color_mode = "system"
        accent = result.accent_color
        result.accent_color = (accent.lower() if isinstance(accent, str) and re.fullmatch(r"#[0-9a-fA-F]{6}", accent)
                               else defaults.accent_color)
        if result.mini_chart_type not in ("kline", "trend", "amplitude"):
            result.mini_chart_type = "kline"
        # Old presets seed the initial popup size once; legacy window-mode keys are ignored.
        legacy_size = {"large": [560, 400], "floating": [560, 400],
                       "medium": [420, 300], "small": [320, 230]}
        if "chart_popup_size" not in cfg and isinstance(cfg.get("chart_display_mode"), str):
            result.chart_popup_size = legacy_size.get(cfg["chart_display_mode"], defaults.chart_popup_size)
        size, fallback = result.chart_popup_size, defaults.chart_popup_size
        if not isinstance(size, (list, tuple)) or len(size) != 2:
            size = fallback
        result.chart_popup_size = [bounded_int(value, default, 200, 16384)
                                   for value, default in zip(size, fallback)]
        pos = result.chart_popup_pos
        if (isinstance(pos, (list, tuple)) and len(pos) == 2
                and all(type(value) in (int, float) and math.isfinite(value) and -65536 <= value <= 65536
                        for value in pos)):
            result.chart_popup_pos = [round(pos[0]), round(pos[1])]
        else:
            result.chart_popup_pos = None
        last = result.chart_last_instrument
        if isinstance(last, dict):
            market = str(last.get("market") or "").strip().lower()
            code = str(last.get("code") or "").strip().lower()
            result.chart_last_instrument = {"market": market, "code": code} if code else None
        else:
            result.chart_last_instrument = None
        if not isinstance(result.chart_ma_periods, (list, tuple)):
            result.chart_ma_periods = defaults.chart_ma_periods
        result.chart_ma_periods = [period for period in (5, 10, 20, 30, 60) if period in result.chart_ma_periods]
        raw_shortcuts = result.chart_shortcuts if isinstance(result.chart_shortcuts, dict) else {}
        result.chart_shortcuts = {
            action: (raw_shortcuts[action].strip() if isinstance(raw_shortcuts.get(action), str) else default)
            for action, default in CHART_SHORTCUT_DEFAULTS.items()
        }
        raw_shortcuts_enabled = (
            result.chart_shortcuts_enabled if isinstance(result.chart_shortcuts_enabled, dict) else {}
        )
        result.chart_shortcuts_enabled = {
            action: bool(raw_shortcuts_enabled.get(action, True))
            for action in CHART_SHORTCUT_DEFAULTS
        }
        result.average_period = bounded_int(result.average_period, 0, 0, 60)
        if result.average_period not in (0, 5, 10, 20, 30, 60):
            result.average_period = 0
        if "taskbar_metrics" not in cfg and metrics is not None:
            result.taskbar_metrics = metrics
        result.taskbar_metrics = normalize_visible_metrics(result.taskbar_metrics)
        if "menubar_metrics" not in cfg and metrics is not None:
            result.menubar_metrics = metrics
        result.menubar_metrics = normalize_visible_metrics(result.menubar_metrics)
        has_row_keys = "menubar_top_metrics" in cfg or "menubar_bottom_metrics" in cfg
        if has_row_keys:
            top, bottom = normalize_menubar_metric_rows(
                cfg.get("menubar_top_metrics", []),
                cfg.get("menubar_bottom_metrics", []),
            )
            result.menubar_top_metrics = top
            result.menubar_bottom_metrics = bottom
            if "menubar_metrics" not in cfg:
                result.menubar_metrics = top + bottom
        else:
            result.menubar_top_metrics, result.menubar_bottom_metrics = split_menubar_metric_ids(
                result.menubar_metrics
            )
        if "float_paging_enabled" not in cfg:
            result.float_paging_enabled = bounded_int(cfg.get("float_max_rows", 0), 0, 0, 20) > 0
        if "taskbar_enabled" not in cfg:
            result.taskbar_enabled = cfg.get("display_mode", "float") in ("taskbar", "both")
        if "menubar_enabled" not in cfg:
            result.menubar_enabled = cfg.get("display_mode", "float") == "menubar"
        if "taskbar_sync_metrics" not in cfg:
            result.taskbar_sync_metrics = "taskbar_metrics" not in cfg
        if "menubar_sync_metrics" not in cfg:
            result.menubar_sync_metrics = "menubar_metrics" not in cfg and not has_row_keys
        legacy_appearance = "taskbar_sync_font" in cfg or "taskbar_sync_color" in cfg
        legacy_sync = cfg.get("taskbar_sync_appearance", legacy_appearance
                              and cfg.get("taskbar_sync_font", True) and cfg.get("taskbar_sync_color", True))
        if "taskbar_auto_color" not in cfg and "taskbar_color" in cfg:
            result.taskbar_auto_color = False
        if legacy_sync:
            result.taskbar_color = cfg.get("fg", defaults.taskbar_color)
            result.taskbar_opacity_pct = bounded_int(cfg.get("opacity_pct", 90), 90, MIN_OPACITY_PCT, 100)
            result.taskbar_auto_color = False
        if "taskbar_sync_paging" not in cfg:
            result.taskbar_sync_paging = "taskbar_page_mode" not in cfg
        if not isinstance(result.taskbar_color, str):
            result.taskbar_color = defaults.taskbar_color
        if not isinstance(result.menubar_color, str):
            result.menubar_color = defaults.menubar_color
        for key in ("chart_enabled", "float_bg_blur", "chart_sync_opacity", "chart_bg_blur", "chart_popup_pinned",
                    "chart_details_enabled", "chart_average_enabled", "chart_volume_enabled", "chart_order_book_enabled",
                    "accent_follow_system", "hide_tray_icon", "float_paging_enabled", "taskbar_enabled",
                    "taskbar_sync_metrics", "taskbar_sync_paging", "taskbar_auto_color", "taskbar_dual_open",
                    "float_split_enabled", "float_split_separator", "taskbar_sync_split",
                    "taskbar_split_enabled", "taskbar_split_separator",
                    "menubar_enabled", "menubar_dual_open", "menubar_sync_metrics", "menubar_auto_color",
                    "menubar_show_separator"):
            setattr(result, key, bool(getattr(result, key)))
        if "taskbar_dual_open" not in cfg:
            result.taskbar_dual_open = cfg.get("display_mode") == "both"
        if "menubar_dual_open" not in cfg and cfg.get("menubar_enabled"):
            result.menubar_dual_open = cfg.get("display_mode") == "both"
        return result

    def to_config(self):
        return asdict(self)

    @property
    def effective_menubar_lines(self) -> int:
        """同步浮窗指标时固定单行；关闭同步后遵循单/双行设置。"""
        return 1 if self.menubar_sync_metrics else self.menubar_lines

    def menubar_metric_rows(self, float_metrics) -> tuple[list[str], list[str]]:
        """返回菜单栏实际渲染使用的 (top_metrics, bottom_metrics)。"""
        if self.menubar_sync_metrics:
            return normalize_visible_metrics(float_metrics), []
        if self.menubar_lines < 2:
            return list(self.menubar_metrics), []
        return list(self.menubar_top_metrics), list(self.menubar_bottom_metrics)

    def page_settings(self, surface):
        """读取指定显示面的有效翻页配置，保留未启用的独立偏好。"""
        if surface == "menubar":
            return self.menubar_page_mode, self.menubar_page_interval
        if surface == "float" or self.taskbar_sync_paging:
            return (self.float_page_mode if self.float_paging_enabled else "first",
                    self.float_page_interval)
        return self.taskbar_page_mode, self.taskbar_page_interval

    def split_settings(self, surface):
        if surface == "menubar":
            return False, False
        prefix = "float" if surface == "float" or self.taskbar_sync_split else "taskbar"
        return getattr(self, f"{prefix}_split_enabled"), getattr(self, f"{prefix}_split_separator")


@dataclass(frozen=True)
class Page:
    index: int
    count: int
    start: int
    stop: int
    controls: bool


def page_slice(total, limit, mode, index=0):
    total = max(0, total)
    if limit <= 0:
        return Page(0, 1, 0, total, False)
    count = max(1, (total + limit - 1) // limit)
    index = 0 if mode == "first" else max(0, min(index, count - 1))
    start = index * limit
    return Page(index, count, start, min(total, start + limit), mode != "first" and count > 1)


def column_ranges(total, split):
    """Split the current page in reading order; an odd extra item stays left."""
    midpoint = (total + 1) // 2 if split else total
    return ((0, midpoint), (midpoint, total)) if split else ((0, total),)
