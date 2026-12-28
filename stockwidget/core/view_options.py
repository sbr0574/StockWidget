"""Validated view preferences and paging math, independent of Qt."""

from dataclasses import asdict, dataclass, field
import math
import re

from stockwidget.core.quote_presentation import DEFAULT_VISIBLE_METRICS, normalize_visible_metrics
from stockwidget.diagnostics import log_error


PAGE_MODES = (("first", "不翻页"), ("manual", "手动翻页"), ("auto", "自动翻页"))
MENUBAR_PAGE_MODES = PAGE_MODES
MENUBAR_LINE_MODES = ((1, "单行"), (2, "双行"))
FLOAT_LAYOUT_MODES = (("vertical", "纵向"), ("horizontal", "横向"), ("matrix", "矩阵"))
FLOAT_MATRIX_ORDERS = (("row_major", "行优先"), ("col_major", "列优先"))
FLOAT_METRIC_DIRECTIONS = (("column", "横向"), ("row", "纵向"))
FLOAT_DUAL_ROW_ALIGNS = (("left", "左对齐"), ("center", "居中"), ("right", "右对齐"))
MIN_MATRIX_DIM = 2
MAX_FLOAT_GRID_DIM = 20
MAX_FLOAT_MATRIX_DIM = 10
MAX_TASKBAR_MATRIX_COLS = 10
MAX_TASKBAR_ROWS = 4
MAX_TASKBAR_TWO_LINE_ROWS = 2
MAX_MENUBAR_ITEMS = 4
BLUR_MODES = (("glass", "液态玻璃"), ("blur", "普通模糊"))
MIN_BG_ALPHA_PCT = 1
MIN_OPACITY_PCT = 10
MIN_FONT_PT = 5
MAX_FONT_PT = 15
MIN_MENUBAR_ITEM_SPACING = 0
MAX_MENUBAR_ITEM_SPACING = 20
DEFAULT_MENUBAR_ITEM_SPACING = 4
FLOAT_LAYOUT_KEYS = (
    "float_layout_mode", "float_limit_enabled", "float_max_items",
    "float_matrix_rows", "float_matrix_cols", "float_matrix_order",
    "float_metric_direction", "float_dual_direction", "float_dual_row_align",
)
TASKBAR_LAYOUT_KEYS = (
    "taskbar_layout_mode",
    "taskbar_rows", "taskbar_max_items",
    "taskbar_matrix_rows", "taskbar_matrix_cols", "taskbar_matrix_order",
)
TASKBAR_STYLE_KEYS = (
    "taskbar_color", "taskbar_auto_color",
    "taskbar_opacity_pct", "taskbar_font_size",
)
MENUBAR_STYLE_KEYS = (
    "menubar_color", "menubar_auto_color", "menubar_font_size",
)
APPEARANCE_OPTION_KEYS = (
    "color_mode", "accent_follow_system", "accent_color",
    "float_bg_blur", "float_blur_mode", "chart_sync_opacity", "chart_bg_blur", "chart_blur_mode",
    "chart_bg_alpha_pct", "chart_opacity_pct",
    *TASKBAR_STYLE_KEYS,
    *MENUBAR_STYLE_KEYS,
)
DATA_DISPLAY_OPTION_KEYS = (
    "chart_enabled", "mini_chart_type", "average_period",
    *FLOAT_LAYOUT_KEYS,
    "float_lines", "float_top_metrics", "float_bottom_metrics",
    "float_page_mode", "float_page_interval",
    "taskbar_enabled", "taskbar_dual_open",
    *TASKBAR_LAYOUT_KEYS,
    "taskbar_page_mode", "taskbar_page_interval",
    "taskbar_metrics", "taskbar_lines", "taskbar_top_metrics", "taskbar_bottom_metrics",
    "taskbar_sync_metrics",
    "menubar_enabled", "menubar_dual_open", "menubar_max_items", "menubar_item_spacing",
    "menubar_lines", "menubar_page_mode", "menubar_page_interval",
    "menubar_metrics", "menubar_top_metrics", "menubar_bottom_metrics",
    "menubar_sync_metrics",
)
GENERAL_OPTION_KEYS = (
    "hide_tray_icon", "show_dock_icon", "taskbar_drag_enable",
)
CHART_SHORTCUT_DEFAULTS = {
    "prev_stock": "Left",
    "next_stock": "Right",
    "intraday": "1",
    "five_day": "2",
    "daily": "3",
    "weekly": "4",
    "monthly": "5",
    "volume": "V",
    "order_book": "B",
    "details": "D",
    "overview": "M",
    "pin": "P",
    "close": "X",
}


def bounded_int(value, default, low, high):
    if value is None:
        return default
    try:
        return max(low, min(high, int(value)))
    except (ValueError, TypeError, OverflowError):
        log_error("显示配置数值无效")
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


def split_metric_ids(metric_ids) -> tuple[list[str], list[str]]:
    """将单行指标 ID 列表拆分为默认双行布局（名称或首项在上行，其余在下行）。"""
    metrics = normalize_visible_metrics(metric_ids)
    if not metrics:
        return [], []
    if len(metrics) == 1:
        return list(metrics), []
    if "name" in metrics:
        return ["name"], [metric for metric in metrics if metric != "name"]
    return [metrics[0]], list(metrics[1:])


def normalize_metric_rows(top_metrics, bottom_metrics) -> tuple[list[str], list[str]]:
    """规范化上下两行指标，确保合法且不重复出现在两行中。"""
    top = normalize_visible_metrics(top_metrics)
    seen = set(top)
    bottom = [metric for metric in normalize_visible_metrics(bottom_metrics) if metric not in seen]
    return top, bottom


split_menubar_metric_ids = split_metric_ids
normalize_menubar_metric_rows = normalize_metric_rows


def matrix_slot(index: int, rows: int, cols: int, order: str = "row_major") -> tuple[int, int]:
    """将一维槽位索引映射为矩阵的 (row, col)。"""
    if order == "col_major":
        rows = max(1, int(rows))
        return index % rows, index // rows
    cols = max(1, int(cols))
    return index // cols, index % cols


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
    chart_navigation_enabled: bool = False
    chart_shortcuts: dict[str, str] = field(default_factory=lambda: dict(CHART_SHORTCUT_DEFAULTS))
    chart_shortcuts_enabled: dict[str, bool] = field(
        default_factory=lambda: {key: True for key in CHART_SHORTCUT_DEFAULTS}
    )
    average_period: int = 0
    color_mode: str = "system"
    accent_follow_system: bool = True
    accent_color: str = "#0078d4"
    hide_tray_icon: bool = False
    show_dock_icon: bool = False
    float_layout_mode: str = "vertical"
    float_limit_enabled: bool = False
    float_max_items: int = 3
    float_matrix_rows: int = 3
    float_matrix_cols: int = 2
    float_matrix_order: str = "row_major"
    float_metric_direction: str = "column"
    float_dual_direction: str = "row"
    float_dual_row_align: str = "left"
    float_lines: int = 1
    float_top_metrics: list[str] = field(default_factory=lambda: ["name"])
    float_bottom_metrics: list[str] = field(
        default_factory=lambda: [metric for metric in DEFAULT_VISIBLE_METRICS if metric != "name"]
    )
    float_page_mode: str = "manual"
    float_page_interval: int = 5
    taskbar_layout_mode: str = "vertical"
    taskbar_metric_direction: str = "column"
    taskbar_rows: int = 3
    taskbar_max_items: int = 3
    taskbar_matrix_rows: int = 2
    taskbar_matrix_cols: int = 2
    taskbar_matrix_order: str = "row_major"
    taskbar_page_mode: str = "first"
    taskbar_page_interval: int = 5
    taskbar_metrics: list[str] = field(default_factory=lambda: list(DEFAULT_VISIBLE_METRICS))
    taskbar_lines: int = 1
    taskbar_top_metrics: list[str] = field(default_factory=lambda: ["name"])
    taskbar_bottom_metrics: list[str] = field(
        default_factory=lambda: [metric for metric in DEFAULT_VISIBLE_METRICS if metric != "name"]
    )
    taskbar_sync_metrics: bool = False
    taskbar_enabled: bool = False
    taskbar_drag_enable: bool = True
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
    menubar_sync_metrics: bool = False
    menubar_color: str = "#FFFFFF"
    menubar_auto_color: bool = True
    menubar_font_size: int = 9
    menubar_item_spacing: int = DEFAULT_MENUBAR_ITEM_SPACING

    @classmethod
    def from_config(cls, cfg, metrics=None):
        defaults = cls()
        result = cls(**{key: cfg.get(key, value) for key, value in asdict(defaults).items()})
        for key, low, high in (
            ("float_max_items", 1, MAX_FLOAT_GRID_DIM),
            ("float_matrix_rows", MIN_MATRIX_DIM, MAX_FLOAT_MATRIX_DIM),
            ("float_matrix_cols", MIN_MATRIX_DIM, MAX_FLOAT_MATRIX_DIM),
            ("float_lines", 1, 2),
            ("float_page_interval", 1, 60),
            ("taskbar_rows", 1, MAX_TASKBAR_ROWS),
            ("taskbar_max_items", 1, MAX_FLOAT_GRID_DIM),
            ("taskbar_matrix_rows", MIN_MATRIX_DIM, MAX_TASKBAR_ROWS),
            ("taskbar_matrix_cols", MIN_MATRIX_DIM, MAX_TASKBAR_MATRIX_COLS),
            ("taskbar_lines", 1, 2),
            ("taskbar_page_interval", 1, 60),
            ("taskbar_font_size", MIN_FONT_PT, MAX_FONT_PT),
            ("taskbar_opacity_pct", MIN_OPACITY_PCT, 100),
            ("chart_bg_alpha_pct", MIN_BG_ALPHA_PCT, 100),
            ("chart_opacity_pct", MIN_OPACITY_PCT, 100),
            ("menubar_max_items", 1, MAX_MENUBAR_ITEMS),
            ("menubar_lines", 1, 2),
            ("menubar_page_interval", 1, 60),
            ("menubar_font_size", MIN_FONT_PT, MAX_FONT_PT),
            ("menubar_item_spacing", MIN_MENUBAR_ITEM_SPACING, MAX_MENUBAR_ITEM_SPACING),
        ):
            setattr(result, key, bounded_int(getattr(result, key), getattr(defaults, key), low, high))
        for key in ("float_page_mode", "taskbar_page_mode", "menubar_page_mode"):
            if getattr(result, key) not in ("first", "manual", "auto"):
                setattr(result, key, getattr(defaults, key))
        for key in ("float_layout_mode", "taskbar_layout_mode"):
            if getattr(result, key) not in ("vertical", "horizontal", "matrix"):
                setattr(result, key, getattr(defaults, key))
        for key in ("float_matrix_order", "taskbar_matrix_order"):
            if getattr(result, key) not in ("row_major", "col_major"):
                setattr(result, key, getattr(defaults, key))
        if result.float_metric_direction not in ("column", "row"):
            result.float_metric_direction = defaults.float_metric_direction
        if "float_metric_direction" not in cfg and cfg.get("taskbar_metric_direction") in ("column", "row"):
            result.float_metric_direction = cfg["taskbar_metric_direction"]
        # 浮窗与任务栏始终共用同一指标排列方向
        result.taskbar_metric_direction = result.float_metric_direction
        if ("float_metric_direction" in cfg or "taskbar_metric_direction" in cfg) and "float_dual_direction" not in cfg:
            result.float_dual_direction = "column" if result.float_metric_direction == "row" else "row"
        elif result.float_dual_direction not in ("row", "column"):
            result.float_dual_direction = defaults.float_dual_direction
        if result.float_dual_row_align not in ("left", "center", "right"):
            result.float_dual_row_align = defaults.float_dual_row_align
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

        # 兼容 v2.2 浮窗行数限制与分栏配置
        if "float_max_items" not in cfg and "float_max_rows" in cfg:
            result.float_max_items = bounded_int(cfg.get("float_max_rows"), defaults.float_max_items, 1, MAX_FLOAT_GRID_DIM)
        if "float_limit_enabled" not in cfg:
            if "float_paging_enabled" in cfg:
                result.float_limit_enabled = bool(cfg.get("float_paging_enabled"))
            else:
                result.float_limit_enabled = bounded_int(cfg.get("float_max_rows", 0), 0, 0, MAX_FLOAT_GRID_DIM) > 0
        if "float_layout_mode" not in cfg and cfg.get("float_split_enabled"):
            result.float_layout_mode = "matrix"
            result.float_matrix_cols = 2
            result.float_matrix_order = "col_major"
            result.float_matrix_rows = bounded_int(
                result.float_max_items if result.float_limit_enabled else 3,
                3,
                MIN_MATRIX_DIM,
                MAX_FLOAT_MATRIX_DIM,
            )

        # 三端单/双行指标规范化与迁移
        has_float_row_keys = "float_top_metrics" in cfg or "float_bottom_metrics" in cfg
        if has_float_row_keys:
            result.float_top_metrics, result.float_bottom_metrics = normalize_metric_rows(
                cfg.get("float_top_metrics", []),
                cfg.get("float_bottom_metrics", []),
            )
        else:
            base_float = metrics if metrics is not None else DEFAULT_VISIBLE_METRICS
            result.float_top_metrics, result.float_bottom_metrics = split_metric_ids(base_float)

        if "taskbar_metrics" not in cfg and metrics is not None:
            result.taskbar_metrics = metrics
        result.taskbar_metrics = normalize_visible_metrics(result.taskbar_metrics)
        has_taskbar_row_keys = "taskbar_top_metrics" in cfg or "taskbar_bottom_metrics" in cfg
        if has_taskbar_row_keys:
            top, bottom = normalize_metric_rows(
                cfg.get("taskbar_top_metrics", []),
                cfg.get("taskbar_bottom_metrics", []),
            )
            result.taskbar_top_metrics = top
            result.taskbar_bottom_metrics = bottom
            if "taskbar_metrics" not in cfg:
                result.taskbar_metrics = top + bottom
        else:
            result.taskbar_top_metrics, result.taskbar_bottom_metrics = split_metric_ids(
                result.taskbar_metrics
            )

        if "menubar_metrics" not in cfg and metrics is not None:
            result.menubar_metrics = metrics
        result.menubar_metrics = normalize_visible_metrics(result.menubar_metrics)
        has_row_keys = "menubar_top_metrics" in cfg or "menubar_bottom_metrics" in cfg
        if has_row_keys:
            top, bottom = normalize_metric_rows(
                cfg.get("menubar_top_metrics", []),
                cfg.get("menubar_bottom_metrics", []),
            )
            result.menubar_top_metrics = top
            result.menubar_bottom_metrics = bottom
            if "menubar_metrics" not in cfg:
                result.menubar_metrics = top + bottom
        else:
            result.menubar_top_metrics, result.menubar_bottom_metrics = split_metric_ids(
                result.menubar_metrics
            )

        if "taskbar_enabled" not in cfg:
            result.taskbar_enabled = cfg.get("display_mode", "float") in ("taskbar", "both")
        elif ("taskbar_drag_enable" not in cfg
              and cfg.get("display_mode") == "float"
              and cfg.get("taskbar_enabled")):
            # v2.2 中 display_mode="float" 且 taskbar_enabled=True 实际表示允许拖动启用，而非当前显示在任务栏。
            result.taskbar_enabled = False
        if "menubar_enabled" not in cfg:
            result.menubar_enabled = cfg.get("display_mode", "float") == "menubar"
        legacy_appearance = "taskbar_sync_font" in cfg or "taskbar_sync_color" in cfg
        legacy_sync = cfg.get("taskbar_sync_appearance", legacy_appearance
                              and cfg.get("taskbar_sync_font", True) and cfg.get("taskbar_sync_color", True))
        if "taskbar_auto_color" not in cfg and "taskbar_color" in cfg:
            result.taskbar_auto_color = False
        if legacy_sync:
            result.taskbar_color = cfg.get("fg", defaults.taskbar_color)
            result.taskbar_opacity_pct = bounded_int(cfg.get("opacity_pct", 90), 90, MIN_OPACITY_PCT, 100)
            result.taskbar_auto_color = False
        if not isinstance(result.taskbar_color, str):
            result.taskbar_color = defaults.taskbar_color
        if not isinstance(result.menubar_color, str):
            result.menubar_color = defaults.menubar_color
        for key in ("chart_enabled", "float_bg_blur", "chart_sync_opacity", "chart_bg_blur", "chart_popup_pinned",
                    "chart_details_enabled", "chart_average_enabled", "chart_volume_enabled", "chart_order_book_enabled",
                    "chart_navigation_enabled",
                    "accent_follow_system", "hide_tray_icon", "show_dock_icon",
                    "float_limit_enabled", "taskbar_enabled", "taskbar_drag_enable",
                    "taskbar_sync_metrics", "taskbar_auto_color", "taskbar_dual_open",
                    "menubar_enabled", "menubar_dual_open", "menubar_sync_metrics", "menubar_auto_color"):
            setattr(result, key, bool(getattr(result, key)))
        # 兼容旧配置中的“任务栏同步浮窗翻页”：迁移时继承浮窗当时生效的翻页方式与间隔，之后两边独立设置。
        if cfg.get("taskbar_sync_paging") is True:
            result.taskbar_page_mode = result.float_page_mode if result.float_paging_active else "first"
            result.taskbar_page_interval = result.float_page_interval
        if "taskbar_dual_open" not in cfg:
            result.taskbar_dual_open = cfg.get("display_mode") == "both"
        if "menubar_dual_open" not in cfg and cfg.get("menubar_enabled"):
            result.menubar_dual_open = cfg.get("display_mode") == "both"
        return result

    def to_config(self):
        return asdict(self)

    @property
    def float_is_table_mode(self) -> bool:
        """单行且个股与指标方向正交时使用标准/转置表格（允许表头与单元格网格）。"""
        return self.float_lines == 1 and (
            (self.float_layout_mode == "vertical" and self.float_metric_direction == "column")
            or (self.float_layout_mode == "horizontal" and self.float_metric_direction == "row")
        )

    @property
    def float_allows_header(self) -> bool:
        return self.float_is_table_mode

    @property
    def float_is_dual_column(self) -> bool:
        return self.float_lines == 2 and self.float_metric_direction == "row"

    @property
    def float_page_capacity(self) -> int:
        if self.float_layout_mode == "matrix":
            return self.float_matrix_rows * self.float_matrix_cols
        return self.float_max_items if self.float_limit_enabled else 0

    @property
    def float_paging_active(self) -> bool:
        return self.float_page_capacity > 0

    def float_grid_dimensions(self, item_count: int) -> tuple[int, int]:
        if self.float_layout_mode == "matrix":
            return self.float_matrix_rows, self.float_matrix_cols
        count = self.float_max_items if self.float_limit_enabled else max(0, int(item_count))
        if self.float_layout_mode == "horizontal":
            return 1, count
        return count, 1

    @property
    def effective_taskbar_lines(self) -> int:
        return self.float_lines if self.taskbar_sync_metrics else self.taskbar_lines

    @property
    def taskbar_is_dual_column(self) -> bool:
        return self.effective_taskbar_lines == 2 and self.float_metric_direction == "row"

    @property
    def taskbar_max_stock_rows(self) -> int:
        """任务栏纵向/矩阵模式下的最大个股行数：双行或纵向指标最多 2 行，其余最多 4 行。"""
        if self.effective_taskbar_lines == 2 or self.float_metric_direction == "row":
            return MAX_TASKBAR_TWO_LINE_ROWS
        return MAX_TASKBAR_ROWS

    @property
    def effective_menubar_lines(self) -> int:
        return self.float_lines if self.menubar_sync_metrics else self.menubar_lines

    @property
    def effective_taskbar_rows(self) -> int:
        return min(self.taskbar_rows, self.taskbar_max_stock_rows)

    @property
    def effective_taskbar_matrix_rows(self) -> int:
        return max(MIN_MATRIX_DIM, min(self.taskbar_matrix_rows, self.taskbar_max_stock_rows))

    @property
    def taskbar_grid_dimensions(self) -> tuple[int, int]:
        """返回任务栏单页的 (rows, cols) 个股槽位网格尺寸。"""
        if self.taskbar_layout_mode == "horizontal":
            return 1, self.taskbar_max_items
        if self.taskbar_layout_mode == "matrix":
            return self.effective_taskbar_matrix_rows, self.taskbar_matrix_cols
        return self.effective_taskbar_rows, 1

    @property
    def taskbar_page_capacity(self) -> int:
        rows, cols = self.taskbar_grid_dimensions
        return rows * cols

    @property
    def taskbar_vertical_metric_limit(self) -> int | None:
        """纵向指标模式下每列允许显示的指标数量上限；横向指标无数量限制。"""
        if self.float_metric_direction != "row":
            return None
        grid_rows, _grid_cols = self.taskbar_grid_dimensions
        return max(1, MAX_TASKBAR_ROWS // max(1, grid_rows))

    def taskbar_metric_limit_state(self, float_metrics) -> tuple[int | None, bool, bool]:
        """返回任务栏纵向指标上限状态：(per_col_limit, at_or_over_limit, has_overflow)。"""
        limit = self.taskbar_vertical_metric_limit
        if limit is None:
            return None, False, False
        top, bottom = self.taskbar_metric_rows(float_metrics)
        if self.effective_taskbar_lines == 2:
            at_or_over = len(top) >= limit or len(bottom) >= limit
            has_overflow = len(top) > limit or len(bottom) > limit
        else:
            at_or_over = len(top) >= limit
            has_overflow = len(top) > limit
        return limit, at_or_over, has_overflow

    def taskbar_render_metric_rows(self, top_metrics, bottom_metrics) -> tuple[list[str], list[str]]:
        """按任务栏最多 4 行文字的限制裁切待渲染指标（不修改已保存配置）。"""
        limit = self.taskbar_vertical_metric_limit
        if limit is None:
            return list(top_metrics), list(bottom_metrics)
        if self.effective_taskbar_lines == 2:
            return list(top_metrics[:limit]), list(bottom_metrics[:limit])
        return list(top_metrics[:limit]), []

    def taskbar_visual_text_lines(self, top_metrics=(), bottom_metrics=()) -> int:
        """返回当前任务栏布局占用的总文字行数（1..4），用于自适应字号计算。"""
        grid_rows, _grid_cols = self.taskbar_grid_dimensions
        if self.float_metric_direction == "row":
            top_cut, bot_cut = self.taskbar_render_metric_rows(top_metrics, bottom_metrics)
            if self.effective_taskbar_lines == 2:
                per_stock = max(1, len(top_cut), len(bot_cut))
            else:
                per_stock = max(1, len(top_cut))
            return min(MAX_TASKBAR_ROWS, grid_rows * per_stock)
        per_stock = 2 if self.effective_taskbar_lines == 2 else 1
        return min(MAX_TASKBAR_ROWS, grid_rows * per_stock)

    def float_metric_rows(self, float_metrics) -> tuple[list[str], list[str]]:
        if self.float_lines < 2:
            return normalize_visible_metrics(float_metrics), []
        return list(self.float_top_metrics), list(self.float_bottom_metrics)

    def taskbar_metric_rows(self, float_metrics) -> tuple[list[str], list[str]]:
        if self.taskbar_sync_metrics:
            return self.float_metric_rows(float_metrics)
        if self.taskbar_lines < 2:
            return list(self.taskbar_metrics), []
        return list(self.taskbar_top_metrics), list(self.taskbar_bottom_metrics)

    def menubar_metric_rows(self, float_metrics) -> tuple[list[str], list[str]]:
        """返回菜单栏实际渲染使用的 (top_metrics, bottom_metrics)。"""
        if self.menubar_sync_metrics:
            return self.float_metric_rows(float_metrics)
        if self.menubar_lines < 2:
            return list(self.menubar_metrics), []
        return list(self.menubar_top_metrics), list(self.menubar_bottom_metrics)

    def page_settings(self, surface):
        """读取指定显示面的有效翻页配置，保留未启用的独立偏好。"""
        if surface == "menubar":
            return self.menubar_page_mode, self.menubar_page_interval
        if surface == "taskbar":
            return self.taskbar_page_mode, self.taskbar_page_interval
        return (self.float_page_mode if self.float_paging_active else "first",
                self.float_page_interval)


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
