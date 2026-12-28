"""浮窗装配、配置与外观，以及浮窗 / 任务栏共用的窗口操作入口。"""

import sys

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QFont, QColor, QGuiApplication
from PySide6.QtWidgets import QApplication, QWidget, QHeaderView

from stockwidget.core.updates import DEVELOPMENT, STABLE
from stockwidget.core.quote_presentation import (
    METRIC_BY_ID,
    legacy_visibility,
    normalize_visible_metrics,
    visible_metrics_from_config,
)
from stockwidget.core.view_options import (
    APPEARANCE_OPTION_KEYS, CHART_SHORTCUT_DEFAULTS, DATA_DISPLAY_OPTION_KEYS, GENERAL_OPTION_KEYS,
    MAX_FONT_PT, MIN_BG_ALPHA_PCT, MIN_FONT_PT, MIN_OPACITY_PCT,
    ViewOptions, bounded_int, menubar_font_point_limit, normalize_metric_rows,
    split_metric_ids, taskbar_font_point_limit,
)
from stockwidget.core.exchange_rates import rate_instruments
from stockwidget.core.watchlist import normalize_watchlist, security_identity
from stockwidget.core.window_rules import normalize_hide_times
from stockwidget.diagnostics import log_error
from stockwidget.platform.capabilities import (
    bar_mode_supported,
    is_wayland,
    is_x11,
    is_cocoa,
    hotkeys_supported,
    click_through_supported,
    background_blur_supported,
    effective_blur_bg_alpha,
    macos_liquid_glass_supported,
    menubar_supported,
    opacity_supported,
    force_top_supported,
    default_font_family,
    boundary_check_supported,
    edge_hide_supported,
    taskbar_supported,
)
from stockwidget.platform.hotkeys import GlobalHotkeyManager, HotkeyResult
from stockwidget.platform.window import (
    apply_background_blur,
    apply_click_through,
    ensure_topmost,
    set_macos_window_resizable,
)
from stockwidget.ui.controls.quote_view import (
    DEFAULT_DOWN_COLOR,
    DEFAULT_NEUTRAL_COLOR,
    DEFAULT_UP_COLOR,
    QuoteItemDelegate,
    SimpleTableModel,
    SortIndicatorStyle,
    pager_size,
)
from stockwidget.ui.controls.mini_chart import MiniChartDelegate
from stockwidget.ui.controls.style import is_dark_theme
from stockwidget.ui.floating.interaction import (
    DragBehaviorMixin,
    HideController,
    PositionController,
)
from stockwidget.ui.floating.presenter import QuotePresenter
from stockwidget.ui.history import HistoryController, resolve_chart_shortcuts
from stockwidget.ui.menus import build_quote_menu


HOTKEY_DEFAULTS = {
    "hotkey": "Ctrl+Alt+F",
    "hotkey_click_through": "Ctrl+Alt+C",
    "hotkey_unicolor": "Ctrl+Alt+U",
    "hotkey_prev_page": "Ctrl+Alt+[",
    "hotkey_next_page": "Ctrl+Alt+]",
    "hotkey_taskbar": "Ctrl+Alt+T",
    "hotkey_chart_close": "Ctrl+Alt+X",
    "hotkey_chart_pin": "Ctrl+Alt+P",
    "hotkey_market_overview": "Ctrl+Alt+M",
    "hotkey_settings": "Ctrl+Alt+S",
}


def _bool_config(cfg: dict, key: str, default: bool) -> bool:
    value = cfg.get(key)
    return value if isinstance(value, bool) else default


def _config_color(value, default: QColor) -> QColor:
    color = QColor(value) if isinstance(value, (QColor, str)) else QColor()
    return color if color.isValid() else QColor(default)


class FloatLabel(DragBehaviorMixin, QWidget):
    widget_visibility_changed = Signal()
    view_options_changed = Signal()
    drag_started = Signal()
    drag_moved = Signal()
    drag_finished = Signal(bool)
    taskbar_options_changed = Signal()
    taskbar_status_changed = Signal(str)
    menubar_options_changed = Signal()
    menubar_status_changed = Signal(str)
    configuration_changed = Signal()
    presentation_changed = Signal()
    hotkey_triggered = Signal()
    click_through_hotkey_triggered = Signal()
    click_through_changed = Signal(bool)
    topmost_changed = Signal()
    display_flags_changed = Signal()  # 显示指标/表头/网格/统一颜色等显示相关设置变化
    taskbar_geometry_changed = Signal()
    menubar_geometry_changed = Signal()
    hide_options_changed = Signal()
    position_options_changed = Signal()
    update_availability_changed = Signal(bool)
    update_ready_changed = Signal(bool)

    def __init__(self, cfg: dict, codes_list: dict):
        super().__init__()
        self._on_change = (lambda: None)
        self._open_settings_cb = None
        self._quit_cb = None
        self._install_update_cb = None
        self._taskbar_visibility_provider = lambda: False
        self._menubar_visibility_provider = lambda: False
        self._menubar_dark_provider = None
        self.taskbar_status = "任务栏显示已关闭"
        self.menubar_status = "菜单栏显示已关闭"
        self._taskbar_geometry = None
        self._menubar_geometry = None
        self.widget_visible = True
        self._watchlist_page_visible = False
        self.has_update = False
        self.update_ready = False
        self._position_before_update = None
        self.taskbar_preview_active = False
        self._updating_topmost = False
        self._applied_float_colors = None
        self._fit_deferred_during_drag = False
        self._last_fit_signature = None
        self._table_resize_mode = {}
        self.quotes = QuotePresenter(self)

        self.setWindowFlags(Qt.FramelessWindowHint | Qt.Tool | Qt.NoDropShadowWindowHint)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setFocusPolicy(Qt.StrongFocus)
        if sys.platform == "darwin":
            self.setAttribute(Qt.WA_MacAlwaysShowToolWindow, True)

        self.codes_list: dict = codes_list
        # 加载自选标的配置（代码 -> {checked, cost, name, type}）
        watchlist_cfg = cfg.get("watchlist", {})
        self.watchlist: dict = normalize_watchlist(watchlist_cfg, self.codes_list)
        self._load_appearance_config(cfg)
        self._load_settings_config(cfg)
        self.setWindowFlag(Qt.WindowStaysOnTopHint, self.float_on_top)

        # 平台能力限制:当前平台不支持时强制关闭对应功能
        # (如 Wayland 下无法实现全局快捷键/鼠标穿透,Linux 下强制置顶不可靠),
        # 并交由设置面板/托盘菜单将相关控件置为不可点按。
        if not click_through_supported():
            self.click_through = False
        if self.float_blur_active and self.click_through:
            self.click_through = False
        if not force_top_supported():
            self.force_top = False
        self.setWindowFlag(Qt.WindowTransparentForInput, (is_x11() or is_cocoa()) and self.click_through)

        # Wayland 会话下窗口位置由合成器接管,须用系统级拖动(startSystemMove)
        self._wayland_drag = is_wayland()

        # UI
        from stockwidget.ui.generated.ui_floating_widget import Ui_FloatingWidget
        self.ui = Ui_FloatingWidget()
        self.ui.setupUi(self)
        self.panel = self.ui.panel
        self.vbox = self.ui.vbox
        self.table = self.ui.table
        self.card_view = self.ui.card_view
        self.float_tables = (self.table,)
        self.message_label = self.ui.message_label
        self.hide_notice = self.ui.hide_notice
        self.hide_notice.hide()
        self.data_layout = self.ui.data_layout
        self.pager = self.ui.pager

        show_header = bool(self.header_visible and self.view_options.float_allows_header)
        transposed = self.view_options.float_is_table_mode and self.view_options.float_layout_mode == "horizontal"
        for header in (self.table.horizontalHeader(), self.table.verticalHeader()):
            header.setStretchLastSection(False)
            header.setSectionResizeMode(QHeaderView.Fixed)
            header.setStyle(SortIndicatorStyle(header))
            header.setSectionsClickable(True)
            header.setSortIndicatorShown(False)
            header.sectionClicked.connect(self.quotes.header_clicked)
            header.setFont(self.font)
        self.table.verticalHeader().setMinimumSectionSize(1)
        self.table.verticalHeader().setDefaultSectionSize(1)
        self.table.horizontalHeader().setVisible(show_header and not transposed)
        self.table.verticalHeader().setVisible(show_header and transposed)
        self.table.setFont(self.font)
        self.card_view.setFont(self.font)
        self.message_label.setVisible(False)
        self._message_kind = None

        # 首次报价到达前只显示紧凑提示，避免所有列撑出临时长条。
        self.model = SimpleTableModel(headers=[], align_right_cols=[])
        self.taskbar_model = SimpleTableModel(parent=self)
        self.menubar_model = SimpleTableModel(parent=self)
        self.table.setModel(self.model)

        self.k_delegate = MiniChartDelegate(self.table, base_pt=12)
        self.card_k_delegate = MiniChartDelegate(self.card_view, base_pt=12)
        self.taskbar_k_delegate = MiniChartDelegate(self, base_pt=12)
        self.menubar_k_delegate = MiniChartDelegate(self, base_pt=12)
        self._default_item_delegate = QuoteItemDelegate(self.table, mini_chart_delegate=self.k_delegate)
        self.table.setItemDelegate(self._default_item_delegate)
        self.card_view.mini_chart_delegate = self.card_k_delegate
        self._sync_colors_to_views()
        QGuiApplication.styleHints().colorSchemeChanged.connect(self._sync_taskbar_theme)
        QApplication.instance().paletteChanged.connect(self._sync_taskbar_theme)
        self.k_delegate.set_point_size(self.font.pointSize())
        self.card_k_delegate.set_point_size(self.font.pointSize())
        self.k_column_visible_index = None

        self.pager.page_requested.connect(lambda delta: self.quotes.change_page("float", delta))
        self.table.hide()
        self.card_view.hide()
        self._show_message("加载中…", kind="loading")

        # 点击与拖动统一判定，表头只有在未发生拖动时才触发排序。
        hheader = self.table.horizontalHeader()
        vheader = self.table.verticalHeader()
        self._init_drag(hheader)
        for w in (
            self.panel, self.message_label, self.hide_notice, self.table, self.table.viewport(),
            hheader.viewport(),
        ):
            self.register_drag_region(w)
        self.register_drag_region(
            vheader.viewport(),
            lambda pos: self.quotes.header_clicked(vheader.logicalIndexAt(pos)),
        )
        self.register_drag_region(self.pager, self.pager.activate_at)
        self.position_controller = PositionController(self)
        self.history = HistoryController(self)

        self.apply_style()
        self.set_window_opacity_percent(self.opacity_pct)
        self._fit_to_contents()

        self.position_controller.restore_config(cfg.get("pos"))
        self.hide_controller = HideController(self)
        self._sync_background_blur()

        # 定时刷新数据
        self.timer = QTimer(self)
        self.timer.setInterval(max(1, self.refresh_seconds)*1000)
        self.timer.timeout.connect(self.quotes.refresh)
        self.timer.start()
        self.quotes.refresh()
        self._defer_fit()

        # 强制置顶定时
        self._keep_top_timer = QTimer(self)
        self._keep_top_timer.setInterval(1000)  # 每 1000ms 检查一次
        self._keep_top_timer.timeout.connect(self._ensure_on_top)
        if self.force_top:
            self._keep_top_timer.start()

        self.set_click_through(self.click_through)
        self.hotkey_triggered.connect(self.toggle_win)
        self.click_through_hotkey_triggered.connect(self.toggle_click_through)
        self._hotkeys = GlobalHotkeyManager(self)
        self._register_current()

    def _load_appearance_config(self, cfg: dict):
        font_family = cfg.get("font_family")
        font_size = bounded_int(cfg.get("font_size"), 10, MIN_FONT_PT, MAX_FONT_PT)
        self.font = QFont(font_family if isinstance(font_family, str) else default_font_family(), font_size)
        self.fg = _config_color(cfg.get("fg"), QColor("#FFFFFF"))
        bg = cfg["bg"] if isinstance(cfg.get("bg"), dict) else {}
        self.bg = QColor(*(bounded_int(bg.get(c), 0, 0, 255) for c in "rgb"),
                         bounded_int(bg.get("a"), 191, round(MIN_BG_ALPHA_PCT * 2.55), 255))
        self.opacity_pct = bounded_int(cfg.get("opacity_pct", 90), 90, MIN_OPACITY_PCT, 100)
        self.unicolor = bool(cfg.get("unicolor", True))
        self.up_color = _config_color(cfg.get("up_color"), DEFAULT_UP_COLOR)
        self.down_color = _config_color(cfg.get("down_color"), DEFAULT_DOWN_COLOR)
        self.neutral_color = _config_color(cfg.get("neutral_color"), DEFAULT_NEUTRAL_COLOR)

    def _load_settings_config(self, cfg: dict):
        # 加载数据与显示配置
        self.header_visible = bool(cfg.get("header_visible", False))
        self.grid_visible = bool(cfg.get("grid_visible", False))
        self.line_extra_px = bounded_int(cfg.get("line_extra_px"), 1, 0, 20)
        self.code_visible = bool(cfg.get("code_visible", False))
        self.type_visible = bool(cfg.get("type_visible", False))
        self.name_length = bounded_int(cfg.get("name_length"), -1, -1, 4)
        self.unit_mode = str(cfg.get("unit_mode", "auto"))
        if self.unit_mode not in ("cn", "en", "auto"):
            self.unit_mode = "auto"
        self.visible_metrics = visible_metrics_from_config(cfg)
        # 加载其他配置
        self.refresh_seconds = bounded_int(cfg.get("refresh_seconds"), 2, 1, 60)
        self.scheduled_hide_enabled = bool(cfg.get("scheduled_hide_enabled", False))
        self.scheduled_hide_times = normalize_hide_times(cfg.get("scheduled_hide_times", []))
        self.auto_hide_enabled = bool(cfg.get("auto_hide_enabled", False))
        self.hide_enabled = bool(cfg.get("hide_enabled", self.scheduled_hide_enabled or self.auto_hide_enabled))
        self.boundary_check_enabled = bool(cfg.get("boundary_check_enabled", False))
        self.edge_hide_enabled = (edge_hide_supported()
                                  and (not boundary_check_supported() or self.boundary_check_enabled)
                                  and bool(cfg.get("edge_hide_enabled", False)))
        self.float_on_top = bool(cfg.get("float_on_top", True))
        self.force_top = self.float_on_top and bool(cfg.get("force_top", False))
        self.click_through = bool(cfg.get("click_through", False))
        for key, default in HOTKEY_DEFAULTS.items():
            sequence = cfg.get(key, default)
            setattr(self, key, sequence if isinstance(sequence, str) else default)
            setattr(self, key + "_enabled", bool(cfg.get(key + "_enabled", key == "hotkey")))
        self.start_on_boot = bool(cfg.get("start_on_boot", False))
        self.update_channel = DEVELOPMENT if cfg.get("update_channel") == DEVELOPMENT else STABLE
        self.auto_download_update = _bool_config(cfg, "auto_download_update", True)
        self.auto_install_update = self.auto_download_update and _bool_config(cfg, "auto_install_update", True)
        self.taskbar_screen = cfg.get("taskbar_screen", "") if isinstance(cfg.get("taskbar_screen", ""), str) else ""
        mode = cfg.get("display_mode", "float")
        if taskbar_supported():
            self.display_mode = mode if mode in ("float", "taskbar", "both") else "float"
        elif menubar_supported():
            self.display_mode = mode if mode in ("float", "menubar", "both") else "float"
        else:
            self.display_mode = "float"
        # 以 96 DPI 像素保存任务栏左侧距离，保留高 DPI 下的像素精度。
        x = cfg.get("taskbar_x")
        self.taskbar_x = x if type(x) in (int, float) and 0 <= x < 2**31 else None
        self._legacy_taskbar_offset = bounded_int(cfg.get("taskbar_offset"), 0, -2000, 2000)
        self.view_options = ViewOptions.from_config(cfg, metrics=self.visible_metrics)
        self._sync_chart_opacity(self.view_options)
        if taskbar_supported():
            if not self.view_options.taskbar_enabled:
                self.display_mode = "float"
            else:
                self.display_mode = "both" if self.view_options.taskbar_dual_open else "taskbar"
        elif menubar_supported():
            if not self.view_options.menubar_enabled:
                self.display_mode = "float"
            else:
                self.display_mode = "both" if self.view_options.menubar_dual_open else "menubar"
        else:
            self.display_mode = "float"

    def reset_data_display(self):
        """恢复“数据与显示”页的所有设置为默认值，保留自选、外观、常规、快捷键与更新配置。"""
        self.position_controller.set_locating(False)
        if self._drag_pos is not None:
            self.finish_drag(False)
        previous = ViewOptions.from_config(self.view_options.to_config())
        defaults = ViewOptions.from_config({})
        self.refresh_seconds = 2
        self.visible_metrics = visible_metrics_from_config({})
        self.header_visible = False
        self.grid_visible = False
        self.line_extra_px = 1
        self.name_length = -1
        self.code_visible = False
        self.type_visible = False
        self.unit_mode = "auto"
        self.display_mode = "float"
        self.taskbar_preview_active = False
        for key in DATA_DISPLAY_OPTION_KEYS:
            value = getattr(defaults, key)
            setattr(self.view_options, key, list(value) if isinstance(value, list) else value)
        self._sync_float_headers()
        self.apply_style()
        self.quotes.clear_sort()
        self.quotes.invalidate(reset_pages=True)
        self.quotes.view_options_changed(previous)
        self.timer.setInterval(max(1, self.refresh_seconds) * 1000)
        self.quotes.refresh()
        self.view_options_changed.emit()
        self.taskbar_options_changed.emit()
        self.menubar_options_changed.emit()
        self.display_flags_changed.emit()
        self._notify_change()

    def reset_appearance(self):
        """恢复“外观”页的所有设置为默认值。"""
        previous = ViewOptions.from_config(self.view_options.to_config())
        self._load_appearance_config({})
        defaults = ViewOptions.from_config({})
        for key in APPEARANCE_OPTION_KEYS:
            setattr(self.view_options, key, getattr(defaults, key))
        self._sync_chart_opacity(self.view_options)
        self.view_options_changed.emit()
        self._sync_colors_to_views()
        self.k_delegate.set_point_size(self.font.pointSize())
        self.card_k_delegate.set_point_size(self.font.pointSize())
        self._sync_float_headers()
        self.apply_style()
        self.set_window_opacity_percent(self.opacity_pct)
        self.quotes.view_options_changed(previous)
        self.taskbar_options_changed.emit()
        self.menubar_options_changed.emit()
        self.display_flags_changed.emit()

    def reset_general(self):
        """恢复“常规”页的所有设置为默认值，保留数据与缓存目录。"""
        self.position_controller.set_locating(False)
        if self._drag_pos is not None:
            self.finish_drag(False)
        defaults = ViewOptions.from_config({})
        self.start_on_boot = False
        for key in GENERAL_OPTION_KEYS:
            setattr(self.view_options, key, getattr(defaults, key))
        self.float_on_top = True
        self.force_top = False
        self.click_through = False
        self.boundary_check_enabled = False
        self.edge_hide_enabled = False
        self.hide_enabled = False
        self.scheduled_hide_enabled = False
        self.scheduled_hide_times = []
        self.auto_hide_enabled = False
        self.position_controller.recheck()
        self.position_options_changed.emit()
        self._apply_window_options()
        self.topmost_changed.emit()
        self._keep_top_timer.stop()
        apply_click_through(self, self._float_click_through())
        self.click_through_changed.emit(self.click_through)
        self.hide_controller.configure()
        self.hide_options_changed.emit()
        self.view_options_changed.emit()
        self._notify_change()

    def reset_shortcuts(self):
        for key, default in HOTKEY_DEFAULTS.items():
            setattr(self, key, default)
            setattr(self, key + "_enabled", key == "hotkey")
        self._register_current()
        self.view_options.chart_shortcuts = dict(CHART_SHORTCUT_DEFAULTS)
        self.view_options.chart_shortcuts_enabled = {key: True for key in CHART_SHORTCUT_DEFAULTS}
        self.view_options_changed.emit()
        self._notify_change()

    @property
    def auto_update(self) -> bool:
        return self.auto_download_update

    def set_update_options(self, *, channel=None, auto_download=None, auto_install=None, automatic=None):
        selected = self.update_channel if channel is None else (DEVELOPMENT if channel == DEVELOPMENT else STABLE)
        if auto_download is None and automatic is not None:
            auto_download = automatic
        dl = self.auto_download_update if auto_download is None else bool(auto_download)
        inst = self.auto_install_update if auto_install is None else bool(auto_install)
        if not dl:
            inst = False
        if (selected, dl, inst) != (self.update_channel, self.auto_download_update, self.auto_install_update):
            self.update_channel, self.auto_download_update, self.auto_install_update = selected, dl, inst
            self._notify_change()

    def set_has_update(self, available: bool):
        available = bool(available)
        if self.has_update == available:
            return
        self.has_update = available
        self.update_availability_changed.emit(available)

    def set_update_ready(self, ready: bool):
        ready = bool(ready)
        if self.update_ready == ready:
            return
        self.update_ready = ready
        self.update_ready_changed.emit(ready)

    @property
    def installing_update(self):
        return self._position_before_update is not None

    def set_installing_update(self, installing: bool):
        """启动时用现有消息区提示重启，临时扩宽浮窗不改变保存的位置。"""
        if self.installing_update == installing:
            return
        if installing:
            self._position_before_update = self.position_controller.full_geometry().topLeft()
            self.hide_controller.cancel_countdown()
            self.position_controller.expand()
            self.table.hide()
            self.card_view.hide()
            self._show_message("安装更新中，请等待程序重启...", kind="installing")
            self._fit_to_contents()
        else:
            # 正常安装会直接退出。准备失败或取消重启时恢复原位置和行情。
            position = self._position_before_update
            self._position_before_update = None
            self._show_message("加载中…", kind="loading")
            self._fit_to_contents()
            self.position_controller.restore_position(position)
            self.position_controller.recheck()
            self.quotes.refresh()

    def reset_settings(self):
        """清空所有页面配置、自选列表及浮窗位置，恢复到与删除并新建配置文件一致的初始状态。"""
        self.position_controller.set_locating(False)
        if self._drag_pos is not None:
            self.finish_drag(False)
        previous = ViewOptions.from_config(self.view_options.to_config())
        self.watchlist = {}
        self._load_appearance_config({})
        self._load_settings_config({})
        self.taskbar_preview_active = False
        self._sync_colors_to_views()
        self.k_delegate.set_point_size(self.font.pointSize())
        self.card_k_delegate.set_point_size(self.font.pointSize())
        self._sync_float_headers()
        self.apply_style()
        self._apply_window_opacity()
        self._apply_window_options()
        self.topmost_changed.emit()
        self.quotes.clear_sort()
        self.quotes.invalidate(reset_pages=True)
        self.hide_controller.configure()
        self.hide_options_changed.emit()
        self.quotes.view_options_changed(previous)
        self.view_options_changed.emit()
        self.taskbar_options_changed.emit()
        self.menubar_options_changed.emit()
        self._register_current()
        self._keep_top_timer.stop()
        apply_click_through(self, self._float_click_through())
        self.click_through_changed.emit(self.click_through)
        self.timer.setInterval(max(1, self.refresh_seconds) * 1000)
        self.sync_refresh_timer()
        self.quotes.refresh()
        self.position_controller.reset_to_default(notify=False)
        self.position_options_changed.emit()
        self.display_flags_changed.emit()
        self._notify_change()

    # ----- 自选标的派生属性（由 watchlist 生成） -----

    @property
    def checked_codes(self) -> dict:
        return {c: dict(e) for c, e in self.watchlist.items() if e.get("checked")}

    @property
    def held_codes(self) -> dict:
        return {c: dict(e) for c, e in self.watchlist.items() if (e.get("shares") or 0) > 0}

    @property
    def held_unchecked_codes(self) -> dict:
        return {
            c: dict(e)
            for c, e in self.watchlist.items()
            if not e.get("checked") and (e.get("shares") or 0) > 0
        }

    @property
    def watchlist_tracked_codes(self) -> dict:
        tracked = {c: dict(e) for c, e in self.watchlist.items()
                   if (e.get("shares") or 0) > 0 or (e.get("cost") or 0) > 0}
        tracked.update(rate_instruments(self.held_codes))
        return tracked

    @property
    def watchlist_unchecked_tracked_codes(self) -> dict:
        return {key: entry for key, entry in self.watchlist_tracked_codes.items()
                if not self.watchlist.get(key, {}).get("checked")}

    @property
    def watchlist_page_visible(self) -> bool:
        return self._watchlist_page_visible

    def set_watchlist_page_visible(self, visible: bool):
        visible = bool(visible)
        if self._watchlist_page_visible == visible:
            return
        self._watchlist_page_visible = visible
        self.quotes.sync_watchlist_page(visible)
        self.sync_refresh_timer()

    # 与 App 连接
    def set_open_settings_callback(self, fn):
        self._open_settings_cb = fn

    def set_quit_callback(self, fn):
        self._quit_cb = fn

    def set_install_update_callback(self, fn):
        self._install_update_cb = fn

    def set_taskbar_visibility_provider(self, fn):
        self._taskbar_visibility_provider = fn

    def set_menubar_visibility_provider(self, fn):
        self._menubar_visibility_provider = fn

    def set_menubar_dark_provider(self, fn):
        self._menubar_dark_provider = fn

    def set_on_change(self, fn):
        self._on_change = fn or (lambda: None)

    def _notify_change(self):
        self.configuration_changed.emit()
        self.presentation_changed.emit()
        self._on_change()

    def current_config(self):
        position = (self._position_before_update if self.installing_update
                    else self.position_controller.full_geometry().topLeft())
        return {
            "watchlist": {c: dict(e) for c, e in self.watchlist.items()},

            "code_visible": self.code_visible,
            "type_visible": self.type_visible,
            "visible_metrics": list(self.visible_metrics),
            **legacy_visibility(self.visible_metrics),
            "font_family": self.font.family(),
            "font_size": self.font.pointSize(),
            "line_extra_px": self.line_extra_px,
            "fg": self.fg.name(QColor.HexRgb),
            "bg": {"r": self.bg.red(), "g": self.bg.green(), "b": self.bg.blue(), "a": self.bg.alpha()},
            "up_color": self.up_color.name(QColor.HexRgb),
            "down_color": self.down_color.name(QColor.HexRgb),
            "neutral_color": self.neutral_color.name(QColor.HexRgb),
            "scheduled_hide_times": list(self.scheduled_hide_times),
            **{key: getattr(self, key) for key in (
                "name_length", "unit_mode", "header_visible", "grid_visible", "opacity_pct", "unicolor",
                "refresh_seconds", "hide_enabled", "scheduled_hide_enabled", "auto_hide_enabled",
                "boundary_check_enabled", "edge_hide_enabled", "float_on_top", "force_top", "click_through",
                "start_on_boot", "update_channel", "auto_download_update", "auto_install_update",
                "display_mode", "taskbar_x", "taskbar_screen",
            )},
            **{attr: getattr(self, attr) for key in HOTKEY_DEFAULTS for attr in (key, key + "_enabled")},
            **({"taskbar_offset": self._legacy_taskbar_offset}
               if self.taskbar_x is None and self._legacy_taskbar_offset else {}),
            **self.view_options.to_config(),
            "pos": {"x": position.x(), "y": position.y()},
        }

    # ----- 外观/尺寸 -----
    def _sync_colors_to_views(self):
        colors = (
            self.unicolor,
            self.fg,
            self.up_color,
            self.down_color,
            self.neutral_color,
        )
        for target in (self.model, self.k_delegate, self.card_view, self.card_k_delegate):
            target.set_colors(*colors)
        _font, color, _opacity, unicolor = self.get_taskbar_appearance()
        taskbar_colors = (unicolor, color, self.up_color, self.down_color, self.neutral_color)
        self.taskbar_model.set_colors(*taskbar_colors)
        self.taskbar_k_delegate.set_colors(*taskbar_colors)
        _mb_font, mb_color = self.get_menubar_appearance()
        menubar_colors = (self.unicolor, mb_color, self.up_color, self.down_color, self.neutral_color)
        self.menubar_model.set_colors(*menubar_colors)
        self.menubar_k_delegate.set_colors(*menubar_colors)
        if hasattr(self, "pager"):
            self.pager.set_page(self.quotes.get_page("float"), self.fg, self.font, self.pager.orientation)
        signature = (
            self.unicolor,
            self.fg.rgba(),
            self.up_color.rgba(),
            self.down_color.rgba(),
            self.neutral_color.rgba(),
        )
        if signature != self._applied_float_colors:
            self._applied_float_colors = signature
            self.table.viewport().update()
            self.table.horizontalHeader().viewport().update()
            self.table.verticalHeader().viewport().update()
            self.card_view.update()

    def _sync_float_headers(self):
        options = self.view_options
        show_header = bool(self.header_visible and options.float_allows_header)
        transposed = options.float_is_table_mode and options.float_layout_mode == "horizontal"
        self.table.horizontalHeader().setVisible(show_header and not transposed)
        self.table.verticalHeader().setVisible(show_header and transposed)

    def apply_style(self):
        # 先更新字体，再让样式表解析表头字重，避免尺寸计算与绘制使用不同字号。
        self.table.setFont(self.font)
        self.table.horizontalHeader().setFont(self.font)
        self.table.verticalHeader().setFont(self.font)
        self.k_delegate.set_point_size(self.font.pointSize())
        self.card_k_delegate.set_point_size(self.font.pointSize())
        self.card_view.set_font_metrics_options(self.font, self.line_extra_px, self.view_options.menubar_item_spacing)
        self.hide_notice.setFont(self.font)
        self.hide_notice.setStyleSheet(f"color: {self.fg.name(QColor.HexRgb)}; padding: 2px 4px;")
        r, g, b, a = self.bg.red(), self.bg.green(), self.bg.blue(), self.bg.alpha()
        paint_a = effective_blur_bg_alpha(a, self.float_blur_active, self.view_options.float_blur_mode)
        fg_r, fg_g, fg_b = self.fg.red(), self.fg.green(), self.fg.blue()
        line_col = f"rgba({fg_r},{fg_g},{fg_b},80)"
        grid_color = QColor(self.fg)
        grid_color.setAlpha(80)
        self.table.set_grid_appearance(self.grid_visible, grid_color)
        self.card_view.set_grid_appearance(self.grid_visible, grid_color)
        radius = self._float_corner_radius()
        self.panel.setStyleSheet(f"""
            QWidget#panel {{
                background: rgba({r},{g},{b},{paint_a});
                border: none;
                border-radius: {radius}px;
            }}
            QTableView {{
                background: transparent;
                border: none;
                color: {self.fg.name()};
                outline: none;
            }}
            QHeaderView {{
                background-color: transparent;
            }}
            QHeaderView::section {{
                background: transparent;
                border: none;
                font-weight: 600;
                color: {self.fg.name()};
                padding: 2px 4px;
            }}
            QHeaderView::section:horizontal {{
                border-bottom: 1px solid {"transparent" if self.grid_visible else line_col};
            }}
            QHeaderView::section:vertical {{
                border-right: 1px solid {"transparent" if self.grid_visible else line_col};
            }}
        """)
        self._last_fit_signature = None
        self._sync_background_blur()
        self._defer_fit()

    def _apply_row_heights(self, table=None):
        target = self.table if table is None else table
        fm = target.fontMetrics()
        h = fm.height() + max(0, self.line_extra_px)
        vheader = target.verticalHeader()
        if vheader.defaultSectionSize() != h:
            vheader.setDefaultSectionSize(h)
        for r in range(target.model().rowCount()):
            if target.rowHeight(r) != h:
                target.setRowHeight(r, h)

    def _fit_to_contents(self):
        if getattr(self, "_dragging", False):
            self._fit_deferred_during_drag = True
            return
        self._fit_deferred_during_drag = False
        options = self.view_options
        page = self.quotes.get_page("float")
        is_table = options.float_is_table_mode
        if is_table:
            table = self.table
            transposed = self.model.transposed
            for header in (table.horizontalHeader(), table.verticalHeader()):
                if header.stretchLastSection():
                    header.setStretchLastSection(False)
            if self._table_resize_mode.get(table) != QHeaderView.Fixed:
                table.horizontalHeader().setSectionResizeMode(QHeaderView.Fixed)
                table.verticalHeader().setSectionResizeMode(QHeaderView.Fixed)
                self._table_resize_mode[table] = QHeaderView.Fixed
            table.resizeColumnsToContents()
            self._apply_row_heights(table)
            show_header = bool(self.header_visible and options.float_allows_header)
            frame = table.frameWidth()
            extra_col = max(0, options.menubar_item_spacing)
            if transposed:
                widths = [table.columnWidth(c) + extra_col for c in range(self.model.columnCount())]
                occupied = len(self.model._rows)
                fallback_w = max([36, table.fontMetrics().horizontalAdvance("—") + 12 + extra_col, *widths[:occupied]])
                for c in range(self.model.columnCount()):
                    w = widths[c] if c < occupied else fallback_w
                    widths[c] = w
                    if table.columnWidth(c) != w:
                        table.setColumnWidth(c, w)
                vheader = table.verticalHeader()
                if show_header:
                    vh_w = max(1, vheader.sizeHint().width())
                    vheader.setFixedWidth(vh_w)
                else:
                    vh_w = 0
                    if vheader.width() != 0 or vheader.minimumWidth() != 0 or vheader.maximumWidth() != 0:
                        vheader.setFixedWidth(0)
                row_h = table.verticalHeader().defaultSectionSize()
                total_w = max(1, vh_w + sum(widths) + 2 * frame)
                total_h = max(1, 2 * frame + self.model.rowCount() * row_h)
            else:
                widths = [table.columnWidth(c) + extra_col for c in range(self.model.columnCount())]
                vheader = table.verticalHeader()
                if vheader.width() != 0 or vheader.minimumWidth() != 0 or vheader.maximumWidth() != 0:
                    vheader.setFixedWidth(0)
                for c, width in enumerate(widths):
                    if table.columnWidth(c) != width:
                        table.setColumnWidth(c, width)
                hh = table.horizontalHeader().sizeHint().height() if show_header else 0
                rows = self.model.rowCount()
                total_w = max(1, sum(widths) + 2 * frame)
                total_h = max(1, hh + 2 * frame + rows * table.verticalHeader().defaultSectionSize())
            if (table.minimumWidth() != total_w or table.maximumWidth() != total_w
                    or table.minimumHeight() != total_h or table.maximumHeight() != total_h):
                table.setFixedSize(total_w, total_h)
            content_h = total_h
        else:
            self.card_view.set_font_metrics_options(self.font, self.line_extra_px, self.view_options.menubar_item_spacing)
            hint = self.card_view.sizeHint()
            cw, ch = max(1, hint.width()), max(1, hint.height())
            if (self.card_view.minimumWidth() != cw or self.card_view.maximumWidth() != cw
                    or self.card_view.minimumHeight() != ch or self.card_view.maximumHeight() != ch):
                self.card_view.setFixedSize(cw, ch)
            content_h = ch

        vert_pager_h = pager_size(page, self.font, orientation=Qt.Vertical).height()
        pager_orientation = Qt.Horizontal if (
            options.float_layout_mode == "horizontal" or content_h < vert_pager_h
        ) else Qt.Vertical
        self.pager.set_page(page, self.fg, self.font, orientation=pager_orientation)
        if self.installing_update:
            self.pager.hide()

        signature = (
            self.message_label.isHidden(),
            self.message_label.text(),
            self.hide_notice.isHidden(),
            self.hide_notice.text(),
            self.pager.isHidden(),
            self.pager.orientation,
            self.pager.minimumSize(),
            is_table,
            self.table.isHidden(),
            self.table.minimumSize(),
            self.card_view.isHidden(),
            self.card_view.minimumSize(),
            options.menubar_item_spacing,
        )
        if (signature == self._last_fit_signature
                and self.panel.size() == self.position_controller.full_geometry().size()):
            return
        self._last_fit_signature = signature
        # 固定表格尺寸后，嵌套布局的 sizeHint 仍可能缓存上一轮数据。
        # 同步重算布局再调整外框，避免浮窗大小慢一轮刷新。
        self.data_layout.invalidate()
        self.vbox.invalidate()
        self.vbox.activate()
        self.panel.adjustSize()
        self.position_controller.fit(self.panel.size())

    def _defer_fit(self):
        QTimer.singleShot(0, self.table, self._fit_to_contents)

    # ----- 数据 & 投影 -----
    def _show_message(self, msg: str, is_error: bool = False, *, kind=None):
        """显示顶部提示；is_error=True 时用红色字体，否则用前景色"""
        text = str(msg) if msg is not None else ""
        color = "#ff6666" if is_error else self.fg.name(QColor.HexRgb)
        self.message_label.setStyleSheet(f"color: {color}; padding: 2px 4px;")
        self.message_label.setText(text)
        self.message_label.setVisible(True)
        self._message_kind = kind
        self._defer_fit()
        self.presentation_changed.emit()

    def _clear_message(self):
        """清除顶部提示"""
        if self.message_label.isHidden() and not self.message_label.text() and self._message_kind is None:
            return
        self.message_label.setVisible(False)
        self.message_label.setText("")
        self._message_kind = None
        self.presentation_changed.emit()

    def get_taskbar_appearance(self):
        options = self.view_options
        color = (QColor("#FFFFFF" if is_dark_theme() else "#000000")
                 if options.taskbar_auto_color else _config_color(options.taskbar_color, self.fg))
        font = QFont(self.font)
        font.setPointSize(options.taskbar_font_size)
        return font, color, options.taskbar_opacity_pct, self.unicolor

    def set_taskbar_geometry(self, height, dpi):
        if self._taskbar_geometry != (height, dpi):
            self._taskbar_geometry = (height, dpi)
            self.taskbar_geometry_changed.emit()

    def taskbar_font_size_limit(self):
        scale = self.devicePixelRatioF()
        height, dpi = self._taskbar_geometry or (round(44 * scale), round(96 * scale))
        top, bottom = self.quotes.effective_metric_rows("taskbar")
        visual_rows = self.view_options.taskbar_visual_text_lines(top, bottom)
        return taskbar_font_point_limit(height, dpi, visual_rows)

    def get_menubar_appearance(self):
        options = self.view_options
        if options.menubar_auto_color:
            dark = self._menubar_dark_provider() if callable(self._menubar_dark_provider) else None
            if dark is None:
                dark = is_dark_theme()
            color = QColor("#FFFFFF" if dark else "#000000")
        else:
            color = _config_color(options.menubar_color, self.fg)
        font = QFont(self.font)
        font.setPointSize(options.menubar_font_size)
        return font, color

    def set_menubar_geometry(self, height, dpr):
        geometry = (int(height), round(float(dpr), 2))
        if self._menubar_geometry != geometry:
            self._menubar_geometry = geometry
            self.menubar_geometry_changed.emit()

    def menubar_font_size_limit(self):
        scale = max(1.0, float(self.devicePixelRatioF()))
        height, dpr = self._menubar_geometry or (round(22 * scale), scale)
        return menubar_font_point_limit(height, dpr, self.view_options.effective_menubar_lines)

    def _sync_taskbar_theme(self, *_args):
        if self.view_options.taskbar_auto_color or self.view_options.menubar_auto_color:
            self._sync_colors_to_views()
            if self.view_options.taskbar_auto_color:
                self.taskbar_options_changed.emit()
            if self.view_options.menubar_auto_color:
                self.menubar_options_changed.emit()
            self.presentation_changed.emit()

    @staticmethod
    def _merge_single_into_rows(new_metrics, prev_top, prev_bottom):
        new_metrics = normalize_visible_metrics(new_metrics)
        top_set, bottom_set = set(prev_top), set(prev_bottom)
        top = [m for m in new_metrics if m in top_set]
        bottom = [m for m in new_metrics if m in bottom_set]
        added = [m for m in new_metrics if m not in top_set and m not in bottom_set]
        if added:
            if top:
                bottom.extend(added)
            elif prev_bottom:
                bottom.extend(added)
            else:
                top.extend(added)
        if not prev_top and not prev_bottom and new_metrics:
            top, bottom = split_metric_ids(new_metrics)
        return new_metrics, top, bottom

    def set_view_options(self, **changes):
        previous = self.view_options
        old = previous.to_config()
        merged = {**old, **{key: value for key, value in changes.items() if key in old}}
        if "float_metric_direction" in changes:
            merged["taskbar_metric_direction"] = merged["float_metric_direction"]
        elif "taskbar_metric_direction" in changes:
            merged["float_metric_direction"] = merged["taskbar_metric_direction"]
        if ("float_metric_direction" in changes or "taskbar_metric_direction" in changes) and "float_dual_direction" not in changes:
            merged["float_dual_direction"] = "column" if merged["float_metric_direction"] == "row" else "row"
        if "float_top_metrics" in changes or "float_bottom_metrics" in changes:
            top, bottom = normalize_metric_rows(
                merged.get("float_top_metrics", []),
                merged.get("float_bottom_metrics", []),
            )
            merged["float_top_metrics"] = top
            merged["float_bottom_metrics"] = bottom
            self.visible_metrics = top + bottom
        float_metrics_or_lines_changed = any(
            key in changes for key in ("float_lines", "float_top_metrics", "float_bottom_metrics")
        )
        for prefix in ("taskbar", "menubar"):
            sync_key = f"{prefix}_sync_metrics"
            top_key, bot_key, single_key, lines_key = (
                f"{prefix}_top_metrics",
                f"{prefix}_bottom_metrics",
                f"{prefix}_metrics",
                f"{prefix}_lines",
            )
            if merged.get(sync_key) and (not old.get(sync_key) or float_metrics_or_lines_changed):
                merged[lines_key] = merged["float_lines"]
                merged[single_key] = list(self.visible_metrics)
                merged[top_key] = list(merged["float_top_metrics"])
                merged[bot_key] = list(merged["float_bottom_metrics"])
                continue
            if top_key in changes or bot_key in changes:
                top, bottom = normalize_metric_rows(merged.get(top_key, []), merged.get(bot_key, []))
                merged[top_key] = top
                merged[bot_key] = bottom
                if single_key not in changes:
                    merged[single_key] = top + bottom
            elif single_key in changes:
                new_m, top, bottom = self._merge_single_into_rows(
                    merged.get(single_key, []),
                    getattr(previous, top_key),
                    getattr(previous, bot_key),
                )
                merged[single_key] = new_m
                merged[top_key] = top
                merged[bot_key] = bottom
        options = ViewOptions.from_config(merged, metrics=self.visible_metrics)
        self._sync_chart_opacity(options)
        if options.to_config() == old and "float_top_metrics" not in changes and "float_bottom_metrics" not in changes:
            return
        if (old["taskbar_enabled"], old["taskbar_dual_open"], old["taskbar_drag_enable"]) != (
                options.taskbar_enabled, options.taskbar_dual_open, options.taskbar_drag_enable):
            self.position_controller.set_locating(False)
            if self._drag_pos is not None and (
                    old["taskbar_enabled"] != options.taskbar_enabled
                    or old["taskbar_dual_open"] != options.taskbar_dual_open
                    or (old["taskbar_drag_enable"] and not options.taskbar_drag_enable)):
                self.finish_drag(False)
        if (old["menubar_enabled"], old["menubar_dual_open"]) != (
                options.menubar_enabled, options.menubar_dual_open):
            self.position_controller.set_locating(False)
            if self._drag_pos is not None:
                self.finish_drag(False)
        self.view_options = options
        if self.float_blur_active and self.click_through:
            self.click_through = False
            self._sync_click_through()
            self.click_through_changed.emit(False)
        if (old["float_bg_blur"], old["float_blur_mode"]) != (
                options.float_bg_blur, options.float_blur_mode):
            self._apply_window_opacity()
            self.apply_style()
        if not old["taskbar_enabled"] and options.taskbar_enabled and not self.taskbar_preview_active:
            self.taskbar_screen = ""
        if taskbar_supported():
            if not options.taskbar_enabled:
                if old["taskbar_enabled"] or self.display_mode == "taskbar" or not options.menubar_enabled:
                    self.display_mode = "float"
                    self.taskbar_preview_active = False
            elif self.display_mode != "float" or (
                not old["taskbar_enabled"] or not old["taskbar_dual_open"] and options.taskbar_dual_open
            ):
                self.display_mode = "both" if options.taskbar_dual_open else "taskbar"
                if not old["taskbar_enabled"] and not self.widget_visible:
                    self.widget_visible = True
                    self.widget_visibility_changed.emit()
        elif menubar_supported():
            if not options.menubar_enabled:
                if old["menubar_enabled"] or self.display_mode == "menubar" or not options.taskbar_enabled:
                    self.display_mode = "float"
            elif self.display_mode != "float" or (
                not old["menubar_enabled"] or not old["menubar_dual_open"] and options.menubar_dual_open
            ):
                self.display_mode = "both" if options.menubar_dual_open else "menubar"
                if not old["menubar_enabled"] and not self.widget_visible:
                    self.widget_visible = True
                    self.widget_visibility_changed.emit()
        else:
            if not options.taskbar_enabled:
                self.display_mode = "float"
                self.taskbar_preview_active = False
        self._sync_float_headers()
        self.quotes.view_options_changed(previous)
        if old["menubar_item_spacing"] != options.menubar_item_spacing:
            self.card_view.set_font_metrics_options(self.font, self.line_extra_px, options.menubar_item_spacing)
            self._defer_fit()
        self.view_options_changed.emit()
        self.taskbar_options_changed.emit()
        self.menubar_options_changed.emit()
        self._notify_change()

    # ----- 应用设置 -----
    def set_watchlist(self, watchlist: dict):
        """整体替换自选列表（key -> {code, market, checked, cost, shares, name, type}）。"""
        updated = normalize_watchlist(watchlist, self.codes_list)
        if self.watchlist == updated and list(self.watchlist) == list(updated):
            return
        old = self.watchlist
        old_tracked = set(self.watchlist_tracked_codes) if self.watchlist_page_visible else set()
        self.watchlist = updated
        if list(old) == list(updated) and all(
                old[key].get("checked") == entry["checked"] and security_identity(old[key]) == security_identity(entry)
                for key, entry in updated.items()):
            self._notify_change()
            self.quotes.reproject()
            if self.watchlist_page_visible:
                was_active = self.timer.isActive()
                self.sync_refresh_timer()
                if was_active and set(self.watchlist_tracked_codes) - old_tracked:
                    self.quotes.refresh()
            return
        self.quotes.invalidate(reset_pages=True)
        self._notify_change()
        was_active = self.timer.isActive()
        self.sync_refresh_timer()
        if self.widget_visible:
            if was_active or not self.timer.isActive():
                self.quotes.refresh()
        elif was_active and self.timer.isActive():
            self.quotes.refresh()
        elif not self.checked_codes and not self.timer.isActive():
            self.quotes.accept_result((True, {}, None))

    def set_codes_list(self, codes_list: dict):
        """替换代码表，并用新代码表补齐自选项元数据。"""
        if self.codes_list == (codes_list or {}):
            return
        self.codes_list = codes_list or {}
        before = self.watchlist
        self.watchlist = normalize_watchlist(before, self.codes_list)
        if before != self.watchlist:
            self.quotes.metadata_changed(before)

    def _set_display_option(self, attr, value):
        if getattr(self, attr) == value:
            return
        setattr(self, attr, value)
        self._notify_change()
        self.quotes.reproject()
        self.display_flags_changed.emit()

    def set_type_visible(self, visible: bool):
        self._set_display_option("type_visible", bool(visible))

    def set_code_visible(self, visible: bool):
        self._set_display_option("code_visible", bool(visible))

    def set_visible_metrics(self, metric_ids):
        """一次性应用指标的显示状态和顺序。"""
        normalized = normalize_visible_metrics(metric_ids)
        if normalized == self.visible_metrics:
            return
        self.visible_metrics = normalized
        _, top, bottom = self._merge_single_into_rows(
            normalized,
            self.view_options.float_top_metrics,
            self.view_options.float_bottom_metrics,
        )
        self.view_options.float_top_metrics = top
        self.view_options.float_bottom_metrics = bottom
        if self.view_options.taskbar_sync_metrics:
            self.view_options.taskbar_lines = self.view_options.float_lines
            self.view_options.taskbar_metrics = list(normalized)
            self.view_options.taskbar_top_metrics = list(top)
            self.view_options.taskbar_bottom_metrics = list(bottom)
        if self.view_options.menubar_sync_metrics:
            self.view_options.menubar_lines = self.view_options.float_lines
            self.view_options.menubar_metrics = list(normalized)
            self.view_options.menubar_top_metrics = list(top)
            self.view_options.menubar_bottom_metrics = list(bottom)
        self.quotes.metrics_changed()
        self._notify_change()
        self.quotes.refresh()
        self.display_flags_changed.emit()

    def set_metric_visible(self, metric_id: str, visible: bool):
        metric_id = str(metric_id or "")
        if metric_id not in METRIC_BY_ID:
            return
        updated = list(self.visible_metrics)
        if visible:
            if metric_id in updated:
                return
            updated.append(metric_id)
        else:
            if metric_id not in updated:
                return
            updated.remove(metric_id)
        self.set_visible_metrics(updated)

    def set_name_length(self, name_len: int):
        # -1 全部显示, 0 不显示, >0 显示前 N 个字
        if name_len == -1 or name_len >= 0:
            self._set_display_option("name_length", name_len)

    def set_unit_mode(self, mode: str):
        """设置成交量/成交额单位模式：cn=中文, en=英文, auto=自动。"""
        mode = str(mode or "").strip().lower()
        if mode in ("cn", "en", "auto"):
            self._set_display_option("unit_mode", mode)

    def set_header_visible(self, vis: bool):
        self.header_visible = bool(vis)
        self._sync_float_headers()
        self._notify_change()
        self._defer_fit()
        self.display_flags_changed.emit()

    def set_grid_visible(self, vis: bool):
        self.grid_visible = bool(vis)
        self.apply_style()
        self._notify_change()
        self.display_flags_changed.emit()

    def set_refresh_interval(self, seconds: int):
        try:
            seconds = max(1, int(seconds))
        except Exception:
            log_error("刷新间隔无效")
            return
        self.refresh_seconds = seconds
        if self.timer is not None:
            self.timer.setInterval(seconds * 1000)
        self._notify_change()


    def set_hide_options(self, *, hide_enabled=None, scheduled_hide_enabled=None, scheduled_hide_times=None,
                         auto_hide_enabled=None):
        if hide_enabled is not None:
            self.hide_enabled = bool(hide_enabled)
        elif scheduled_hide_enabled or auto_hide_enabled:
            # 保持旧调用方启用单项隐藏时即可生效的行为。
            self.hide_enabled = True
        if scheduled_hide_enabled is not None:
            self.scheduled_hide_enabled = bool(scheduled_hide_enabled)
        if scheduled_hide_times is not None:
            self.scheduled_hide_times = normalize_hide_times(scheduled_hide_times)
        if auto_hide_enabled is not None:
            self.auto_hide_enabled = bool(auto_hide_enabled)
        self.hide_controller.configure()
        self.hide_options_changed.emit()
        self._notify_change()

    def set_fg_color(self, c: QColor):
        if isinstance(c, QColor) and c.isValid():
            self.fg = QColor(c)
            self._sync_colors_to_views()
            self.apply_style()
            self._notify_change()

    def set_bg_rgb_keep_alpha(self, c: QColor):
        if isinstance(c, QColor) and c.isValid():
            c2 = QColor(c)
            c2.setAlpha(self.bg.alpha())
            self.bg = c2
            self.apply_style()
            self._notify_change()

    @property
    def bg_alpha_pct(self):
        return round(self.bg.alpha() / 2.55)

    @property
    def float_blur_active(self) -> bool:
        return bool(self.view_options.float_bg_blur and background_blur_supported())

    @property
    def chart_blur_active(self) -> bool:
        return bool(self.view_options.chart_bg_blur and background_blur_supported())

    def _float_corner_radius(self) -> int:
        if sys.platform == "win32" and self.float_blur_active:
            return 0
        if macos_liquid_glass_supported() and self.float_blur_active and self.view_options.float_blur_mode == "glass":
            return 8
        return 5

    def _sync_background_blur(self):
        collapsed = hasattr(self, "position_controller") and self.position_controller.collapsed
        active = self.float_blur_active and not collapsed
        tint = (self.bg.red(), self.bg.green(), self.bg.blue(), self.bg.alpha())
        apply_background_blur(
            self,
            active,
            corner_radius=self._float_corner_radius(),
            dark=self.bg.lightness() < 128,
            tint=tint,
            material=self.view_options.float_blur_mode,
        )

    def _sync_chart_opacity(self, options):
        if options.chart_sync_opacity:
            options.chart_bg_blur = options.float_bg_blur
            options.chart_blur_mode = options.float_blur_mode
            options.chart_bg_alpha_pct = self.bg_alpha_pct
            options.chart_opacity_pct = self.opacity_pct

    def set_bg_alpha_percent(self, percent: int):
        p = max(MIN_BG_ALPHA_PCT, min(100, int(percent)))
        self.bg.setAlpha(int(round(p*2.55)))
        self._sync_chart_opacity(self.view_options)
        self.apply_style()
        self._notify_change()

    def set_window_opacity_percent(self, percent: int):
        self.opacity_pct = max(MIN_OPACITY_PCT, min(100, int(percent)))
        self._sync_chart_opacity(self.view_options)
        self._apply_window_opacity()
        self._defer_fit()
        self._notify_change()

    def _apply_window_opacity(self):
        if opacity_supported():
            locating_float = self.position_controller.location_surface == "float"
            opacity = 1.0 if (locating_float or self.float_blur_active) else self.opacity_pct / 100.0
            self.setWindowOpacity(opacity)

    def set_font_size(self, pt: int):
        pt = max(MIN_FONT_PT, min(MAX_FONT_PT, int(pt)))
        self.font.setPointSize(pt)
        self.k_delegate.set_point_size(pt)
        self.card_k_delegate.set_point_size(pt)
        self.apply_style()
        self._notify_change()
        self.table.viewport().update()
        self.card_view.update()
        self._defer_fit()

    def set_font_family(self, family: str):
        if family and family != self.font.family():
            self.font.setFamily(family)
            self.apply_style()
            self._notify_change()

    def set_line_extra(self, px: int):
        self.line_extra_px = max(0, int(px))
        self.apply_style()
        self._defer_fit()
        self._notify_change()

    def _set_direction_color(self, attr: str, color: QColor):
        if not isinstance(color, QColor) or not color.isValid():
            return
        setattr(self, attr, QColor(color))
        self._sync_colors_to_views()
        self._notify_change()

    def set_up_color(self, color: QColor):
        self._set_direction_color("up_color", color)

    def set_down_color(self, color: QColor):
        self._set_direction_color("down_color", color)

    def set_neutral_color(self, color: QColor):
        self._set_direction_color("neutral_color", color)

    def set_unicolor(self, enabled: bool):
        enabled = bool(enabled)
        if self.unicolor == enabled:
            return
        self.unicolor = enabled
        self._sync_colors_to_views()
        self.apply_style()
        self._notify_change()
        self._defer_fit()
        self.display_flags_changed.emit()

    def toggle_unicolor(self):
        self.set_unicolor(not self.unicolor)

    def open_settings(self):
        if callable(self._open_settings_cb):
            self._open_settings_cb()

    def step_page(self, delta: int):
        if not self.widget_visible:
            return
        if self.isVisible() and not self.position_controller.collapsed:
            self.quotes.change_page("float", delta)
        if self.taskbar_visible:
            self.quotes.change_page("taskbar", delta)
        if self.menubar_visible:
            self.quotes.change_page("menubar", delta)

    # ----- 鼠标穿透 / 浮窗置顶 / 强制置顶 / 快捷键开关 -----
    def set_display_mode(self, mode, *, taskbar_screen=None):
        if mode not in ("float", "taskbar", "menubar", "both"):
            return
        self.position_controller.set_locating(False)
        if mode == "taskbar":
            if not taskbar_supported() or not self.view_options.taskbar_enabled:
                mode = "float"
        elif mode == "menubar":
            if not menubar_supported() or not self.view_options.menubar_enabled:
                mode = "float"
        elif mode == "both":
            if taskbar_supported():
                if not self.view_options.taskbar_enabled:
                    mode = "float"
            elif menubar_supported():
                if not self.view_options.menubar_enabled:
                    mode = "float"
            else:
                mode = "float"
        if mode != self.display_mode and self._drag_pos is not None:
            self.finish_drag(False)
        if taskbar_screen is not None:
            self.taskbar_screen = taskbar_screen
        elif self.display_mode == "float" and mode != "float":
            self.taskbar_screen = ""
        if mode == self.display_mode:
            self.set_widget_visible(True)
            return
        self.display_mode = mode
        if mode != "float":
            if taskbar_supported():
                self.view_options.taskbar_dual_open = mode == "both"
            elif menubar_supported():
                self.view_options.menubar_dual_open = mode == "both"
        was_hidden = not self.widget_visible
        self.widget_visible = True
        if was_hidden:
            self.widget_visibility_changed.emit()
        self.sync_refresh_timer()
        self.taskbar_options_changed.emit()
        self.menubar_options_changed.emit()
        self._notify_change()

    @property
    def taskbar_visible(self):
        return self.widget_visible and self._taskbar_visibility_provider() and (
            self.display_mode != "float" or self.taskbar_preview_active)

    @property
    def menubar_visible(self):
        return self.widget_visible and self._menubar_visibility_provider() and self.display_mode != "float"

    def sync_refresh_timer(self):
        float_visible = self.isVisible() and not self.position_controller.collapsed
        watchlist_polling = self._watchlist_page_visible and bool(self.watchlist_tracked_codes)
        if float_visible or self.taskbar_visible or self.menubar_visible or self.history.chart_visible or watchlist_polling:
            if not self.timer.isActive():
                self.timer.start()
                self.quotes.refresh()
        else:
            self.timer.stop()
        self.quotes.sync_page_timers()

    def set_position_options(self, *, boundary_check_enabled=None, edge_hide_enabled=None):
        boundary = self.boundary_check_enabled if boundary_check_enabled is None else bool(boundary_check_enabled)
        edge_hide = self.edge_hide_enabled if edge_hide_enabled is None else bool(edge_hide_enabled)
        edge_hide = edge_hide_supported() and (not boundary_check_supported() or boundary) and edge_hide
        if (boundary, edge_hide) == (self.boundary_check_enabled, self.edge_hide_enabled):
            return
        self.boundary_check_enabled, self.edge_hide_enabled = boundary, edge_hide
        self.position_controller.recheck()
        self.position_options_changed.emit()
        self._notify_change()

    def set_click_through(self, enable: bool):
        enable = bool(enable)
        if self.click_through == enable:
            return
        if enable and self._drag_pos is not None:
            self.finish_drag(False)
        self.click_through = enable
        if enable and self.view_options.float_bg_blur:
            self.view_options.float_bg_blur = False
            self._sync_chart_opacity(self.view_options)
            self._apply_window_opacity()
            self.apply_style()
            self.view_options_changed.emit()
        self._sync_click_through()
        self._ensure_on_top()
        self.click_through_changed.emit(self.click_through)
        self._notify_change()

    def toggle_click_through(self):
        self.set_click_through(not self.click_through)

    def _float_click_through(self):
        return self.click_through and self.position_controller.location_surface != "float"

    def _sync_click_through(self):
        self._apply_window_options()
        apply_click_through(self, self._float_click_through())

    def _apply_window_options(self):
        flags = self.windowFlags()
        through = self._float_click_through()
        for flag, enabled in ((Qt.WindowStaysOnTopHint, self.float_on_top),
                              (Qt.WindowTransparentForInput, (is_x11() or is_cocoa()) and through)):
            flags = flags | flag if enabled else flags & ~flag
        if flags == self.windowFlags():
            return
        visible = self.isVisible()
        geometry = self.geometry()
        show_without_activating = self.testAttribute(Qt.WA_ShowWithoutActivating)
        # Qt 修改窗口标志会暂时隐藏窗口；这不是用户隐藏，不能联动任务栏或隐藏倒计时。
        self._updating_topmost = True
        try:
            self.setWindowFlags(flags)
            self.setGeometry(geometry)
            if visible:
                self.setAttribute(Qt.WA_ShowWithoutActivating, True)
                self.show()
                if (is_x11() or is_cocoa()) and through:
                    apply_click_through(self, True)
                self._sync_background_blur()
        finally:
            self.setAttribute(Qt.WA_ShowWithoutActivating, show_without_activating)
            self._updating_topmost = False

    def set_float_on_top(self, enabled: bool):
        enabled = bool(enabled)
        if self.float_on_top == enabled:
            return
        self.float_on_top = enabled
        if not enabled:
            self.force_top = False
            self._keep_top_timer.stop()
        self._apply_window_options()
        self.topmost_changed.emit()
        self._notify_change()

    def set_force_top(self, enabled: bool):
        enabled = bool(enabled)
        if not self.float_on_top or not force_top_supported():
            # 仅 Windows 支持强制置顶,其余平台忽略该开关
            enabled = False
        if self.force_top == enabled:
            return
        self.force_top = enabled
        if self.force_top:
            if self.isVisible() and self._keep_top_timer and not self._keep_top_timer.isActive():
                self._keep_top_timer.start()
            self._ensure_on_top()
        else:
            if self._keep_top_timer and self._keep_top_timer.isActive():
                self._keep_top_timer.stop()
        self.topmost_changed.emit()
        self._notify_change()

    def _set_hotkey_option(self, attr: str, value, *, register: bool = True) -> HotkeyResult:
        """保留用户设置；注册失败仍允许修改，并单独记录每个快捷键的生效状态。"""
        old = getattr(self, attr)
        key = attr.removesuffix("_enabled")
        if value == old and self.hotkey_results.get(key, HotkeyResult(True)):
            return HotkeyResult(True)
        setattr(self, attr, value)
        if register:
            self._register_current()
        if value != old:
            self._notify_change()
        return self.hotkey_results.get(key, HotkeyResult(True)) if register else HotkeyResult(True)

    def set_hotkey_enabled(self, enabled: bool, *, key="hotkey") -> HotkeyResult:
        return self._set_hotkey_option(key + "_enabled", bool(enabled))

    def set_click_through_hotkey_enabled(self, enabled: bool) -> HotkeyResult:
        return self.set_hotkey_enabled(enabled, key="hotkey_click_through")

    def update_hotkey(self, new_hotkey: str, *, key="hotkey") -> HotkeyResult:
        return self._set_hotkey_option(
            key, new_hotkey.strip(), register=getattr(self, key + "_enabled"),
        )

    def update_click_through_hotkey(self, new_hotkey: str) -> HotkeyResult:
        return self.update_hotkey(new_hotkey, key="hotkey_click_through")

    @property
    def chart_shortcut_results(self) -> dict[str, HotkeyResult]:
        _, results = resolve_chart_shortcuts(
            self.view_options.chart_shortcuts,
            self.view_options.chart_shortcuts_enabled,
        )
        return results

    def set_chart_shortcut_enabled(self, action: str, enabled: bool) -> HotkeyResult:
        if action not in CHART_SHORTCUT_DEFAULTS:
            return HotkeyResult(False, "invalid")
        updated = dict(self.view_options.chart_shortcuts_enabled)
        updated[action] = bool(enabled)
        self.set_view_options(chart_shortcuts_enabled=updated)
        return self.chart_shortcut_results.get(action, HotkeyResult(True))

    def update_chart_shortcut(self, action: str, sequence: str) -> HotkeyResult:
        if action not in CHART_SHORTCUT_DEFAULTS:
            return HotkeyResult(False, "invalid")
        updated = dict(self.view_options.chart_shortcuts)
        updated[action] = sequence.strip()
        self.set_view_options(chart_shortcuts=updated)
        return self.chart_shortcut_results.get(action, HotkeyResult(True))

    # ----- 交互 -----
    def contextMenuEvent(self, event):
        if self._drag_pos is not None:
            self.finish_drag(False)
        pos = event.globalPos()
        event.accept()
        if sys.platform == "win32":
            # 先退出 Windows 右键消息分发，再创建弹窗，避免嵌套事件循环。
            QTimer.singleShot(0, self, lambda: self.show_context_menu(pos) if self.isVisible() else None)
        else:
            self.show_context_menu(pos)

    def build_context_menu(self, surface="float"):
        return build_quote_menu(self, surface)

    def get_float_metric_rows(self) -> tuple[list[str], list[str]]:
        return self.view_options.float_metric_rows(self.visible_metrics)

    def get_taskbar_metric_rows(self) -> tuple[list[str], list[str]]:
        return self.view_options.taskbar_metric_rows(self.visible_metrics)

    def get_menubar_metric_rows(self) -> tuple[list[str], list[str]]:
        return self.view_options.menubar_metric_rows(self.visible_metrics)

    def get_surface_metrics(self, surface):
        if surface == "float":
            top, bottom = self.get_float_metric_rows()
            return top + bottom
        if surface == "menubar":
            top, bottom = self.get_menubar_metric_rows()
            return top + bottom
        top, bottom = self.get_taskbar_metric_rows()
        return top + bottom

    def set_surface_metric_visible(self, surface, metric_id, visible):
        if surface == "float":
            if self.view_options.float_lines == 2:
                top = list(self.view_options.float_top_metrics)
                bottom = list(self.view_options.float_bottom_metrics)
                if visible:
                    if metric_id not in top and metric_id not in bottom:
                        (bottom if top else top).append(metric_id)
                else:
                    if metric_id in top:
                        top.remove(metric_id)
                    if metric_id in bottom:
                        bottom.remove(metric_id)
                self.set_view_options(float_top_metrics=top, float_bottom_metrics=bottom)
            else:
                self.set_metric_visible(metric_id, visible)
            return
        prefix = "menubar" if surface == "menubar" else "taskbar"
        if getattr(self.view_options, f"{prefix}_sync_metrics"):
            self.set_surface_metric_visible("float", metric_id, visible)
            return
        if getattr(self.view_options, f"{prefix}_lines") == 2:
            top = list(getattr(self.view_options, f"{prefix}_top_metrics"))
            bottom = list(getattr(self.view_options, f"{prefix}_bottom_metrics"))
            if visible:
                if metric_id not in top and metric_id not in bottom:
                    (bottom if top else top).append(metric_id)
            else:
                if metric_id in top:
                    top.remove(metric_id)
                if metric_id in bottom:
                    bottom.remove(metric_id)
            self.set_view_options(**{f"{prefix}_top_metrics": top, f"{prefix}_bottom_metrics": bottom})
        else:
            metrics = list(getattr(self.view_options, f"{prefix}_metrics"))
            if visible and metric_id not in metrics:
                metrics.append(metric_id)
            elif not visible and metric_id in metrics:
                metrics.remove(metric_id)
            self.set_view_options(**{f"{prefix}_metrics": metrics})

    def show_context_menu(self, global_pos, surface="float"):
        active = getattr(self, "_context_menu", None)
        if active is not None:
            active.close()
        menu = self.build_context_menu(surface)
        self._context_menu = menu

        def cleanup():
            if self._context_menu is menu:
                self._context_menu = None
            menu.deleteLater()

        menu.aboutToHide.connect(cleanup)
        try:
            menu.popup(global_pos)
        except Exception:
            cleanup()
            raise

    def closeEvent(self, event):
        # 接受关闭事件，让 Qt 退出时能继续关闭其他窗口。
        event.accept()
        self.hide_widget()

    def showEvent(self, event):
        super().showEvent(event)
        set_macos_window_resizable(self, False)
        if not self._updating_topmost and self.display_mode not in ("taskbar", "menubar") and not self.widget_visible:
            self.widget_visible = True
            self.widget_visibility_changed.emit()
        self.quotes.sync_page_timers()
        self.sync_refresh_timer()
        self.history.schedule_history_refresh()
        if self.force_top and self._keep_top_timer and not self._keep_top_timer.isActive():
            self._keep_top_timer.start()
        apply_click_through(self, self._float_click_through())
        self._sync_background_blur()
        if is_cocoa() and self.float_blur_active:
            QTimer.singleShot(0, self, lambda: self._sync_background_blur() if self.isVisible() else None)
        if (is_x11() or is_cocoa()) and self._float_click_through():
            # showEvent 先于原生映射 / 重建，呼出时在映射完成后恢复输入区域。
            QTimer.singleShot(0, self, lambda: apply_click_through(self, self._float_click_through()))
        self._defer_fit()
        self._ensure_on_top()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if is_cocoa() and self.float_blur_active:
            self._sync_background_blur()

    def hideEvent(self, event):
        super().hideEvent(event)
        if self._updating_topmost:
            return
        if (menu := getattr(self, "_context_menu", None)) is not None and menu.isVisible():
            menu.close()
        if self.position_controller.location_surface == "float":
            self.position_controller.set_locating(False)
        if self.display_mode not in ("taskbar", "menubar") and self.widget_visible and not self.taskbar_preview_active:
            self.widget_visible = False
            self.widget_visibility_changed.emit()
        self.sync_refresh_timer()
        if self._keep_top_timer and self._keep_top_timer.isActive():
            self._keep_top_timer.stop()

    def _ensure_on_top(self):
        if not self.float_on_top or not self.force_top or not self.isVisible():
            return
        try:
            aw = QApplication.activeWindow()
            popup = QApplication.activePopupWidget()
            if aw is not None and aw is not self and not self.isAncestorOf(aw):
                return
            if popup is not None and popup is not self and not self.isAncestorOf(popup):
                return
        except Exception:
            log_error("窗口置顶状态检查失败")
        ensure_topmost(self)

    def _toggle_bar_mode(self):
        if menubar_supported():
            self.set_view_options(menubar_enabled=not self.view_options.menubar_enabled)
        elif taskbar_supported():
            self.set_view_options(taskbar_enabled=not self.view_options.taskbar_enabled)

    def _register_current(self) -> HotkeyResult:
        """分别注册已启用的快捷键，并保留各自的注册结果。"""
        self._hotkeys.unregister_all()
        self.hotkey_results = {}
        actions = {
            "hotkey": self.hotkey_triggered.emit,
            "hotkey_click_through": self.click_through_hotkey_triggered.emit,
            "hotkey_unicolor": self.toggle_unicolor,
            "hotkey_prev_page": lambda: self.step_page(-1),
            "hotkey_next_page": lambda: self.step_page(1),
            "hotkey_taskbar": self._toggle_bar_mode,
            "hotkey_chart_close": self.history.toggle_chart,
            "hotkey_chart_pin": self.history.toggle_popup_pin,
            "hotkey_market_overview": self.history.open_market_overview,
            "hotkey_settings": self.open_settings,
        }
        supported = hotkeys_supported()
        for key, action in actions.items():
            if not getattr(self, key + "_enabled"):
                continue
            if (not supported or key == "hotkey_taskbar" and not bar_mode_supported()
                    or key == "hotkey_click_through" and not click_through_supported()):
                self.hotkey_results[key] = HotkeyResult(False, "unsupported")
            else:
                self.hotkey_results[key] = self._hotkeys.register(getattr(self, key), action)
        for result in self.hotkey_results.values():
            if not result:
                return result
        return HotkeyResult(True)

    def set_widget_visible(self, visible):
        """Visibility belongs to the widget, independently of its display location."""
        visible = bool(visible)
        self.position_controller.set_locating(False)
        if visible == self.widget_visible:
            return
        if not visible and self._drag_pos is not None:
            self.finish_drag(False)
        self.widget_visible = visible
        if visible and self.display_mode not in ("taskbar", "menubar"):
            self.show()
            self.raise_()
            self.activateWindow()
            self.setFocus(Qt.ActiveWindowFocusReason)
        elif not visible:
            self.hide()
        self.widget_visibility_changed.emit()
        self.sync_refresh_timer()
        self._notify_change()

    def hide_widget(self):
        self.set_widget_visible(False)

    def toggle_win(self):
        self.set_widget_visible(not self.widget_visible)
