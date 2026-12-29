"""Floating chart popup and bounded asynchronous history request lifecycle."""

from dataclasses import replace
import sys
import threading
import time
from typing import NamedTuple

from PySide6.QtCore import (
    QEvent, QKeyCombination, QObject, QPoint, QRect, QRectF, QSize, Qt, QTimer, QSignalBlocker, Signal,
)
from PySide6.QtGui import (
    QColor, QContextMenuEvent, QCursor, QFont, QFontInfo, QFontMetrics,
    QKeySequence, QPainter, QPalette, QShortcut,
)
from PySide6.QtWidgets import (
    QApplication, QAbstractButton, QButtonGroup, QDialog, QMenu, QToolTip, QWidget,
)
from shiboken6 import isValid

from stockwidget.core.candles import CANDLE_VIEWS
from stockwidget.core.quote_presentation import (
    MARKET_OVERVIEW_QUOTES, MARKET_TURNOVER_INDICES, is_cn_index, previous_turnover,
)
from stockwidget.core.view_options import CHART_SHORTCUT_DEFAULTS
from stockwidget.core.watchlist import security_identity
from stockwidget.core.window_rules import adjacent_popup_position, best_screen
from stockwidget.core.config_store import history_cache_dir
from stockwidget.data.bar_cache import BarCache
from stockwidget.data.bars import MA_PERIODS, BarResult, HistorySeries, history_day, merge_quote, mini_trend_points, quote_moving_average, quote_volume_ratio, select_bars, trading_date
from stockwidget.diagnostics import log_error
from stockwidget.platform.capabilities import (
    effective_blur_bg_alpha,
    is_cocoa,
    is_wayland,
    macos_liquid_glass_supported,
)
from stockwidget.platform.hotkeys import HotkeyResult
from stockwidget.platform.macos_overlay import MacosSurfaceOverlay
from stockwidget.platform.window import (
    apply_background_blur,
    set_macos_cursor,
    set_macos_window_resizable,
    set_windows_arrow_cursor,
)
from stockwidget.ui.controls.history_chart import (
    CROSSHAIR_BADGE_RADIUS, MA_COLORS, render_crosshair_badge_image,
)
from stockwidget.ui.controls.history_details import QuoteExtendedOverlay
from stockwidget.ui.generated.ui_history import Ui_HistoryDialog
from stockwidget.ui.controls.style import (
    apply_history_theme, details_icon, history_warning_icon, is_dark_theme, market_overview_icon,
    navigation_arrow_icon, order_book_icon, pin_icon, theme_palette, volume_icon,
)
from stockwidget.ui.menus import build_history_menu


_RECENT_DAILY_LIMIT = 6
_KEYPAD_MIRROR_KEYS = frozenset({
    Qt.Key_0, Qt.Key_1, Qt.Key_2, Qt.Key_3, Qt.Key_4,
    Qt.Key_5, Qt.Key_6, Qt.Key_7, Qt.Key_8, Qt.Key_9,
    Qt.Key_Left, Qt.Key_Right, Qt.Key_Up, Qt.Key_Down,
    Qt.Key_Home, Qt.Key_End, Qt.Key_PageUp, Qt.Key_PageDown,
    Qt.Key_Plus, Qt.Key_Minus, Qt.Key_Asterisk, Qt.Key_Slash, Qt.Key_Period,
})


def normalize_chart_shortcut(sequence: str) -> tuple[QKeySequence | None, str]:
    """Parse and canonicalize a single-stroke in-window chart shortcut."""
    text = sequence.strip() if isinstance(sequence, str) else ""
    if not text:
        return None, ""
    parsed = QKeySequence.fromString(text, QKeySequence.PortableText)
    if parsed.count() != 1:
        return None, ""
    combo = parsed[0]
    if combo.key() == Qt.Key_unknown:
        return None, ""
    normalized = QKeySequence(QKeyCombination(combo.keyboardModifiers() & ~Qt.KeypadModifier, combo.key()))
    portable = normalized.toString(QKeySequence.PortableText)
    if not portable:
        return None, ""
    return normalized, portable


def resolve_chart_shortcuts(shortcuts: dict[str, str], enabled_map: dict[str, bool]):
    """Validate enabled chart popup shortcuts; return (active_sequences, results)."""
    active: dict[str, list[QKeySequence]] = {}
    results: dict[str, HotkeyResult] = {}
    claimed: set[str] = set()
    for action in CHART_SHORTCUT_DEFAULTS:
        if not enabled_map.get(action, True):
            continue
        seq, portable = normalize_chart_shortcut(shortcuts.get(action, ""))
        if seq is None:
            results[action] = HotkeyResult(False, "invalid")
            continue
        if portable in claimed:
            results[action] = HotkeyResult(False, "conflict")
            continue
        claimed.add(portable)
        results[action] = HotkeyResult(True)
        keys = [seq]
        combo = seq[0]
        if combo.key() in _KEYPAD_MIRROR_KEYS:
            keys.append(QKeySequence(QKeyCombination(combo.keyboardModifiers() | Qt.KeypadModifier, combo.key())))
        active[action] = keys
    return active, results


class _ChartGesture(NamedTuple):
    edges: Qt.Edges
    start: QPoint
    original: QRect
    inspect: bool


class HistoryDialog(QDialog):
    view_changed = Signal()
    dismissed = Signal()
    hide_quotes_requested = Signal()
    size_changed = Signal(object)
    position_changed = Signal(object)
    options_changed = Signal(object)
    instrument_changed = Signal(int)
    overview_toggled = Signal(bool)
    gesture_finished = Signal()

    def __init__(self, parent):
        super().__init__(parent, Qt.Tool | Qt.FramelessWindowHint | Qt.NoDropShadowWindowHint)
        self.display_mode = "popup"
        self._restoring = False
        self._has_shown = False
        self._saved_size = None
        self._preferred_size = None
        self._gesture = None
        self._drag_started = False
        self._last_press_on_button = False
        self._pressed_on_quote_header = False
        self._pressed_outside_details = False
        self._outside_grab = False
        self._context_menu = None
        self._native_resize_cursor = False
        self._book_enabled = False
        self._fx_mode = False
        self._details_enabled = False
        self._breadth_mode = False
        self._overview_mode = False
        self._average_enabled = True
        self._bg_blur = False
        self._bg_dark = True
        self._bg_tint = None
        self._blur_mode = "glass"
        self._theme_palette = None
        self._limits_bounds = None
        self._readout_layout_key = None
        self._shortcuts: dict[str, QShortcut] = {}
        self._shortcut_signature = None
        self.setMouseTracking(True)
        self.setAttribute(Qt.WA_TranslucentBackground, True)
        self.setAttribute(Qt.WA_MacAlwaysShowToolWindow, True)
        self.setModal(False)
        self.ui = Ui_HistoryDialog()
        self.ui.setupUi(self)
        for name in ("title_row", "title", "volume_button", "order_book_button", "details_button",
                     "overview_button", "pin_button", "close_button",
                     "quote_header", "chart", "market_overview", "order_book", "status"):
            setattr(self, name, getattr(self.ui, name))
        self.extended_details = QuoteExtendedOverlay(self)
        self._surface_overlay = MacosSurfaceOverlay(self)
        for name, direction in (("previous", -1), ("next", 1)):
            button = getattr(self.ui, f"btn_{name}")
            button.setIconSize(QSize(12, 12))
            button.clicked.connect(lambda checked=False, direction=direction: self.instrument_changed.emit(direction))
        for button in (self.volume_button, self.order_book_button, self.details_button,
                       self.overview_button, self.pin_button):
            button.setIconSize(QSize(14, 14))
        self._set_navigation_icons()
        self.overview_button.toggled.connect(self._overview_changed)
        self.pin_button.toggled.connect(self._pin_changed)
        self.chart.flat = self.order_book.flat = self.market_overview.flat = self.quote_header.flat = True
        self.chart.readout_changed.connect(self._update_readout)
        self.chart.readout_layout_changed.connect(self._sync_readout_height)
        self._title_text = self._status_text = ""
        for period in MA_PERIODS:
            getattr(self.ui, f"cb_ma{period}").set_subtext("—")
        self._sync_fixed_row_heights()
        self.quote_header.hide()
        self.market_overview.hide()
        self.order_book.hide()
        self.ui.ma_row.hide()
        self.status.hide()
        self.status.setIconSize(QSize(16, 16))
        self.status.clicked.connect(self._show_status)
        self._sync_readout_height()
        self.view_group = QButtonGroup(self)
        self._view = "intraday"
        self.view_buttons = {view: getattr(self.ui, f"btn_{view}") for view in ("intraday", "five_day", *CANDLE_VIEWS)}
        for button in self.view_buttons.values():
            self.view_group.addButton(button)
            button.setFixedWidth(button.fontMetrics().horizontalAdvance(button.text()) + 12)
        self.view_group.buttonToggled.connect(self._view_changed)
        self.close_button.clicked.connect(self.close)
        for control, key in ((self.order_book_button, "chart_order_book_enabled"),
                             (self.details_button, "chart_details_enabled"),
                             (self.volume_button, "chart_volume_enabled")):
            control.toggled.connect(lambda checked, key=key: self.options_changed.emit({key: checked}))
        self._sync_top_buttons()
        for period in MA_PERIODS:
            getattr(self.ui, f"cb_ma{period}").toggled.connect(self._ma_changed)
        self.setWindowOpacity(.92)
        self._save_timer = QTimer(self)
        self._save_timer.setSingleShot(True)
        self._save_timer.setInterval(200)
        self._save_timer.timeout.connect(self.save_size)
        self._dismissed_by_deactivate = False

    @property
    def average_enabled(self) -> bool:
        return self._average_enabled

    def set_average_enabled(self, enabled: bool):
        self.options_changed.emit({"chart_average_enabled": bool(enabled)})

    @property
    def details_enabled(self) -> bool:
        return self._details_enabled

    @property
    def extended_details_visible(self) -> bool:
        return self.extended_details.isVisible()

    def set_extended_details_visible(self, visible: bool):
        show = (bool(visible) and self._details_enabled and not self._overview_mode
                and not self._fx_mode and not self.quote_header.isHidden())
        self.quote_header.set_expanded(show)
        if show:
            self._position_extended_details()
            self.extended_details.show()
            self.extended_details.raise_()
            self.sync_extended_details_overlay()
        else:
            self.extended_details.hide()
            self._surface_overlay.clear_group("details")

    def toggle_extended_details(self):
        self.set_extended_details_visible(not self.extended_details.isVisible())

    def _position_extended_details(self):
        if not self._details_enabled or self._overview_mode or self.quote_header.isHidden():
            return
        header_rect = self.quote_header.geometry()
        header_w = max(1, header_rect.width())
        self.extended_details.set_exclude_ohl(self.quote_header.shows_ohl_column(header_w))
        metrics_box = self.quote_header.metrics_rect(header_w, header_rect.height())
        margins = self.layout().contentsMargins() if self.layout() else None
        left_margin = margins.left() if margins is not None else 8
        right_margin = margins.right() if margins is not None else 8
        bottom_margin = margins.bottom() if margins is not None else 8
        max_w = max(1, self.width() - left_margin - right_margin)
        width = min(max(1, round(metrics_box.width())), max_w)
        left = header_rect.x() + round(metrics_box.left())
        left = max(left_margin, min(left, self.width() - right_margin - width))
        top = header_rect.bottom() + 3
        available_h = max(40, self.height() - top - bottom_margin)
        height = min(self.extended_details.preferred_height(width), available_h)
        self.extended_details.setGeometry(left, top, width, height)
        self.extended_details.raise_()
        if self.extended_details.isVisible():
            self.sync_extended_details_overlay()

    def sync_extended_details_overlay(self):
        if not self.isVisible() or not self.extended_details.isVisible() or not self._surface_overlay.active:
            self._surface_overlay.clear_group("details")
            return
        image = self.extended_details.render_overlay_image()
        mounted = self._surface_overlay.set_group_slots(
            "details",
            [("extended", QRectF(self.extended_details.geometry()), self.extended_details.corner_radius, image)],
        )
        self.extended_details.set_surface_material(
            self._blur_mode if self._bg_blur else "none",
            dark=self._bg_dark,
            native=mounted,
        )

    def _on_crosshair_badges_changed(self, badges):
        if not self._surface_overlay.active or not self.isVisible() or not badges:
            self._surface_overlay.clear_group("crosshair")
            return
        offset = self.chart.mapTo(self, QPoint(0, 0))
        dx, dy = float(offset.x()), float(offset.y())
        dpr = max(1.0, float(self.devicePixelRatioF() or 1.0))
        mode = self._surface_overlay.kind or self._blur_mode
        slots = [
            (
                key,
                rect.translated(dx, dy),
                CROSSHAIR_BADGE_RADIUS,
                render_crosshair_badge_image(
                    rect,
                    text,
                    font,
                    fg,
                    dpr,
                    radius=CROSSHAIR_BADGE_RADIUS,
                    border=border,
                    surface_mode=mode,
                    dark=self._bg_dark,
                ),
            )
            for key, rect, text, border, font, fg in badges
        ]
        self._surface_overlay.set_group_slots("crosshair", slots)

    def _sync_top_buttons(self):
        book_label = "涨跌分布" if (self._overview_mode or self._breadth_mode) else "五档"
        self.order_book_button.setToolTip(book_label)
        self.order_book_button.setAccessibleName(book_label)
        self.order_book_button.setEnabled(self._overview_mode or (self.view == "intraday" and not self._fx_mode))
        self.volume_button.setEnabled(self._overview_mode or not self._fx_mode)
        self.details_button.setEnabled(not self._overview_mode)

    def _resize_anchored(self, target_size: QSize, anchor_rect: QRect | None):
        """Resize while keeping the top-right corner fixed (expanding left/down),
        clamping inside the active screen only if an edge would leave it."""
        bounded = target_size.expandedTo(self.minimumSize()).boundedTo(self.maximumSize())
        if anchor_rect is not None and self.isVisible():
            rect = QRect(
                anchor_rect.right() - bounded.width() + 1,
                anchor_rect.top(),
                bounded.width(),
                bounded.height(),
            )
            bounds = best_screen(
                *anchor_rect.getRect(),
                [screen.availableGeometry().getRect() for screen in QApplication.screens()],
            )
            if bounds:
                area = QRect(*bounds)
                x = max(area.left(), min(area.right() - rect.width() + 1, rect.left()))
                y = max(area.top(), min(area.bottom() - rect.height() + 1, rect.top()))
                rect.moveTo(x, y)
            if self.geometry() != rect:
                self.setGeometry(rect)
        elif bounded != self.size():
            self.resize(bounded)

    def _sync_shortcut_enabled(self):
        enabled = self._gesture is None and self._context_menu is None
        for shortcut in self._shortcuts.values():
            shortcut.setEnabled(enabled)

    def _sync_shortcuts(self, options):
        active, _results = resolve_chart_shortcuts(options.chart_shortcuts, options.chart_shortcuts_enabled)
        signature = tuple(
            (action, tuple(seq.toString(QKeySequence.PortableText) for seq in keys))
            for action, keys in active.items()
        )
        if signature == self._shortcut_signature:
            self._sync_shortcut_enabled()
            return
        self._shortcut_signature = signature
        for shortcut in self._shortcuts.values():
            shortcut.setEnabled(False)
            shortcut.setParent(None)
            shortcut.deleteLater()
        self._shortcuts.clear()
        for action, keys in active.items():
            shortcut = QShortcut(self)
            shortcut.setContext(Qt.WidgetWithChildrenShortcut)
            shortcut.setAutoRepeat(False)
            shortcut.setKeys(keys)
            shortcut.activated.connect(lambda action=action: self._trigger_chart_shortcut(action))
            self._shortcuts[action] = shortcut
        self._sync_shortcut_enabled()

    def _trigger_chart_shortcut(self, action: str):
        if not self.isVisible() or self._gesture is not None or self._context_menu is not None:
            return
        if action == "prev_stock":
            if self.ui.btn_previous.isEnabled():
                self.ui.btn_previous.click()
        elif action == "next_stock":
            if self.ui.btn_next.isEnabled():
                self.ui.btn_next.click()
        elif action in self.view_buttons:
            button = self.view_buttons[action]
            if not self._overview_mode and button.isEnabled():
                button.click()
        elif action == "volume":
            if self.volume_button.isEnabled():
                self.volume_button.click()
        elif action == "order_book":
            if self.order_book_button.isEnabled():
                self.order_book_button.click()
        elif action == "details":
            if self.details_button.isEnabled():
                self.details_button.click()
        elif action == "overview":
            if self.overview_button.isEnabled():
                self.overview_button.click()
        elif action == "pin":
            if self.pin_button.isEnabled():
                self.pin_button.click()
        elif action == "close":
            if self.close_button.isEnabled():
                self.close_button.click()

    def set_chart_options(self, options, unit_mode, *, fx=False):
        restoring, self._restoring = self._restoring, True
        self._fx_mode = fx
        if fx and not self._overview_mode:
            options = replace(options, chart_volume_enabled=False, chart_order_book_enabled=False)
        self._sync_top_buttons()
        self._sync_shortcuts(options)
        anchor_rect = self.frameGeometry() if self.isVisible() else None
        if self.pin_button.isChecked() != options.chart_popup_pinned:
            with QSignalBlocker(self.pin_button):
                self.pin_button.setChecked(options.chart_popup_pinned)
            self._sync_outside_grab()
        self.chart.set_options(options.chart_ma_periods, options.chart_average_enabled,
                               options.chart_volume_enabled, unit_mode)
        turnover_changed = self.market_overview.set_show_turnover(options.chart_volume_enabled)
        for control, checked in ((self.order_book_button, options.chart_order_book_enabled),
                                 (self.details_button, options.chart_details_enabled),
                                 (self.volume_button, options.chart_volume_enabled)):
            with QSignalBlocker(control):
                control.setChecked(checked)
        for period, color in zip(MA_PERIODS, MA_COLORS):
            control = getattr(self.ui, f"cb_ma{period}")
            with QSignalBlocker(control):
                control.setChecked(period in options.chart_ma_periods)
            control.set_subtext_color(color)
        self._average_enabled = bool(options.chart_average_enabled)
        self.ui.ma_row.setVisible(not self._overview_mode and self.view in CANDLE_VIEWS and options.chart_average_enabled)
        book_changed = self._book_enabled != bool(options.chart_order_book_enabled)
        details_changed = self._details_enabled != bool(options.chart_details_enabled)
        self._book_enabled = bool(options.chart_order_book_enabled)
        self._details_enabled = bool(options.chart_details_enabled)
        self.order_book.setVisible(self._book_enabled if self._overview_mode
                                   else (self._book_enabled and self.view == "intraday"))
        self.quote_header.setVisible(self._details_enabled and not self._overview_mode)
        if not self._details_enabled or self._overview_mode or fx:
            self.set_extended_details_visible(False)
        self._sync_top_buttons()
        self.update_size_limits()
        if (book_changed or details_changed or (turnover_changed and self._overview_mode)) and self._preferred_size is not None:
            self._resize_anchored(QSize(*self._preferred_size), anchor_rect)
        self.layout().activate()
        self._sync_readout_height()
        if self.extended_details.isVisible():
            self._position_extended_details()
        self._keep_within_screen()
        self._restoring = restoring

    def _ma_changed(self):
        self.options_changed.emit({"chart_ma_periods": [period for period in MA_PERIODS
                                                       if getattr(self.ui, f"cb_ma{period}").isChecked()]})

    @property
    def overview_mode(self) -> bool:
        return self._overview_mode

    def set_overview_mode(self, enabled: bool):
        overview = bool(enabled)
        if self.overview_button.isChecked() != overview:
            with QSignalBlocker(self.overview_button):
                self.overview_button.setChecked(overview)
        if self._overview_mode == overview:
            return
        restoring, self._restoring = self._restoring, True
        anchor_rect = self.frameGeometry() if self.isVisible() else None
        self._overview_mode = overview
        if overview:
            self.quote_header.hide()
            self.set_extended_details_visible(False)
            self._surface_overlay.clear_group("crosshair")
            self.ui.toolbar.hide()
            self.ui.ma_row.hide()
            self.chart.hide()
            self.ui.chart_readout.hide()
            self.status.hide()
            self.market_overview.show()
            self.order_book.set_breadth_mode(True)
            self.order_book.setVisible(self._book_enabled)
        else:
            self.market_overview.hide()
            self.quote_header.setVisible(self._details_enabled)
            self.ui.toolbar.show()
            self.ui.ma_row.setVisible(self.view in CANDLE_VIEWS and self._average_enabled)
            self.chart.show()
            self.ui.chart_readout.show()
            self.status.setVisible(bool(self._status_text))
            self.order_book.set_breadth_mode(self._breadth_mode)
            self.order_book.setVisible(self._book_enabled and self.view == "intraday")
        self._sync_top_buttons()
        self.update_size_limits()
        if self._preferred_size is not None:
            self._resize_anchored(QSize(*self._preferred_size), anchor_rect)
        self.layout().activate()
        self._sync_readout_height()
        if self.extended_details.isVisible():
            self._position_extended_details()
        self._keep_within_screen()
        self._restoring = restoring

    def _overview_changed(self, checked):
        self.set_overview_mode(checked)
        self.overview_toggled.emit(self._overview_mode)

    def set_order_book(self, enabled):
        restoring, self._restoring = self._restoring, True
        anchor_rect = self.frameGeometry() if self.isVisible() else None
        changed = self._book_enabled != bool(enabled)
        self._book_enabled = bool(enabled)
        self.order_book.setVisible(self._book_enabled if self._overview_mode
                                   else (self._book_enabled and self.view == "intraday"))
        self.update_size_limits()
        if changed and self._preferred_size is not None:
            self._resize_anchored(QSize(*self._preferred_size), anchor_rect)
        self.layout().activate()
        self._sync_readout_height()
        if self.extended_details.isVisible():
            self._position_extended_details()
        self._keep_within_screen()
        self._restoring = restoring

    def set_details_enabled(self, enabled):
        restoring, self._restoring = self._restoring, True
        anchor_rect = self.frameGeometry() if self.isVisible() else None
        details = bool(enabled)
        changed = self._details_enabled != details
        self._details_enabled = details
        self.quote_header.setVisible(details and not self._overview_mode)
        if not details:
            self.set_extended_details_visible(False)
        self.update_size_limits()
        if changed and self._preferred_size is not None:
            self._resize_anchored(QSize(*self._preferred_size), anchor_rect)
        self.layout().activate()
        self._sync_readout_height()
        if self.extended_details.isVisible():
            self._position_extended_details()
        self._keep_within_screen()
        self._restoring = restoring

    def set_breadth_mode(self, enabled):
        restoring, self._restoring = self._restoring, True
        anchor_rect = self.frameGeometry() if self.isVisible() else None
        breadth = bool(enabled)
        changed = self._breadth_mode != breadth
        self._breadth_mode = breadth
        self._sync_top_buttons()
        self.order_book.set_breadth_mode(True if self._overview_mode else breadth)
        if changed:
            self.ui.toolbar.updateGeometry()
            self.update_size_limits()
            if not self._overview_mode and self._preferred_size is not None:
                self._resize_anchored(QSize(*self._preferred_size), anchor_rect)
            self.layout().activate()
            self._sync_readout_height()
            if self.extended_details.isVisible():
                self._position_extended_details()
            self._keep_within_screen()
        self._restoring = restoring

    def _sync_ma_fonts(self):
        if not hasattr(self, "chart"):
            return
        axis_font = self.chart.axis_font(self.font())
        for period in MA_PERIODS:
            control = getattr(self.ui, f"cb_ma{period}", None)
            if control is not None and control.font() != axis_font:
                control.setFont(axis_font)

    def _sync_fixed_row_heights(self):
        self._sync_ma_fonts()
        for row, floor in ((self.title_row, 26), (self.ui.toolbar, 24), (self.ui.ma_row, 22)):
            row.ensurePolished()
            height = max(floor, row.layout().minimumSize().height())
            if row.minimumHeight() != height or row.maximumHeight() != height:
                row.setFixedHeight(height)

    def update_size_limits(self, bounds=None):
        self.ensurePolished()
        self._place_status()
        self._sync_fixed_row_heights()
        screen = QApplication.screenAt(self.frameGeometry().center()) or QApplication.primaryScreen()
        bounds = bounds or screen.availableGeometry()
        self._limits_bounds = QRect(bounds)
        screen_max = bounds.size()
        base_min = QSize(300, 210)
        minimum = base_min.expandedTo(QSize(460, base_min.height())) if self._book_enabled else QSize(base_min)
        if self.layout():
            layout = self.layout()
            # Unified popup minimum/maximum geometry across stock/index, views,
            # volume/average, overview, and extended overlay; only order-book
            # and basic-details toggles adjust minimum dimensions.
            self.quote_header._sync_size()
            self.market_overview._sync_size()
            self.order_book._sync_size()
            self.ui.left_layout.invalidate()
            self.ui.content_layout.invalidate()
            self.ui.toolbar.layout().invalidate()
            self.title_row.layout().invalidate()
            self.ui.ma_layout.invalidate()
            layout.invalidate()
            content = layout.minimumSize()
            margins = layout.contentsMargins()
            horizontal = margins.left() + margins.right()
            vertical = margins.top() + margins.bottom()
            v_gap = layout.spacing()
            left_gap = self.ui.left_layout.spacing()
            title_min = self.title_row.minimumSize().expandedTo(self.title_row.layout().minimumSize())
            toolbar_min = self.ui.toolbar.minimumSize().expandedTo(self.ui.toolbar.layout().minimumSize())
            ma_min = self.ui.ma_row.minimumSize().expandedTo(self.ui.ma_row.layout().minimumSize())
            chart_min = self.chart.minimumSize()
            overview_min = self.market_overview.minimumSize()
            readout_h = max(self.ui.chart_readout.minimumHeight(), self.ui.chart_readout.sizeHint().height())
            book_min_w, book_min_h = self.order_book.unified_minimum_size()
            left_intraday_w = max(toolbar_min.width(), chart_min.width(), overview_min.width())
            left_daily_w = max(left_intraday_w, ma_min.width())
            left_intraday_h = toolbar_min.height() + left_gap + chart_min.height() + left_gap + readout_h
            left_daily_h = max(left_intraday_h + left_gap + ma_min.height(), overview_min.height())
            overhead_h = vertical + title_min.height() + v_gap
            details_h = (self.quote_header.basic_height() + v_gap) if self._details_enabled else 0
            no_book_w = horizontal + max(title_min.width(), left_daily_w, self.quote_header.minimumWidth())
            no_book_h = overhead_h + left_daily_h
            content_without_book = QSize(no_book_w, no_book_h)
            if self._book_enabled:
                book_w = book_min_w + self.ui.content_layout.spacing()
                with_book_w = max(no_book_w, horizontal + left_intraday_w + book_w)
                with_book_h = overhead_h + details_h + max(left_daily_h, book_min_h + self.status.height())
                content_with_book = QSize(with_book_w, with_book_h).expandedTo(content)
            else:
                content_with_book = QSize(no_book_w, no_book_h + details_h).expandedTo(content)
            base_min = base_min.expandedTo(content_without_book)
            minimum = minimum.expandedTo(content_with_book)
        popup_cap = QSize(base_min.width() * 2, base_min.height() * 2)
        maximum = popup_cap.boundedTo(screen_max).expandedTo(minimum).boundedTo(screen_max)
        maximum = maximum.expandedTo(QSize(200, 200))
        self.setMinimumSize(minimum.boundedTo(maximum))
        self.setMaximumSize(maximum)

    def _keep_within_screen(self):
        if not self.isVisible() or self.isMaximized() or self.isMinimized() or self._gesture:
            return
        frame = self.frameGeometry()
        bounds = best_screen(
            *frame.getRect(),
            [screen.availableGeometry().getRect() for screen in QApplication.screens()],
        )
        if not bounds:
            return
        area = QRect(*bounds)
        x = max(area.left(), min(area.right() - frame.width() + 1, frame.left()))
        y = max(area.top(), min(area.bottom() - frame.height() + 1, frame.top()))
        if (x, y) != (frame.x(), frame.y()):
            self.move(self.pos() + QPoint(x - frame.x(), y - frame.y()))

    def restore_size(self, size, bounds):
        self._restoring = True
        self._preferred_size = list(size)
        self.update_size_limits(bounds)
        # Settle the footer's fitted font before saving the restored geometry.
        for _ in range(3):
            self.resize(QSize(*size).expandedTo(self.minimumSize()).boundedTo(self.maximumSize()))
            self.layout().activate()
            self._sync_readout_height()
            if self.size() == QSize(*size).expandedTo(self.minimumSize()).boundedTo(self.maximumSize()):
                break
        self._restoring = False

    def save_size(self):
        self._save_timer.stop()
        if self._saved_size is not None:
            size, self._saved_size = self._saved_size, None
            self.size_changed.emit(size)

    def save_position(self):
        if not self._has_shown or self.isMaximized() or self.isMinimized():
            return
        pos = self._gesture.original.topLeft() if self._gesture else self.pos()
        self.position_changed.emit([pos.x(), pos.y()])

    def _pin_changed(self, pinned):
        self._sync_outside_grab()
        self.options_changed.emit({"chart_popup_pinned": pinned})

    def _sync_outside_grab(self, *, closing=False):
        # The Windows taskbar and X11 panels can receive clicks without taking focus.
        handle = self.windowHandle()
        grab = (not closing and self.isVisible() and self._context_menu is None
                and not self.pin_button.isChecked() and handle is not None
                and handle.isVisible() and QApplication.platformName() in ("windows", "xcb"))
        if self._outside_grab != grab:
            grabbed = handle.setMouseGrabEnabled(grab) if handle is not None else False
            self._outside_grab = grab and grabbed

    def hideEvent(self, event):
        QApplication.instance().removeEventFilter(self)
        self._sync_outside_grab(closing=True)
        if menu := self._context_menu:
            menu.setAttribute(Qt.WA_NoMouseReplay)
            menu.close()
        self.set_extended_details_visible(False)
        self._surface_overlay.clear_group("crosshair")
        self.save_position()
        had_gesture = self._gesture is not None
        self.chart.end_pan()
        # 仅在浮窗关闭时复位，临时切到大盘总览仍保留当前范围。
        if self.chart.navigable:
            self.chart.reset_viewport()
        self._gesture = None
        self._drag_started = False
        self._pressed_on_quote_header = False
        self._pressed_outside_details = False
        self._sync_shortcut_enabled()
        self._apply_cursor(Qt.ArrowCursor)
        self.save_size()
        super().hideEvent(event)
        QToolTip.hideText()
        if had_gesture:
            self.gesture_finished.emit()
        self.dismissed.emit()

    def _corner_radius(self) -> int:
        return 12 if (macos_liquid_glass_supported() and self._bg_blur and self._blur_mode == "glass") else 10

    def _sync_native_blur(self):
        apply_background_blur(
            self,
            self._bg_blur,
            corner_radius=self._corner_radius(),
            dark=self._bg_dark,
            tint=self._bg_tint,
            material=self._blur_mode,
        )
        overlay_active = self._surface_overlay.set_style(
            self._bg_blur,
            dark=self._bg_dark,
            mode=self._blur_mode,
        )
        self.extended_details.set_surface_material(
            self._blur_mode if self._bg_blur else "none",
            dark=self._bg_dark,
            native=overlay_active,
        )
        self.chart.set_native_crosshair_badges(overlay_active, self._on_crosshair_badges_changed)
        self.sync_extended_details_overlay()
        if overlay_active and self.chart.isVisible():
            self.chart.update()

    def set_background_blur(self, enabled: bool, *, dark: bool = True, tint=None, material: str = "glass"):
        self._bg_blur = bool(enabled)
        self._bg_dark = bool(dark)
        self._bg_tint = tint
        self._blur_mode = material if material in ("glass", "blur") else "glass"
        self._sync_native_blur()
        self.update()

    def showEvent(self, event):
        super().showEvent(event)
        # 禁用 AppKit 原生窗口边缘缩放，避免与图表浮窗自带 7px 边缘缩放手势和光标抢占。
        set_macos_window_resizable(self, False)
        self._has_shown = True
        self.layout().activate()
        self._elide_title()
        self._sync_native_blur()
        if self._bg_blur and is_cocoa():
            QTimer.singleShot(0, self, lambda: self._sync_native_blur() if self.isVisible() else None)
        QApplication.instance().installEventFilter(self)
        # Wait until the platform window is visible before grabbing the mouse.
        QTimer.singleShot(0, self, self._sync_outside_grab)

    @property
    def view(self):
        return self._view

    def set_view(self, view):
        self.view_buttons[view].setChecked(True)

    def _view_changed(self, button, checked):
        if not checked:
            return
        self._view = next(view for view, candidate in self.view_buttons.items() if candidate is button)
        self._sync_top_buttons()
        self.view_changed.emit()

    def set_title(self, text):
        self._title_text = text
        self.setWindowTitle(text)
        self._elide_title()

    def set_status(self, text, *, stale=False):
        if stale and "缓存" not in text:
            text = "正在显示缓存数据\n" + (text or "历史行情更新失败")
        if text == self._status_text:
            return
        if self._status_text and QToolTip.text() == self._status_text:
            QToolTip.hideText()
        self._status_text = text
        self.status.setToolTip(text)
        self.status.setAccessibleDescription(text)
        self._place_status()
        self.status.setVisible(bool(text) and not self._overview_mode)
        self.layout().activate()
        self._sync_readout_height()

    def _place_status(self):
        # 图表读数与盘口各自占满一列，图标放在当前最右侧一列的底部。
        target = self.ui.readout_layout if self.order_book.isHidden() else self.ui.book_layout
        if target.indexOf(self.status) == -1:
            self.ui.readout_layout.removeWidget(self.status)
            self.ui.book_layout.removeWidget(self.status)
            target.addWidget(self.status, 0, Qt.AlignRight | Qt.AlignVCenter)

    def _show_status(self):
        QToolTip.showText(self.status.mapToGlobal(self.status.rect().center()), self._status_text, self.status)

    def _elide_title(self):
        text = self.title.fontMetrics().elidedText(self._title_text, Qt.ElideRight, max(1, self.title.width()))
        self.title.setText(text)
        self.title.setToolTip(self._title_text if text != self._title_text else "")

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.layout().activate()
        self._sync_readout_height()
        self._elide_title()
        self.extended_details.set_exclude_ohl(self.quote_header.shows_ohl_column())
        if self.extended_details.isVisible():
            self._position_extended_details()
        if self._bg_blur and is_cocoa():
            self._sync_native_blur()
        if self.isVisible() and not self.isMaximized() and not self.isMinimized():
            if not self._restoring:
                self._keep_within_screen()
                self._saved_size = [self.width(), self.height()]
                self._preferred_size = list(self._saved_size)
                if not self._gesture:
                    self._save_timer.start()

    def _sync_readout_height(self):
        if not hasattr(self, "chart") or not hasattr(self.ui, "chart_readout"):
            return
        label = self.ui.chart_readout
        sample = self.chart.readout_size_sample()
        base_font = self.chart.axis_font(self.font())
        available = label.contentsRect().width() - 2
        layout_key = (sample, available, base_font.key())
        if layout_key == self._readout_layout_key:
            return
        self._readout_layout_key = layout_key
        lines = sample.splitlines()
        metrics = QFontMetrics(base_font)
        width = max(metrics.horizontalAdvance(line) for line in lines) + 2
        # Fit whole rows in compact panels without changing font on hover.
        scale = min(1, available / width) if available > 20 else 1
        font = QFont(base_font)
        if scale < 1:
            base_px = QFontInfo(base_font).pixelSize()
            if base_px > 0:
                font.setPixelSize(max(1, int(base_px * scale)))
            elif base_font.pointSizeF() > 0:
                font.setPointSizeF(max(1.0, base_font.pointSizeF() * scale))
        if label.font() != font:
            label.setFont(font)
        height = max(self.status.height(), metrics.height() + 2)
        if label.minimumHeight() != height or label.maximumHeight() != height:
            label.setFixedHeight(height)
            self.update_size_limits()

    def _update_readout(self, text):
        self.ui.chart_readout.setText(self.chart.readout_text(rich=True))
        ma_values = self.chart.ma_values()
        for period in MA_PERIODS:
            getattr(self.ui, f"cb_ma{period}").set_subtext(ma_values[period])

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(self.palette().window())
        if sys.platform == "win32" and self._bg_blur:
            painter.fillRect(self.rect(), self.palette().window())
        else:
            radius = self._corner_radius()
            painter.drawRoundedRect(self.rect(), radius, radius)

    def _set_navigation_icons(self):
        ratio, palette = self.devicePixelRatioF(), self.palette()
        self.status.setIcon(history_warning_icon(ratio))
        self.volume_button.setIcon(volume_icon(ratio, palette))
        self.order_book_button.setIcon(order_book_icon(ratio, palette))
        self.details_button.setIcon(details_icon(ratio, palette))
        self.overview_button.setIcon(market_overview_icon(ratio, palette))
        self.pin_button.setIcon(pin_icon(ratio, palette))
        for name, direction in (("previous", -1), ("next", 1)):
            getattr(self.ui, f"btn_{name}").setIcon(navigation_arrow_icon(direction, ratio, palette))

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() in {QEvent.PaletteChange, QEvent.DevicePixelRatioChange} and hasattr(self, "chart"):
            self._set_navigation_icons()
        if event.type() in {QEvent.FontChange, QEvent.DevicePixelRatioChange} and hasattr(self, "chart"):
            self._sync_fixed_row_heights()
            self._sync_readout_height()
            self.update_size_limits()
            if self.extended_details.isVisible():
                self._position_extended_details()

    def moveEvent(self, event):
        super().moveEvent(event)
        if self.isVisible() and not self._restoring:
            screen = QApplication.screenAt(self.frameGeometry().center()) or QApplication.primaryScreen()
            bounds = screen.availableGeometry() if screen is not None else None
            if bounds is not None and bounds != self._limits_bounds:
                self._restoring = True
                self.update_size_limits(bounds)
                self._restoring = False

    def _edges(self, position):
        if not self.rect().contains(position):
            return Qt.Edges()
        edges = Qt.Edges()
        for hit, edge in ((position.x() < 7, Qt.LeftEdge), (position.x() >= self.width() - 7, Qt.RightEdge),
                          (position.y() < 7, Qt.TopEdge), (position.y() >= self.height() - 7, Qt.BottomEdge)):
            if hit:
                edges |= edge
        return edges

    @staticmethod
    def _edge_cursor(edges):
        horizontal = bool(edges & (Qt.LeftEdge | Qt.RightEdge))
        vertical = bool(edges & (Qt.TopEdge | Qt.BottomEdge))
        if horizontal and vertical:
            return (Qt.SizeFDiagCursor if bool(edges & Qt.LeftEdge) == bool(edges & Qt.TopEdge)
                    else Qt.SizeBDiagCursor)
        if horizontal:
            return Qt.SizeHorCursor
        return Qt.SizeVerCursor if vertical else Qt.ArrowCursor

    def _apply_cursor(self, cursor):
        previous = self.cursor().shape()
        self.setCursor(cursor)
        if QApplication.platformName() == "windows":
            if cursor == Qt.ArrowCursor and previous != cursor:
                set_windows_arrow_cursor()
        if cursor == Qt.ArrowCursor and not self._native_resize_cursor:
            return
        if set_macos_cursor(cursor):
            self._native_resize_cursor = cursor != Qt.ArrowCursor

    def _sync_cursor(self):
        self._apply_cursor(self._edge_cursor(self._edges(self.mapFromGlobal(QCursor.pos()))))

    def _start_gesture(self, position, *, inspect=False):
        edges = self._edges(self.mapFromGlobal(position))
        if edges:
            self._apply_cursor(self._edge_cursor(edges))
        self.save_size()
        self._gesture = _ChartGesture(edges, position, self.geometry(), inspect)
        self._drag_started = False
        self._sync_shortcut_enabled()

    def mouseMoveEvent(self, event):
        if self._gesture:
            edges, start, original, inspect = self._gesture
            if inspect:
                self.chart.set_pointer(self.chart.mapFromGlobal(event.globalPosition()), track_price=True)
                event.accept()
                return
            delta = event.globalPosition().toPoint() - start
            if not edges:
                if not self._drag_started:
                    if delta.manhattanLength() < QApplication.startDragDistance():
                        event.accept()
                        return
                    self._drag_started = True
                    if not self.chart.panning and is_wayland() and self.windowHandle().startSystemMove():
                        self._gesture = None
                        self._sync_shortcut_enabled()
                        event.accept()
                        return
                if self.chart.panning:
                    self.chart.pan_by(delta.x())
                else:
                    self.move(original.topLeft() + delta)
                event.accept()
                return
            width = original.width() + (delta.x() if edges & Qt.RightEdge else -delta.x() if edges & Qt.LeftEdge else 0)
            height = original.height() + (delta.y() if edges & Qt.BottomEdge else -delta.y() if edges & Qt.TopEdge else 0)
            width = max(self.minimumWidth(), min(self.maximumWidth(), width))
            height = max(self.minimumHeight(), min(self.maximumHeight(), height))
            x = original.right() - width + 1 if edges & Qt.LeftEdge else original.x()
            y = original.bottom() - height + 1 if edges & Qt.TopEdge else original.y()
            screen = QApplication.screenAt(original.center()) or QApplication.primaryScreen()
            bounds = screen.availableGeometry()
            self.setGeometry(max(bounds.left(), min(bounds.right() - width + 1, x)),
                             max(bounds.top(), min(bounds.bottom() - height + 1, y)), width, height)
            event.accept()
            return
        self._apply_cursor(self._edge_cursor(self._edges(event.position().toPoint())))
        super().mouseMoveEvent(event)

    def enterEvent(self, event):
        super().enterEvent(event)
        if not self._gesture:
            self._apply_cursor(self._edge_cursor(self._edges(event.position().toPoint())))

    def leaveEvent(self, event):
        if not self._gesture:
            self._apply_cursor(Qt.ArrowCursor)
        super().leaveEvent(event)

    def mouseReleaseEvent(self, event):
        if self._gesture and event.button() == Qt.LeftButton:
            was_edge = bool(self._gesture.edges)
            if self._gesture.inspect or self.chart.panning:
                self.chart.set_pointer(self.chart.mapFromGlobal(event.globalPosition()))
            moved = not was_edge and self._drag_started and not self.chart.panning
            self.chart.end_pan()
            pressed_header = self._pressed_on_quote_header
            pressed_outside_details = self._pressed_outside_details
            self._gesture = None
            self._drag_started = False
            self._pressed_on_quote_header = False
            self._pressed_outside_details = False
            self._sync_shortcut_enabled()
            if moved:
                bounds = best_screen(*self.geometry().getRect(),
                                     [screen.availableGeometry().getRect() for screen in QApplication.screens()])
                if bounds:
                    area = QRect(*bounds)
                    self.move(max(area.left(), min(area.right() - self.width() + 1, self.x())),
                              max(area.top(), min(area.bottom() - self.height() + 1, self.y())))
            elif not was_edge:
                local_pos = self.mapFromGlobal(event.globalPosition().toPoint())
                if (pressed_header and self.quote_header.isVisible()
                        and self.quote_header.geometry().contains(local_pos)
                        and self.quote_header.is_interactive_pos(self.quote_header.mapFrom(self, local_pos))):
                    self.toggle_extended_details()
                elif pressed_outside_details and self.extended_details.isVisible():
                    self.set_extended_details_visible(False)
            self._sync_cursor()
            self.save_size()
            if moved or was_edge:
                self.save_position()
            self.gesture_finished.emit()
            event.accept()
        else:
            super().mouseReleaseEvent(event)

    def _cancel_gesture(self, *, restore: bool = False):
        if not self._gesture:
            return
        original = self._gesture.original
        if self._gesture.inspect:
            self.chart.set_pointer(None)
        self.chart.end_pan(restore=restore)
        self._gesture = None
        self._drag_started = False
        self._pressed_on_quote_header = False
        self._pressed_outside_details = False
        self._sync_shortcut_enabled()
        if restore:
            self.setGeometry(original)
        self._sync_cursor()
        self.save_size()
        self.gesture_finished.emit()

    def keyPressEvent(self, event):
        if event.key() != Qt.Key_Escape:
            return super().keyPressEvent(event)
        if self._gesture:
            self._cancel_gesture(restore=True)
        elif self.extended_details.isVisible():
            self.set_extended_details_visible(False)
        elif not self.pin_button.isChecked():
            return super().keyPressEvent(event)
        event.accept()

    def contextMenuEvent(self, event):
        if not self.rect().contains(event.pos()):
            event.ignore()
            return
        if self._gesture:
            self._cancel_gesture(restore=False)
        self._apply_cursor(Qt.ArrowCursor)
        if self._context_menu is None:
            menu = self._context_menu = build_history_menu(self)
            menu.aboutToHide.connect(self._context_menu_hidden)
            self._sync_shortcut_enabled()
            self._sync_outside_grab()
            menu.popup(event.globalPos())
        event.accept()

    def _context_menu_hidden(self):
        menu, self._context_menu = self._context_menu, None
        self._sync_shortcut_enabled()
        menu.deleteLater()
        # Qt releases the menu's mouse grab after emitting aboutToHide.
        QTimer.singleShot(0, self, self._sync_outside_grab)
        QTimer.singleShot(0, self, self._sync_cursor)

    def eventFilter(self, obj, event):
        kind = event.type()
        if kind == QEvent.WindowDeactivate and obj is self and self._gesture:
            self._cancel_gesture(restore=False)
        if kind == QEvent.ApplicationDeactivate:
            if self._gesture:
                self._cancel_gesture(restore=False)
            if not self.pin_button.isChecked():
                self._dismissed_by_deactivate = True
                try:
                    self.close()
                finally:
                    self._dismissed_by_deactivate = False
        if (kind == QEvent.ContextMenu and obj is self.windowHandle()
                and event.reason() == QContextMenuEvent.Mouse):
            # After a menu closes, Qt can still have another window as its last mouse receiver.
            self.contextMenuEvent(event)
            return True
        if kind not in (QEvent.MouseButtonPress, QEvent.MouseButtonDblClick, QEvent.MouseButtonRelease,
                        QEvent.MouseMove, QEvent.Enter, QEvent.KeyPress) or not isinstance(obj, QWidget):
            return False
        inside = obj.window() is self
        if kind in (QEvent.MouseButtonPress, QEvent.MouseButtonDblClick):
            position = event.globalPosition().toPoint()
            point = self.mapFromGlobal(position)
            over_chart = self.rect().contains(point)
            if menu := self._context_menu:
                if over_chart or any(
                        popup.isVisible() and popup.rect().contains(popup.mapFromGlobal(position))
                        for popup in (menu, *menu.findChildren(QMenu))):
                    return False
            if not inside or not over_chart:
                if not self.pin_button.isChecked():
                    self._dismissed_by_deactivate = True
                    try:
                        self.close()
                    finally:
                        self._dismissed_by_deactivate = False
                    return True
            elif event.button() == Qt.LeftButton and not (
                sys.platform == "darwin" and bool(event.modifiers() & Qt.MetaModifier)
            ):
                child = self.childAt(point)
                over_button = isinstance(child, QAbstractButton)
                over_header = child is self.quote_header or (child is not None and self.quote_header.isAncestorOf(child))
                over_header_metrics = (
                    over_header
                    and self.quote_header.is_interactive_pos(self.quote_header.mapFrom(self, point))
                )
                over_extended = (child is self.extended_details
                                 or (child is not None and self.extended_details.isAncestorOf(child)))
                chart_pos = self.chart.mapFromGlobal(event.globalPosition()) if child is self.chart else None
                on_plot = self.chart.in_plot(chart_pos) and not self._edges(point)
                navigate = on_plot and self.chart.navigable
                if kind == QEvent.MouseButtonPress:
                    self._last_press_on_button = over_button or over_header_metrics or over_extended
                    self._pressed_on_quote_header = over_header_metrics and not bool(self._edges(point))
                    self._pressed_outside_details = (
                        not over_button and not over_header and not over_extended and not bool(self._edges(point))
                    )
                    if not over_button:
                        if navigate:
                            self.chart.begin_pan()
                        elif on_plot:
                            self.chart.set_pointer(chart_pos, track_price=True)
                        elif child is self.chart:
                            self.chart.set_pointer(None)
                        self._start_gesture(position, inspect=on_plot and not navigate)
                        return True
                elif child is self.chart and not on_plot:
                    # 双击坐标轴既不复位 K 线，也不触发浮窗的双击隐藏。
                    return True
                elif navigate:
                    self._cancel_gesture()
                    self.chart.reset_viewport()
                    return True
                elif over_header_metrics:
                    self._last_press_on_button = True
                    self._pressed_on_quote_header = not bool(self._edges(point))
                    self._pressed_outside_details = False
                    self._start_gesture(position)
                    return True
                elif not over_button and not over_extended and not self._last_press_on_button:
                    self.hide_quotes_requested.emit()
                    self.close()
                    return True
                else:
                    return False
            return False
        if not inside or obj is self:
            return False
        # Keep move and release with the same gesture across chart children.
        if self._gesture:
            if kind == QEvent.MouseMove:
                self.mouseMoveEvent(event)
                return True
            if kind == QEvent.MouseButtonRelease and event.button() == Qt.LeftButton:
                self.mouseReleaseEvent(event)
                return True
            if kind == QEvent.KeyPress and event.key() == Qt.Key_Escape:
                self.keyPressEvent(event)
                return True
        elif (kind in (QEvent.Enter, QEvent.MouseMove)
              and (self._native_resize_cursor or self.cursor().shape() != Qt.ArrowCursor)):
            # Child entry can bypass the dialog's border mouse move.
            self._apply_cursor(Qt.ArrowCursor)
        return False


class HistoryController(QObject):
    result_ready = Signal(object)

    def __init__(self, window):
        super().__init__(window)
        self.window = window
        def _table_click(pos):
            index = window.table.indexAt(pos)
            if not index.isValid():
                return
            slot = index.column() if window.model.transposed else index.row()
            self.request_row("float", slot)
        window.register_drag_region(window.table.viewport(), _table_click)
        if hasattr(window, "card_view") and window.card_view is not None:
            def _card_click(pos):
                slot = window.card_view.stock_index_at(pos)
                if slot is not None:
                    self.request_row("float", slot)
            window.register_drag_region(window.card_view, _card_click)
        self.dialog = None
        self.instrument = None
        self.cache = BarCache(history_cache_dir())
        self._generation = 0
        self._discard_before = 0
        self._busy = False
        self._pending = None
        self._displayed_key = None
        self._series = {}
        self._recent_daily = {}
        self._discard_active = False
        self._active_key = None
        self._turnover_checks = {}
        self._history_pending = {}
        self._history_scheduled = False
        self._pending_reproject = False
        self._pending_reproject_reformat = False
        self.result_ready.connect(self._accept)
        self.window.drag_finished.connect(self._on_float_drag_finished)
        self.window.view_options_changed.connect(self._options_changed)
        self.window.configuration_changed.connect(self._apply_theme)
        QApplication.instance().paletteChanged.connect(self._apply_theme)
        self.window.display_flags_changed.connect(self._apply_chart_options)
        self.window.quotes.quotes_updated.connect(self._quotes_updated)
        self.window.quotes.details_updated.connect(self._update_details)
        self.window.presentation_changed.connect(self.schedule_history_refresh)
        self.click_timer = QTimer(self)
        self.click_timer.setSingleShot(True)
        self.click_timer.setTimerType(Qt.PreciseTimer)
        self.click_timer.timeout.connect(self._open_pending)
        self._clicked_instrument = None
        self._surface = "float"
        self._taskbar_position = QPoint()
        self._bar_anchor = QRect()
        self._has_explicit_bar_anchor = False
        self._recent_auto_dismiss = None
        self._restore_pinned_chart = None
        self._hiding_with_widget = False
        self._clearing_cache = False
        self.window.widget_visibility_changed.connect(self._visibility_changed)

    def request_row(self, surface, row, block=0, *, global_pos=None):
        if not self.window.view_options.chart_enabled:
            return
        self._clicked_instrument = self.window.quotes.instrument_at(surface, row, block)
        if self._clicked_instrument:
            self._set_anchor(surface, global_pos)
            # Preserve the existing double-click-to-hide gesture without a popup.
            self.click_timer.start(QApplication.doubleClickInterval())

    def _open_pending(self):
        if self._clicked_instrument and self.window.view_options.chart_enabled and self.window.widget_visible:
            self._open(self._clicked_instrument)

    def _visibility_changed(self):
        if not self.window.widget_visible:
            self.click_timer.stop()
            if self.chart_visible and self.window.view_options.chart_popup_pinned:
                self._restore_pinned_chart = {
                    "instrument": dict(self.instrument) if self.instrument else None,
                    "overview": bool(self.dialog.overview_mode),
                }
            else:
                self._restore_pinned_chart = None
            self._hiding_with_widget = True
            try:
                self._closed()
                self._discard_before = self._generation
                self._history_pending.clear()
                self._pending_reproject = False
                self._pending_reproject_reformat = False
                if self.dialog:
                    self.dialog.close()
            finally:
                self._hiding_with_widget = False
        else:
            pending, self._restore_pinned_chart = self._restore_pinned_chart, None
            self.schedule_history_refresh()
            if (pending is not None and self.window.view_options.chart_enabled
                    and self.window.view_options.chart_popup_pinned and not self.chart_visible):
                self._restore_chart(pending)

    def _default_surface(self):
        if self.window.display_mode == "menubar":
            return "menubar"
        if self.window.display_mode == "taskbar":
            return "taskbar"
        return "float"

    def _restore_chart(self, state: dict):
        overview = bool(state.get("overview"))
        saved = state.get("instrument")
        self._set_anchor(self._default_surface(), None)
        if overview:
            target = self._resolve_saved_instrument(saved, fallback=False)
            self._open(target, overview=True)
        else:
            target = self._resolve_saved_instrument(saved, fallback=True)
            self._open(target, overview=False)

    def open_row(self, surface, row, block=0, *, global_pos=None, anchor_rect=None):
        if not self.window.view_options.chart_enabled:
            return
        instrument = self.window.quotes.instrument_at(surface, row, block)
        if instrument is None:
            return
        self._set_anchor(surface, global_pos, anchor_rect=anchor_rect)
        self._open(instrument)

    def toggle_or_open_row(self, surface, row, block=0, *, global_pos=None, anchor_rect=None) -> bool:
        """用于 macOS 菜单栏点击：点击个股在槽位下方显示图表，再点同股关闭，点他股重新定位。"""
        if not self.window.view_options.chart_enabled:
            return False
        instrument = self.window.quotes.instrument_at(surface, row, block)
        if instrument is None:
            return False
        if (self.chart_visible and not self.dialog.overview_mode
                and self._is_current_instrument(instrument)):
            self._recent_auto_dismiss = None
            self.dialog.close()
            return False
        if surface == "menubar" and not self.chart_visible and self._recent_auto_dismiss is not None:
            dismissed_at, dismissed_key = self._recent_auto_dismiss
            self._recent_auto_dismiss = None
            if (time.monotonic() - dismissed_at < 0.4
                    and dismissed_key == (instrument.get("market"), instrument.get("code"))):
                return False
        self._recent_auto_dismiss = None
        was_visible = self.chart_visible
        self._set_anchor(surface, global_pos, anchor_rect=anchor_rect)
        self._open(instrument, reposition=was_visible and anchor_rect is not None)
        return True

    def _set_anchor(self, surface, global_pos, *, anchor_rect=None):
        self._surface = surface
        self._has_explicit_bar_anchor = False
        if surface in ("taskbar", "menubar"):
            if anchor_rect is not None and anchor_rect.isValid():
                self._bar_anchor = QRect(anchor_rect)
                self._taskbar_position = QPoint(anchor_rect.center())
                self._has_explicit_bar_anchor = True
            else:
                pos = QPoint(global_pos if global_pos is not None else QCursor.pos())
                self._taskbar_position = pos
                self._bar_anchor = QRect(pos, QSize(1, 1))

    @property
    def chart_visible(self) -> bool:
        return self.dialog is not None and self.dialog.isVisible() and not self.dialog.isMinimized()

    def toggle_popup_pin(self):
        if self.chart_visible:
            self.dialog.pin_button.toggle()

    def close_popup(self):
        self.click_timer.stop()
        self._clicked_instrument = None
        if self.chart_visible:
            self.dialog.close()

    def toggle_chart(self):
        """Toggle the chart popup via global shortcut."""
        if self.chart_visible:
            self.close_popup()
        else:
            self.open_chart()

    def open_chart(self):
        """Open the chart popup via shortcut, restoring the last viewed stock when closed."""
        if not self.window.view_options.chart_enabled:
            return
        self.click_timer.stop()
        self._clicked_instrument = None
        if self.chart_visible:
            if self.dialog.overview_mode:
                target = self._resolve_saved_instrument(
                    self.instrument or self.window.view_options.chart_last_instrument,
                    fallback=True,
                )
                self._open(target, overview=False)
                return
            self.dialog.raise_()
            self.dialog.activateWindow()
            return
        self._set_anchor(self._default_surface(), None)
        target = self._resolve_saved_instrument(
            self.instrument or self.window.view_options.chart_last_instrument,
            fallback=True,
        )
        self._open(target, overview=False)

    def open_market_overview(self):
        if not self.window.view_options.chart_enabled:
            return
        self.click_timer.stop()
        self._clicked_instrument = None
        if self.chart_visible:
            self.dialog.overview_button.setChecked(True)
            self.dialog.raise_()
            self.dialog.activateWindow()
            return
        opened = self.dialog is not None and self.dialog.isVisible()
        if not opened:
            self._set_anchor(self._default_surface(), None)
        self._open(self.instrument if opened else None, overview=True)

    def _sync_dialog_title(self):
        if not self.dialog:
            return
        if self.dialog.overview_mode:
            self.dialog.set_title("大盘总览")
        elif self.instrument:
            self.dialog.set_title(str(self.instrument.get("name") or self.instrument.get("code") or ""))
        else:
            self.dialog.set_title("行情图表")

    def _remember_instrument(self, instrument):
        if not instrument:
            return
        code = str(instrument.get("code") or "").strip().lower()
        if not code:
            return
        saved = {"market": str(instrument.get("market") or "").strip().lower(), "code": code}
        if self.window.view_options.chart_last_instrument != saved:
            self.window.set_view_options(chart_last_instrument=saved)

    def _resolve_saved_instrument(self, saved, *, fallback: bool):
        checked = list(self.window.checked_codes.values())
        if isinstance(saved, dict):
            market = str(saved.get("market") or "").strip().lower()
            code = str(saved.get("code") or "").strip().lower()
            if code:
                for entry in checked:
                    if (str(entry.get("market") or "").strip().lower() == market
                            and str(entry.get("code") or "").strip().lower() == code):
                        return entry
        return checked[0] if (fallback and checked) else None

    def _open(self, instrument, *, overview=False, reposition=False):
        if self.dialog is None:
            self.dialog = self._create_dialog()
        self.instrument = dict(instrument) if instrument else None
        self.dialog.set_overview_mode(overview)
        self._sync_dialog_title()
        self._apply_theme()
        self._apply_chart_options()
        self._show(reposition=reposition)
        if overview:
            self._refresh_overview()
        else:
            self.reload()

    def _create_dialog(self):
        dialog = HistoryDialog(self.window)
        self.window.destroyed.connect(dialog.deleteLater)
        dialog.view_changed.connect(self._view_changed)
        dialog.chart.older_requested.connect(self._load_older)
        dialog.dismissed.connect(self._on_dialog_dismissed)
        dialog.dismissed.connect(self.window.sync_refresh_timer)
        dialog.hide_quotes_requested.connect(self.window.hide_widget)
        dialog.hide_quotes_requested.connect(dialog.close)
        dialog.size_changed.connect(self._save_size)
        dialog.position_changed.connect(self._save_position)
        dialog.options_changed.connect(lambda changes: self.window.set_view_options(**changes))
        dialog.instrument_changed.connect(self._navigate)
        dialog.overview_toggled.connect(self._overview_toggled)
        dialog.gesture_finished.connect(self._flush_deferred_reproject)
        return dialog

    def _navigate(self, direction):
        if not self.dialog or not self.dialog.isVisible() or self.dialog.overview_mode:
            return
        instruments = list(self.window.checked_codes.values())
        if not instruments:
            self.dialog.close()
            return
        current = next((i for i, entry in enumerate(instruments) if self._is_current_instrument(entry)), -1)
        if current == -1 and direction < 0:
            current = 0
        target = instruments[(current + direction) % len(instruments)]
        if not self._is_current_instrument(target):
            self._open(target)

    def _is_current_instrument(self, entry):
        return (self.instrument is not None and entry.get("market") == self.instrument.get("market")
                and entry.get("code") == self.instrument.get("code"))

    def _save_size(self, size):
        self.window.set_view_options(chart_popup_size=size)

    def _save_position(self, pos):
        if self._clearing_cache or not self.window.view_options.chart_popup_pinned:
            return
        if pos != self.window.view_options.chart_popup_pos:
            self.window.set_view_options(chart_popup_pos=pos)

    def flush_popup_state(self):
        """Persist active popup stock and pinned position before quitting."""
        if not self.dialog or not self.dialog.isVisible():
            return
        if self.instrument is not None:
            self._remember_instrument(self.instrument)
        self.dialog.save_position()

    def _on_dialog_dismissed(self):
        if (self.dialog is not None and getattr(self.dialog, "_dismissed_by_deactivate", False)
                and self._surface == "menubar" and not self.dialog.overview_mode
                and self.instrument is not None):
            self._recent_auto_dismiss = (
                time.monotonic(),
                (self.instrument.get("market"), self.instrument.get("code")),
            )
        else:
            self._recent_auto_dismiss = None
        if not self._clearing_cache and self.instrument is not None:
            self._remember_instrument(self.instrument)
        if not self._hiding_with_widget:
            self._restore_pinned_chart = None
        self._closed()

    def _view_changed(self):
        self.window.quotes.sync_market_breadth(self.needs_market_breadth())
        self._apply_chart_options()
        self.reload()

    def needs_market_overview(self) -> bool:
        return self.chart_visible and self.dialog.overview_mode

    def needs_market_breadth(self) -> bool:
        if not self.chart_visible or not self.window.view_options.chart_order_book_enabled:
            return False
        if self.dialog.overview_mode:
            return True
        return self.dialog.view == "intraday" and is_cn_index(self.instrument)

    def needs_quote_details(self) -> bool:
        return (
            self.chart_visible
            and not self.dialog.overview_mode
            and self.window.view_options.chart_details_enabled
            and self.instrument is not None
            and self.instrument.get("market") != "fx"
        )

    def _overview_return_instrument(self):
        checked = self.window.checked_codes.values()
        for entry in checked:
            if self._is_current_instrument(entry):
                return entry
        return next(iter(checked), None)

    def _overview_toggled(self, enabled):
        if not self.dialog:
            return
        if not enabled:
            self.instrument = self._overview_return_instrument()
        self._sync_dialog_title()
        self.window.quotes.sync_market_overview(self.needs_market_overview())
        self.window.quotes.sync_market_breadth(self.needs_market_breadth())
        self.window.quotes.set_detail_instrument(self.instrument if self.needs_quote_details() else None)
        if enabled:
            self._apply_chart_options()
            self._refresh_overview()
        else:
            self._apply_chart_options()
            self.reload()

    def _refresh_overview(self):
        self._start_next_background()
        overview_quotes = self.window.quotes.market_overview_quotes()
        if (len(overview_quotes) < len(MARKET_OVERVIEW_QUOTES)
                or (self.needs_market_breadth() and self.window.quotes.market_breadth() is None)):
            self.window.quotes.refresh()

    def _show(self, *, reposition=False):
        prefer_anchor = self._surface == "menubar" and self._has_explicit_bar_anchor
        self._place_floating(
            restore=reposition or not self.dialog.isVisible(),
            prefer_anchor=prefer_anchor,
        )
        self.dialog.show()
        self.window.quotes.sync_market_overview(self.needs_market_overview())
        self.window.quotes.sync_market_breadth(self.needs_market_breadth())
        self.window.quotes.set_detail_instrument(self.instrument if self.needs_quote_details() else None)
        self._update_details()
        self.dialog.raise_()
        self.dialog.activateWindow()
        self.window.sync_refresh_timer()

    def _place_floating(self, *, restore=False, prefer_anchor=False):
        self.dialog.layout().activate()
        screens = [screen.availableGeometry().getRect() for screen in QApplication.screens()]
        options = self.window.view_options
        saved_pos = (
            options.chart_popup_pos
            if (options.chart_popup_pinned and not prefer_anchor)
            else None
        )
        if restore and saved_pos is not None:
            size = options.chart_popup_size
            bounds = best_screen(saved_pos[0], saved_pos[1], size[0], size[1], screens)
            if bounds:
                area = QRect(*bounds)
                self.dialog.restore_size(size, area)
                x = max(area.left(), min(area.right() - self.dialog.width() + 1, saved_pos[0]))
                y = max(area.top(), min(area.bottom() - self.dialog.height() + 1, saved_pos[1]))
                self.dialog.move(x, y)
                return
        anchor = (
            self.window.position_controller.full_geometry()
            if self._surface == "float"
            else (QRect(self._bar_anchor) if self._bar_anchor.isValid() else QRect(self._taskbar_position, QSize(1, 1)))
        )
        bounds = best_screen(*anchor.getRect(), screens)
        if bounds and restore:
            size = options.chart_popup_size
            self.dialog.restore_size(size, QRect(*bounds))
            self.dialog.move(*adjacent_popup_position(
                anchor.getRect(),
                bounds,
                self.dialog.width(),
                self.dialog.height(),
                prefer_above=self._surface == "taskbar",
                prefer_below=self._surface == "menubar",
                center_horizontally=self._surface == "menubar",
            ))

    def _apply_theme(self):
        if self.dialog is None:
            return
        options = self.window.view_options
        mode = options.color_mode
        dark = mode == "dark" or (mode == "system" and is_dark_theme())
        palette = theme_palette(dark, QApplication.palette())
        colors = (QColor(self.window.fg), QColor(self.window.bg))
        blur = self.window.chart_blur_active
        blur_mode = options.chart_blur_mode
        raw_alpha = round(options.chart_bg_alpha_pct * 2.55)
        tint = (colors[1].red(), colors[1].green(), colors[1].blue(), raw_alpha)
        colors[1].setAlpha(effective_blur_bg_alpha(raw_alpha, blur, blur_mode))
        opacity = 1. if blur else options.chart_opacity_pct / 100
        theme = (palette, *colors, QColor(self.window.up_color), QColor(self.window.down_color),
                 QColor(self.window.neutral_color), opacity, blur, blur_mode, tint)
        if self.dialog._theme_palette == theme:
            return
        if self.dialog._theme_palette is None or self.dialog._theme_palette[:3] != theme[:3]:
            apply_history_theme(self.dialog, dark, palette, *colors)
            self.dialog.update_size_limits()
        self.dialog._theme_palette = theme
        if not is_wayland():
            self.dialog.setWindowOpacity(opacity)
        self.dialog.set_background_blur(blur, dark=colors[1].lightness() < 128, tint=tint, material=blur_mode)
        self.dialog.chart.up_color = self.window.up_color
        self.dialog.chart.down_color = self.window.down_color
        self.dialog.chart.neutral_color = self.window.neutral_color
        self.dialog.order_book.neutral_color = self.window.neutral_color
        self.dialog.market_overview.neutral_color = self.window.neutral_color
        self.dialog.quote_header.neutral_color = self.window.neutral_color
        self.dialog.extended_details.neutral_color = self.window.neutral_color
        self.dialog.chart._emit_readout()
        self.dialog.update()
        self._update_details()

    def _options_changed(self):
        self.schedule_history_refresh()
        if not self.window.view_options.chart_enabled:
            self.click_timer.stop()
            self._restore_pinned_chart = None
            if self.dialog:
                self.dialog.close()
        else:
            if not self.window.view_options.chart_popup_pinned:
                self._restore_pinned_chart = None
            self.window.quotes.sync_market_overview(self.needs_market_overview())
            self.window.quotes.sync_market_breadth(self.needs_market_breadth())
            self._apply_theme()
            self._apply_chart_options()
            self.window.quotes.set_detail_instrument(self.instrument if self.needs_quote_details() else None)
            if self.needs_market_overview() or self.needs_quote_details():
                self._start_next_background()
            if self.needs_market_overview() and self.needs_market_breadth() and self.window.quotes.market_breadth() is None:
                self.window.quotes.refresh()

    def _apply_chart_options(self):
        if self.dialog:
            options = self.window.view_options
            self.dialog.set_breadth_mode(is_cn_index(self.instrument))
            self.dialog.set_chart_options(options, self.window.unit_mode, fx=(self.instrument or {}).get("market") == "fx")
            self._update_details()

    def _sync_navigation_buttons(self):
        if not self.dialog:
            return
        nav_enabled = not self.dialog.overview_mode and len(self.window.checked_codes) > 1
        self.dialog.ui.btn_previous.setEnabled(nav_enabled)
        self.dialog.ui.btn_next.setEnabled(nav_enabled)

    def _update_details(self):
        if not self.dialog:
            return
        self._sync_navigation_buttons()
        if self.dialog.overview_mode:
            breadth = self.window.quotes.market_breadth()
            self.dialog.order_book.set_quote(
                self.instrument, None, self.window.unit_mode,
                self.window.up_color, self.window.down_color,
                market_breadth=breadth, force_breadth=True,
            )
            overview_quotes = self.window.quotes.market_overview_quotes()
            today_dates = {
                str(q.get("date") or "").strip().replace("/", "-")
                for key, _ in MARKET_TURNOVER_INDICES
                if isinstance((q := overview_quotes.get(key)), dict) and q.get("date")
            }
            today_date = next(iter(today_dates)) if len(today_dates) == 1 else None
            turnover_bars = {
                key: self._series[series_key].previous_bars_before(today_date)
                for key, inst in MARKET_TURNOVER_INDICES
                if (series_key := self._key(inst, "intraday")) in self._series
                and not self._series[series_key].result.stale
            }
            self.dialog.market_overview.set_overview(
                overview_quotes, turnover_bars, self.window.unit_mode,
                self.window.up_color, self.window.down_color,
            )
            return
        if self.dialog.isVisible():
            checked = self.window.checked_codes.values()
            if (self.instrument or checked) and not any(self._is_current_instrument(entry) for entry in checked):
                self._navigate(1)
                return
        instrument = self.instrument or {}
        quote = self.window.quotes.quote_for(instrument)
        breadth = self.window.quotes.market_breadth() if is_cn_index(instrument) else None
        self.dialog.order_book.set_quote(
            instrument, quote, self.window.unit_mode,
            self.window.up_color, self.window.down_color,
            market_breadth=breadth,
        )
        daily = self._series.get(self._key(instrument, "daily")) if self.instrument else None
        ratio = (quote_volume_ratio(daily.result.bars, quote, instrument)
                 if daily and not daily.result.stale else None)
        self.dialog.quote_header.set_quote(
            instrument, quote, self.window.unit_mode,
            self.window.up_color, self.window.down_color, ratio,
            self.window.quotes.details_for(instrument),
        )
        self.dialog.extended_details.set_data(
            self.dialog.quote_header.metric_data,
            self.window.up_color, self.window.down_color,
            neutral_color=self.window.neutral_color,
            exclude_ohl=self.dialog.quote_header.shows_ohl_column(),
        )
        self.dialog.sync_extended_details_overlay()

    def _closed(self, *_args):
        self.click_timer.stop()
        self._clicked_instrument = None
        self._generation += 1
        self._pending = None
        self.window.quotes.set_detail_instrument(None)
        self.window.quotes.sync_market_overview(False)
        self.window.quotes.sync_market_breadth(False)

    def invalidate_quotes(self):
        """Watchlist changes invalidate both consumers of history."""
        self._closed()
        self._discard_before = self._generation
        self._history_pending.clear()
        self._pending_reproject = False
        self._pending_reproject_reformat = False
        self._series.clear()
        self._recent_daily.clear()
        self._turnover_checks.clear()
        self._displayed_key = None
        self._sync_navigation_buttons()
        if self.window.view_options.mini_chart_type == "trend":
            self.window.quotes.reproject()

    def clear_cache(self):
        cleared = self.cache.clear()
        self._discard_cached_history()
        return cleared

    def metadata_changed(self, previous):
        selected = None
        for key, old in previous.items():
            for view in ("daily", "intraday"):
                identity = self._key(old, view)
                if identity == self._active_key:
                    self._discard_active = True
                self._series.pop(identity, None)
                self._recent_daily.pop(identity, None)
                self._history_pending.pop(identity, None)
                self._turnover_checks.pop(identity, None)
            if self._is_current_instrument(old):
                selected = self.window.watchlist[key]
        if selected:
            self.instrument = dict(selected)
            self._sync_dialog_title()
            if self.chart_visible and not self.dialog.overview_mode:
                self._apply_chart_options()
                self.reload()

    def _discard_cached_history(self):
        self.click_timer.stop()
        self._clicked_instrument = None
        self._restore_pinned_chart = None
        self._closed()
        self.window.quotes.clear_details()
        self._discard_before = self._generation
        self._series.clear()
        self._recent_daily.clear()
        self._turnover_checks.clear()
        self._history_pending.clear()
        self._displayed_key = None
        if self.dialog:
            self._clearing_cache = True
            try:
                self.dialog.close()
                self.dialog.chart.set_data((), self.dialog.view, self.instrument or {})
                self.dialog.market_overview.set_overview(
                    {}, {}, self.window.unit_mode, self.window.up_color, self.window.down_color
                )
            finally:
                self._clearing_cache = False

    @staticmethod
    def _key(instrument, view):
        return (*security_identity(instrument), "daily" if view in CANDLE_VIEWS else "five_day")

    def _series_for(self, instrument, view):
        key = self._key(instrument, view)
        if key not in self._series:
            self._series[key] = HistorySeries(instrument, view)
        series = self._series[key]
        quote = self.window.quotes.quote_for(instrument)
        if quote:
            series.update_quote(quote)
        return series

    def _remember_daily(self, series):
        if series.view != "daily" or not series.result.expanded:
            return
        key = self._key(series.instrument, "daily")
        self._recent_daily.pop(key, None)
        self._recent_daily[key] = series
        while len(self._recent_daily) > _RECENT_DAILY_LIMIT:
            oldest = next(iter(self._recent_daily))
            self._recent_daily.pop(oldest).compact_daily()

    def sync_quotes(self):
        """Ingest latest accepted quotes into tracked history series before table projection."""
        for series in self._series.values():
            quote = self.window.quotes.quote_for(series.instrument)
            if quote:
                series.update_quote(quote)

    def _quotes_updated(self):
        if self.needs_quote_details():
            self.window.quotes.set_detail_instrument(self.instrument)
        self.sync_quotes()
        if self.chart_visible:
            self._update_details()
            if self.instrument and not self.dialog.overview_mode:
                series = self._series_for(self.instrument, self.dialog.view)
                if series.loaded_day is not None:
                    self._render(series, self.dialog.view)
                if not self._busy and series.needs_download(self.cache.clock()):
                    self.reload()
            self._start_next_background()
        self.schedule_history_refresh()

    def quote_metrics(self, instrument, quote):
        series = self._series.get(self._key(instrument, "daily"))
        if series is None or series.result.stale:
            return {}
        return {"volume_ratio": quote_volume_ratio(series.result.bars, quote, instrument),
                "average_price": quote_moving_average(series.result.bars, quote, instrument,
                                                      self.window.view_options.average_period)}

    def mini_chart_data(self, instrument):
        """Use the popup's minute series and live quote at the same cadence."""
        series = self._series_for(instrument, "intraday")
        now = self.cache.clock()
        if series.loaded_day is not None:
            return series.mini_trend(now)
        bars = series.result.bars
        quote = self.window.quotes.quote_for(instrument)
        if quote:
            bars = merge_quote(bars, instrument, "five_day", quote)
        reference = series.reference_price_for(bars)
        bars = select_bars(bars, "intraday", instrument)
        return mini_trend_points(bars, instrument, now), reference

    def schedule_history_refresh(self):
        if not self._history_scheduled:
            self._history_scheduled = True
            QTimer.singleShot(0, self, self._refresh_background)

    def _refresh_background(self):
        self._history_scheduled = False
        self._history_pending = {self._key(instrument, view): (instrument, view)
                              for view in ("intraday", "daily")
                              for instrument in self.window.quotes.history_instruments(view).values()}
        self._start_next_background()

    def _turnover_baseline_needed(self, instrument, now) -> bool:
        day = history_day(instrument, now)
        key = self._key(instrument, "intraday")
        series = self._series.get(key)
        if series is None or series.loaded_day != day:
            return True
        if now.timestamp() < series.retry_after:
            return False
        if series.result.stale or not series.result.bars:
            return True
        bars = series.previous_bars_before(day)
        cached = self._turnover_checks.get(key)
        if cached is None or cached[0] is not bars or cached[1] != day:
            cached = self._turnover_checks[key] = (bars, day, previous_turnover(bars, day) is not None)
        return not cached[2]

    def _start_next_background(self):
        if self._busy:
            return
        if self.needs_market_overview() and self.window.view_options.chart_volume_enabled:
            now = self.cache.clock()
            for _key, instrument in MARKET_TURNOVER_INDICES:
                if self._turnover_baseline_needed(instrument, now):
                    day = history_day(instrument, now)
                    existing = self._series.get(self._key(instrument, "intraday"))
                    self._start((self._generation, dict(instrument), "intraday", day,
                                 existing is not None and existing.loaded_day == day))
                    return
        if (self.needs_quote_details()
                and self.instrument.get("market") in {"sh", "sz", "bj"}
                and self.instrument.get("type") not in {"期", "指"}):
            now = self.cache.clock()
            series = self._series_for(self.instrument, "daily")
            if series.needs_download(now):
                self._start((self._generation, dict(self.instrument), "daily", history_day(self.instrument, now), False))
                return
        # A new projection schedules a fresh queue on the next event loop pass.
        # Do not rebuild the same watchlist for every completed download.
        if self._history_scheduled:
            return
        while self._history_pending:
            key = next(iter(self._history_pending))
            instrument, view = self._history_pending.pop(key)
            now = self.cache.clock()
            series = self._series_for(instrument, view)
            if series.needs_download(now):
                self._start((self._generation, dict(instrument), view,
                             history_day(instrument, now), series.loaded_day == history_day(instrument, now)))
                return

    def _load_older(self):
        if self.instrument and not self._series_for(self.instrument, "daily").result.expanded:
            self.reload()

    def reload(self):
        if (not self.dialog or not self.dialog.isVisible()
                or not self.window.view_options.chart_enabled or self.dialog.overview_mode):
            return
        self._generation += 1
        view = self.dialog.view
        if not self.instrument:
            self._displayed_key = self._pending = None
            self.dialog.chart.set_data((), view, {})
            self.dialog.set_status("")
            return
        series = self._series_for(self.instrument, view)
        now = self.cache.clock()
        day = history_day(self.instrument, now)
        request = (self._generation, dict(self.instrument), view, day,
                   series.loaded_day == day and series.needs_download(now))
        key = (self._key(self.instrument, view), view)
        if key != self._displayed_key:
            self.dialog.chart.set_data((), self.dialog.view, self.instrument)
        # 表格已备好近期日线时可立即出图，首次回看再补齐。周、月 K 首屏就需要长历史。
        expand = view in ("weekly", "monthly") or (view == "daily" and self.dialog.chart.browsing_history)
        if not series.needs_download(now, expanded=expand):
            self._pending = None
            self.dialog.chart.set_loading(False)
            self._render(series, view)
            self._start_next_background()
            return
        if not self.dialog.chart.bars:
            self.dialog.chart.set_loading(True)
            self.dialog.set_status("")
        if self._busy:
            self._pending = request  # At most one worker; latest selection wins.
        else:
            self._start(request)

    def _start(self, request):
        self._busy = True
        self._pending = None
        _, instrument, view, *_ = request
        self._active_key = self._key(instrument, view)
        expanded = (view in CANDLE_VIEWS and self.chart_visible and not self.dialog.overview_mode
                    and self.instrument and self.dialog.view in CANDLE_VIEWS
                    and self._key(instrument, view) == self._key(self.instrument, self.dialog.view))
        threading.Thread(target=self._worker, args=(request, self.cache.generation, bool(expanded)), daemon=True).start()

    def _worker(self, request, cache_generation, expanded=False):
        generation, instrument, view, day, repair = request
        try:
            result = self.cache.get(instrument, "daily" if view in CANDLE_VIEWS else "five_day",
                                    repair=repair, generation=cache_generation, expanded=expanded)
            if expanded and result.bars and not result.stale:
                result = replace(result, expanded=True)
        except Exception:
            log_error("历史数据处理失败")
            result = BarResult(message="暂无可用历史数据 · 历史数据处理失败")
        try:
            self.result_ready.emit((*request, result))
        except RuntimeError:
            if isValid(self):
                log_error("历史行情结果发送失败")

    def _table_needs_history_view(self, view: str) -> bool:
        options = self.window.view_options
        surfaces = ["float"]
        if options.taskbar_enabled:
            surfaces.append("taskbar")
        if options.menubar_enabled:
            surfaces.append("menubar")
        for surface in surfaces:
            metrics = self.window.get_surface_metrics(surface)
            if view in CANDLE_VIEWS:
                if (options.average_period and "average" in metrics) or "volume_ratio" in metrics:
                    return True
            elif options.mini_chart_type == "trend" and "kline" in metrics:
                return True
        return False

    def _is_any_dragging(self) -> bool:
        return bool(getattr(self.window, "_dragging", False)
                    or (self.dialog is not None and self.dialog._gesture is not None))

    def _flush_deferred_reproject(self):
        if not self._pending_reproject or self._is_any_dragging():
            return
        reformat = self._pending_reproject_reformat
        self._pending_reproject = False
        self._pending_reproject_reformat = False
        self.window.quotes.reproject(reformat=reformat)

    def _on_float_drag_finished(self, _accepted=True):
        self._flush_deferred_reproject()

    def _accept(self, payload):
        obsolete, self._discard_active = self._discard_active, False
        self._active_key = None
        self._busy = False
        generation, instrument, view, day, repair, result = payload
        affects_table = False
        had_bars = False
        if not obsolete and generation >= self._discard_before and (self.window.widget_visible or self.chart_visible):
            series = self._series_for(instrument, view)
            had_bars = bool(series.result.bars)
            series.set_history(result, day, self.cache.clock())
            self._remember_daily(series)
            if self.dialog and self.dialog.isVisible():
                self._update_details()
            if (generation == self._generation and self.dialog and self.dialog.isVisible() and self.instrument
                    and not self.dialog.overview_mode
                    and self._key(instrument, view) == self._key(self.instrument, self.dialog.view)):
                self._render(series, self.dialog.view)
            affects_table = self._table_needs_history_view(view)
            if affects_table:
                self._pending_reproject = True
                if view in CANDLE_VIEWS:
                    self._pending_reproject_reformat = True
        if self._pending is not None:
            pending, self._pending = self._pending, None
            if (pending[0] == self._generation and self.dialog
                    and self.dialog.isVisible() and not self.dialog.overview_mode):
                # The completed worker may have loaded the same minute family
                # while the user switched from intraday to five-day view.
                self.reload()
        self._start_next_background()
        if self._pending_reproject and not self._is_any_dragging():
            # Coalesce consecutive background refreshes while preserving progressive first-load display.
            if not self._busy or not had_bars:
                self._flush_deferred_reproject()

    def _render(self, series, view):
        self._remember_daily(series)
        result = series.result
        instrument = series.instrument
        bars = series.bars_for_view(view)
        quote = self.window.quotes.quote_for(instrument) or {}
        limits = ((quote.get("low_price"), quote.get("high_price"))
                  if bars and quote.get("date") == trading_date(bars[-1], instrument) else ())
        self.dialog.chart.set_data(bars, view, instrument, reference_price=series.reference_price,
                                   session_range=limits, now=self.cache.clock())
        self._displayed_key = (self._key(instrument, view), view)
        self.dialog.set_status(result.message, stale=result.stale)
