"""行情请求生命周期、共享排序与浮窗 / 任务栏分页投影。

FloatLabel 持有配置和 Qt 视图，QuotePresenter 独占行情缓存、请求代数、
排序和页码。设置通过窗口入口修改，两个显示面共用此展示控制器。
"""

from functools import partial
from dataclasses import replace
import threading

from PySide6.QtCore import QObject, Qt, QTimer, Signal
from shiboken6 import isValid

from stockwidget.core.quote_presentation import (
    MARKET_OVERVIEW_QUOTES,
    NAME_METRIC_ID,
    MiniChartCell,
    amplitude_limits,
    SORTABLE_HEADERS,
    QuoteDisplayOptions,
    format_quote,
    metric_headers,
    sorted_quote_indices,
    project_quote_columns,
)
from stockwidget.core.view_options import matrix_slot, page_slice
from stockwidget.core.window_rules import quote_timestamp
from stockwidget.core.watchlist import security_identity
from stockwidget.data.quotes import MARKET_BREADTH_KEY, QuoteRetries, fetch_quote_result, request_quote_details
from stockwidget.diagnostics import log_error


def _is_newer_breadth(previous, candidate) -> bool:
    if previous is None:
        return True
    old_time = quote_timestamp(previous)
    new_time = quote_timestamp(candidate)
    if old_time is not None:
        if new_time is None or new_time < old_time:
            return False
        if new_time > old_time:
            return True
    old_seq, new_seq = previous.get("seq"), candidate.get("seq")
    if old_seq is not None and new_seq is not None and new_seq < old_seq:
        return False
    return True


class QuotePresenter(QObject):
    data_ready = Signal(object)
    quotes_updated = Signal()
    details_ready = Signal(object)
    details_updated = Signal()

    def __init__(self, window):
        super().__init__(window)
        self.window = window
        self.float_page = self.taskbar_page = self.menubar_page = 0
        self.sort_header = None
        self.sort_order = Qt.SortOrder.DescendingOrder
        self._ordered_rows = []
        self._ordered_color_roles = []
        self._last_full_rows = []
        self._last_color_roles = []
        self._last_sort_values = []
        self._last_keys = []
        self._latest_quotes = {}
        self._latest_quotes_by_id = {}
        self._ordered_keys = []
        self._quote_generation = 0
        self.retries = QuoteRetries()
        self._refresh_thread = None
        self.data_ready.connect(self.accept_result)
        self.details_ready.connect(self._accept_details)
        self._detail_instrument = None
        self._detail_generation = 0
        self._detail_busy = False
        self._detail_values = {}
        self._fundamentals = {}
        self._market_breadth = None
        self._overview_quotes = {}
        self._watchlist_quotes = {}
        self.page_timers = {}
        for surface in ("float", "taskbar", "menubar"):
            timer = QTimer(self)
            timer.timeout.connect(partial(self.change_page, surface, 1, automatic=True))
            self.page_timers[surface] = timer

    def _effective_float_metric_rows(self) -> tuple[list[str], list[str]]:
        """排序期间临时补上名称，但不改写用户保存的指标显示配置。"""
        top, bottom = self.window.view_options.float_metric_rows(self.window.visible_metrics)
        if self.sort_header is not None and NAME_METRIC_ID not in top and NAME_METRIC_ID not in bottom:
            top = [NAME_METRIC_ID, *top]
        return top, bottom

    def effective_metric_rows(self, surface: str) -> tuple[list[str], list[str]]:
        """返回指定显示面的有效双行指标（同步浮窗时保留排序补齐的名称）。"""
        options = self.window.view_options
        if surface == "float":
            return self._effective_float_metric_rows()
        if surface == "menubar":
            if options.menubar_sync_metrics:
                return self._effective_float_metric_rows()
            return self.window.get_menubar_metric_rows()
        if options.taskbar_sync_metrics:
            return self._effective_float_metric_rows()
        return self.window.get_taskbar_metric_rows()

    def _effective_visible_metrics(self):
        top, bottom = self._effective_float_metric_rows()
        return top + bottom

    def _available_sort_headers(self):
        """Shared sorting can use any enabled surface's effective metrics."""
        headers = set(metric_headers(self.window.get_surface_metrics("float")))
        options = self.window.view_options
        if options.taskbar_enabled and not options.taskbar_sync_metrics:
            headers.update(metric_headers(self.window.get_surface_metrics("taskbar")))
        if options.menubar_enabled and not options.menubar_sync_metrics:
            headers.update(metric_headers(self.window.get_surface_metrics("menubar")))
        return headers

    def invalidate(self, *, reset_pages=False):
        """自选或配置更改后丢弃在途结果，停止旧行情倒计时。"""
        self._quote_generation += 1
        self._latest_quotes = {}
        self._latest_quotes_by_id = {}
        self._watchlist_quotes.clear()
        self.clear_details()
        if reset_pages:
            self.float_page = self.taskbar_page = self.menubar_page = 0
        self.window.hide_controller.cancel_countdown()
        if hasattr(self.window, "history"):
            self.window.history.invalidate_quotes()

    def metadata_changed(self, previous):
        """Hydrating one legacy entry must not erase other symbols or their histories."""
        current = self.window.watchlist
        changed = {key for key, entry in current.items() if security_identity(previous[key]) != security_identity(entry)}
        if changed:
            self._quote_generation += 1
            for key in changed:
                self._latest_quotes.pop(key, None)
                self._watchlist_quotes.pop(key, None)
                old = self._detail_key(previous[key])
                self._detail_values.pop(old, None)
                self._fundamentals.pop(old, None)
            self._rebuild_quote_index()
            self.window.history.metadata_changed({key: previous[key] for key in changed})
        if self._last_keys:
            self._format_rows({key: self._latest_quotes.get(key) for key in self._last_keys})
            self.reproject(reformat=False)
        if changed and self.window.timer.isActive():
            self.refresh()

    def view_options_changed(self, previous):
        """同步设置只改变有效视图；各显示面的页码仍独立维护。"""
        options = self.window.view_options
        if (previous.float_page_capacity != options.float_page_capacity
                or previous.float_layout_mode != options.float_layout_mode
                or previous.page_settings("float")[0] != options.page_settings("float")[0]
                or previous.float_page_mode != options.float_page_mode):
            self.float_page = 0
        if (previous.taskbar_page_capacity != options.taskbar_page_capacity
                or previous.taskbar_layout_mode != options.taskbar_layout_mode
                or previous.page_settings("taskbar")[0] != options.page_settings("taskbar")[0]
                or previous.taskbar_page_mode != options.taskbar_page_mode):
            self.taskbar_page = 0
        if (previous.menubar_max_items != options.menubar_max_items
                or previous.page_settings("menubar")[0] != options.page_settings("menubar")[0]
                or previous.menubar_page_mode != options.menubar_page_mode):
            self.menubar_page = 0
        self.metrics_changed()

    def metrics_changed(self):
        """各显示面均不再使用当前排序指标时恢复自选顺序。"""
        if self.sort_header is not None and self.sort_header not in self._available_sort_headers():
            self.sort_header = None
            self.float_page = self.taskbar_page = self.menubar_page = 0
            self.window.table.horizontalHeader().setSortIndicatorShown(False)
            self.window.table.verticalHeader().setSortIndicatorShown(False)
        self.reproject()

    def project_rows(self, full_rows: list[dict], color_roles: list[dict], sort_values=None):
        sort_values = sort_values or [{} for _ in full_rows]
        indices = sorted_quote_indices(sort_values, self.sort_header,
                                       descending=self.sort_order == Qt.DescendingOrder)
        self._ordered_rows = [full_rows[i] for i in indices]
        self._ordered_color_roles = [color_roles[i] for i in indices]
        self._ordered_keys = [self._last_keys[i] if i < len(self._last_keys) else None for i in indices]
        self._project_float_page()
        self._project_taskbar_page()
        self._project_menubar_page()
        self.sync_page_timers()
        self.window.presentation_changed.emit()

    def get_page(self, surface):
        options = self.window.view_options
        if surface == "float":
            limit = options.float_page_capacity
        elif surface == "menubar":
            limit = options.menubar_max_items
        else:
            limit = options.taskbar_page_capacity
        mode, _interval = options.page_settings(surface)
        return page_slice(len(self._ordered_rows), limit, mode,
                          getattr(self, f"{surface}_page"))

    def instrument_at(self, surface, row, block=0):
        """Resolve identity through sorting and independent pages."""
        page = self.get_page(surface)
        if not 0 <= row < page.stop - page.start:
            return None
        offset = page.start + row
        key = self._ordered_keys[offset] if offset < len(self._ordered_keys) else None
        entry = self.window.watchlist.get(key)
        return dict(entry) if entry and entry.get("checked") else None

    def _rebuild_quote_index(self):
        index = {}
        for key, entry in self.window.watchlist.items():
            if entry.get("checked") and key in self._latest_quotes:
                ident = (entry.get("market"), entry.get("code"))
                if ident not in index:
                    index[ident] = self._latest_quotes[key]
        self._latest_quotes_by_id = index

    def quote_for(self, instrument):
        """Return the latest accepted quote for this instrument."""
        if not instrument or not self._latest_quotes:
            return None
        ident = (instrument.get("market"), instrument.get("code"))
        cached = self._latest_quotes_by_id.get(ident)
        if cached is not None:
            return cached
        for key, entry in self.window.watchlist.items():
            if entry.get("checked") and entry.get("market") == ident[0] and entry.get("code") == ident[1]:
                return self._latest_quotes.get(key)
        return None

    @staticmethod
    def _detail_key(instrument):
        return tuple(instrument.get(field) for field in ("market", "code", "type"))

    def clear_details(self):
        self.set_detail_instrument(None)
        self._detail_values.clear()
        self._fundamentals.clear()
        self._market_breadth = None
        self._overview_quotes.clear()

    def market_breadth(self):
        return dict(self._market_breadth) if self._market_breadth is not None else None

    def _needs_market_breadth(self) -> bool:
        history = getattr(self.window, "history", None)
        return bool(history is not None and history.needs_market_breadth())

    def sync_market_breadth(self, active: bool):
        if not active:
            self._market_breadth = None

    def _needs_market_overview(self) -> bool:
        history = getattr(self.window, "history", None)
        return bool(history is not None and history.needs_market_overview())

    def sync_market_overview(self, active: bool):
        if not active:
            self._overview_quotes.clear()

    def _needs_watchlist_polling(self) -> bool:
        return bool(self.window.watchlist_page_visible and self.window.watchlist_tracked_codes)

    def _surface_active(self) -> bool:
        return bool(
            (self.window.isVisible() and not self.window.position_controller.collapsed)
            or self.window.taskbar_visible
            or self.window.menubar_visible
            or self.window.history.chart_visible
        )

    def _watchlist_only_polling(self) -> bool:
        return (
            self._needs_watchlist_polling()
            and not self._surface_active()
            and (not self.window.widget_visible or self.window.position_controller.collapsed)
        )

    def sync_watchlist_page(self, active: bool):
        if not active:
            self._watchlist_quotes.clear()

    def watchlist_quotes(self) -> dict:
        """返回自选列表可用的行情快照（含当前浮窗行情与自选页打开期间拉取的持仓行情）。"""
        return {code: dict(quote) for code, quote in {**self._latest_quotes, **self._watchlist_quotes}.items()}

    def _merge_watchlist_quotes(self, raw_data: dict, allowed_keys) -> None:
        if not self.window.watchlist_page_visible:
            self._watchlist_quotes.clear()
            return
        allowed = set(allowed_keys)
        previous = {**self._latest_quotes, **self._watchlist_quotes}
        updated = {code: dict(previous[code], stale=True) for code in allowed if code in previous}
        for code in allowed:
            quote = raw_data.get(code)
            if not isinstance(quote, dict):
                continue
            old = updated.get(code)
            old_time = quote_timestamp(old) if old is not None else None
            new_time = quote_timestamp(quote)
            if old_time is not None and (new_time is None or new_time < old_time):
                continue
            updated[code] = dict(quote)
        self._watchlist_quotes = updated

    def market_overview_quotes(self) -> dict:
        """Return latest accepted quotes for the overview indices without leaking them into watchlist."""
        merged = {}
        for key in MARKET_OVERVIEW_QUOTES:
            candidate = self._overview_quotes.get(key)
            watched = self._latest_quotes.get(key)
            if candidate is None:
                if watched is not None:
                    merged[key] = dict(watched)
            elif watched is None:
                merged[key] = dict(candidate)
            else:
                cand_time = quote_timestamp(candidate)
                watch_time = quote_timestamp(watched)
                if watch_time is not None and (cand_time is None or watch_time > cand_time):
                    merged[key] = dict(watched)
                else:
                    merged[key] = dict(candidate)
        return merged

    def set_detail_instrument(self, instrument):
        """One active chart detail subscription; selection/close invalidates late results."""
        key = self._detail_key(instrument) if instrument else None
        old_key = self._detail_key(self._detail_instrument) if self._detail_instrument else None
        if old_key != key:
            self._detail_generation += 1
            self._detail_instrument = dict(instrument) if instrument else None
            self._refresh_details()

    def details_for(self, instrument):
        key = self._detail_key(instrument)
        quote = self.quote_for(instrument) or {}
        data = self._detail_values.get(key, {})
        return {**self._fundamentals.get(key, ({}, 0))[0],
                **(data.get("activity", {}) if data.get("date") == str(quote.get("date") or "").replace("/", "-") else {})}

    def _refresh_details(self):
        instrument = self._detail_instrument
        if (not instrument or self._detail_busy
                or not (self.window.widget_visible or self.window.history.chart_visible)):
            return
        if not any(entry.get("checked") and (entry.get("market"), entry.get("code")) ==
                   (instrument.get("market"), instrument.get("code")) for entry in self.window.watchlist.values()):
            return
        # Fundamentals don't need the global quote cadence. Activity uses the
        # existing refresh events, with no separate refresh timer.
        key = self._detail_key(instrument)
        cache = self.window.history.cache
        fundamentals, saved = self._fundamentals.get(key, (None, 0))
        if fundamentals is None or not cache.fundamentals_fresh(instrument, fundamentals, saved):
            fundamentals = None
        if ((fundamentals is not None or not self.retries.fundamentals.ready)
                and cache.clock().timestamp() < self._detail_values.get(key, {}).get("next_update", 0)):
            return
        quote = self.quote_for(instrument) or {}
        self._detail_busy = True
        threading.Thread(target=self._detail_worker,
                         args=(self._detail_generation, dict(instrument), quote.get("date"), fundamentals, saved, cache, cache.generation),
                         daemon=True).start()

    def _detail_worker(self, generation, instrument, date, fundamentals, saved_at, cache, cache_generation):
        def is_current():
            return generation == self._detail_generation and cache_generation == cache.generation

        try:
            if fundamentals is None:
                cached = cache.read_fundamentals(instrument)
                if cached is not None:
                    fundamentals, saved_at = cached
            downloaded = fundamentals is None
            fundamental, activity = (request_quote_details(instrument, fundamentals, retries=self.retries)
                                     if is_current() else ({}, {}))
        except Exception:
            log_error("行情详情处理失败")
            fundamental, activity, downloaded = fundamentals or {}, {}, fundamentals is None
        if downloaded and is_current() and self.retries.fundamentals.ready and self.retries.snapshots.ready:
            saved_at = cache.clock().timestamp()
            cache.write_fundamentals(instrument, fundamental, saved_at, generation=cache_generation,
                                     is_current=is_current)
        try:
            self.details_ready.emit((generation, instrument, date, fundamental, activity, saved_at, cache_generation))
        except RuntimeError:
            if isValid(self):
                log_error("行情详情结果发送失败")

    def _accept_details(self, payload):
        self._detail_busy = False
        generation, instrument, date, fundamental, activity, saved_at, cache_generation = payload
        cache = self.window.history.cache
        if (generation != self._detail_generation or not self._detail_instrument or cache_generation != cache.generation
                or not (self.window.widget_visible or self.window.history.chart_visible)):
            self._refresh_details()
            return
        key = self._detail_key(instrument)
        if key != self._detail_key(self._detail_instrument):
            return
        if saved_at:
            self._fundamentals[key] = dict(fundamental), saved_at
        previous = self._detail_values.get(key, {}).get("activity", {})
        if (activity.get("activity_timestamp") is not None and previous.get("activity_timestamp") is not None
                and activity["activity_timestamp"] < previous["activity_timestamp"]):
            activity = previous
        self._detail_values[key] = {"activity": dict(activity), "date": activity.get("activity_date", date),
                                   "next_update": cache.clock().timestamp() + (5 if activity else 30)}
        self.details_updated.emit()

    def history_instruments(self, view="intraday"):
        """Request only histories needed by visible charts or derived metrics."""
        result = {}
        if not self.window.widget_visible:
            return result
        options = self.window.view_options
        for surface in ("float", "taskbar", "menubar"):
            if surface == "float" and (not self.window.isVisible() or self.window.position_controller.collapsed):
                continue
            if surface == "taskbar" and (
                not options.taskbar_enabled
                or (self.window.display_mode not in ("taskbar", "both") and not self.window.taskbar_preview_active)
            ):
                continue
            if surface == "menubar" and (
                not options.menubar_enabled
                or (not self.window.menubar_visible and self.window.display_mode not in ("menubar", "both"))
            ):
                continue
            metrics = self.window.get_surface_metrics(surface)
            trend = view == "intraday" and options.mini_chart_type == "trend" and "kline" in metrics
            average = view == "daily" and options.average_period and "average" in metrics
            ratio = view == "daily" and "volume_ratio" in metrics
            if not (trend or average or ratio):
                continue
            page = self.get_page(surface)
            keys = (self._ordered_keys if view == "daily" and self.sort_header in {"均值", "量比"}
                    else self._ordered_keys[page.start:page.stop])
            for key in keys:
                instrument = self.window.watchlist.get(key)
                if not instrument or not instrument.get("checked"):
                    continue
                if trend or average or (instrument.get("market") in {"sh", "sz", "bj"}
                                        and instrument.get("type") not in {"指", "期"}):
                    result[key] = instrument
        return result

    def _mini_cells(self, rows, headers, keys, *, column_groups=None):
        if "迷你图" not in headers:
            return rows
        column = headers.index("迷你图")
        kind = self.window.view_options.mini_chart_type
        for i, row in enumerate(rows):
            key = keys[i] if i < len(keys) else None
            raw = row[column]
            candle = raw.get("k", ()) if isinstance(raw, dict) else ()
            points = ()
            instrument = self.window.watchlist.get(key) if kind == "trend" else None
            if instrument and instrument.get("checked") and hasattr(self.window, "history"):
                points, reference = self.window.history.mini_chart_data(instrument)
                if len(candle) == 5:
                    candle = (*candle[:4], reference or 0)
            row[column] = MiniChartCell(kind, candle, points)
        if kind == "amplitude":
            groups = [list(range(len(rows)))] if column_groups is None else column_groups
            for indices in groups:
                limits = amplitude_limits(rows[i][column] for i in indices if 0 <= i < len(rows))
                for i in indices:
                    if 0 <= i < len(rows):
                        rows[i][column] = replace(rows[i][column], limits=limits)
        return rows

    def _project_float_page(self):
        if self.window.installing_update:
            return
        page = self.get_page("float")
        self.float_page = page.index
        full_rows = self._ordered_rows[page.start:page.stop]
        color_roles = self._ordered_color_roles[page.start:page.stop]
        options = self.window.view_options

        top_metrics, bottom_metrics = self._effective_float_metric_rows()
        headers = metric_headers(top_metrics + bottom_metrics)
        proj_rows, projected_roles, right_cols = project_quote_columns(full_rows, color_roles, headers)
        grid_rows, grid_cols = options.float_grid_dimensions(len(proj_rows))
        if options.float_lines == 1 and options.float_layout_mode == "matrix" and options.float_metric_direction == "column":
            grouped: dict[int, list[int]] = {}
            for i in range(len(proj_rows)):
                _r, c = matrix_slot(i, grid_rows, grid_cols, options.float_matrix_order)
                grouped.setdefault(c, []).append(i)
            column_groups = list(grouped.values())
        elif options.float_lines == 2 or options.float_metric_direction == "row" or options.float_layout_mode == "horizontal":
            column_groups = [[i] for i in range(len(proj_rows))]
        else:
            column_groups = [list(range(len(proj_rows)))]
        self._mini_cells(proj_rows, headers, self._ordered_keys[page.start:page.stop], column_groups=column_groups)

        is_table = options.float_is_table_mode
        table = self.window.table
        card_view = self.window.card_view
        if is_table:
            transposed = options.float_layout_mode == "horizontal"
            fixed_slots = options.float_max_items if (options.float_limit_enabled and proj_rows) else 0
            self.window.model.set_align_right_cols(right_cols)
            self.window.model.set_rows_headers(
                proj_rows, headers, projected_roles, transposed=transposed, fixed_slots=fixed_slots
            )
            show_header = bool(self.window.header_visible and options.float_allows_header)
            hheader = table.horizontalHeader()
            vheader = table.verticalHeader()
            hheader.setVisible(show_header and not transposed)
            vheader.setVisible(show_header and transposed)
            active_header = vheader if transposed else hheader
            inactive_header = hheader if transposed else vheader
            inactive_header.setSortIndicatorShown(False)
            if self.sort_header in headers:
                active_header.setSortIndicator(headers.index(self.sort_header), self.sort_order)
                active_header.setSortIndicatorShown(True)
            else:
                active_header.setSortIndicatorShown(False)
            table.setVisible(bool(headers))
            card_view.setVisible(False)
        else:
            header_to_col = {header: idx for idx, header in enumerate(headers)}
            top_cols = [header_to_col[h] for h in metric_headers(top_metrics) if h in header_to_col]
            bottom_cols = [header_to_col[h] for h in metric_headers(bottom_metrics) if h in header_to_col]
            self.window.model.set_rows_headers([], headers, [], transposed=False, fixed_slots=0)
            table.horizontalHeader().setSortIndicatorShown(False)
            table.verticalHeader().setSortIndicatorShown(False)
            card_view.set_data(
                rows=proj_rows,
                headers=headers,
                color_roles=projected_roles,
                right_cols=right_cols,
                top_cols=top_cols,
                bottom_cols=bottom_cols,
                lines=options.float_lines,
                layout_mode=options.float_layout_mode,
                metric_direction=options.float_metric_direction,
                dual_direction="column" if options.float_is_dual_column else "row",
                matrix_order=options.float_matrix_order,
                dual_row_align=options.float_dual_row_align,
                grid_rows=grid_rows,
                grid_cols=grid_cols,
                mini_chart_type=options.mini_chart_type,
            )
            table.setVisible(False)
            card_view.setVisible(bool(headers and proj_rows))

        self.window.k_delegate.set_point_size(self.window.font.pointSize())
        self.window.k_column_visible_index = headers.index("迷你图") if "迷你图" in headers else None
        self.window._sync_colors_to_views()

        if not headers:
            self.window._show_message(
                "请在设置面板中选择至少一个显示指标",
                is_error=True,
                kind="metrics",
            )
        elif headers and self.window._message_kind == "metrics":
            self.window._clear_message()

        self.window._fit_to_contents()

    def _project_taskbar_page(self):
        page = self.get_page("taskbar")
        self.taskbar_page = page.index
        options = self.window.view_options
        if options.taskbar_sync_metrics:
            top, bottom = self._effective_float_metric_rows()
            metrics = top + bottom
        else:
            metrics = self.window.get_surface_metrics("taskbar")
        headers = metric_headers(metrics)
        rows, roles, right_cols = project_quote_columns(
            self._ordered_rows[page.start:page.stop], self._ordered_color_roles[page.start:page.stop], headers)
        grid_rows, grid_cols = options.taskbar_grid_dimensions
        if options.effective_taskbar_lines == 1 and options.taskbar_layout_mode == "matrix" and options.taskbar_metric_direction == "column":
            grouped: dict[int, list[int]] = {}
            for i in range(len(rows)):
                _r, c = matrix_slot(i, grid_rows, grid_cols, options.taskbar_matrix_order)
                grouped.setdefault(c, []).append(i)
            groups = list(grouped.values())
        elif (options.effective_taskbar_lines == 2
              or options.taskbar_metric_direction == "row"
              or options.taskbar_layout_mode == "horizontal"):
            groups = [[i] for i in range(len(rows))]
        else:
            groups = None
        self._mini_cells(rows, headers, self._ordered_keys[page.start:page.stop], column_groups=groups)
        self.window.taskbar_model.set_align_right_cols(right_cols)
        self.window.taskbar_model.set_rows_headers(rows, headers, roles)
        self.window._sync_colors_to_views()

    def _project_menubar_page(self):
        page = self.get_page("menubar")
        self.menubar_page = page.index
        if self.window.view_options.menubar_sync_metrics:
            top, bottom = self._effective_float_metric_rows()
            metrics = top + bottom
        else:
            metrics = self.window.get_surface_metrics("menubar")
        headers = metric_headers(metrics)
        rows, roles, right_cols = project_quote_columns(
            self._ordered_rows[page.start:page.stop], self._ordered_color_roles[page.start:page.stop], headers)
        self._mini_cells(rows, headers, self._ordered_keys[page.start:page.stop], column_groups=[[i] for i in range(len(rows))])
        self.window.menubar_model.set_align_right_cols(right_cols)
        self.window.menubar_model.set_rows_headers(rows, headers, roles)
        self.window._sync_colors_to_views()

    def change_page(self, surface, delta, *, automatic=False):
        page = self.get_page(surface)
        if not page.controls:
            return
        setattr(self, f"{surface}_page", (page.index + delta) % page.count)
        if surface == "float":
            self._project_float_page()
        elif surface == "menubar":
            self._project_menubar_page()
        else:
            self._project_taskbar_page()
        self.window.presentation_changed.emit()
        if not automatic and self.page_timers[surface].isActive():
            self.page_timers[surface].start()

    def sync_page_timers(self):
        for surface, timer in self.page_timers.items():
            if surface == "float":
                active = self.window.isVisible() and not self.window.position_controller.collapsed
            elif surface == "menubar":
                active = self.window.menubar_visible
            else:
                active = self.window.taskbar_visible
            mode, seconds = self.window.view_options.page_settings(surface)
            interval = seconds * 1000
            if timer.interval() != interval:
                timer.setInterval(interval)
            if active and self.get_page(surface).controls and mode == "auto":
                if not timer.isActive():
                    timer.start()
            else:
                timer.stop()

    def reproject(self, *, reformat: bool = True):
        if reformat and self._latest_quotes and self._last_keys:
            self._format_rows({key: self._latest_quotes.get(key) for key in self._last_keys})
        self.project_rows(
            self._last_full_rows,
            self._last_color_roles,
            self._last_sort_values,
        )

    def retry_quotes(self):
        if self.retries.can_retry:
            self.retries.reset()
            for values in self._detail_values.values():
                values.pop("next_update", None)
            if self.window.timer.isActive():
                self.refresh()

    def refresh(self):
        """定时入口：将网络请求丢到后台线程执行，避免阻塞 UI。
        若上一轮请求尚未完成则跳过本次刷新，防止请求重叠。"""
        if self.window.installing_update:
            return
        watchlist_only = self._watchlist_only_polling()
        if not watchlist_only and self.window.position_controller.collapsed and not (
            self.window.taskbar_visible or self.window.menubar_visible or self.window.history.chart_visible
        ):
            return
        if watchlist_only:
            request_codes = dict(self.window.watchlist_tracked_codes)
            if not request_codes:
                return
            if not self.retries.snapshots.ready or (self._refresh_thread is not None and self._refresh_thread.is_alive()):
                return
            self._refresh_thread = threading.Thread(
                target=self._fetch_worker,
                args=(request_codes, self._quote_generation, False),
                daemon=True,
            )
            self._refresh_thread.start()
            return
        checked_codes = self.window.checked_codes
        include_overview = self._needs_market_overview()
        tracked_unchecked = (
            self.window.watchlist_unchecked_tracked_codes if self.window.watchlist_page_visible else {}
        )
        if not checked_codes and not include_overview and not tracked_unchecked:
            self.accept_result((True, {}, None))
            return
        if not self.retries.snapshots.ready or (self._refresh_thread is not None and self._refresh_thread.is_alive()):
            return
        include_breadth = self._needs_market_breadth()
        request_codes = {}
        if include_overview:
            request_codes.update(MARKET_OVERVIEW_QUOTES)
        if tracked_unchecked:
            request_codes.update(tracked_unchecked)
        request_codes.update(checked_codes)
        self._refresh_thread = threading.Thread(
            target=self._fetch_worker,
            args=(request_codes, self._quote_generation, include_breadth),
            daemon=True,
        )
        self._refresh_thread.start()

    def _fetch_worker(self, codes: dict, generation: int, include_breadth: bool = False):
        """后台线程：执行网络请求，结果经 data_ready 信号回到主线程。"""
        payload = fetch_quote_result(codes, include_breadth=include_breadth, retry=self.retries.snapshots)
        try:
            self.data_ready.emit((*payload, generation))
        except RuntimeError:
            if isValid(self):
                log_error("行情结果发送失败")

    def _format_rows(self, data):
        full_rows = []
        full_color_roles = []
        sort_values = []
        options = QuoteDisplayOptions(
            name_length=self.window.name_length,
            code_visible=self.window.code_visible,
            type_visible=self.window.type_visible,
            unit_mode=self.window.unit_mode,
            average_period=self.window.view_options.average_period,
        )
        for c, d in data.items():
            entry = self.window.watchlist.get(c) or {}
            code_info = self.window.codes_list.get(c, {})
            type_ = entry.get("type") or code_info.get("type")
            market = entry.get("market") or code_info.get("market") or ""
            display_code = entry.get("code") or code_info.get("code") or c
            if not d or d.get("stale"):
                label = entry.get("name") or (d or {}).get("name") or display_code
                full_rows.append({"名称": label, "现价": "未更新" if d else "暂无"})
                full_color_roles.append({})
                sort_values.append({})
                continue
            derived = (self.window.history.quote_metrics({**code_info, **entry}, d)
                       if hasattr(self.window, "history") else {})
            row, color_roles, row_sort_values = format_quote(
                d, type_, display_code, market=market,
                cost=entry.get("cost"), options=options, **derived,
            )
            full_rows.append(row)
            full_color_roles.append(color_roles)
            sort_values.append(row_sort_values)

        self._last_full_rows = full_rows
        self._last_color_roles = full_color_roles
        self._last_sort_values = sort_values

    def accept_result(self, payload):
        """主线程：处理请求结果并更新表格。payload = (ok, data, error)"""
        # 启动时发出的首轮请求可能晚于更新包校验完成。
        if self.window.installing_update:
            return
        watchlist_only = self._watchlist_only_polling()
        if not watchlist_only and self.window.position_controller.collapsed and not (
            self.window.taskbar_visible or self.window.menubar_visible or self.window.history.chart_visible
        ):
            return
        ok, data, error = payload[:3]
        if len(payload) > 3 and payload[3] != self._quote_generation:
            return
        if watchlist_only:
            self._merge_watchlist_quotes(data if ok and isinstance(data, dict) else {}, self.window.watchlist_tracked_codes)
            self.quotes_updated.emit()
            return
        raw_data = data if ok and isinstance(data, dict) else {}
        raw_breadth = raw_data.get(MARKET_BREADTH_KEY)
        raw_overview = {code: raw_data[code] for code in MARKET_OVERVIEW_QUOTES if code in raw_data}
        tracked_unchecked = (
            self.window.watchlist_unchecked_tracked_codes if self.window.watchlist_page_visible else {}
        )
        checked_codes = self.window.checked_codes
        if not checked_codes:
            ok, data = True, {}
        elif ok:
            # 请求期间可能删除、取消勾选或调整顺序，以当前自选列表为准。
            data = {code: raw_data[code] for code in checked_codes if code in raw_data}
        if not ok:
            self._latest_quotes = {key: dict(value, stale=True) for key, value in self._latest_quotes.items()}
            self._overview_quotes = {key: dict(value, stale=True) for key, value in self._overview_quotes.items()}
            self._rebuild_quote_index()
            self._merge_watchlist_quotes({}, tracked_unchecked)
            self.quotes_updated.emit()
            self.window.hide_controller.cancel_countdown()
            self.window._show_message(error or "请求失败", is_error=True)
            self.window._fit_to_contents()
            return

        previous = self._latest_quotes
        for code, quote in data.items():
            old = previous.get(code)
            old_time = quote_timestamp(old) if old is not None else None
            new_time = quote_timestamp(quote)
            # Equal-second snapshots can contain newer prices/volumes. A known
            # accepted timestamp must not be replaced by an older or unknown one.
            if old_time is not None and (new_time is None or new_time < old_time):
                data[code] = old

        self._last_keys = list(checked_codes)
        # Retain the last accepted time through partial/empty responses, so a
        # later response cannot roll back an instrument that was briefly absent.
        self._latest_quotes = {code: dict(data[code]) if code in data else dict(previous[code], stale=True)
                               for code in checked_codes if code in data or code in previous}
        self._rebuild_quote_index()
        self._merge_watchlist_quotes(raw_data, tracked_unchecked)

        if not self._needs_market_breadth():
            self._market_breadth = None
        elif isinstance(raw_breadth, dict) and _is_newer_breadth(self._market_breadth, raw_breadth):
            self._market_breadth = dict(raw_breadth)
        if not self._needs_market_overview():
            self._overview_quotes.clear()
        else:
            for code in self._overview_quotes.keys() - raw_overview.keys():
                self._overview_quotes[code] = dict(self._overview_quotes[code], stale=True)
            for code, quote in raw_overview.items():
                old = self._overview_quotes.get(code)
                old_time = quote_timestamp(old) if old is not None else None
                new_time = quote_timestamp(quote)
                if old_time is not None and (new_time is None or new_time < old_time):
                    continue
                self._overview_quotes[code] = dict(quote)

        if hasattr(self.window, "history"):
            self.window.history.sync_quotes()

        self._format_rows({key: self._latest_quotes.get(key) for key in self._last_keys})
        if checked_codes:
            self.window._clear_message()
        else:
            self.window._show_message("请在设置面板中添加自选股", is_error=True)
        self.project_rows(self._last_full_rows, self._last_color_roles, self._last_sort_values)
        self.window.hide_controller.quotes_refreshed(data)
        self.quotes_updated.emit()
        self._refresh_details()

    def set_sort(self, header: str, order):
        if header not in SORTABLE_HEADERS:
            return
        if header not in self._available_sort_headers():
            return
        order = Qt.SortOrder(order)
        if self.sort_header == header and self.sort_order == order:
            return
        self.sort_header = header
        self.sort_order = order
        self.float_page = self.taskbar_page = self.menubar_page = 0
        self.reproject()

    def clear_sort(self):
        if self.sort_header is None:
            return
        self.sort_header = None
        self.float_page = self.taskbar_page = self.menubar_page = 0
        self.window.table.horizontalHeader().setSortIndicatorShown(False)
        self.window.table.verticalHeader().setSortIndicatorShown(False)
        self.reproject()

    def header_clicked(self, section: int):
        orientation = Qt.Orientation.Vertical if self.window.model.transposed else Qt.Orientation.Horizontal
        header_name = self.window.model.headerData(
            section, orientation, Qt.ItemDataRole.DisplayRole
        )
        if header_name not in SORTABLE_HEADERS:
            return
        if self.sort_header != header_name:
            self.set_sort(header_name, Qt.SortOrder.DescendingOrder)
        elif self.sort_order == Qt.SortOrder.DescendingOrder:
            self.set_sort(header_name, Qt.SortOrder.AscendingOrder)
        else:
            self.clear_sort()
