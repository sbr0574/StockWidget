"""行情请求生命周期、共享排序与浮窗 / 任务栏分页投影。

FloatLabel 持有配置和 Qt 视图，QuotePresenter 独占行情缓存、请求代数、
排序和页码。设置通过窗口入口修改，两个显示面共用此展示控制器。
"""

from functools import partial
from dataclasses import replace
import threading

from PySide6.QtCore import QObject, Qt, QTimer, Signal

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
from stockwidget.core.view_options import column_ranges, page_slice
from stockwidget.core.window_rules import quote_timestamp
from stockwidget.data.quotes import MARKET_BREADTH_KEY, fetch_quote_result, request_quote_details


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

    def _effective_visible_metrics(self):
        """排序期间强制显示名称，但不改写用户保存的指标显示配置。"""
        metrics = list(self.window.visible_metrics)
        if self.sort_header is not None and NAME_METRIC_ID not in metrics:
            metrics.insert(0, NAME_METRIC_ID)
        return metrics

    def _available_sort_headers(self):
        """Shared sorting can use either enabled surface's effective metrics."""
        headers = set(metric_headers(self.window.visible_metrics))
        options = self.window.view_options
        if options.taskbar_enabled and not options.taskbar_sync_metrics:
            headers.update(metric_headers(options.taskbar_metrics))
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

    def view_options_changed(self, previous):
        """同步设置只改变有效视图；各显示面的页码仍独立维护。"""
        options = self.window.view_options
        limit_keys = {"float": "float_max_rows", "taskbar": "taskbar_rows", "menubar": "menubar_max_items"}
        for surface, limit in limit_keys.items():
            if (getattr(previous, limit) != getattr(options, limit)
                    or previous.page_settings(surface)[0] != options.page_settings(surface)[0]
                    or getattr(previous, f"{surface}_page_mode") != getattr(options, f"{surface}_page_mode")
                    or previous.split_settings(surface)[0] != options.split_settings(surface)[0]
                    or (surface == "float" and previous.float_paging_enabled != options.float_paging_enabled)):
                setattr(self, f"{surface}_page", 0)
        self.metrics_changed()

    def metrics_changed(self):
        """两处均不再使用当前排序指标时恢复自选顺序。"""
        if self.sort_header is not None and self.sort_header not in self._available_sort_headers():
            self.sort_header = None
            self.float_page = self.taskbar_page = self.menubar_page = 0
            self.window.table.horizontalHeader().setSortIndicatorShown(False)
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
            limit = options.float_max_rows if options.float_paging_enabled else 0
        elif surface == "menubar":
            limit = options.menubar_max_items
        else:
            limit = options.taskbar_rows
        if options.split_settings(surface)[0]:
            limit *= 2
        mode, _interval = options.page_settings(surface)
        return page_slice(len(self._ordered_rows), limit, mode,
                          getattr(self, f"{surface}_page"))

    def instrument_at(self, surface, row, block=0):
        """Resolve identity through sorting, independent pages and split columns."""
        page = self.get_page(surface)
        ranges = column_ranges(page.stop - page.start, self.window.view_options.split_settings(surface)[0])
        if not 0 <= block < len(ranges):
            return None
        start, stop = ranges[block]
        if not 0 <= row < stop - start:
            return None
        offset = page.start + start + row
        key = self._ordered_keys[offset] if offset < len(self._ordered_keys) else None
        return self.window.checked_codes.get(key)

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
        merged = {code: dict(quote) for code, quote in self._watchlist_quotes.items()}
        for code, quote in self._latest_quotes.items():
            old = merged.get(code)
            old_time = quote_timestamp(old) if old is not None else None
            new_time = quote_timestamp(quote)
            if old is None or old_time is None or (new_time is not None and new_time >= old_time):
                merged[code] = dict(quote)
        return merged

    def _merge_watchlist_quotes(self, raw_data: dict, allowed_keys) -> None:
        if not self.window.watchlist_page_visible:
            self._watchlist_quotes.clear()
            return
        allowed = set(allowed_keys)
        updated = {code: dict(quote) for code, quote in self._watchlist_quotes.items() if code in allowed}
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
        if not any((entry.get("market"), entry.get("code")) == (instrument.get("market"), instrument.get("code"))
                   for entry in self.window.checked_codes.values()):
            return
        # Fundamentals don't need the global quote cadence. Activity uses the
        # existing refresh events, with no separate refresh timer.
        key = self._detail_key(instrument)
        cache = self.window.history.cache
        fundamentals, saved = self._fundamentals.get(key, (None, 0))
        if fundamentals is None or not cache.fundamentals_fresh(instrument, fundamentals, saved):
            fundamentals = None
        if fundamentals is not None and cache.clock().timestamp() < self._detail_values.get(key, {}).get("next_update", 0):
            return
        quote = self.quote_for(instrument) or {}
        self._detail_busy = True
        threading.Thread(target=self._detail_worker,
                         args=(self._detail_generation, dict(instrument), quote.get("date"), fundamentals, saved, cache, cache.generation),
                         daemon=True).start()

    def _detail_worker(self, generation, instrument, date, fundamentals, saved_at, cache, cache_generation):
        try:
            if fundamentals is None:
                cached = cache.read_fundamentals(instrument)
                if cached is not None:
                    fundamentals, saved_at = cached
            downloaded = fundamentals is None
            fundamental, activity = request_quote_details(instrument, fundamentals)
        except Exception:
            fundamental, activity, downloaded = fundamentals or {}, {}, fundamentals is None
        if downloaded:
            saved_at = cache.clock().timestamp()
        try:
            self.details_ready.emit((generation, instrument, date, fundamental, activity, saved_at, cache_generation, downloaded))
        except RuntimeError:
            pass

    def _accept_details(self, payload):
        self._detail_busy = False
        generation, instrument, date, fundamental, activity, saved_at, cache_generation, downloaded = payload
        cache = self.window.history.cache
        if (generation != self._detail_generation or not self._detail_instrument or cache_generation != cache.generation
                or not (self.window.widget_visible or self.window.history.chart_visible)):
            self._refresh_details()
            return
        key = self._detail_key(instrument)
        if key != self._detail_key(self._detail_instrument):
            return
        self._fundamentals[key] = dict(fundamental), saved_at
        if downloaded:
            cache.write_fundamentals(instrument, fundamental, saved_at, generation=cache_generation)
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
                instrument = self.window.checked_codes.get(key)
                if instrument and (trend or average or (instrument.get("market") in {"sh", "sz", "bj"}
                                                        and instrument.get("type") not in {"指", "期"})):
                    result[key] = instrument
        return result

    def _mini_cells(self, rows, headers, keys, split=False):
        if "迷你图" not in headers:
            return rows
        column = headers.index("迷你图")
        kind = self.window.view_options.mini_chart_type
        for i, row in enumerate(rows):
            key = keys[i] if i < len(keys) else None
            raw = row[column]
            candle = raw.get("k", ()) if isinstance(raw, dict) else ()
            instrument = self.window.checked_codes.get(key)
            points = ()
            if kind == "trend" and instrument and hasattr(self.window, "history"):
                points, reference = self.window.history.mini_chart_data(instrument)
                if len(candle) == 5:
                    candle = (*candle[:4], reference or 0)
            row[column] = MiniChartCell(kind, candle, points)
        if kind == "amplitude":
            for start, stop in column_ranges(len(rows), split):
                limits = amplitude_limits(row[column] for row in rows[start:stop])
                for row in rows[start:stop]:
                    row[column] = replace(row[column], limits=limits)
        return rows

    def _project_float_page(self):
        page = self.get_page("float")
        self.float_page = page.index
        full_rows = self._ordered_rows[page.start:page.stop]
        color_roles = self._ordered_color_roles[page.start:page.stop]

        # 名称与其余指标统一按用户配置顺序展开；排序期间名称被临时补到首列。
        headers = metric_headers(self._effective_visible_metrics())

        proj_rows, projected_roles, right_cols = project_quote_columns(full_rows, color_roles, headers)
        split, separator = self.window.view_options.split_settings("float")
        self._mini_cells(proj_rows, headers, self._ordered_keys[page.start:page.stop], split)
        ranges = column_ranges(len(proj_rows), split)
        for model, (start, stop) in zip((self.window.model, self.window.right_model), ranges):
            model.set_align_right_cols(right_cols)
            model.set_rows_headers(proj_rows[start:stop], headers, projected_roles[start:stop])
        if not split:
            self.window.right_model.set_rows_headers([], headers, [])
        self.window.table.setVisible(bool(headers))
        self.window.right_table.setVisible(bool(headers) and split)
        self.window.split_separator.setVisible(bool(headers) and split and separator)
        self.window._sync_colors_to_views()

        old_kline_col = self.window.k_column_visible_index
        new_kline_col = headers.index("迷你图") if "迷你图" in headers else None
        for table, delegate, default in ((self.window.table, self.window.k_delegate, self.window._default_item_delegate),
                                         (self.window.right_table, self.window.right_k_delegate, self.window._right_default_delegate)):
            if old_kline_col is not None and old_kline_col != new_kline_col:
                table.setItemDelegateForColumn(old_kline_col, default)
            if new_kline_col is not None:
                delegate.set_point_size(self.window.font.pointSize())
                table.setItemDelegateForColumn(new_kline_col, delegate)
            header = table.horizontalHeader()
            if self.sort_header in headers:
                header.setSortIndicator(headers.index(self.sort_header), self.sort_order)
                header.setSortIndicatorShown(True)
            else:
                header.setSortIndicatorShown(False)
        self.window.k_column_visible_index = new_kline_col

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
        metrics = self._effective_visible_metrics() if self.window.view_options.taskbar_sync_metrics else self.window.view_options.taskbar_metrics
        headers = metric_headers(metrics)
        rows, roles, right_cols = project_quote_columns(
            self._ordered_rows[page.start:page.stop], self._ordered_color_roles[page.start:page.stop], headers)
        self._mini_cells(rows, headers, self._ordered_keys[page.start:page.stop],
                         self.window.view_options.split_settings("taskbar")[0])
        self.window.taskbar_model.set_align_right_cols(right_cols)
        self.window.taskbar_model.set_rows_headers(rows, headers, roles)
        self.window._sync_colors_to_views()

    def _project_menubar_page(self):
        page = self.get_page("menubar")
        self.menubar_page = page.index
        metrics = (self._effective_visible_metrics()
                   if self.window.view_options.menubar_sync_metrics
                   else self.window.get_surface_metrics("menubar"))
        headers = metric_headers(metrics)
        rows, roles, right_cols = project_quote_columns(
            self._ordered_rows[page.start:page.stop], self._ordered_color_roles[page.start:page.stop], headers)
        self._mini_cells(rows, headers, self._ordered_keys[page.start:page.stop], False)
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
            self._format_rows({key: self._latest_quotes[key] for key in self._last_keys if key in self._latest_quotes})
        self.project_rows(
            self._last_full_rows,
            self._last_color_roles,
            self._last_sort_values,
        )

    def refresh(self):
        """定时入口：将网络请求丢到后台线程执行，避免阻塞 UI。
        若上一轮请求尚未完成则跳过本次刷新，防止请求重叠。"""
        watchlist_only = self._watchlist_only_polling()
        if not watchlist_only and self.window.position_controller.collapsed and not (
            self.window.taskbar_visible or self.window.menubar_visible or self.window.history.chart_visible
        ):
            return
        if watchlist_only:
            request_codes = dict(self.window.watchlist_tracked_codes)
            if not request_codes:
                return
            if self._refresh_thread is not None and self._refresh_thread.is_alive():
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
        if self._refresh_thread is not None and self._refresh_thread.is_alive():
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
        payload = (fetch_quote_result(codes, include_breadth=True)
                   if include_breadth else fetch_quote_result(codes))
        try:
            self.data_ready.emit((*payload, generation))
        except RuntimeError:
            # The owning window may have been destroyed while the request was running.
            pass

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
        watchlist_only = self._watchlist_only_polling()
        if not watchlist_only and self.window.position_controller.collapsed and not (
            self.window.taskbar_visible or self.window.menubar_visible or self.window.history.chart_visible
        ):
            return
        ok, data, error = payload[:3]
        if len(payload) > 3 and payload[3] != self._quote_generation:
            return
        if watchlist_only:
            if ok and isinstance(data, dict):
                self._merge_watchlist_quotes(data, self.window.watchlist_tracked_codes)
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

        self._last_keys = list(data)
        # Retain the last accepted time through partial/empty responses, so a
        # later response cannot roll back an instrument that was briefly absent.
        self._latest_quotes = {code: dict(data.get(code, previous.get(code)))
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
            for code, quote in raw_overview.items():
                old = self._overview_quotes.get(code)
                old_time = quote_timestamp(old) if old is not None else None
                new_time = quote_timestamp(quote)
                if old_time is not None and (new_time is None or new_time < old_time):
                    continue
                self._overview_quotes[code] = dict(quote)

        if hasattr(self.window, "history"):
            self.window.history.sync_quotes()

        self._format_rows(data)
        if data:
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
        self.reproject()

    def header_clicked(self, section: int):
        header_name = self.window.model.headerData(
            section, Qt.Orientation.Horizontal, Qt.ItemDataRole.DisplayRole
        )
        if header_name not in SORTABLE_HEADERS:
            return
        if self.sort_header != header_name:
            self.set_sort(header_name, Qt.SortOrder.DescendingOrder)
        elif self.sort_order == Qt.SortOrder.DescendingOrder:
            self.set_sort(header_name, Qt.SortOrder.AscendingOrder)
        else:
            self.clear_sort()
