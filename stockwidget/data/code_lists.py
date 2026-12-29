# -*- coding: utf-8 -*-
"""分类代码列表的本地加载、状态检查和远端同步。"""

import base64
from datetime import date, datetime, time as date_time, timedelta, timezone
import json
from threading import RLock
from time import monotonic

import requests
from PySide6.QtCore import QFile, QIODevice

from stockwidget.constants import (
    CODES_SOURCE_URLS,
    CODES_STATUS_FILE,
    CODE_LIST_FILES,
    CODE_LIST_LABELS,
)
from stockwidget.core.config_store import data_cache_dir, load_file, save_file
from stockwidget.core.exchange_rates import FX_CODES
from stockwidget.data.network_errors import report_request_error
from stockwidget.diagnostics import log_error


CODES_CHECK_HOUR = 9
CODES_RETRY_SECONDS = 30 * 60
CODES_HTTP_TIMEOUT = (3, 15)
CODES_DOWNLOAD_SECONDS = 60
_UTC8 = timezone(timedelta(hours=8))


def load_json_from_resource(path: str) -> dict:
    """读取内置代码表；缺失或损坏时让调用方回退到本地缓存。"""
    file = QFile(path)
    if not file.open(QIODevice.ReadOnly | QIODevice.Text):
        log_error("内置代码表读取失败")
        return {}
    try:
        data = json.loads(bytes(file.readAll()).decode("utf-8"))
        return data if isinstance(data, dict) else {}
    except ValueError:
        log_error("内置代码表解析失败")
        return {}
    finally:
        file.close()


def _time_utc8(now: datetime | None = None) -> datetime:
    if now is None:
        return datetime.now(_UTC8)
    if now.tzinfo is None:
        return now.replace(tzinfo=_UTC8)
    return now.astimezone(_UTC8)


def _next_workday(value):
    value += timedelta(days=1)
    while value.weekday() >= 5:
        value += timedelta(days=1)
    return value


def next_code_check_delay(now: datetime | None = None) -> int:
    """返回下一次工作日 9:00 的等待秒数。"""
    current = _time_utc8(now)
    today_target = datetime.combine(
        current.date(), date_time(CODES_CHECK_HOUR), _UTC8
    )
    if current.weekday() < 5 and current < today_target:
        target_date = current.date()
    else:
        target_date = _next_workday(current.date())
    target = datetime.combine(target_date, date_time(CODES_CHECK_HOUR), _UTC8)
    return max(1, int((target - current).total_seconds()))


class CodeDownloadError(RuntimeError):
    """可向用户展示的下载失败原因。"""


def fetch_json_from_url(url: str, timeout=CODES_HTTP_TIMEOUT):
    """分别限制连接与读取等待，并在分块下载时检查总耗时。"""
    started = monotonic()
    try:
        with requests.get(
            url,
            timeout=timeout,
            stream=True,
            headers={"Cache-Control": "no-cache", "User-Agent": "StockWidget"},
        ) as response:
            response.raise_for_status()
            chunks = []
            for chunk in response.iter_content(chunk_size=64 * 1024):
                if monotonic() - started > CODES_DOWNLOAD_SECONDS:
                    raise CodeDownloadError("下载耗时过长")
                chunks.append(chunk)
            data = json.loads(b"".join(chunks))
            # Gitee 的公开文件 API 使用 Base64 包装，原始文件接口受限时仍可用。
            if "/api/v5/repos/" in url:
                if not isinstance(data, dict) or data.get("encoding") != "base64":
                    raise CodeDownloadError("文件 API 未返回有效内容")
                content = data.get("content")
                if not isinstance(content, str):
                    raise CodeDownloadError("文件 API 缺少内容")
                data = json.loads(base64.b64decode(content))
            if not isinstance(data, dict):
                raise CodeDownloadError("返回内容不是代码数据")
            return data
    except requests.RequestException as exc:
        raise CodeDownloadError(report_request_error("代码列表下载", exc)) from exc
    except ValueError as exc:
        log_error("代码列表响应解析失败")
        raise CodeDownloadError("返回内容不是有效 JSON") from exc
    except CodeDownloadError:
        log_error("代码列表下载超时或响应无效")
        raise


def _valid_date(value) -> bool:
    try:
        return isinstance(value, str) and date.fromisoformat(value).isoformat() == value
    except ValueError:
        return False


def _valid_codes(data) -> bool:
    return (
        isinstance(data, dict)
        and isinstance(data.get("codes"), dict)
        and bool(data["codes"])
        and _valid_date(data.get("last_update"))
    )


def _status_run_time(status: dict) -> str:
    """返回可排序的状态运行时间，兼容只有 run_date 的旧状态文件。"""
    for key in ("started_at", "completed_at", "run_date"):
        value = str((status or {}).get(key) or "").strip()
        if value:
            return value
    return ""


def _valid_status(status) -> bool:
    return (
        isinstance(status, dict)
        and _valid_date(status.get("run_date"))
        and bool(_status_run_time(status))
        and isinstance(status.get("files"), dict)
    )


def _matches_file(payload, expected):
    return (_valid_codes(payload) and (not expected or payload["last_update"] == expected)
            and all(isinstance(row, dict) for row in payload["codes"].values()))


def _failed_categories(status):
    files = status.get("files", {})
    return {name for name in CODE_LIST_FILES if isinstance(files.get(name), dict) and files[name].get("error")}


def _partial_update_message(status, failed):
    labels = "、".join(CODE_LIST_LABELS[name] for name in CODE_LIST_FILES if name in failed)
    # 只映射已知原因，绝不直接显示远端的错误文本、请求地址或凭据。
    reason = ""
    if len(failed) == 1 and status["files"][next(iter(failed))].get("error_message") == "响应不是有效 JSON":
        reason = "，数据源返回的内容无法解析为 JSON"
    return f"{labels or '辅助数据'}未更新{reason}。"


def _current_status(status, local, pending_run, payloads):
    if not _valid_status(status) or _status_run_time(status) < max(_status_run_time(local), pending_run):
        return False
    # Legacy manifests had no per-file metadata. A partial modern manifest is
    # not a legacy one and must never silently certify all categories.
    if not status["files"]:
        return not local.get("files")
    for name in CODE_LIST_FILES:
        entry = status["files"].get(name)
        if not isinstance(entry, dict):
            return False
        if entry.get("error"):
            continue
        expected = entry.get("last_update")
        if not _valid_date(expected) or expected < payloads.get(name, {}).get("last_update", ""):
            return False
    return True


class CodeListManager:
    """一次性加载各分类，并在内存中维护合并后的代码索引。"""

    def __init__(self, fetcher=fetch_json_from_url):
        self._fetcher = fetcher
        self._lock = RLock()
        self._payloads: dict[str, dict] = {}
        self._codes: dict[str, dict] = {}
        self._state = "cached"
        self._state_date = ""
        self._local_status: dict = {}
        self._preferred_source = CODES_SOURCE_URLS[0]
        self._failed_sources = set()
        self._last_error = ""
        self._failed_files = set()
        self._pending_run = ""
        self._pending_downloads: dict[str, dict] = {}

    def load_local(self) -> dict:
        """逐份选择 qrc 与本地缓存中内容日期较新的有效版本。"""
        selected = {}
        directory = data_cache_dir()
        for filename in CODE_LIST_FILES:
            resource = load_json_from_resource(f":/{filename}")
            local = load_file(filename, directory=directory)
            candidates = [data for data in (resource, local) if _matches_file(data, None)]
            if candidates:
                # 同日时本地缓存排在后面并胜出。
                selected[filename] = max(
                    enumerate(candidates),
                    key=lambda item: (str(item[1].get("last_update") or ""), item[0]),
                )[1]
        local_status = load_file(CODES_STATUS_FILE, directory=directory)
        with self._lock:
            self._payloads = selected
            self._local_status = local_status if _valid_status(local_status) else {}
            self._failed_files = _failed_categories(self._local_status)
            self._rebuild_codes_locked()
            self._state = "cached"
            self._state_date = str(self._local_status.get("run_date") or "")
            return self._codes

    def codes(self) -> dict:
        with self._lock:
            return self._codes

    def state(self) -> tuple[str, str]:
        with self._lock:
            return self._state, self._state_date

    def last_error(self) -> str:
        with self._lock:
            return self._last_error

    def category_stats(self) -> list[dict]:
        """按固定类别顺序返回每份代码列表的证券数量与更新时间。"""
        with self._lock:
            stats = []
            for filename in CODE_LIST_FILES:
                payload = self._payloads.get(filename)
                if _valid_codes(payload):
                    count = len(payload["codes"])
                    last_update = str(payload.get("last_update") or "").strip()
                else:
                    count = 0
                    last_update = ""
                stats.append({
                    "filename": filename,
                    "label": CODE_LIST_LABELS.get(filename, filename),
                    "count": count,
                    "error": filename in self._failed_files,
                    "last_update": last_update,
                })
            return stats

    def begin_remote_check(self) -> None:
        """再次检查期间保留上次已确认的未更新类别。"""
        with self._lock:
            if self._state != "partial":
                self._state = "cached"
                self._last_error = ""
            self._failed_files = _failed_categories(self._local_status)
        self._failed_sources.clear()

    def sync_remote(self, now: datetime | None = None) -> dict:
        """逐份核对实际使用中的代码表。相同批次也要修复损坏后回退到旧资源的分类。"""
        current = _time_utc8(now)
        self.begin_remote_check()
        with self._lock:
            local = self._local_status
            payloads = dict(self._payloads)
        local_run = _status_run_time(local)
        status = self._fetch_remote(
            CODES_STATUS_FILE, validator=lambda value: _current_status(value, local, self._pending_run, payloads)
        )
        if status is None:
            return self._sync_result(CODES_RETRY_SECONDS)

        run = _status_run_time(status)
        if self._pending_run != run:
            self._pending_run = run
            self._pending_downloads.clear()
        files = status["files"]
        failed = _failed_categories(status)
        if len(failed) == len(CODE_LIST_FILES):
            with self._lock:
                self._failed_files = failed
                self._last_error = "服务器未能更新任何类别。"
            return self._sync_result(CODES_RETRY_SECONDS)
        previous_failures = _failed_categories(local)
        legacy_refresh = not files and (run > local_run or not all(name in payloads for name in CODE_LIST_FILES))
        downloaded = {}
        for name in CODE_LIST_FILES:
            if name in failed:
                continue
            entry = files.get(name, {})
            expected = entry.get("last_update")
            cached = payloads.get(name)
            # Multiple runs can change the same file on the same calendar day.
            revised = entry.get("updated") and (run > local_run or name in previous_failures)
            if not legacy_refresh and not revised and _valid_codes(cached) and (
                    not expected or cached["last_update"] == expected):
                continue
            payload = self._pending_downloads.get(name)
            if not _matches_file(payload, expected):
                minimum = (cached or {}).get("last_update", "")
                payload = self._fetch_remote(
                    name, validator=lambda data: _matches_file(data, expected) and data["last_update"] >= minimum
                )
                if payload is None:
                    with self._lock:
                        self._failed_files = failed | {name}
                    return self._sync_result(CODES_RETRY_SECONDS)
                self._pending_downloads[name] = payload
            if payload is not cached:
                downloaded[name] = payload

        directory = data_cache_dir()
        has_errors = bool(failed or status.get("has_errors"))
        try:
            for name, payload in downloaded.items():
                save_file(payload, name, directory=directory)
            # 清单同时记录检查日期与各类失败标记。成功项落盘后才保存，避免重启重复下载。
            if downloaded or status != local:
                save_file(status, CODES_STATUS_FILE, directory=directory)
        except OSError:
            log_error("代码列表缓存保存失败")
            with self._lock:
                self._last_error = "代码缓存保存失败，请检查目录权限和剩余空间"
            return self._sync_result(CODES_RETRY_SECONDS)

        with self._lock:
            if downloaded:
                self._payloads.update(downloaded)
                self._rebuild_codes_locked()
            self._local_status = status
            self._pending_downloads.clear()
            self._failed_files = failed
            self._last_error = _partial_update_message(status, failed) if has_errors else ""
        delay = CODES_RETRY_SECONDS if has_errors else next_code_check_delay(current)
        return self._sync_result(delay, updated=tuple(downloaded), state="partial" if has_errors else "current")

    def _sync_result(self, retry_seconds: int, *, updated=(), state="cached") -> dict:
        with self._lock:
            self._state = state
            self._state_date = str(self._local_status.get("run_date") or "")
            return {
                "state": self._state,
                "date": self._state_date,
                "retry_seconds": retry_seconds,
                "updated": updated,
            }

    def _fetch_remote(self, filename: str, validator=None):
        errors = []
        sources = sorted(
            CODES_SOURCE_URLS,
            key=lambda source: (source in self._failed_sources, source != self._preferred_source),
        )
        for template in sources:
            url = template.format(name=filename)
            try:
                data = self._fetcher(url)
            except requests.RequestException as exc:
                error = report_request_error("代码列表下载", exc)
            except CodeDownloadError as exc:
                error = str(exc)
            except ValueError:
                error = "代码列表响应解析失败"
            else:
                if isinstance(data, dict) and (validator is None or validator(data)):
                    self._preferred_source = template
                    return data
                error = "内容缺失或格式不正确"
                log_error("代码列表内容缺失或格式不正确")
            source_name = (
                "GitHub" if "githubusercontent" in template
                else "Gitee API" if "/api/" in template else "Gitee"
            )
            self._failed_sources.add(template)
            errors.append(f"{source_name}：{error}")
        with self._lock:
            self._last_error = f"{filename} 更新失败；" + "；".join(errors)
        return None

    def _rebuild_codes_locked(self) -> None:
        merged = {}
        for filename in CODE_LIST_FILES:
            payload = self._payloads.get(filename)
            if _valid_codes(payload):
                merged.update(payload["codes"])
        self._codes = {**merged, **FX_CODES}
