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
_PENDING_FILES = "_client_pending_files"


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


def _pending_files(status):
    """只读本机记录的缺项。清单里的 error 和 has_errors 属于服务器采集任务。"""
    pending = status.get(_PENDING_FILES)
    if not isinstance(pending, list):
        return set()
    return {name for name in CODE_LIST_FILES if name in pending}


def _download_errors(failures):
    # 多个文件遇到相同问题时合并提示，不展示服务器采集日志。
    groups = {}
    for name, reason in failures.items():
        groups.setdefault(reason, []).append(CODE_LIST_LABELS[name])
    return "\n".join(f"{'、'.join(labels)}下载失败（{reason}）" for reason, labels in groups.items())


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
        expected = entry.get("last_update")
        if not expected and entry.get("error"):
            # 没有版本日期时必须直接检查已发布的 JSON。
            continue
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
            self._last_error = ""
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
            pending = _pending_files(self._local_status)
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
                    "error": filename in pending,
                    "last_update": last_update,
                })
            return stats

    def begin_remote_check(self) -> None:
        """检查期间保留本机上次未完成的下载，直到新一轮校验结束。"""
        with self._lock:
            if self._state != "partial":
                self._state = "cached"
                self._last_error = ""
        self._failed_sources.clear()

    def sync_remote(self, now: datetime | None = None) -> dict:
        """逐份核对实际使用中的代码表。相同批次也要修复损坏后回退到旧资源的分类。"""
        current = _time_utc8(now)
        self.begin_remote_check()
        with self._lock:
            local = self._local_status
            payloads = dict(self._payloads)
        local_run = _status_run_time(local)
        try:
            status = self._fetch_remote(
                CODES_STATUS_FILE, validator=lambda value: _current_status(value, local, self._pending_run, payloads)
            )
        except CodeDownloadError as exc:
            return self._sync_result(CODES_RETRY_SECONDS, error=str(exc))

        run = _status_run_time(status)
        if self._pending_run != run:
            self._pending_run = run
            self._pending_downloads.clear()
        files = status["files"]
        pending = _pending_files(local)
        # 旧清单没有逐文件日期。新批次全部下载，同批次重试时只补缺项。
        legacy_refresh = not files and (run > local_run or (not pending and len(payloads) < len(CODE_LIST_FILES)))
        downloaded = {}
        failures = {}
        for name in CODE_LIST_FILES:
            entry = files.get(name, {})
            expected = entry.get("last_update")
            cached = payloads.get(name)
            # 同日修订也要同步。曾经下载失败的文件不能只凭日期相同判为最新。
            revised = entry.get("updated") and run > local_run
            matches = _valid_codes(cached) and (not files or cached["last_update"] == expected)
            if matches and name not in pending and not legacy_refresh and not revised:
                continue
            payload = self._pending_downloads.get(name)
            if not _matches_file(payload, expected):
                minimum = (cached or {}).get("last_update", "")
                try:
                    payload = self._fetch_remote(
                        name, validator=lambda data: _matches_file(data, expected) and data["last_update"] >= minimum
                    )
                except CodeDownloadError as exc:
                    failures[name] = str(exc)
                    continue
                self._pending_downloads[name] = payload
            if payload is not cached:
                downloaded[name] = payload

        directory = data_cache_dir()
        # 保存本机的重试进度，不能信任远端同名字段，也不能修改下载器返回的清单。
        status = status.copy()
        status.pop(_PENDING_FILES, None)
        if failures:
            status[_PENDING_FILES] = list(failures)
        try:
            for name, payload in downloaded.items():
                save_file(payload, name, directory=directory)
            # 成功项落盘后才保存清单，避免重启重复下载。
            if downloaded or status != local:
                save_file(status, CODES_STATUS_FILE, directory=directory)
        except OSError:
            log_error("代码列表缓存保存失败")
            return self._sync_result(CODES_RETRY_SECONDS, state="storage_error",
                                     error="代码缓存保存失败，请检查目录权限和剩余空间。")

        with self._lock:
            if downloaded:
                self._payloads.update(downloaded)
                self._rebuild_codes_locked()
            self._local_status = status
            self._pending_downloads.clear()
            if failures:
                return self._sync_result(CODES_RETRY_SECONDS, updated=tuple(downloaded), state="partial",
                                         error=_download_errors(failures))
            return self._sync_result(next_code_check_delay(current), updated=tuple(downloaded), state="current")

    def _sync_result(self, retry_seconds: int, *, updated=(), state="cached", error="") -> dict:
        with self._lock:
            self._state = state
            self._last_error = error
            self._state_date = str(self._local_status.get("run_date") or "")
            return {
                "state": self._state,
                "date": self._state_date,
                "retry_seconds": retry_seconds,
                "updated": updated,
            }

    def _fetch_remote(self, filename: str, validator=None):
        errors = {}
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
            errors.setdefault(error, []).append(source_name)
        if len(errors) == 1:
            raise CodeDownloadError(next(iter(errors)))
        raise CodeDownloadError("；".join(f"{'、'.join(sources)}：{reason}" for reason, sources in errors.items()))

    def _rebuild_codes_locked(self) -> None:
        merged = {}
        for filename in CODE_LIST_FILES:
            payload = self._payloads.get(filename)
            if _valid_codes(payload):
                merged.update(payload["codes"])
        self._codes = {**merged, **FX_CODES}
