"""Versioned history cache; minute views share one five-session download.

Exchange clocks include US DST and futures night sessions. This deliberately
uses weekday/session boundaries rather than pretending to have a holiday
calendar: holidays can cause one extra refresh, never indefinite stale data.
"""

from contextlib import closing
from dataclasses import replace
from datetime import datetime, timedelta, timezone
import hashlib
import json
import math
from pathlib import Path
import re
import sqlite3
import threading

from stockwidget.core.config_store import history_cache_dir
from stockwidget.core.candles import CANDLE_VIEWS
from stockwidget.data.bars import DAILY_HISTORY, BarResult, fetch_bars, history_day, make_bar, market_now, select_bars, trading_date
from stockwidget.diagnostics import log_error


def cache_state(instrument, now):
    local = market_now(instrument, now)
    day = local.date()
    minutes = local.hour * 60 + local.minute
    futures = instrument.get("type") == "期" or not instrument.get("market")
    if futures:
        active = ((local.weekday() < 5 and (540 <= minutes < 920 or minutes >= 1260))
                  or (local.weekday() in {1, 2, 3, 4, 5} and minutes < 160))
        phase = "night" if minutes >= 1260 or minutes < 160 else "day" if minutes >= 540 else "before"
    else:
        opening = 570
        closing = 970 if instrument.get("market") in {"hk", "us"} else 910
        active = local.weekday() < 5 and opening <= minutes < closing
        phase = "before" if minutes < opening else "open" if minutes < closing else "closed"
    # Unknown global exchanges: poll conservatively, do not freeze a guessed close.
    if instrument.get("market") in {"gb", "fx"}:
        active, phase = True, "unknown"
    if local.weekday() >= 5 and not active:
        while day.weekday() >= 5:
            day -= timedelta(days=1)
        phase = "closed"
    return f"{day.isoformat()}:{phase}", active


class BarCache:
    def __init__(self, directory=None, *, clock=None, fetcher=None):
        self.directory = Path(directory or history_cache_dir())
        self.clock = clock or (lambda: datetime.now(timezone.utc))
        self.fetcher = fetcher or fetch_bars
        self._lock = threading.Lock()
        self._retry_after = {}
        self._generation = 0
        self.database = self.directory / "history.sqlite3"

    @property
    def generation(self):
        # 提交任务时只取计数器快照，避免界面等待 SQLite。读写时在锁内再次核对。
        return self._generation

    @staticmethod
    def key(instrument, view):
        identity = {name: str(instrument.get(name, "")).strip().lower()
                    for name in ("market", "code", "type", "timezone")}
        # Keep the old digest so upgrading can extend an existing 100-day entry.
        identity.update(version=3, view="daily" if view in CANDLE_VIEWS else "five_day",
                        adjustment="none", daily_count=100)
        return hashlib.sha256(json.dumps(identity, sort_keys=True).encode()).hexdigest()

    def _connect(self, *, timeout=.25):
        self._database_files()
        self.directory.mkdir(parents=True, exist_ok=True)
        for attempt in range(2):
            db = sqlite3.connect(self.database, timeout=timeout)
            try:
                db.execute("PRAGMA foreign_keys = ON")
                version = db.execute("PRAGMA user_version").fetchone()[0]
                if version not in (0, 1):
                    raise sqlite3.DatabaseError("Unsupported history cache version")
                db.execute("""CREATE TABLE IF NOT EXISTS entries (
                    id INTEGER PRIMARY KEY, cache_key TEXT NOT NULL UNIQUE, saved_at REAL NOT NULL, stamp TEXT NOT NULL,
                    active INTEGER NOT NULL, day TEXT NOT NULL, source TEXT NOT NULL, message TEXT NOT NULL,
                    expanded INTEGER NOT NULL DEFAULT 0
                )""")
                if "expanded" not in {row[1] for row in db.execute("PRAGMA table_info(entries)")}:
                    db.execute("ALTER TABLE entries ADD COLUMN expanded INTEGER NOT NULL DEFAULT 0")
                db.execute("""CREATE TABLE IF NOT EXISTS bars (
                    entry_id INTEGER NOT NULL REFERENCES entries(id) ON DELETE CASCADE,
                    time TEXT NOT NULL, open REAL NOT NULL, high REAL NOT NULL, low REAL NOT NULL,
                    close REAL NOT NULL, volume REAL NOT NULL, amount REAL, average REAL,
                    PRIMARY KEY (entry_id, time)
                ) WITHOUT ROWID""")
                db.execute("""CREATE TABLE IF NOT EXISTS fundamentals (
                    security_key TEXT PRIMARY KEY, saved_at REAL NOT NULL, payload TEXT NOT NULL
                ) WITHOUT ROWID""")
                if version == 0:
                    db.execute("PRAGMA user_version = 1")
                return db
            except sqlite3.DatabaseError as error:
                db.close()
                if attempt or getattr(error, "sqlite_errorcode", None) not in {sqlite3.SQLITE_CORRUPT, sqlite3.SQLITE_NOTADB}:
                    raise
                # Only a confirmed corrupt cache is recreated; locked/read-only
                # databases and newer schemas must not be deleted.
                log_error("历史数据库损坏，尝试重建")
                self._remove_database()

    def _database_files(self):
        if self.directory.is_symlink() or self.directory.is_junction():
            raise OSError("历史缓存目录不能是链接")
        files = tuple(Path(str(self.database) + suffix) for suffix in ("", "-journal", "-wal", "-shm"))
        if any(path.is_symlink() or path.is_junction() for path in files):
            raise OSError("历史缓存文件不能是链接")
        return files

    def _legacy_files(self):
        if self.directory.exists():
            for path in self.directory.iterdir():
                if (re.fullmatch(r"[0-9a-f]{64}(?:\.json|.*\.tmp)", path.name)
                        and not path.is_symlink() and path.is_file()):
                    yield path

    def size_bytes(self):
        """仅统计清理操作覆盖的文件，避免遍历同目录的私人文件夹。"""
        size = 0
        try:
            for path in (*self._database_files(), *self._legacy_files()):
                if path.is_file():
                    size += path.stat().st_size
        except OSError:
            log_error("无法读取历史缓存大小")
        return size

    def _remove_database(self):
        for path in self._database_files():
            path.unlink(missing_ok=True)

    @staticmethod
    def _fundamentals_key(instrument):
        return "sina-fundamentals:1:" + ":".join(str(instrument.get(k, "")).lower() for k in ("market", "code"))

    def fundamentals_fresh(self, instrument, values, saved_at):
        now = self.clock()
        if not math.isfinite(saved_at) or saved_at > now.timestamp():
            return False
        saved = datetime.fromtimestamp(saved_at, timezone.utc)
        same_day = market_now(instrument, saved).date() == market_now(instrument, now).date()
        # A failed optional fetch backs off instead of hammering at quote speed.
        return same_day and (bool(values) or now.timestamp() - saved_at < 600)

    def read_fundamentals(self, instrument):
        with self._lock:
            if self.database.exists():
                try:
                    with closing(self._connect(timeout=0)) as db:
                        row = db.execute("SELECT saved_at, payload FROM fundamentals WHERE security_key = ?",
                                         (self._fundamentals_key(instrument),)).fetchone()
                    if row:
                        values = json.loads(row[1])
                        if (isinstance(values, dict) and all(v is None or
                                (k == "report_date" and isinstance(v, str) and re.fullmatch(r"\d{8}", v)) or
                                (type(v) in {int, float} and math.isfinite(v)) for k, v in values.items())
                                and self.fundamentals_fresh(instrument, values, row[0])):
                            return values, row[0]
                except (OSError, sqlite3.Error, ValueError, TypeError, OverflowError):
                    log_error("财务缓存读取失败")
        return None

    def write_fundamentals(self, instrument, values, saved_at, *, generation, is_current=None):
        with self._lock:
            if generation != self._generation or (is_current and not is_current()):
                return False
            try:
                payload = json.dumps(values, ensure_ascii=False, allow_nan=False)
                with closing(self._connect(timeout=0)) as db, db:
                    if is_current and not is_current():
                        return False
                    db.execute("INSERT OR REPLACE INTO fundamentals VALUES (?, ?, ?)",
                               (self._fundamentals_key(instrument), saved_at, payload))
                    if is_current and not is_current():
                        db.rollback()
                        return False
                return True
            except (OSError, sqlite3.Error, ValueError, TypeError):
                log_error("财务缓存写入失败")
                return False

    def _read(self, key, *, limit=-1):
        if self.database.exists():
            try:
                with closing(self._connect()) as db, db:
                    row = db.execute("SELECT id, saved_at, stamp, active, day, source, message, expanded FROM entries WHERE cache_key = ?",
                                     (key,)).fetchone()
                    if row:
                        payload = dict(zip(("saved_at", "stamp", "active", "day", "source", "message", "expanded"), row[1:]))
                        bars = tuple(make_bar(*values) for values in db.execute(
                            "SELECT time, open, high, low, close, volume, amount, average FROM bars WHERE entry_id = ? ORDER BY time DESC LIMIT ?",
                            (row[0], limit)))[::-1]
                        if not math.isfinite(payload["saved_at"]):
                            raise ValueError("Invalid cache timestamp")
                        return payload, BarResult(bars, payload["source"], payload["message"], cached=True,
                                                  expanded=bool(payload["expanded"]) and limit < 0)
            except (OSError, sqlite3.Error, ValueError, TypeError) as error:
                log_error("历史缓存读取失败")
                if getattr(error, "sqlite_errorcode", None) in {sqlite3.SQLITE_CORRUPT, sqlite3.SQLITE_NOTADB}:
                    try:
                        self._remove_database()
                    except OSError:
                        log_error("损坏的历史缓存移除失败")
        return None, None

    def _write(self, key, payload, bars):
        try:
            rows = [(bar.time, bar.open, bar.high, bar.low, bar.close, bar.volume, bar.amount, bar.average)
                    for bar in bars]
            if not math.isfinite(payload["saved_at"]) or any(
                    value is not None and not math.isfinite(value) for row in rows for value in row[1:]):
                log_error("历史缓存含无效数值")
                return False
            with closing(self._connect()) as db, db:
                if not payload.get("expanded"):
                    db.execute("DELETE FROM entries WHERE cache_key = ?", (key,))
                db.execute("""INSERT INTO entries (cache_key, saved_at, stamp, active, day, source, message, expanded)
                              VALUES (?, ?, ?, ?, ?, ?, ?, ?) ON CONFLICT(cache_key) DO UPDATE SET
                              saved_at=excluded.saved_at, stamp=excluded.stamp, active=excluded.active,
                              day=excluded.day, source=excluded.source, message=excluded.message, expanded=excluded.expanded""",
                           (key, payload["saved_at"], payload["stamp"], payload["active"], payload.get("day", ""),
                            payload["source"], payload.get("message", ""), payload.get("expanded", False)))
                entry_id = db.execute("SELECT id FROM entries WHERE cache_key = ?", (key,)).fetchone()[0]
                db.executemany("INSERT OR REPLACE INTO bars VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                               ((entry_id, *row) for row in rows))
            return True
        except (OSError, sqlite3.Error, ValueError, TypeError, KeyError):
            log_error("历史缓存写入失败")
            return False  # Failed transactions retain the previous cache.

    def clear(self):
        """Clear only history files, and invalidate downloads already in flight."""
        with self._lock:
            self._generation += 1
            self._retry_after.clear()
            try:
                self._remove_database()
                for path in self._legacy_files():
                    path.unlink(missing_ok=True)
                return True
            except OSError:
                log_error("历史缓存清理失败")
                return False

    def get(self, instrument, view, *, repair=False, generation=None, expanded=False):
        daily = view in CANDLE_VIEWS
        if not daily and view not in {"intraday", "five_day"}:
            raise ValueError("Unknown history view")
        expanded = daily and (expanded or view != "daily")
        limit = DAILY_HISTORY if daily and not expanded else -1
        with self._lock:
            if generation is not None and generation != self._generation:
                return BarResult()
            generation = self._generation
            now = self.clock()
            stamp, active = cache_state(instrument, now)
            key = self.key(instrument, view)
            payload, cached = self._read(key, limit=limit)
            ttl = 86400 if daily else 60 if active else 43200
            if payload and not cached.bars:
                ttl = 300  # Temporary outages/unsupported responses aren't permanent.
            if payload:
                age = now.timestamp() - float(payload.get("saved_at", 0))
                valid = (payload.get("day") == history_day(instrument, now) if daily
                         else payload.get("stamp") == stamp and payload.get("active") == active)
                covered = not expanded or cached.expanded or not cached.bars
                if not repair and covered and valid and age >= 0 and ((daily and cached.bars) or age < ttl):
                    return replace(cached, bars=select_bars(cached.bars, view, instrument))
                if cached.bars and now.timestamp() < self._retry_after.get(key, 0):
                    return replace(cached, bars=select_bars(cached.bars, view, instrument), stale=True,
                                   message="缓存数据，稍后重试更新")
        request_view = "daily" if daily else "five_day"
        # The archive is needed once. Subsequent sessions only require the most
        # recent batch unless the last successful download was too long ago.
        archive = bool(daily and payload and payload["expanded"] and cached.bars)
        long_gap = archive and age >= DAILY_HISTORY * 86400
        extend = (expanded and not archive) or long_gap
        result = (self.fetcher(instrument, request_view, expanded=True) if extend
                  else self.fetcher(instrument, request_view))
        with self._lock:
            if generation != self._generation:
                return result  # A clear must not be undone by a late download.
            if not result.bars and cached and cached.bars:
                self._retry_after[key] = now.timestamp() + 300
                # Do not overwrite a good download with an outage or empty response.
                return replace(cached, bars=select_bars(cached.bars, view, instrument), stale=True,
                               message="缓存数据，更新失败 · " + result.message)
            self._retry_after.pop(key, None)
            if request_view == "five_day" and cached and cached.bars:
                # Especially useful for short futures minute windows: accumulate
                # observed Sina sessions without changing adjustment bases.
                merged = {bar.time: bar for bar in (*cached.bars, *result.bars)}
                bars = select_bars(tuple(sorted(merged.values(), key=lambda bar: bar.time)), "five_day", instrument)
                result = replace(result, bars=bars)
                if len({trading_date(bar, instrument) for bar in bars}) >= 5 and result.message.startswith("接口仅返回"):
                    result = replace(result, message="")
            archive = daily and bool(result.bars) and (archive or extend or result.expanded)
            self._write(key, {"saved_at": now.timestamp(), "stamp": stamp, "active": active, "expanded": archive,
                               "day": history_day(instrument, now),
                               "source": result.source, "message": result.message}, result.bars)
            bars = result.bars
            if archive and cached and cached.bars:
                by_date = {bar.time: bar for bar in (*cached.bars, *bars)}
                bars = tuple(by_date[date] for date in sorted(by_date))
            if limit > 0:
                bars = bars[-limit:]
            return replace(result, bars=select_bars(bars, view, instrument), expanded=archive and expanded)
