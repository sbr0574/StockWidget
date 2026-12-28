"""仅在本地记录错误。日志不包含异常原文、源码、局部变量或请求参数。"""

from contextlib import contextmanager, nullcontext
import faulthandler
import logging
from logging.handlers import MemoryHandler, RotatingFileHandler
from pathlib import Path
import re
import sys
import threading
import traceback

from stockwidget.constants import APP_VERSION


events = logging.getLogger("stockwidget.diagnostics")
_LIMIT = 1024 * 1024


def _record(reason, exc_type, tb):
    if not events.handlers or (exc_type and issubclass(exc_type, (KeyboardInterrupt, SystemExit))):
        return
    if exc_type is not None:
        # 不能用 exc_info 或 format_exception，异常文本可能带有 URL、代理凭据或自选信息。
        locations = " > ".join(
            f"{Path(frame.f_code.co_filename).name}:{line} ({frame.f_code.co_name})"
            for frame, line in traceback.walk_tb(tb)
        )
        reason = f"{reason} [{exc_type.__name__}] {locations}"
    events.error("%s", reason)


def log_error(reason: str):
    """只传固定错误描述或经过分类的安全原因。位于 except 内时附带异常类型和位置。"""
    exc_type, _, tb = sys.exc_info()
    _record(reason, exc_type, tb)


def _install_hooks():
    previous = sys.excepthook
    previous_thread = threading.excepthook
    previous_unraisable = sys.unraisablehook

    def handle(exc_type, value, tb):
        try:
            _record("未捕获异常", exc_type, tb)
        finally:
            previous(exc_type, value, tb)

    def handle_thread(args):
        try:
            _record("后台线程异常", args.exc_type, args.exc_traceback)
        finally:
            previous_thread(args)

    def handle_unraisable(args):
        try:
            _record("无法传播的异常", args.exc_type, args.exc_traceback)
        finally:
            previous_unraisable(args)

    sys.excepthook = handle
    threading.excepthook = handle_thread
    sys.unraisablehook = handle_unraisable


class _ErrorLog(RotatingFileHandler):
    """崩溃日志独占描述符，不能与滚动日志共用，也不能关闭外部调试器的句柄。"""

    crash_stream = None

    def enable_crash_log(self, folder):
        if faulthandler.is_enabled():
            return
        path = folder / "crash.log"
        try:
            if path.is_symlink():
                return
            if path.exists() and path.stat().st_size >= _LIMIT:
                path.replace(folder / "crash.log.1")
            stream = path.open("a", encoding="utf-8")
            try:
                faulthandler.enable(file=stream, all_threads=True)
            except Exception:
                stream.close()
                raise
            self.crash_stream = stream
        except (OSError, RuntimeError, ValueError):
            log_error("无法启用崩溃日志")

    def close(self):
        if self.crash_stream is not None:
            faulthandler.disable()
            self.crash_stream.close()
            self.crash_stream = None
        super().close()

    def handleError(self, record):
        # 磁盘已满、目录不可写等情况不应干扰原来的错误恢复或向 stderr 倾倒异常。
        pass


def enable_diagnostics(directory):
    """各桌面平台共用同一数据目录规则，目录不可写时不改动异常钩子。"""
    if events.handlers:
        return
    folder = Path(directory) / "logs"
    path = folder / "stockwidget.log"
    try:
        if folder.is_symlink() or folder.is_junction() or path.is_symlink():
            return
        folder.mkdir(parents=True, exist_ok=True)
        handler = _ErrorLog(path, maxBytes=_LIMIT, backupCount=2, encoding="utf-8")
    except OSError:
        return
    handler.setLevel(logging.ERROR)
    handler.setFormatter(logging.Formatter(
        f"%(asctime)s %(levelname)s StockWidget {APP_VERSION} {sys.platform} %(message)s"
    ))
    events.setLevel(logging.ERROR)
    events.propagate = False
    events.addHandler(handler)
    _install_hooks()
    handler.enable_crash_log(folder)


@contextmanager
def capture_startup_errors(data_directory):
    """数据目录选择和迁移完成后，再将启动期间的错误写入最终目录。"""
    early = MemoryHandler(capacity=64)
    early.setLevel(logging.ERROR)
    events.propagate = False
    events.addHandler(early)
    try:
        yield
    finally:
        events.removeHandler(early)
        enable_diagnostics(data_directory())
        if events.handlers:
            early.setTarget(events.handlers[0])
        early.close()


def _log_files(directory):
    """统计和清理使用同一范围，不跟随链接，也不删除目录中的其他文件。"""
    folder = Path(directory).absolute() / "logs"
    if folder.is_symlink() or folder.is_junction():
        raise OSError("日志目录不能是链接")
    try:
        return [
            path for path in folder.iterdir()
            if re.fullmatch(r"(?:stockwidget|crash)\.log(?:\.\d+)?", path.name)
            and not path.is_symlink() and path.is_file()
        ]
    except FileNotFoundError:
        return []


def log_size_bytes(directory) -> int:
    try:
        return sum(path.stat().st_size for path in _log_files(directory))
    except OSError:
        return 0


def clear_logs(directory) -> bool:
    handler = next((h for h in events.handlers if isinstance(h, _ErrorLog)), None)
    # 与写入和轮换互斥。Windows 不能删除已打开的文件，原地截断也能保留崩溃钩子的描述符。
    with handler.lock if handler else nullcontext():
        streams = {}
        if handler:
            for stream in (handler.stream, handler.crash_stream):
                if stream is not None:
                    streams[Path(stream.name).absolute()] = stream
        try:
            files = _log_files(directory)
        except OSError:
            return False
        cleared = True
        for path in files:
            try:
                if path in streams:
                    stream = streams[path]
                    stream.seek(0)
                    stream.truncate()
                else:
                    path.unlink(missing_ok=True)
            except OSError:
                cleared = False
        return cleared
