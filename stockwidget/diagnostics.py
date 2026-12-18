"""Windows 本地故障诊断。只记录运行环境、操作阶段和调用位置。"""

import faulthandler
import logging
from logging.handlers import RotatingFileHandler
from pathlib import Path
import sys
import threading
import traceback

from PySide6 import __version__ as pyside_version
from PySide6.QtCore import qVersion

from stockwidget.constants import APP_VERSION

events = logging.getLogger("stockwidget.diagnostics")
_LIMIT = 1024 * 1024


def _exception_locations(exc_type, tb):
    # 省略可能包含请求地址、凭据和业务数据的异常文本及源码行。
    frames = [
        f"{Path(frame.f_code.co_filename).name}:{line} ({frame.f_code.co_name})"
        for frame, line in traceback.walk_tb(tb)
    ]
    events.error("%s\n%s", exc_type.__name__, "\n".join(frames))


def _install_hooks():
    previous = sys.excepthook
    previous_thread = threading.excepthook

    def handle(exc_type, value, tb):
        try:
            _exception_locations(exc_type, tb)
        finally:
            previous(exc_type, value, tb)

    def handle_thread(args):
        try:
            _exception_locations(args.exc_type, args.exc_traceback)
        finally:
            previous_thread(args)

    sys.excepthook = handle
    threading.excepthook = handle_thread


def enable_windows_diagnostics(directory):
    """程序启动时调用一次。日志目录不可写或已有调试器时仍可运行。"""
    if sys.platform != "win32" or events.handlers:
        return
    folder = Path(directory) / "logs"
    try:
        folder.mkdir(parents=True, exist_ok=True)
        handler = RotatingFileHandler(folder / "stockwidget.log", maxBytes=_LIMIT, backupCount=2, encoding="utf-8")
    except OSError:
        return
    handler.setFormatter(logging.Formatter("%(asctime)s pid=%(process)d %(levelname)s %(message)s"))
    events.addHandler(handler)
    events.setLevel(logging.INFO)
    events.propagate = False
    _install_hooks()
    events.info("StockWidget %s Windows %s Python %s PySide6 %s Qt %s",
                APP_VERSION, sys.getwindowsversion().build, sys.version.split()[0], pyside_version, qVersion())
    if faulthandler.is_enabled():
        events.info("faulthandler already enabled")
        return
    # faulthandler 长期持有同一文件描述符，不能复用会自动轮换的 handler。
    path = folder / "crash.log"
    try:
        if path.exists() and path.stat().st_size >= _LIMIT:
            path.replace(folder / "crash.log.1")
        stream = path.open("a", encoding="utf-8")
        try:
            faulthandler.enable(file=stream, all_threads=True)
        except Exception:
            stream.close()
            raise
    except (OSError, RuntimeError, ValueError):
        events.warning("faulthandler unavailable")
