"""由已验证的新版程序担任独立更新助手，无需在用户机器上安装 Python。"""

import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import time
import uuid

from stockwidget.constants import APP_VERSION
from stockwidget.core.updates import Package, UpdateError, package_name, version_key
from stockwidget.platform import update_macos, update_windows
from stockwidget.platform.autostart import packaged_executable


APPLY = "--stockwidget-apply-update"
UPDATED = "--stockwidget-updated"
RESTORED = "--stockwidget-restored"
_WORK = re.compile(r"\.stockwidget-update-[0-9a-f]{32}")


def installation():
    binary = packaged_executable()
    if not binary:
        return None
    exe = Path(binary).resolve()
    if sys.platform == "win32" and exe.name.lower() == "stockwidget.exe":
        return exe.parent
    if sys.platform == "darwin" and exe.as_posix().endswith("/StockWidget.app/" + update_macos.BINARY):
        return exe.parents[3]
    return None


def _platform():
    return update_macos if sys.platform == "darwin" else update_windows


def native_package():
    binary = packaged_executable()
    if not binary:
        raise UpdateError("仅发行包支持自动安装。")
    return package_name(sys.platform, _platform().architecture(Path(binary)))


def _launch(binary, *args):
    command = [str(binary), *args]
    if sys.platform == "darwin":
        command = ["/usr/bin/open", "-n", "-W", str(binary.parents[2]), "--args", *args]
    return subprocess.Popen(command, cwd=binary.parent, stdin=subprocess.DEVNULL,
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def _wait(seconds, condition, process=None):
    end = time.monotonic() + seconds
    while time.monotonic() < end:
        if condition():
            return True
        if process is not None and process.poll() is not None:
            return condition()
        time.sleep(.1)
    return False


def prepare(archive: Path, asset: Package, version: str, cancel) -> Path:
    root = installation()
    if root is None or version_key(version) <= version_key(APP_VERSION) or asset.name != native_package():
        raise UpdateError("当前程序无法自动安装此版本。")
    if sys.platform == "darwin" and (root.is_relative_to("/Volumes") or "AppTranslocation" in root.parts):
        raise UpdateError("请将 StockWidget 移入应用程序文件夹，重新打开后再更新。")
    asset.check_file(archive)
    work = root / (".stockwidget-update-" + uuid.uuid4().hex)
    work.mkdir(mode=0o700)
    try:
        binary = _platform().prepare(archive, work, APP_VERSION, version)
        if cancel.is_set():
            raise UpdateError("已取消更新。")
        process = _launch(binary, APPLY, str(os.getpid()), APP_VERSION)
        ready = work / "ready"
        if not _wait(25, ready.exists, process) or ready.read_text() != version:
            raise UpdateError("更新助手无法启动或版本不匹配，请手动更新。")
        if cancel.is_set() or process.poll() is not None:
            raise UpdateError("更新助手已停止。")
        return work
    except Exception:
        abort(work)
        raise


def abort(work):
    if work.is_dir() and not (work / "install").exists():
        (work / "cancel").touch()
        shutil.rmtree(work, ignore_errors=True)


def _parent_exited(pid):
    if sys.platform == "win32":
        import ctypes
        from ctypes import wintypes
        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        kernel.OpenProcess.argtypes = (wintypes.DWORD, wintypes.BOOL, wintypes.DWORD)
        kernel.OpenProcess.restype = wintypes.HANDLE
        kernel.WaitForSingleObject.argtypes = (wintypes.HANDLE, wintypes.DWORD)
        kernel.CloseHandle.argtypes = (wintypes.HANDLE,)
        handle = kernel.OpenProcess(0x00100000, False, pid)  # SYNCHRONIZE
        if not handle:
            return ctypes.get_last_error() == 87  # ERROR_INVALID_PARAMETER，进程已退出
        try:
            return kernel.WaitForSingleObject(handle, 0) == 0
        finally:
            kernel.CloseHandle(handle)
    try:
        os.kill(pid, 0)
        return False
    except ProcessLookupError:
        return True


def _restart(work, flag):
    binary = (work.parent / update_macos.BUNDLE / update_macos.BINARY if sys.platform == "darwin"
              else work.parent / update_windows.EXECUTABLE)
    return _launch(binary, flag, work.name)


def _apply(work, current):
    try:
        with _platform().replace_installation(work, current, APP_VERSION):
            process = _restart(work, UPDATED)
            if not _wait(60, (work / "running").exists, process):
                if process.poll() is None:
                    # 仍有进程在使用新版本时保留备份，不强制结束进程或覆盖文件。
                    return 1
                raise UpdateError("新版本启动失败。")
    except Exception:
        _restart(work, RESTORED)
        return 1
    (work / "complete").touch()
    return 0


def run_helper(args):
    """只允许在随机暂存目录内执行，命令行不接收目标路径。"""
    root = installation()
    if (root is None or root.name != "new" or not _WORK.fullmatch(root.parent.name)
            or len(args) != 2 or not args[0].isdecimal()):
        return 1
    work = root.parent
    pid, current = int(args[0]), args[1]
    if pid <= 0 or version_key(current) >= version_key(APP_VERSION):
        return 1
    ready = work / "ready.tmp"
    ready.write_text(APP_VERSION)
    ready.replace(work / "ready")
    if not _wait(60, lambda: (work / "install").exists() or not (work / "ready").exists()
                 or (work / "cancel").exists()):
        return 1
    if not (work / "install").exists() or not _wait(60, lambda: _parent_exited(pid)):
        return 1
    return _apply(work, current)


def confirm_start(app, args):
    """Qt 事件循环启动后确认新程序可用，等待助手退出再清理暂存文件。"""
    from PySide6.QtCore import QTimer
    from PySide6.QtWidgets import QMessageBox

    root = installation()
    if root is None or len(args) != 2 or args[0] not in (UPDATED, RESTORED) or not _WORK.fullmatch(args[1]):
        return
    work = root / args[1]
    if work.is_symlink() or work.is_junction() or not (work / "install").is_file():
        return
    if args[0] == RESTORED:
        QMessageBox.warning(None, "程序更新", "未能完成更新，已重新打开原版本。请稍后重试或手动安装。")
        return
    if (work / "ready").read_text() != APP_VERSION:
        return
    (work / "running").touch()

    def cleanup(remaining=15):
        if (work / "complete").is_file():
            shutil.rmtree(work, ignore_errors=True)
        if remaining and work.exists():
            QTimer.singleShot(1000, lambda: cleanup(remaining - 1))

    QTimer.singleShot(1500, cleanup)
