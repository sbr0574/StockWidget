"""在原目录旁预备完整的 .app，保留包内链接、扩展属性和代码签名。"""

from contextlib import contextmanager
import os
from pathlib import Path
import plistlib
import subprocess
import tempfile

from stockwidget.core.updates import UpdateError
from stockwidget.diagnostics import log_error


BUNDLE = "StockWidget.app"
BINARY = "Contents/MacOS/StockWidget"
IDENTIFIER = "com.sbr0574.StockWidget"


def _run(*args, timeout=90):
    return subprocess.run(args, check=True, timeout=timeout, capture_output=True).stdout


def architecture(binary):
    arch = _run("/usr/bin/lipo", "-archs", binary).strip()
    if arch not in (b"x86_64", b"arm64"):
        raise UpdateError("无法识别 macOS 应用架构。")
    return arch.decode("ascii")


def _check_bundle(bundle, version):
    if bundle.is_symlink() or not (bundle / BINARY).is_file():
        raise UpdateError("应用包不完整。")
    with (bundle / "Contents/Info.plist").open("rb") as file:
        info = plistlib.load(file)
    if (info.get("CFBundleIdentifier") != IDENTIFIER or info.get("CFBundleExecutable") != "StockWidget"
            or info.get("CFBundleShortVersionString") != version):
        raise UpdateError("应用标识或版本不匹配。")
    _run("/usr/bin/codesign", "--verify", "--deep", "--strict", bundle)


def prepare(archive: Path, work: Path, current: str, version: str):
    installed = work.parent / BUNDLE
    _check_bundle(installed, current)
    staged = work / "new" / BUNDLE
    staged.parent.mkdir()
    # 单独使用空挂载点，避免卸载失败时递归清理已挂载的卷。
    mount = Path(tempfile.mkdtemp(prefix="stockwidget-dmg-"))
    try:
        _run("/usr/bin/hdiutil", "attach", "-readonly", "-nobrowse", "-noautoopen",
             "-mountpoint", mount, archive)
        try:
            if (mount / BUNDLE).is_symlink():
                raise UpdateError("镜像内的应用包无效。")
            _run("/usr/bin/ditto", mount / BUNDLE, staged)
        finally:
            _run("/usr/bin/hdiutil", "detach", mount)
    finally:
        try:
            mount.rmdir()
        except OSError:
            log_error("更新挂载目录清理失败")
    _check_bundle(staged, version)
    if architecture(installed / BINARY) != architecture(staged / BINARY):
        raise UpdateError("更新包架构与当前程序不符。")
    return staged / BINARY


@contextmanager
def replace_installation(work: Path, current: str, version: str):
    target, backup = work.parent / BUNDLE, work / "backup.app"
    ready = work / BUNDLE
    # 更新助手从 new 运行，不能在运行中移动它自己的应用包。
    _run("/usr/bin/ditto", work / "new" / BUNDLE, ready)
    _check_bundle(ready, version)
    _check_bundle(target, current)
    os.replace(target, backup)
    try:
        os.replace(ready, target)
        yield
    except Exception:
        if target.exists():
            os.replace(target, ready)
        os.replace(backup, target)
        raise
