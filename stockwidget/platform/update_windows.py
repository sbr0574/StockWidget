"""目录版 Windows 安装。只触碰两份发行清单中登记的程序文件。"""

from contextlib import contextmanager
import hashlib
import json
import os
from pathlib import Path, PureWindowsPath
import shutil
import stat
import zipfile

from stockwidget.core.updates import UpdateError


_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"{prefix}{n}" for prefix in ("COM", "LPT") for n in range(1, 10))}
INVENTORY = "StockWidget.files.json"
EXECUTABLE = "StockWidget.exe"


def _digest(path):
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def write_inventory(directory: Path, version: str):
    files = {path.relative_to(directory).as_posix(): _digest(path)
             for path in sorted(directory.rglob("*")) if path.is_file() and path.name != INVENTORY}
    if EXECUTABLE not in files:
        raise ValueError("缺少 StockWidget.exe")
    (directory / INVENTORY).write_text(json.dumps({"version": version, "files": files}), encoding="utf-8")


def _safe_path(directory, name):
    parts = name.split("/")
    if (PureWindowsPath(name).anchor or "\\" in name
            or any(not part or part.endswith((" ", ".")) or ":" in part or part.partition(".")[0].upper() in _RESERVED
                   for part in parts)):
        raise UpdateError("更新包中有不安全的文件名。")
    path = directory
    for part in parts:
        path /= part
        if path.is_symlink() or path.is_junction():
            raise UpdateError("安装路径中存在链接，请手动更新。")
    return path


def _inventory(directory, version):
    index = _safe_path(directory, INVENTORY)
    try:
        info = json.loads(index.read_bytes())
        files = info["files"]
        if (not isinstance(files, dict) or info["version"] != version or EXECUTABLE not in files
                or INVENTORY in files or len({name.casefold() for name in files}) != len(files)):
            raise ValueError()
    except (ValueError, TypeError, KeyError, OSError) as exc:
        raise UpdateError("缺少匹配的安装清单，请重新解压完整发行包。") from exc
    for name, digest in files.items():
        path = _safe_path(directory, name)
        if not path.is_file() or digest != _digest(path):
            raise UpdateError("程序文件缺失或已修改，请手动更新。")
    return set(files) | {INVENTORY}


def architecture(path: Path):
    with path.open("rb") as file:
        if file.read(2) == b"MZ":
            file.seek(60)
            file.seek(int.from_bytes(file.read(4), "little"))
            if file.read(4) == b"PE\0\0":
                arch = {0x8664: "x64", 0xAA64: "arm64"}.get(int.from_bytes(file.read(2), "little"))
                if arch:
                    return arch
    raise UpdateError("无法识别 Windows 程序架构。")


def prepare(archive: Path, work: Path, current: str, version: str):
    target = work.parent
    _inventory(target, current)
    staged = work / "new"
    staged.mkdir()
    total = 0
    names = set()
    try:
        with zipfile.ZipFile(archive) as bundle:
            for item in bundle.infolist():
                total += item.file_size
                if total > 2 * 1024**3 or stat.S_ISLNK(item.external_attr >> 16):
                    raise UpdateError("更新包解压大小或文件类型异常。")
                name = item.filename.replace("\\", "/").removesuffix("/")
                path = _safe_path(staged, name)
                if item.is_dir():
                    continue
                if name.casefold() in names:
                    raise UpdateError("更新包包含重复文件。")
                names.add(name.casefold())
                path.parent.mkdir(parents=True, exist_ok=True)
                with bundle.open(item) as source, path.open("xb") as output:
                    shutil.copyfileobj(source, output)
    except zipfile.BadZipFile as exc:
        raise UpdateError("更新压缩包无效。") from exc
    if {name.casefold() for name in _inventory(staged, version)} != names:
        raise UpdateError("更新包与文件清单不符。")
    if architecture(target / EXECUTABLE) != architecture(staged / EXECUTABLE):
        raise UpdateError("更新包架构与当前程序不符。")
    return staged / EXECUTABLE


@contextmanager
def replace_installation(work: Path, current: str, version: str):
    """保留原目录和未登记的用户文件，任何一步失败都撤销本次已执行的替换。"""
    target, staged, backup = work.parent, work / "new", work / "backup"
    previous = _inventory(target, current)
    incoming = _inventory(staged, version)
    old_names = {name.casefold() for name in previous}
    for name in incoming:
        if _safe_path(target, name).exists() and name.casefold() not in old_names:
            raise UpdateError("更新包与安装目录已有文件冲突，请手动更新。")
    saved, installed = [], []
    try:
        for name in sorted(previous):
            old = backup / name
            old.parent.mkdir(parents=True, exist_ok=True)
            os.replace(target / name, old)
            saved.append(name)
        for name in sorted(incoming):
            dest = target / name
            dest.parent.mkdir(parents=True, exist_ok=True)
            with (staged / name).open("rb") as source, dest.open("xb") as output:
                installed.append(dest)
                shutil.copyfileobj(source, output)
        _inventory(target, version)
        yield
    except Exception:
        for dest in reversed(installed):
            dest.unlink(missing_ok=True)
        for name in reversed(saved):
            os.replace(backup / name, target / name)
        raise
