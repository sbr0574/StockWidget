"""在干净的 Windows 构建机上验证静默安装、保留设置的重装与卸载。"""

import argparse
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))

from stockwidget.constants import APP_VERSION, CONFIG_FILE
from stockwidget.core import config_store
from stockwidget.platform.update_windows import EXECUTABLE, _inventory, architecture


def verify(arch):
    if sys.platform != "win32" or os.getenv("GITHUB_ACTIONS") != "true":
        raise RuntimeError("仅在临时 Windows CI 运行器上执行安装测试")
    setup = ROOT / f"StockWidget-Windows-{arch}-Setup.exe"
    with tempfile.TemporaryDirectory() as tmp:
        # Windows 运行器的 TEMP 可能使用 RUNNER~1 等短名，应用读取安装记录时会展开为长路径。
        root = Path(tmp).resolve(strict=True)
        occupied = root / "已有文件"
        occupied.mkdir()
        (occupied / EXECUTABLE).write_bytes(b"private")
        result = subprocess.run(f'"{setup}" /S /D={occupied}', timeout=180)
        if not result.returncode or (occupied / EXECUTABLE).read_bytes() != b"private":
            raise RuntimeError("安装程序未拒绝非空的未登记目录")
        verify_paths(setup, arch, root / "安装 程序", root / "用户 数据")
        nested = root / "嵌套目录"
        verify_paths(setup, arch, nested, nested / "用户 数据")


def cleanup_test_uninstaller(path):
    # _?= 让 NSIS 原地运行卸载程序。进程退出后 Windows 仍可能短暂占用该文件。
    deadline = time.monotonic() + 5
    while True:
        try:
            path.unlink(missing_ok=True)
            return
        except PermissionError as error:
            if getattr(error, "winerror", None) not in (5, 32) or time.monotonic() >= deadline:
                raise
            time.sleep(0.1)


def verify_paths(setup, arch, install, data):
    # NSIS 要求 /D 和 _?= 始终位于末尾且不加引号。
    sample = {"watchlist": {"test": {}}}
    location = install / config_store.INSTALL_LOCATION
    for options in (f'/DATA="{data}"', ""):
        subprocess.run(f'"{setup}" /S {options} /D={install}', check=True, timeout=180)
        with patch.object(config_store, "program_directory", return_value=install):
            if not data.is_dir():
                raise RuntimeError(f"安装程序未创建所选数据目录 {data}")
            saved = config_store._installed_data_directory()
            if saved != data:
                raise RuntimeError(f"安装记录中的数据目录不一致，预期 {data}，实际 {saved}")
            config_store.activate_data_directory()
            if (Path(config_store.config_paths()) != data or Path(config_store.data_cache_dir()) != data / "data"
                    or Path(config_store.history_cache_dir()) != data / "cache"):
                raise RuntimeError("配置和缓存未使用同一数据目录")
        _inventory(install, APP_VERSION)
        if architecture(install / EXECUTABLE) != arch:
            raise RuntimeError("已安装程序架构不匹配")
        if options:
            config_store.save_file(sample, CONFIG_FILE)
            (data / "cache").mkdir()
            (data / "cache" / "notes.txt").write_text("private")
            (install / "user.txt").write_text("private")
    uninstaller = install / "Uninstall.exe"
    subprocess.run(f'"{uninstaller}" /S _?={install}', check=True, timeout=120)
    if ((install / EXECUTABLE).exists() or location.exists()
            or (install / "user.txt").read_text() != "private" or (data / "cache" / "notes.txt").read_text() != "private"
            or config_store.load_file(CONFIG_FILE, directory=str(data)) != sample):
        raise RuntimeError("卸载文件范围不正确")
    cleanup_test_uninstaller(uninstaller)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--arch", choices=["x64", "arm64"], required=True)
    verify(parser.parse_args().arch)
