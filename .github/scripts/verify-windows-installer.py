"""在干净的 Windows 构建机上验证静默安装、保留设置的重装与卸载。"""

import argparse
import os
from pathlib import Path
import subprocess
import sys
import tempfile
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
        root = Path(tmp)
        occupied = root / "已有文件"
        occupied.mkdir()
        (occupied / EXECUTABLE).write_bytes(b"private")
        result = subprocess.run(f'"{setup}" /S /D={occupied}', timeout=180)
        if not result.returncode or (occupied / EXECUTABLE).read_bytes() != b"private":
            raise RuntimeError("安装程序未拒绝非空的未登记目录")
        verify_paths(setup, arch, root / "安装 程序", root / "用户 数据")
        nested = root / "嵌套目录"
        verify_paths(setup, arch, nested, nested / "用户 数据", legacy_upgrade=True)


def verify_paths(setup, arch, install, data, *, legacy_upgrade=False):
    # NSIS 要求 /D 和 _?= 始终位于末尾且不加引号。
    sample = {"watchlist": {"test": {}}}
    location = install / config_store.INSTALL_LOCATION
    legacy = install / "旧存储" if legacy_upgrade else None
    for options in (f'/CONFIG="{data}"', ""):
        if legacy and not options:
            location.write_text(f"[StockWidget]\nConfiguration={data}\nCache={legacy}\n", encoding="utf-16")
            (legacy / "cache").mkdir(parents=True)
            (legacy / "cache" / "keep").write_text("legacy")
        subprocess.run(f'"{setup}" /S {options} /D={install}', check=True, timeout=180)
        with patch.object(config_store, "program_directory", return_value=install):
            if config_store._installed_paths() != (data, None if options else legacy) or not data.is_dir():
                raise RuntimeError("安装路径未被正确保存")
            config_store.activate_data_directory()
            if legacy and not options:
                config_store.prepare_data_directory(str(data), sample)
                config_store.activate_data_directory()
                if (data / "cache" / "keep").read_text() != "legacy":
                    raise RuntimeError("旧版独立缓存未能迁入数据目录")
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
    subprocess.run(f'"{install / "Uninstall.exe"}" /S _?={install}', check=True, timeout=120)
    if ((install / EXECUTABLE).exists() or location.exists()
            or (install / "user.txt").read_text() != "private" or (data / "cache" / "notes.txt").read_text() != "private"
            or config_store.load_file(CONFIG_FILE, directory=str(data)) != sample
            or (legacy and (legacy / "cache" / "keep").read_text() != "legacy")):
        raise RuntimeError("卸载文件范围不正确")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--arch", choices=["x64", "arm64"], required=True)
    verify(parser.parse_args().arch)
