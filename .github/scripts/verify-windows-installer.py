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
        install, config, cache = (Path(tmp) / d for d in ("安装 程序", "用户 设置", "缓存 目录"))
        config.mkdir()
        cache.mkdir()
        config_store.save_file({"watchlist": {"test": {}}}, CONFIG_FILE, directory=str(config))
        (cache / "keep").write_text("private")
        # NSIS 要求 /D 和 _?= 始终位于末尾且不加引号。
        for options in (f'/CONFIG="{config}" /CACHE="{cache}"', ""):
            subprocess.run(f'"{setup}" /S {options} /D={install}', check=True, timeout=180)
            with patch.object(config_store, "program_directory", return_value=install):
                if config_store._installed_paths() != (config, cache):
                    raise RuntimeError("安装路径未被正确保存")
            _inventory(install, APP_VERSION)
            if architecture(install / EXECUTABLE) != arch:
                raise RuntimeError("已安装程序架构不匹配")
        (install / "user.txt").write_text("private")
        subprocess.run(f'"{install / "Uninstall.exe"}" /S _?={install}', check=True, timeout=120)
        if ((install / EXECUTABLE).exists() or (install / config_store.INSTALL_LOCATION).exists()
                or (install / "user.txt").read_text() != "private" or (cache / "keep").read_text() != "private"
                or config_store.load_file(CONFIG_FILE, directory=str(config)) != {"watchlist": {"test": {}}}):
            raise RuntimeError("卸载文件范围不正确")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--arch", choices=["x64", "arm64"], required=True)
    verify(parser.parse_args().arch)
