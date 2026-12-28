"""用已校验的 Nuitka 目录生成 Windows 安装包和精确的卸载文件列表。"""

import argparse
from pathlib import Path, PureWindowsPath
import shutil
import subprocess
import sys
import tempfile

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from package import parse_numeric_version
from stockwidget.constants import APP_VERSION
from stockwidget.core.config_store import INSTALL_LOCATION
from stockwidget.platform.update_windows import EXECUTABLE, _inventory, architecture


def uninstall_commands(files):
    """仅删除发行文件及空子目录。路径来自构建时校验过的清单，不递归移除安装目录。"""
    folders = set()
    for name in sorted(files):
        path = PureWindowsPath(name)
        if (path.anchor or ".." in path.parts or any(c in name for c in '*?"$\r\n:<>|')
                or name.casefold() in {INSTALL_LOCATION.casefold(), "uninstall.exe"}):
            raise ValueError(f"Unsafe installer filename: {name}")
        yield f'Delete "$INSTDIR\\{path}"'
        folders.update(parent for parent in path.parents if parent.parts)
    for parent in sorted(folders, key=lambda p: (-len(p.parts), str(p))):
        yield f'RMDir "$INSTDIR\\{parent}"'


def build(directory, output, arch, *, compiler=None):
    directory = Path(directory).resolve()
    if architecture(directory / EXECUTABLE) != arch:
        raise ValueError("Installer payload architecture mismatch")
    files = _inventory(directory, APP_VERSION)
    if {f.relative_to(directory).as_posix() for f in directory.rglob("*") if f.is_file()} != files:
        raise ValueError("Installer payload includes unregistered files")
    compiler = compiler or shutil.which("makensis")
    if not compiler:
        raise RuntimeError("请安装 NSIS 3 并将 makensis 加入 PATH")
    version = ".".join(map(str, parse_numeric_version(APP_VERSION)))
    output = Path(output).resolve()
    output.mkdir(parents=True, exist_ok=True)
    filename = f"StockWidget-Windows-{arch}-Setup.exe"
    flag = "/" if sys.platform == "win32" else "-"
    with tempfile.TemporaryDirectory() as tmp:
        include = Path(tmp) / "uninstall.nsh"
        include.write_text("\n".join(uninstall_commands(files)) + "\n", encoding="utf-8-sig")
        defines = {
            "ARCH": arch, "PAYLOAD": directory, "DESTINATION": Path(tmp) / filename,
            "VERSION": APP_VERSION, "PE_VERSION": version, "LOCATION": INSTALL_LOCATION,
            "UNINSTALL_FILES": include, "ICON": ROOT / "resources/icons/StockWidget.ico",
        }
        subprocess.run([str(compiler), flag + "V2", flag + "WX",
                        *(f"{flag}D{key}={value}" for key, value in defines.items()),
                        str(Path(__file__).with_name("windows-installer.nsi"))], check=True)
        target = output / filename
        shutil.copy2(defines["DESTINATION"], target)
        return target


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--arch", choices=["x64", "arm64"], required=True)
    parser.add_argument("--directory", default=ROOT / "dist/StockWidget")
    parser.add_argument("--output", default=ROOT)
    args = parser.parse_args()
    print(build(args.directory, args.output, args.arch))
