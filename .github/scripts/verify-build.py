"""Check native package architecture, macOS deployment baseline and Qt loading."""

import argparse
import os
from pathlib import Path
import platform
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import uuid


ROOT = Path(__file__).resolve().parents[2]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


def verify_binary(path, system, arch):
    if system == "darwin":
        actual = subprocess.check_output(["lipo", "-archs", str(path)], text=True).split()
        expected = "x86_64" if arch == "x64" else "arm64"
        if actual != [expected]:
            raise ValueError(f"{path.name}: expected {expected}, found {actual}")
        return
    with path.open("rb") as binary:
        header = binary.read(64)
        if system == "win32":
            if len(header) < 64 or header[:2] != b"MZ":
                raise ValueError(f"{path.name}: invalid PE header")
            binary.seek(struct.unpack_from("<I", header, 0x3C)[0])
            header = binary.read(24)
            if len(header) < 24 or header[:4] != b"PE\0\0":
                raise ValueError(f"{path.name}: invalid PE signature")
            machine = struct.unpack_from("<H", header, 4)[0]
            expected = {"x64": 0x8664, "arm64": 0xAA64}[arch]
        elif system == "linux":
            if len(header) < 20 or header[:6] != b"\x7fELF\x02\x01":
                raise ValueError(f"{path.name}: expected a 64-bit little-endian ELF executable")
            machine = struct.unpack_from("<H", header, 18)[0]
            expected = {"x64": 62, "arm64": 183}[arch]
        else:
            raise ValueError(f"Unsupported build platform: {system}")
    if machine != expected:
        raise ValueError(f"{path.name}: expected {arch} (0x{expected:x}), found machine 0x{machine:x}")


def macos_minimum(text):
    versions = [(0, 0, 0)]
    for command in re.split(r"Load command \d+", text):
        if re.search(r"\bcmd LC_BUILD_VERSION\b", command):
            match = re.search(r"^\s*minos ([0-9.]+)\s*$", command, re.MULTILINE)
        elif re.search(r"\bcmd LC_VERSION_MIN_MACOSX\b", command):
            match = re.search(r"^\s*version ([0-9.]+)\s*$", command, re.MULTILINE)
        else:
            continue
        if match:
            parts = tuple(int(part) for part in match[1].split("."))
            versions.append(parts + (0,) * (3 - len(parts)))
    return max(versions)


def verify_macos_direct_links(bundle, binary, commands):
    """Check mandatory direct links, including modules the updater never imports."""
    roots = {"@executable_path": bundle / "Contents/MacOS", "@loader_path": binary.parent}
    for command in re.split(r"Load command \d+", commands):
        if not re.search(r"^\s*cmd LC_(?:LOAD|REEXPORT|LOAD_UPWARD)_DYLIB\s*$", command, re.MULTILINE):
            continue
        match = re.search(r"^\s*name (.+?) \(offset \d+\)", command, re.MULTILINE)
        if not match:
            raise ValueError(f"{binary.relative_to(bundle)}: unreadable library reference")
        name = match[1]
        # System libraries may live only in the dyld cache. @rpath is resolved
        # through a stack of loading images, not a direct path in this file.
        if name.startswith(("/System/", "/usr/lib/", "@rpath/")):
            continue
        prefix, _, suffix = name.partition("/")
        if prefix in roots:
            target = (roots[prefix] / suffix).resolve()
            if target.is_relative_to(bundle.resolve()) and target.is_file():
                continue
        raise ValueError(f"{binary.relative_to(bundle)}: missing or external library {name}")


def verify_macos_minimum(bundle, version):
    target = tuple(int(part) for part in version.split("."))
    target += (0,) * (3 - len(target))
    magic = {b"\xcf\xfa\xed\xfe", b"\xfe\xed\xfa\xcf", b"\xca\xfe\xba\xbe", b"\xca\xfe\xba\xbf"}
    checked = set()
    for path in bundle.rglob("*"):
        if not path.is_file() or path.resolve() in checked:
            continue
        checked.add(path.resolve())
        with path.open("rb") as binary:
            if binary.read(4) not in magic:
                continue
        commands = subprocess.check_output(["otool", "-l", str(path)], text=True)
        verify_macos_direct_links(bundle, path, commands)
        required = macos_minimum(commands)
        if required > target:
            minimum = ".".join(str(part) for part in required)
            raise ValueError(f"{path.relative_to(bundle)} requires macOS {minimum}, above release baseline {version}")


def verify_update_helper(product, system):
    """Run the packaged helper in an isolated staging layout, cancelled before any install."""
    from stockwidget.constants import APP_VERSION
    from stockwidget.platform.updater import APPLY

    with tempfile.TemporaryDirectory() as temp:
        work = Path(temp) / (".stockwidget-update-" + uuid.uuid4().hex)
        stage = work / "new"
        if system == "darwin":
            shutil.copytree(product, stage / "StockWidget.app", symlinks=True)
            binary = stage / "StockWidget.app/Contents/MacOS/StockWidget"
        else:
            shutil.copytree(product, stage)
            binary = stage / "StockWidget.exe"
        (work / "cancel").touch()
        subprocess.run([binary, APPLY, str(os.getpid()), "0"], timeout=30, capture_output=True)
        ready = work / "ready"
        if not ready.is_file() or ready.read_text() != APP_VERSION or (work / "install").exists():
            raise RuntimeError("Packaged update helper failed its version handshake")
    print("Verified packaged update helper startup and cancellation")


def smoke_qt():
    os.environ["QT_QPA_PLATFORM"] = "offscreen"
    from PySide6.QtCore import qVersion
    from PySide6.QtWidgets import QApplication, QWidget
    import stockwidget.app  # noqa: F401

    application = QApplication([])
    preview = QWidget()
    preview.resize(64, 64)
    if preview.grab().isNull():
        raise RuntimeError("Qt offscreen rendering failed")
    preview.close()
    application.processEvents()
    print(f"Qt {qVersion()} import and offscreen rendering passed")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--arch", choices=("x64", "arm64"), required=True)
    parser.add_argument("--macos-minimum", default="13.0")
    args = parser.parse_args()
    aliases = {"x64": {"x64", "amd64", "x86_64"}, "arm64": {"arm64", "aarch64"}}
    if platform.machine().lower() not in aliases[args.arch] or struct.calcsize("P") != 8:
        parser.error(f"Python architecture {platform.machine()} does not match {args.arch}")
    if sys.platform == "darwin":
        bundle = ROOT / "dist/StockWidget.app"
        binary = bundle / "Contents/MacOS/StockWidget"
        verify_binary(binary, sys.platform, args.arch)
        verify_macos_minimum(bundle, args.macos_minimum)
        verify_update_helper(bundle, sys.platform)
    else:
        name = "StockWidget.exe" if sys.platform == "win32" else "StockWidget"
        verify_binary(ROOT / "dist/StockWidget" / name, sys.platform, args.arch)
        if sys.platform == "win32":
            verify_update_helper(ROOT / "dist/StockWidget", sys.platform)
    smoke_qt()
    print(f"Verified {sys.platform} {args.arch} build")


if __name__ == "__main__":
    main()
