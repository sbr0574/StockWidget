# -*- coding: utf-8 -*-
"""使用 Nuitka 构建跨平台目录版（standalone / macOS .app 与 .dmg）发布产物。

输出路径：
- Windows：dist/StockWidget/StockWidget.exe（平铺目录）
- Linux：  dist/StockWidget/StockWidget（平铺目录）
- macOS：  dist/StockWidget.app（标准应用包）与 dist/StockWidget.dmg（拖拽安装镜像）
"""

from __future__ import annotations

import argparse
from importlib.util import find_spec
import os
from pathlib import Path
import plistlib
import re
from runpy import run_path
import shutil
import subprocess
import sys


from stockwidget.core.updates import version_key


ROOT = Path(__file__).resolve().parent
BUNDLE_IDENTIFIER = "com.sbr0574.StockWidget"
COPYRIGHT_TEXT = "Copyright © 2026 sbr0574"
FILE_DESCRIPTION = "StockWidget - Desktop Stock Monitor"

# 排除未使用的 PDF 图像插件与虚拟键盘插件及其拉入的 QtPdf / QtQml / QtQuick 动态库。
EXCLUDED_QT_PLUGIN_FAMILIES = ("mediaservice", "printsupport", "tls")
EXCLUDED_DLL_PATTERNS = (
    "*.cpp.o",
    "*.qsb",
    "*qpdf*",
    "*qtvirtualkeyboard*",
    "*Qt6Pdf*",
    "*qt6pdf*",
    "*QtPdf*",
    "*Qt6Qml*",
    "*qt6qml*",
    "*QtQml*",
    "*Qt6Quick*",
    "*qt6quick*",
    "*QtQuick*",
    "*Qt6VirtualKeyboard*",
    "*qt6virtualkeyboard*",
    "*QtVirtualKeyboard*",
)


def parse_numeric_version(version: str) -> tuple[int, int, int, int]:
    """校验 1~4 段数字版本号并补齐为 4 段整数元组（供 Windows PE 版本资源与 Nuitka 使用）。"""
    if not re.fullmatch(r"[0-9]+(?:\.[0-9]+){0,3}", str(version)):
        raise ValueError("APP_VERSION must contain 1 to 4 dot-separated integers")
    parts = tuple(int(part) for part in str(version).split("."))
    if any(part > 65535 for part in parts):
        raise ValueError("Each APP_VERSION component must be between 0 and 65535")
    return parts + (0,) * (4 - len(parts))


def build_nuitka_command(
    *,
    system: str = sys.platform,
    python_executable: str = sys.executable,
    root: Path = ROOT,
    build_dir: Path | None = None,
    app_name: str,
    app_version: str,
) -> list[str]:
    """生成对应平台的 Nuitka standalone 编译参数列表。"""
    version_key(app_version)
    # 预发布后缀保留在应用版本及 Info.plist，原生文件版本只接受数字。
    app_version = re.split(r"[a-zA-Z]", app_version, maxsplit=1)[0].rstrip(".-")
    parse_numeric_version(app_version)
    output_dir = build_dir or (root / "build" / "nuitka")

    command = [
        python_executable,
        "-m",
        "nuitka",
        str(root / "main.py"),
        "--standalone",
        "--enable-plugin=pyside6",
        "--assume-yes-for-downloads",
        "--noinclude-qt-translations",
        *(f"--noinclude-qt-plugins={family}" for family in EXCLUDED_QT_PLUGIN_FAMILIES),
        f"--output-dir={output_dir}",
        f"--output-folder-name={app_name}",
        f"--output-filename={app_name}",
        "--include-package=tzdata",
        "--company-name=sbr0574",
        f"--product-name={app_name}",
        f"--file-version={app_version}",
        f"--product-version={app_version}",
        f"--copyright={COPYRIGHT_TEXT}",
    ]

    for pattern in EXCLUDED_DLL_PATTERNS:
        command.append(f"--noinclude-dlls={pattern}")

    if system == "win32":
        command.extend([
            "--windows-console-mode=disable",
            f"--file-description={FILE_DESCRIPTION}",
            f"--windows-icon-from-ico={root / 'resources/icons/StockWidget.ico'}",
        ])
    elif system == "darwin":
        command.extend([
            "--include-qt-plugins=platforminputcontexts",
            "--macos-create-app-bundle",
            f"--macos-app-name={app_name}",
            f"--macos-signed-app-name={BUNDLE_IDENTIFIER}",
            f"--macos-app-version={app_version}",
            "--macos-app-mode=ui-element",
            f"--macos-app-icon={root / 'resources/icons/StockWidget.icns'}",
        ])
    elif system.startswith("linux"):
        command.extend([
            "--include-qt-plugins=platforminputcontexts",
            f"--linux-icon={root / 'resources/icons/StockWidget.png'}",
        ])
    else:
        raise ValueError(f"Unsupported platform for packaging: {system}")

    return command


def patch_macos_info_plist(plist_path: Path, *, app_version: str, copyright_text: str = COPYRIGHT_TEXT) -> None:
    """补齐 Nuitka ui-element 模式下未写入的 Retina 与应用分类键值。"""
    with plist_path.open("rb") as f:
        info = plistlib.load(f)
    info["LSUIElement"] = True
    info["NSHighResolutionCapable"] = True
    info["NSHumanReadableCopyright"] = copyright_text
    info["LSApplicationCategoryType"] = "public.app-category.finance"
    info["CFBundleShortVersionString"] = app_version
    info["CFBundleIdentifier"] = BUNDLE_IDENTIFIER
    with plist_path.open("wb") as f:
        plistlib.dump(info, f, sort_keys=False)


def copy_macos_bundle_docs(bundle_path: Path, *, root: Path = ROOT) -> None:
    """将许可、署名与说明文档随应用包附带至 Contents/Resources，保持 DMG 根目录整洁。"""
    resources_dir = Path(bundle_path) / "Contents" / "Resources"
    resources_dir.mkdir(parents=True, exist_ok=True)
    for name in ("LICENSE", "NOTICE", "README.md"):
        src = Path(root) / name
        if src.is_file():
            shutil.copy2(src, resources_dir / name)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build standalone StockWidget release packages.")
    parser.add_argument(
        "--no-dmg",
        action="store_true",
        help="Skip creating dist/StockWidget.dmg on macOS after building the .app bundle.",
    )
    args = parser.parse_args(argv)

    if find_spec("nuitka") is None:
        raise SystemExit("找不到 Nuitka，请先执行 pip install -r requirements.txt")
    rc_file = ROOT / "resources" / "resources_rc.py"
    if not rc_file.is_file():
        raise SystemExit("找不到 resources/resources_rc.py，请先执行 pyside6-rcc resources/resources.qrc -o resources/resources_rc.py")

    metadata = run_path(str(ROOT / "stockwidget" / "constants.py"))
    app_name = metadata["APP_NAME"]
    app_version = metadata["APP_VERSION"]

    build_dir = ROOT / "build" / "nuitka"
    dist_dir = ROOT / "dist"
    build_dir.mkdir(parents=True, exist_ok=True)
    dist_dir.mkdir(parents=True, exist_ok=True)

    command = build_nuitka_command(
        system=sys.platform,
        python_executable=sys.executable,
        root=ROOT,
        build_dir=build_dir,
        app_name=app_name,
        app_version=app_version,
    )
    subprocess.run(command, check=True)

    if sys.platform == "darwin":
        built_bundle = build_dir / f"{app_name}.app"
        target_bundle = dist_dir / f"{app_name}.app"
        patch_macos_info_plist(built_bundle / "Contents" / "Info.plist", app_version=app_version)
        copy_macos_bundle_docs(built_bundle, root=ROOT)
        if target_bundle.exists():
            shutil.rmtree(target_bundle)
        os.replace(built_bundle, target_bundle)
        subprocess.run(["codesign", "--force", "--deep", "-s", "-", str(target_bundle)], check=True)
        print(f"Packaged macOS app bundle: {target_bundle}")
        if not args.no_dmg:
            packager = run_path(str(ROOT / ".github" / "scripts" / "package-dmg.py"))
            dmg_path = dist_dir / f"{app_name}.dmg"
            icon_path = ROOT / "resources" / "icons" / "StockWidget.icns"
            packager["build_dmg_installer"](
                target_bundle,
                dmg_path,
                volume_name=app_name,
                icon_path=icon_path if icon_path.is_file() else None,
            )
            print(f"Packaged macOS DMG installer: {dmg_path}")
    else:
        built_folder = build_dir / f"{app_name}.dist"
        target_folder = dist_dir / app_name
        if target_folder.exists():
            shutil.rmtree(target_folder)
        os.replace(built_folder, target_folder)
        if sys.platform == "win32":
            from stockwidget.platform.update_windows import write_inventory
            for name in ("README.md", "LICENSE", "NOTICE"):
                shutil.copy2(ROOT / name, target_folder / name)
            write_inventory(target_folder, app_version)
        print(f"Packaged standalone directory: {target_folder}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
