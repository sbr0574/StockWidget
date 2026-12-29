"""Release architecture, deployment baseline and Qt bundle collection checks."""

from contextlib import nullcontext
from pathlib import Path
import plistlib
import runpy
import shutil
import struct
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from PySide6.QtGui import QImage

import package


ROOT = Path(__file__).resolve().parents[1]
BUILD_CHECK = runpy.run_path(str(ROOT / ".github/scripts/verify-build.py"))
DMG_PACKAGER = runpy.run_path(str(ROOT / ".github/scripts/package-dmg.py"))
WINDOWS_PACKAGER = runpy.run_path(str(ROOT / ".github/scripts/package-windows.py"))
WINDOWS_VERIFIER = runpy.run_path(str(ROOT / ".github/scripts/verify-windows-installer.py"))


class BuildVerificationTests(unittest.TestCase):
    def setUp(self):
        self.directory = Path(self.enterContext(tempfile.TemporaryDirectory()))

    def test_installer_verification_normalizes_the_runner_temp_directory(self):
        verify = WINDOWS_VERIFIER["verify"]
        # 用同一目录的另一种写法模拟 Windows 短路径，无需创建特权符号链接。
        alias = self.directory / "runner"
        alias.mkdir()
        temp = alias / ".."
        root = self.directory.resolve()
        paths = []
        with (patch.object(sys, "platform", "win32"),
              patch.dict("os.environ", {"GITHUB_ACTIONS": "true"}),
              patch.object(tempfile, "TemporaryDirectory", return_value=nullcontext(str(temp))),
              patch.object(subprocess, "run", return_value=subprocess.CompletedProcess([], 1)),
              patch.dict(verify.__globals__, verify_paths=lambda _, arch, install, data: paths.append((install, data)))):
            verify("x64")
        self.assertEqual(paths, [(root / "安装 程序", root / "用户 数据"),
                                 (root / "嵌套目录", root / "嵌套目录" / "用户 数据")])

    def test_installer_verification_waits_for_temporary_uninstaller_lock(self):
        cleanup = WINDOWS_VERIFIER["cleanup_test_uninstaller"]
        path = self.directory / "Uninstall.exe"
        cleanup(path)  # 卸载程序已自行删除。
        locked = PermissionError()
        locked.winerror = 5
        with (patch.object(Path, "unlink", side_effect=[locked, None]) as unlink,
              patch("time.sleep") as pause):
            cleanup(path)
            self.assertEqual(unlink.call_count, 2)
            pause.assert_called_once()
        with (patch.object(Path, "unlink", side_effect=locked),
              patch("time.monotonic", side_effect=[0, 6]),
              self.assertRaises(PermissionError)):
            cleanup(path)

    def test_installer_uninstalls_only_build_inventory_and_empty_directories(self):
        generate = WINDOWS_PACKAGER["uninstall_commands"]
        files = {"StockWidget.exe", "Qt/plugins/platforms/qwindows.dll", "StockWidget.files.json"}
        commands = list(generate(files))
        self.assertEqual(len(commands), 6)
        self.assertEqual(commands[-1], r'RMDir "$INSTDIR\Qt"')
        self.assertIn(r'Delete "$INSTDIR\Qt\plugins\platforms\qwindows.dll"', commands)
        self.assertNotIn("RMDir /r", "\n".join(commands))
        for path in ("../other", "a/*", "/root", "Uninstall.exe", "StockWidget.install.ini", "$0.dll"):
            with self.subTest(path=path), self.assertRaises(ValueError):
                list(generate([path]))

    def test_installer_rejects_wrong_architecture_and_unregistered_payload(self):
        from stockwidget.constants import APP_VERSION
        from stockwidget.platform.update_windows import write_inventory
        (self.directory / "StockWidget.exe").write_bytes(
            b"MZ".ljust(60, b"\0") + struct.pack("<I", 64) + b"PE\0\0" + struct.pack("<H", 0x8664))
        write_inventory(self.directory, APP_VERSION)
        build = WINDOWS_PACKAGER["build"]
        with self.assertRaisesRegex(ValueError, "architecture"):
            build(self.directory, self.directory, "arm64")
        (self.directory / "private.txt").write_text("do not distribute")
        with self.assertRaisesRegex(ValueError, "unregistered"):
            build(self.directory, self.directory, "x64")

    def test_numeric_version_parsing_accepts_one_to_four_parts_and_rejects_invalid(self):
        self.assertEqual(package.parse_numeric_version("2"), (2, 0, 0, 0))
        self.assertEqual(package.parse_numeric_version("2.2"), (2, 2, 0, 0))
        self.assertEqual(package.parse_numeric_version("2.2.1"), (2, 2, 1, 0))
        self.assertEqual(package.parse_numeric_version("2.2.1.4"), (2, 2, 1, 4))
        for invalid in ("", "v2.2", "2.2.0-beta", "1.2.3.4.5", "70000.1"):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                package.parse_numeric_version(invalid)

    def test_nuitka_command_preserves_binary_name_and_trims_unused_qt_modules(self):
        win_cmd = package.build_nuitka_command(
            system="win32", root=ROOT, build_dir=self.directory, app_name="StockWidget", app_version="2.2",
        )
        mac_cmd = package.build_nuitka_command(
            system="darwin", root=ROOT, build_dir=self.directory, app_name="StockWidget", app_version="2.2",
        )
        linux_cmd = package.build_nuitka_command(
            system="linux", root=ROOT, build_dir=self.directory, app_name="StockWidget", app_version="2.2",
        )

        for cmd in (win_cmd, mac_cmd, linux_cmd):
            self.assertIn("--standalone", cmd)
            self.assertIn("--enable-plugin=pyside6", cmd)
            self.assertIn("--output-folder-name=StockWidget", cmd)
            self.assertIn("--output-filename=StockWidget", cmd)
            self.assertIn("--include-package=tzdata", cmd)
            self.assertIn("--noinclude-qt-plugins=mediaservice", cmd)
            self.assertIn("--noinclude-qt-plugins=printsupport", cmd)
            self.assertIn("--noinclude-qt-plugins=tls", cmd)
            self.assertIn("--noinclude-dlls=*qpdf*", cmd)
            self.assertIn("--noinclude-dlls=*qtvirtualkeyboard*", cmd)
            self.assertIn("--noinclude-dlls=*Qt6Pdf*", cmd)
            self.assertIn("--noinclude-dlls=*Qt6Quick*", cmd)

        self.assertIn("--windows-console-mode=disable", win_cmd)
        self.assertNotIn("--include-qt-plugins=platforminputcontexts", win_cmd)
        self.assertTrue(any(arg.endswith("StockWidget.ico") for arg in win_cmd))

        self.assertIn("--include-qt-plugins=platforminputcontexts", mac_cmd)
        self.assertIn("--macos-create-app-bundle", mac_cmd)
        self.assertIn("--macos-app-mode=ui-element", mac_cmd)
        self.assertTrue(any(arg.endswith("StockWidget.icns") for arg in mac_cmd))

        self.assertIn("--include-qt-plugins=platforminputcontexts", linux_cmd)
        self.assertTrue(any(arg.endswith("StockWidget.png") for arg in linux_cmd))

    def test_macos_info_plist_patch_preserves_ui_element_and_retina_metadata(self):
        plist_path = self.directory / "Info.plist"
        with plist_path.open("wb") as f:
            plistlib.dump({"CFBundleExecutable": "StockWidget"}, f)
        package.patch_macos_info_plist(plist_path, app_version="2.2")
        with plist_path.open("rb") as f:
            info = plistlib.load(f)
        self.assertEqual(info["CFBundleExecutable"], "StockWidget")
        self.assertTrue(info["LSUIElement"])
        self.assertTrue(info["NSHighResolutionCapable"])
        self.assertEqual(info["CFBundleShortVersionString"], "2.2")
        self.assertEqual(info["CFBundleIdentifier"], "com.sbr0574.StockWidget")
        self.assertEqual(info["LSApplicationCategoryType"], "public.app-category.finance")

    def test_native_headers_accept_matching_architecture_and_reject_wrong_labels(self):
        for system, machines in (("win32", {"x64": 0x8664, "arm64": 0xAA64}),
                                 ("linux", {"x64": 62, "arm64": 183})):
            for architecture, machine in machines.items():
                with self.subTest(system=system, architecture=architecture):
                    header = bytearray(128)
                    if system == "win32":
                        header[:2] = b"MZ"
                        struct.pack_into("<I", header, 0x3C, 64)
                        header[64:68] = b"PE\0\0"
                        struct.pack_into("<H", header, 68, machine)
                    else:
                        header[:6] = b"\x7fELF\x02\x01"
                        struct.pack_into("<H", header, 18, machine)
                    binary = self.directory / "StockWidget"
                    binary.write_bytes(header)
                    BUILD_CHECK["verify_binary"](binary, system, architecture)
                    other = "arm64" if architecture == "x64" else "x64"
                    with self.assertRaisesRegex(ValueError, "expected"):
                        BUILD_CHECK["verify_binary"](binary, system, other)

    def test_invalid_or_truncated_native_executables_are_rejected(self):
        binary = self.directory / "StockWidget"
        for contents in (b"", b"not executable", b"MZ" + bytes(62), b"\x7fELF\x01\x01" + bytes(58)):
            for system in ("win32", "linux"):
                with self.subTest(contents=contents[:6], system=system), self.assertRaises(ValueError):
                    binary.write_bytes(contents)
                    BUILD_CHECK["verify_binary"](binary, system, "x64")

    def test_macos_architecture_check_rejects_mislabeled_or_universal_outputs(self):
        binary = self.directory / "StockWidget"
        for output, architecture, accepted in (("arm64", "arm64", True), ("x86_64", "x64", True),
                                                ("arm64", "x64", False), ("x86_64 arm64", "x64", False)):
            with self.subTest(output=output, architecture=architecture), \
                    patch("subprocess.check_output", return_value=output):
                if accepted:
                    BUILD_CHECK["verify_binary"](binary, "darwin", architecture)
                else:
                    with self.assertRaises(ValueError):
                        BUILD_CHECK["verify_binary"](binary, "darwin", architecture)

    def test_macos_baseline_ignores_sdk_and_source_versions(self):
        commands = """Load command 1
              cmd LC_BUILD_VERSION
            minos 13.0
              sdk 26.0
Load command 2
              cmd LC_SOURCE_VERSION
          version 999.0
Load command 3
              cmd LC_VERSION_MIN_MACOSX
          version 12.3
              sdk 15.0
"""
        self.assertEqual(BUILD_CHECK["macos_minimum"](commands), (13, 0, 0))

    def test_bundled_library_can_raise_the_required_macos_version(self):
        library = self.directory / "Frameworks/QtGui"
        library.parent.mkdir()
        library.write_bytes(b"\xcf\xfa\xed\xfe")
        (self.directory / "README.md").write_text("ordinary data", encoding="utf-8")
        for required, accepted in (("13.0", True), ("14.1", False)):
            with self.subTest(required=required), patch("subprocess.check_output",
                    return_value=f"Load command 1\ncmd LC_BUILD_VERSION\nminos {required}\nsdk 26.0\n") as inspect:
                if accepted:
                    BUILD_CHECK["verify_macos_minimum"](self.directory, "13.0")
                else:
                    with self.assertRaisesRegex(ValueError, "QtGui requires macOS 14.1.0"):
                        BUILD_CHECK["verify_macos_minimum"](self.directory, "13.0")
                inspect.assert_called_once()

    def test_macos_build_rejects_missing_or_local_dylibs_even_when_updater_can_start(self):
        bundle = self.directory / "StockWidget.app"
        binary = bundle / "Contents/MacOS/modules/_ssl.so"
        binary.parent.mkdir(parents=True)
        binary.write_bytes(b"\xcf\xfa\xed\xfe")
        (bundle / "Contents/MacOS/libssl.3.dylib").touch()
        outside = self.directory / "libcrypto.3.dylib"
        outside.touch()

        def command(name, kind="LC_LOAD_DYLIB"):
            return f"Load command 1\n          cmd {kind}\n      cmdsize 80\n         name {name} (offset 24)\n"

        valid = (command("@loader_path/../libssl.3.dylib") + command("@executable_path/libssl.3.dylib")
                 + command("/usr/lib/libSystem.B.dylib") + command("/System/Library/Frameworks/AppKit.framework/AppKit")
                 + command("/build/optional.dylib", "LC_LOAD_WEAK_DYLIB") + command("/build/_ssl.so", "LC_ID_DYLIB"))
        with patch("subprocess.check_output", return_value=valid):
            BUILD_CHECK["verify_macos_minimum"](bundle, "13.0")
        for name in ("@loader_path/../../libcrypto.3.dylib", "@executable_path/libcrypto.3.dylib",
                     "@loader_path/../../../../libcrypto.3.dylib", str(outside)):
            with self.subTest(link=name), patch("subprocess.check_output", return_value=valid + command(name)):
                with self.assertRaisesRegex(ValueError, r"_ssl\.so: missing or external library"):
                    BUILD_CHECK["verify_macos_minimum"](bundle, "13.0")

    def test_macos_bundle_docs_are_copied_into_app_resources(self):
        bundle = self.directory / "StockWidget.app"
        package.copy_macos_bundle_docs(bundle, root=ROOT)
        resources = bundle / "Contents" / "Resources"
        for name in ("LICENSE", "NOTICE", "README.md"):
            self.assertTrue((resources / name).is_file(), f"Missing bundled doc {name}")

    def test_dmg_background_and_settings_configure_drag_to_applications_layout(self):
        bg_dir = self.directory / "bg"
        background = DMG_PACKAGER["render_dmg_background"](bg_dir)
        bg_1x = bg_dir / "bg_1x.png"
        bg_2x = bg_dir / "bg_2x.png"
        self.assertTrue(bg_1x.is_file())
        self.assertTrue(bg_2x.is_file())
        img_1x = QImage(str(bg_1x))
        img_2x = QImage(str(bg_2x))
        self.assertEqual((img_1x.width(), img_1x.height()), (600, 380))
        self.assertEqual((img_2x.width(), img_2x.height()), (1200, 760))
        if sys.platform == "darwin" and shutil.which("tiffutil"):
            self.assertEqual(background.name, "background.tiff")
        else:
            self.assertEqual(background, bg_1x)
        self.assertTrue(background.is_file())

        icon = ROOT / "resources" / "icons" / "StockWidget.icns"
        app_bundle = self.directory / "StockWidget.app"
        settings = DMG_PACKAGER["make_dmg_settings"](app_bundle, background, icon_path=icon)
        self.assertEqual(settings["format"], "UDZO")
        self.assertEqual(settings["files"], [str(app_bundle)])
        self.assertEqual(settings["symlinks"], {"Applications": "/Applications"})
        self.assertEqual(settings["icon_locations"]["StockWidget.app"], (165, 175))
        self.assertEqual(settings["icon_locations"]["Applications"], (435, 175))
        self.assertFalse(settings["show_toolbar"])
        self.assertFalse(settings["show_sidebar"])
        self.assertFalse(settings["show_status_bar"])
        self.assertFalse(settings["show_pathbar"])
        self.assertEqual(settings["icon"], str(icon))
        self.assertNotIn("badge_icon", settings)

    @unittest.skipUnless(sys.platform == "darwin", "macOS hdiutil required")
    def test_macos_dmg_installer_builds_verifiable_udzo_image(self):
        bundle = self.directory / "StockWidget.app"
        (bundle / "Contents" / "MacOS").mkdir(parents=True)
        (bundle / "Contents" / "MacOS" / "StockWidget").write_text("#!/bin/sh\nexit 0\n", encoding="utf-8")
        with (bundle / "Contents" / "Info.plist").open("wb") as f:
            plistlib.dump({"CFBundleExecutable": "StockWidget", "CFBundleIdentifier": "com.sbr0574.StockWidget"}, f)
        package.copy_macos_bundle_docs(bundle, root=ROOT)

        dmg_path = self.directory / "StockWidget-test.dmg"
        icon = ROOT / "resources" / "icons" / "StockWidget.icns"
        built = DMG_PACKAGER["build_dmg_installer"](
            bundle, dmg_path, volume_name="StockWidget", icon_path=icon
        )
        self.assertEqual(built, dmg_path.resolve())
        self.assertTrue(dmg_path.is_file())
        self.assertGreater(dmg_path.stat().st_size, 0)
        subprocess.run(["hdiutil", "verify", str(dmg_path)], check=True, capture_output=True, text=True)
