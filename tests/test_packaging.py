"""Release architecture, deployment baseline and Qt bundle collection checks."""

from pathlib import Path
import plistlib
import runpy
import struct
import tempfile
import unittest
from unittest.mock import patch

import package


ROOT = Path(__file__).resolve().parents[1]
BUILD_CHECK = runpy.run_path(str(ROOT / ".github/scripts/verify-build.py"))


class BuildVerificationTests(unittest.TestCase):
    def setUp(self):
        self.directory = Path(self.enterContext(tempfile.TemporaryDirectory()))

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
        for system, machines in (("win32", {"amd64": 0x8664, "arm64": 0xAA64}),
                                 ("linux", {"amd64": 62, "arm64": 183})):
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
                    other = "arm64" if architecture == "amd64" else "amd64"
                    with self.assertRaisesRegex(ValueError, "expected"):
                        BUILD_CHECK["verify_binary"](binary, system, other)

    def test_invalid_or_truncated_native_executables_are_rejected(self):
        binary = self.directory / "StockWidget"
        for contents in (b"", b"not executable", b"MZ" + bytes(62), b"\x7fELF\x01\x01" + bytes(58)):
            for system in ("win32", "linux"):
                with self.subTest(contents=contents[:6], system=system), self.assertRaises(ValueError):
                    binary.write_bytes(contents)
                    BUILD_CHECK["verify_binary"](binary, system, "amd64")

    def test_macos_architecture_check_rejects_mislabeled_or_universal_outputs(self):
        binary = self.directory / "StockWidget"
        for output, architecture, accepted in (("arm64", "arm64", True), ("x86_64", "amd64", True),
                                                ("arm64", "amd64", False), ("x86_64 arm64", "amd64", False)):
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
