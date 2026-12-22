"""使用隔离的安装目录测试助手，绝不操作正在使用的程序或配置。"""

from pathlib import Path
import plistlib
import shutil
import struct
import tempfile
import unittest
from unittest.mock import Mock, patch
from types import SimpleNamespace

from stockwidget.platform import autostart
import zipfile

from stockwidget.core.updates import UpdateError
from stockwidget.platform import update_macos as mac, update_windows as win, updater


def make_program(directory, version):
    directory.mkdir(exist_ok=True)
    header = bytearray(128)
    header[0:2] = b"MZ"
    header[60:64] = struct.pack("<I", 64)
    header[64:70] = b"PE\0\0" + struct.pack("<H", 0x8664)
    (directory / win.EXECUTABLE).write_bytes(header + version.encode())
    (directory / f"{version}.dll").write_text("library")
    win.write_inventory(directory, version)


class WindowsUpdateTests(unittest.TestCase):
    def setUp(self):
        root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.root = root / "安装 目录"
        make_program(self.root, "2.2")
        self.work = self.root / ".stockwidget-update-test"
        self.work.mkdir()
        self.zip = root / "update.zip"
        make_program(root / "package", "2.3")
        shutil.make_archive(str(self.zip.with_suffix("")), "zip", root / "package")
        self.program = self.root / win.EXECUTABLE
        self.config = self.root / "stock_widget_config.json"
        self.config.write_text("user settings")

    def stage(self):
        return win.prepare(self.zip, self.work, "2.2", "2.3")

    def test_replace_only_managed_files_and_retire_obsolete_libraries(self):
        self.assertEqual(self.stage(), self.work / "new" / win.EXECUTABLE)
        with win.replace_installation(self.work, "2.2", "2.3"):
            self.assertTrue(self.program.read_bytes().endswith(b"2.3"))
            self.assertFalse((self.root / "2.2.dll").exists())
            self.assertTrue((self.root / "2.3.dll").is_file())
        self.assertEqual(self.config.read_text(), "user settings")

    def test_failed_restart_rolls_back_and_starts_original(self):
        self.stage()
        with patch.object(updater, "_platform", return_value=win), patch.object(
                updater, "_restart", return_value=Mock()) as restart, patch.object(
                updater, "APP_VERSION", "2.3"), patch.object(updater, "_wait", return_value=False):
            self.assertEqual(updater._apply(self.work, "2.2"), 1)
        self.assertEqual([c.args[1] for c in restart.call_args_list], [updater.UPDATED, updater.RESTORED])
        self.assertTrue(self.program.read_bytes().endswith(b"2.2"))
        self.assertTrue((self.root / "2.2.dll").exists())
        self.assertFalse((self.root / "2.3.dll").exists())
        self.assertEqual(self.config.read_text(), "user settings")

    def test_running_app_acknowledges_before_cleanup(self):
        self.stage()
        with patch.object(updater, "_platform", return_value=win), patch.object(
                updater, "_restart", side_effect=lambda work, flag: (work / "running").touch()), patch.object(
                updater, "APP_VERSION", "2.3"):
            self.assertEqual(updater._apply(self.work, "2.2"), 0)
        self.assertTrue((self.work / "complete").exists())

    def test_replace_failure_rolls_back_partial_copy(self):
        self.stage()
        with patch.object(win.shutil, "copyfileobj", side_effect=PermissionError()), self.assertRaises(PermissionError):
            with win.replace_installation(self.work, "2.2", "2.3"):
                self.fail()
        self.assertTrue(self.program.read_bytes().endswith(b"2.2"))
        self.assertEqual(self.config.read_text(), "user settings")

    def test_user_file_collision_aborts_before_replacement(self):
        self.stage()
        path = self.root / "2.3.dll"
        path.write_text("mine")
        with self.assertRaises(UpdateError):
            with win.replace_installation(self.work, "2.2", "2.3"):
                self.fail()
        self.assertEqual(path.read_text(), "mine")
        self.assertTrue(self.program.read_bytes().endswith(b"2.2"))

    def test_zip_traversal_rejected(self):
        with zipfile.ZipFile(self.zip, "a") as bundle:
            bundle.writestr("..\\..\\config.json", "unsafe")
        with self.assertRaises(UpdateError):
            self.stage()
        self.assertFalse((self.root / "config.json").exists())

    def test_modified_program_or_inventory_does_not_install(self):
        self.program.write_text("unexpected")
        with self.assertRaises(UpdateError):
            self.stage()

    def test_nuitka_process_path_is_used_for_installer_and_autostart(self):
        meta = SimpleNamespace(onefile=False, process_exe=str(self.program))
        with patch.dict(autostart.__dict__, {"__compiled__": meta}), patch("sys.platform", "win32"), patch(
                "sys.executable", str(self.root / "python.exe")):
            self.assertEqual(updater.installation(), self.root.resolve())
            self.assertEqual(updater.native_package(), "StockWidget-Windows-x64.zip")
            self.assertEqual(autostart._launch_command(), f'"{self.program}"')

    def test_no_helper_for_source_or_arbitrary_directory(self):
        self.assertIsNone(updater.installation())
        with patch.object(updater, "installation", return_value=self.root):
            self.assertEqual(updater.run_helper(["1", "1.0"]), 1)


def make_app(bundle, version):
    binary = bundle / mac.BINARY
    binary.parent.mkdir(parents=True)
    binary.write_text(version)
    info = {"CFBundleIdentifier": mac.IDENTIFIER, "CFBundleExecutable": "StockWidget",
            "CFBundleShortVersionString": version}
    (bundle / "Contents/Info.plist").write_bytes(plistlib.dumps(info))


class MacUpdateTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.work = self.root / ".stockwidget-update-test"
        self.original = self.root / mac.BUNDLE
        make_app(self.original, "2.2")
        self.work.mkdir()

    def test_bundle_replacement_restores_previous_app_on_restart_error(self):
        make_app(self.work / "new" / mac.BUNDLE, "2.3")

        def run(tool, *args):
            if tool.endswith("ditto"):
                shutil.copytree(*args)

        with patch.object(mac, "_run", side_effect=run), self.assertRaises(OSError):
            with mac.replace_installation(self.work, "2.2", "2.3"):
                self.assertEqual((self.original / mac.BINARY).read_text(), "2.3")
                raise OSError("failed")
        self.assertEqual((self.original / mac.BINARY).read_text(), "2.2")

    def test_dmg_is_mounted_readonly_and_detached_on_copy_failure(self):
        def run(tool, *args):
            if tool.endswith("ditto"):
                raise OSError()

        with patch.object(mac, "_run", side_effect=run) as invoke, self.assertRaises(OSError):
            mac.prepare(Path("test.dmg"), self.work, "2.2", "2.3")
        calls = [c.args for c in invoke.call_args_list if c.args[0].endswith("hdiutil")]
        self.assertIn("-readonly", calls[0])
        self.assertEqual(calls[-1][1], "detach")

    def test_unexpected_bundle_rejected(self):
        with self.assertRaises(UpdateError):
            mac._check_bundle(self.original, "9.8")
