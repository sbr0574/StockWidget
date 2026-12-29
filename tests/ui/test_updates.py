import hashlib
import json
from pathlib import Path
import threading
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
from PySide6.QtGui import QIcon
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QLabel
from shiboken6 import delete

from stockwidget.app import App
from stockwidget.core.updates import DEVELOPMENT, REPOSITORY, STABLE, Package, Release, UpdateError, verify_manifest
from stockwidget.data.update_download import Progress
from stockwidget.platform import updater
from stockwidget.ui.floating.menubar import menubar_message
from stockwidget.ui.floating.taskbar import taskbar_message
from stockwidget.ui.menus import TrayIcon, build_quote_menu
from stockwidget.ui.settings.dialog import SettingsDialog
from stockwidget.ui.updates import UpdateController, _clear_staged, _load_staged, _save_staged
from tests.support import SettingsTestCase


_TEST_KEY = Ed25519PrivateKey.generate()
_TEST_PUBLIC = _TEST_KEY.public_key().public_bytes_raw().hex()


def _make_archive(folder: Path, name: str, payload: bytes = b"pkg-bytes", *, tag="v99.0") -> tuple[Path, Package]:
    folder.mkdir(parents=True, exist_ok=True)
    archive = folder / name
    archive.write_bytes(payload)
    digest = hashlib.sha256(payload).hexdigest()
    body = json.dumps({
        "repository": REPOSITORY, "tag": tag, "preview": False,
        "files": {name: {"size": len(payload), "sha256": digest}},
    }).encode()
    return archive, verify_manifest(body, _TEST_KEY.sign(body).hex().encode(), _TEST_PUBLIC, Release(tag, "GitHub"), name)


class _StartupApp(SimpleNamespace):
    _on_update_changed = App._on_update_changed
    _on_network_finished = App._on_network_finished


class UpdateSettingsTests(SettingsTestCase):
    def test_clean_only_managed_files_even_when_updates_directory_is_shared(self):
        _, _, task = self.build()
        root = task._staging_root()
        (root / "other").mkdir(parents=True)
        foreign = [root / "other" / "notes.txt", root / "another.part", root / "random.dmg",
                   root / "StockWidget-Windows-arm64.zip"]
        for path in foreign:
            path.write_bytes(b"keep")
        task._receive(task._serial, "checking", Release("v1", "GitHub"))
        partial = root / ("Gitee-" + "a" * 64 + ".part")
        partial.touch()
        task.stop()
        self.assertFalse(partial.exists())
        archive, package = _make_archive(root, "StockWidget-Windows-x64.zip")
        _save_staged(root, STABLE, Release("v99", "GitHub"), package)
        _clear_staged(root)
        self.assertFalse(archive.exists())
        manifest = root / "staged.json"
        manifest.write_bytes(b"{}")
        _clear_staged(root)
        self.assertEqual(manifest.read_bytes(), b"{}")
        for path in foreign:
            self.assertEqual(path.read_bytes(), b"keep")

    def test_update_and_history_cleanup_skip_linked_directories(self):
        from stockwidget.data.bar_cache import BarCache
        _, _, task = self.build()
        root = task._staging_root()
        other = root.parent / "other"
        other.mkdir(parents=True)
        try:
            root.symlink_to(other, target_is_directory=True)
        except OSError:
            self.skipTest("当前系统不允许创建目录链接")
        partial = other / ("GitHub-" + "b" * 64 + ".part")
        partial.touch()
        (other / "history.sqlite3").touch()
        _clear_staged(root)
        self.assertFalse(BarCache(root).clear())
        self.assertTrue(partial.exists())
        self.assertTrue((other / "history.sqlite3").exists())

    def build(self, supported=True, **config):
        self.enterContext(patch("stockwidget.ui.updates.UPDATE_PUBLIC_KEY", _TEST_PUBLIC))
        _, window = self._make_dialog(**config)
        staging = Path(window.history.cache.directory).parent / "updates"
        controller = UpdateController(window, Mock(return_value=True), staging_dir=staging)
        controller.supported = supported
        app = Mock(pending_data_directory=None, save_error="", _icon_choice="Light_Classic",
                   _custom_icon_path="", app_version="2.2", updates=controller, _has_update=False,
                   _latest_version=None)
        app.code_data_state.return_value = ("current", "2026-12-21")
        app.code_data_error.return_value = ""
        with patch.object(SettingsDialog, "_start_github_check"):
            dialog = SettingsDialog(window, app)
        self.addCleanup(delete, controller)
        self.addCleanup(delete, dialog)
        dialog.ui.settings_navigation.setCurrentRow(5)
        dialog.show()
        self.qt_app.processEvents()
        self.addCleanup(controller.stop)
        return dialog, window, controller

    def wait(self, task, expected):
        for _ in range(100):
            self.qt_app.processEvents()
            if task.state == expected:
                break
            QTest.qWait(5)
        self.assertEqual(task.state, expected, task.error)

    def test_channel_and_split_auto_preferences_roundtrip_and_reset(self):
        dialog, win, task = self.build(
            update_channel="bogus", auto_download_update="false", auto_install_update="false"
        )
        ui = dialog.ui
        self.assertTrue(ui.rb_update_stable.isChecked())
        self.assertTrue(ui.cb_auto_download.isChecked())
        self.assertTrue(ui.cb_auto_install.isChecked())
        self.assertTrue(ui.cb_auto_install.isEnabled())
        self.assertIsNone(dialog.findChild(QLabel, "cb_auto_update_description"))

        # 关闭自动下载后，自动安装同步关闭且不可编辑
        ui.cb_auto_download.click()
        self.assertFalse(win.auto_download_update)
        self.assertFalse(win.auto_install_update)
        self.assertFalse(ui.cb_auto_install.isChecked())
        self.assertFalse(ui.cb_auto_install.isEnabled())

        with patch.object(task, "check") as query:
            ui.rb_update_development.click()
            query.assert_called_once()
            stored = win.current_config()
            self.assertEqual(stored["update_channel"], DEVELOPMENT)
            self.assertFalse(stored["auto_download_update"])
            self.assertFalse(stored["auto_install_update"])
            self.assertNotIn("auto_update", stored)
            restored, _ = self._make_dialog(**stored)
            self.assertTrue(restored.ui.rb_update_development.isChecked())
            self.assertFalse(restored.ui.cb_auto_download.isChecked())
            self.assertFalse(restored.ui.cb_auto_install.isChecked())
            self.confirm_clear(ui.btn_reset_settings)
            self.assertEqual(win.update_channel, STABLE)
            self.assertTrue(win.auto_download_update)
            self.assertTrue(win.auto_install_update)
            self.assertTrue(ui.rb_update_stable.isChecked())
            self.assertTrue(ui.cb_auto_download.isChecked())
            self.assertTrue(ui.cb_auto_install.isChecked())

    def test_manual_check_and_auto_download_wait_for_explicit_restart(self):
        dialog, win, task = self.build(auto_download_update=False, auto_install_update=False)
        ui = dialog.ui
        release = Release("v99.0", "GitHub")
        with (
            patch("stockwidget.ui.updates.find_release", return_value=release) as check,
            patch.object(dialog, "_exec_update_dialog", return_value="close") as prompt,
        ):
            ui.btn_check_update.click()
            self.wait(task, "available")
            self.assertEqual(check.call_args.args, (STABLE,))
            prompt.assert_called_once()
            self.assertTrue(prompt.call_args.kwargs["has_update"])
        self.assertEqual(ui.btn_update_action.text(), "下载更新")
        self.assertEqual(task.status_dot_level(), "yellow")
        self.assertIn("发现新版本 v99.0", ui.label_latest_version.text())
        self.assertEqual(ui.label_update_status.text(), "")
        self.assertFalse(ui.update_status_row.isHidden())
        self.assertTrue(ui.label_update_status.isHidden())

        def complete(rel, name, folder, cancel, progress):
            progress(Progress("Gitee", 20, 40, 50000))
            return _make_archive(folder, name, b"verified-pkg")

        with patch("stockwidget.ui.updates.download", side_effect=complete), patch(
            "stockwidget.ui.updates.updater.native_package", return_value="test.zip"
        ):
            win.set_update_options(auto_download=True, auto_install=True)
            self.wait(task, "ready")
        self.assertEqual(ui.btn_update_action.text(), "立即更新")
        self.assertTrue((task._staging_root() / "staged.json").is_file())
        task._restart.assert_not_called()
        work = task._staging_root() / "work"
        work.mkdir()
        with patch("stockwidget.ui.updates.updater.prepare", return_value=work):
            ui.btn_update_action.click()
            for _ in range(50):
                self.qt_app.processEvents()
                if task._restart.called:
                    break
                QTest.qWait(5)
            task._restart.assert_called_once_with(work)

    def test_cancel_and_channel_change_discard_delayed_events(self):
        dialog, win, task = self.build()
        ui = dialog.ui
        task.release = Release("v9.0", "GitHub", True)
        task.state = "downloading"
        serial = task._serial
        task._receive(serial, "progress", Progress("Gitee", 12, 24, 60000))
        self.qt_app.processEvents()
        self.assertEqual(ui.update_progress.value(), 50)
        self.assertIn("Gitee", ui.label_update_status.text())
        self.assertFalse(ui.update_progress.isHidden())
        self.assertTrue(ui.about_version_row.isAncestorOf(ui.update_progress))
        self.assertTrue(ui.about_version_row.isAncestorOf(ui.update_status_row))
        self.assertLess(
            ui.label_version_state.mapTo(ui.gb_update, ui.label_version_state.rect().bottomLeft()).y(),
            ui.update_progress.mapTo(ui.gb_update, ui.update_progress.rect().topLeft()).y(),
        )
        self.assertLess(
            ui.update_progress.mapTo(ui.gb_update, ui.update_progress.rect().bottomLeft()).y(),
            ui.update_status_row.mapTo(ui.gb_update, ui.update_status_row.rect().topLeft()).y(),
        )
        self.assertLess(
            ui.update_status_row.mapTo(ui.gb_update, ui.update_status_row.rect().bottomLeft()).y(),
            ui.update_channel_row.mapTo(ui.gb_update, ui.update_channel_row.rect().topLeft()).y(),
        )
        ui.btn_update_action.click()
        task._receive(serial, "downloading", (Path("test.zip"), Package("test.zip", 1, "a" * 64)))
        self.assertEqual(task.state, "available")
        self.assertTrue(ui.update_progress.isHidden())
        _make_archive(task._staging_root(), "test.zip", b"old")
        _save_staged(task._staging_root(), STABLE, Release("v99.0", "GitHub"), Package("test.zip", 3, hashlib.sha256(b"old").hexdigest()))
        with patch.object(task, "check"):
            win.set_update_options(channel=DEVELOPMENT)
        self.assertFalse((task._staging_root() / "staged.json").exists())
        task._receive(serial, "checking", Release("v99", "GitHub"))
        self.assertIsNone(task.release)
        self.assertFalse(task.available)

    def test_check_after_closing_settings_does_not_start_a_second_download(self):
        dialog, _, task = self.build(auto_download_update=True, auto_install_update=True)
        dialog.close()
        with patch("stockwidget.ui.updates.find_release", return_value=Release("v99", "GitHub")), patch(
                "stockwidget.ui.updates.updater.native_package", return_value="test.zip"), patch(
                "stockwidget.ui.updates.download",
                side_effect=lambda _r, name, folder, _c, _p: _make_archive(folder, name, b"abc")) as download:
            task.check()
            task.check()
            self.wait(task, "ready")
            task.check()
            download.assert_called_once()
            # 停止控制器（退出程序）时保留已验证的暂存包
            task.stop()
            self.assertTrue((task._staging_root() / "staged.json").is_file())
            self.assertTrue((task._staging_root() / "test.zip").is_file())

    def test_restore_requires_original_signed_manifest_and_matching_channel_arch_and_archive(self):
        _, _, task = self.build()
        root, name = task._staging_root(), "StockWidget-Windows-x64.zip"
        for case in ("old", "missing", "signature", "manifest", "tag", "preview", "channel", "arch", "payload",
                     "size", "digest", "replaced"):
            with self.subTest(case=case):
                archive, package = _make_archive(root, name)
                _save_staged(root, STABLE, Release("v99.0", "GitHub"), package)
                target = root / "staged.json"
                data = json.loads(target.read_bytes())
                if case == "old":
                    data["version"] = 1
                elif case == "missing":
                    data.pop("signature")
                elif case in ("signature", "manifest"):
                    data[case] = "YQ=="
                elif case == "tag":
                    data["tag"] = "v98"
                elif case == "preview":
                    data["preview"] = True
                elif case == "channel":
                    data["channel"] = DEVELOPMENT
                elif case == "payload":
                    archive.write_bytes(b"bad-bytes")
                elif case == "size":
                    data["package"]["size"] += 1
                elif case == "digest":
                    data["package"]["sha256"] = "a" * 64
                elif case == "replaced":
                    archive.write_bytes(b"other")
                    data["package"].update(size=5, sha256=hashlib.sha256(b"other").hexdigest())
                target.write_text(json.dumps(data))
                expected = "StockWidget-Windows-arm64.zip" if case == "arch" else name
                with self.assertRaisesRegex(UpdateError, "重新检查"):
                    _load_staged(root, STABLE, "2.3.1", expected)
                self.assertTrue(archive.exists())
                self.assertTrue(target.exists())

    def test_unsigned_staged_update_stops_and_prompts_for_download(self):
        _, _, task = self.build()
        name = "StockWidget-Windows-arm64.zip"
        archive, _ = _make_archive(task._staging_root(), name)
        pkg = Package(name, archive.stat().st_size, hashlib.sha256(archive.read_bytes()).hexdigest())
        _save_staged(task._staging_root(), STABLE, Release("v99.0", "GitHub"), pkg)
        with patch("stockwidget.ui.updates.updater.native_package", return_value=name), patch.object(task, "install") as install:
            task.startup(argv=[])
            self.wait(task, "error")
            self.assertIn("下载更新", task.error)
            install.assert_not_called()
            self.assertFalse(archive.exists())
            self.assertFalse((task._staging_root() / "staged.json").exists())

    def test_startup_file_check_does_not_block_or_clear_new_channel_on_late_failure(self):
        _, win, task = self.build()
        root, name = task._staging_root(), "StockWidget-Windows-arm64.zip"
        _, package = _make_archive(root, name)
        _save_staged(root, STABLE, Release("v99.0", "GitHub"), package)
        entered, unblock, finished = threading.Event(), threading.Event(), threading.Event()
        self.addCleanup(unblock.set)
        caller = threading.get_ident()
        checks = []

        def delayed(_path):
            checks.append(threading.get_ident())
            entered.set()
            unblock.wait(3)
            finished.set()
            raise UpdateError("旧包失效")

        with (patch.object(Package, "check_file", side_effect=delayed),
              patch("stockwidget.ui.updates.updater.native_package", return_value=name),
              patch.object(task, "check")):
            task.startup()
            self.assertTrue(entered.wait(2))
            self.assertNotEqual(checks, [caller])
            self.assertEqual(task.state, "checking")
            win.set_update_options(channel=DEVELOPMENT)
            new_archive, package = _make_archive(root, name, b"new")
            _save_staged(root, DEVELOPMENT, Release("v99.0", "GitHub"), package)
            unblock.set()
            self.assertTrue(finished.wait(2))
            QTest.qWait(30)
            self.assertEqual(new_archive.read_bytes(), b"new")
            self.assertTrue((root / "staged.json").exists())
            self.assertEqual(task.state, "idle")
            task._restart.assert_not_called()

    def test_startup_auto_installs_staged_package_and_respects_flags(self):
        release = Release("v99.0", "GitHub")
        _, win, task = self.build(auto_download_update=True, auto_install_update=True)
        archive, package = _make_archive(task._staging_root(), "StockWidget-Windows-x64.zip", b"ready-bytes")
        _save_staged(task._staging_root(), STABLE, release, package)

        # auto_install=True 且正常启动 -> 自动调用 install()
        with (
            patch("stockwidget.ui.updates.updater.native_package", return_value=package.name),
            patch.object(task, "install") as install,
            patch.object(task, "check") as check,
        ):
            task.startup(argv=[])
            self.wait(task, "ready")
            install.assert_called_once_with(on_startup=True)
            check.assert_not_called()

        # UPDATED 参数启动 -> 不再次自动安装
        with (
            patch("stockwidget.ui.updates.updater.native_package", return_value=package.name),
            patch.object(task, "install") as install,
        ):
            task.startup(argv=[updater.UPDATED, "work"])
            self.wait(task, "ready")
            install.assert_not_called()

        # auto_install=False -> 停留在 ready，不自动安装
        win.set_update_options(auto_install=False)
        with (
            patch("stockwidget.ui.updates.updater.native_package", return_value=package.name),
            patch.object(task, "install") as install,
        ):
            task.startup(argv=[])
            self.wait(task, "ready")
            install.assert_not_called()

        # RESTORED 参数启动 -> 清理暂存包防死循环，重新检查
        self.assertTrue(archive.is_file())
        with patch.object(task, "check") as check:
            task.startup(argv=[updater.RESTORED, "work"])
            self.assertFalse(archive.exists())
            self.assertFalse((task._staging_root() / "staged.json").exists())
            check.assert_called_once()

    def test_startup_notice_survives_late_quotes_until_restart_or_failure(self):
        dialog, win, task = self.build(auto_download_update=True, auto_install_update=True)
        dialog.close()
        win.show()
        self.qt_app.processEvents()
        app = _StartupApp(win=win, updates=task, settings_dlg=None, _has_update=True, _latest_version="99.0")
        task.changed.connect(app._on_update_changed)
        _, package = _make_archive(task._staging_root(), "test.zip")
        _save_staged(task._staging_root(), STABLE, Release("v99.0", "GitHub"), package)
        notice = "安装更新中，请等待程序重启..."
        work = task._staging_root() / "work"
        work.mkdir()
        at_restart = []

        def cancel_restart(_work):
            at_restart.append(win.message_label.text())
            return False

        task._restart.side_effect = cancel_restart
        proceed = threading.Event()
        self.addCleanup(proceed.set)
        with (
            patch("stockwidget.ui.updates.updater.native_package", return_value=package.name),
            patch("stockwidget.ui.updates.updater.prepare", side_effect=lambda *_: (proceed.wait(3), work)[1]),
        ):
            task.startup(argv=[])
            self.wait(task, "preparing")
            self.assertTrue(task.installing_on_startup)
            self.assertTrue(win.has_update)
            self.assertEqual(app._latest_version, "99.0")
            win.quotes.accept_result((False, {}, "网络错误"))
            win.quotes.accept_result((True, {}, None))
            win.quotes.reproject()
            self.assertTrue(win.message_label.isVisible())
            self.assertEqual(win.message_label.text(), notice)
            self.assertEqual(taskbar_message(win), notice)
            self.assertEqual(menubar_message(win), notice)
            self.assertTrue(win.table.isHidden() and win.card_view.isHidden() and win.pager.isHidden())
            self.assertGreaterEqual(win.message_label.width(), win.message_label.sizeHint().width())
            proceed.set()
            self.wait(task, "ready")
            task._restart.assert_called_once_with(work)
        self.assertEqual(at_restart, [notice])

        # 取消重启后恢复行情，手动重试不再显示自动安装提示。
        self.assertIn("取消重启", task.error)
        self.assertFalse(win.installing_update)
        win.quotes.accept_result((True, {}, None))
        self.assertIn("添加自选股", win.message_label.text())
        with patch("stockwidget.ui.updates.updater.prepare", side_effect=OSError):
            task.install()
            self.assertFalse(task.installing_on_startup)
            self.wait(task, "error")
        self.assertFalse(win.installing_update)

    def test_failed_startup_preparation_restores_quotes_without_showing_hidden_float(self):
        _, win, task = self.build()
        self.assertFalse(win.isVisible())
        app = _StartupApp(win=win, updates=task, settings_dlg=None, _has_update=True, _latest_version="99")
        task.changed.connect(app._on_update_changed)
        _, package = _make_archive(task._staging_root(), "test.zip", tag="v99")
        _save_staged(task._staging_root(), STABLE, Release("v99", "GitHub"), package)
        notices = []
        task.changed.connect(lambda: notices.append(win.installing_update))
        with (
            patch("stockwidget.ui.updates.updater.native_package", return_value=package.name),
            patch("stockwidget.ui.updates.updater.prepare", side_effect=OSError),
        ):
            task.startup(argv=[])
            self.assertFalse(win.isVisible())
            self.wait(task, "error")
        self.assertIn(True, notices)
        self.assertTrue(win.has_update)
        self.assertEqual(app._latest_version, "99")
        self.assertFalse(win.installing_update)
        self.assertFalse(win.isVisible())
        self.assertNotIn("安装更新中", win.message_label.text())
        task._restart.assert_not_called()

    def test_status_dots_and_request_install_when_ready(self):
        from stockwidget.ui.controls.settings_widgets import NavigationItemDelegate

        dialog, _, task = self.build(auto_download_update=False, auto_install_update=False)
        about_item = dialog.ui.settings_navigation.item(5)
        self.assertEqual(task.status_dot_level(), "yellow")
        self.assertEqual(about_item.text(), "关于")
        self.assertEqual(about_item.data(NavigationItemDelegate.STATUS_DOT_ROLE), "yellow")
        task.state = "current"
        task.changed.emit()
        self.assertEqual(task.status_dot_level(), "green")
        self.assertIsNone(about_item.data(NavigationItemDelegate.STATUS_DOT_ROLE))
        task.state = "error"
        task.changed.emit()
        self.assertEqual(task.status_dot_level(), "red")
        self.assertEqual(about_item.data(NavigationItemDelegate.STATUS_DOT_ROLE), "red")

        task.release = Release("v99.0", "GitHub")
        task.state = "available"
        with (
            patch("stockwidget.ui.updates.updater.native_package", return_value="test.zip"),
            patch("stockwidget.ui.updates.download",
                  side_effect=lambda _r, name, folder, _c, _p: _make_archive(folder, name, b"now")),
            patch.object(task, "install") as install,
        ):
            task.request_install_when_ready()
            self.wait(task, "ready")
            install.assert_called_once()

    def test_source_and_linux_check_without_automatic_install(self):
        dialog, _, task = self.build(supported=False, auto_download_update=True, auto_install_update=True)
        with (
            patch("stockwidget.ui.updates.find_release", return_value=Release("v99", "GitHub")),
            patch("stockwidget.ui.updates.download") as download,
            patch.object(dialog, "_exec_update_dialog", return_value="close") as prompt,
        ):
            dialog.ui.btn_check_update.click()
            self.wait(task, "available")
            download.assert_not_called()
            prompt.assert_called_once()
        self.assertTrue(dialog.ui.btn_update_action.isHidden())
        self.assertTrue(dialog.ui.update_status_row.isHidden())
        self.assertEqual(dialog.ui.label_update_status.text(), "")
        self.assertIn("发现新版本 v99", dialog.ui.label_latest_version.text())
        self.assertFalse(dialog.ui.cb_auto_download.isEnabled())
        self.assertFalse(dialog.ui.cb_auto_install.isEnabled())

    def test_version_status_moves_under_current_version_and_hides_bottom_row(self):
        dialog, _, task = self.build(auto_download_update=False, auto_install_update=False)
        ui = dialog.ui

        # 检查结果为最新：提示显示在当前版本下方，底部行隐藏
        task._receive(task._serial, "checking", Release("v1.0", "GitHub"))
        self.assertEqual(task.state, "current")
        self.assertEqual(ui.label_latest_version.text(), "当前已是最新版本")
        self.assertFalse(ui.label_latest_version.isHidden())
        self.assertEqual(ui.label_update_status.text(), "")
        self.assertTrue(ui.update_status_row.isHidden())

        # 检查失败（无可用新版本）：错误显示在当前版本下方，底部行隐藏
        task.release = None
        task.state = "checking"
        task._receive(task._serial, "error", "检查更新超时")
        self.assertEqual(ui.label_latest_version.text(), "检查更新超时")
        self.assertFalse(ui.label_latest_version.isHidden())
        self.assertEqual(ui.label_update_status.text(), "")
        self.assertTrue(ui.update_status_row.isHidden())

        # 下载失败（已有可用新版本）：错误与“重新下载”按钮显示在底部行
        task.release = Release("v99.0", "GitHub")
        task.state = "downloading"
        task._receive(task._serial, "error", "下载中断")
        self.assertEqual(ui.label_update_status.text(), "下载中断")
        self.assertFalse(ui.update_status_row.isHidden())
        self.assertFalse(ui.btn_update_action.isHidden())
        self.assertEqual(ui.btn_update_action.text(), "重新下载")

    def test_context_menus_and_tray_show_install_update_only_when_ready(self):
        _, win, _task = self.build()
        install_cb = Mock()
        win.set_install_update_callback(install_cb)

        for surface in ("float", "taskbar", "menubar"):
            menu = build_quote_menu(win, surface)
            self.assertNotIn("安装更新", [a.text() for a in menu.actions()])
            delete(menu)

        tray = TrayIcon(
            QIcon(), "StockWidget",
            on_toggle=Mock(), on_open_settings=Mock(), on_quit=Mock(), source=win,
        )
        self.addCleanup(delete, tray)
        self.assertFalse(tray._install_update_action.isVisible())

        win.set_update_ready(True)
        self.assertTrue(tray._install_update_action.isVisible())
        tray._install_update_action.trigger()
        install_cb.assert_called_once()
        install_cb.reset_mock()

        for surface in ("float", "taskbar", "menubar"):
            menu = build_quote_menu(win, surface)
            action = next((a for a in menu.actions() if a.text() == "安装更新"), None)
            self.assertIsNotNone(action, surface)
            action.trigger()
            delete(menu)
        self.assertEqual(install_cb.call_count, 3)


class InstallConfirmationTests(unittest.TestCase):
    def test_save_failure_cancels_restart_without_quitting(self):
        app = SimpleNamespace(win=Mock(), save_now=Mock(return_value=False), tray=Mock(), quit=Mock())
        work = Mock()
        self.assertFalse(App._restart_for_update(app, work))
        app.quit.assert_not_called()
        app.tray.hide.assert_not_called()
