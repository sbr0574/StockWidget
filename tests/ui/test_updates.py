from pathlib import Path
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from PySide6.QtTest import QTest
from shiboken6 import delete

from stockwidget.app import App
from stockwidget.core.updates import DEVELOPMENT, STABLE, Release
from stockwidget.data.update_download import Progress
from stockwidget.ui.settings.dialog import SettingsDialog
from stockwidget.ui.updates import UpdateController
from tests.support import SettingsTestCase


class UpdateSettingsTests(SettingsTestCase):
    def build(self, supported=True, **config):
        _, window = self._make_dialog(**config)
        controller = UpdateController(window, Mock(return_value=True))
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

    def test_channel_and_auto_preferences_roundtrip_and_reset(self):
        dialog, win, task = self.build(update_channel="bogus", auto_update="false")
        ui = dialog.ui
        self.assertTrue(ui.rb_update_stable.isChecked())
        self.assertFalse(ui.cb_auto_update.isChecked())
        with patch.object(task, "check") as query:
            ui.rb_update_development.click()
            query.assert_called_once()
            ui.cb_auto_update.click()
            stored = win.current_config()
            self.assertEqual(stored["update_channel"], DEVELOPMENT)
            self.assertTrue(stored["auto_update"])
            restored, _ = self._make_dialog(**stored)
            self.assertTrue(restored.ui.rb_update_development.isChecked())
            self.assertTrue(restored.ui.cb_auto_update.isChecked())
            ui.btn_reset_settings.click()
            self.assertEqual(win.update_channel, STABLE)
            self.assertFalse(win.auto_update)
            self.assertTrue(ui.rb_update_stable.isChecked())

    def test_manual_check_and_auto_download_wait_for_explicit_restart(self):
        dialog, win, task = self.build()
        ui = dialog.ui
        release = Release("v99.0", "GitHub")
        with patch("stockwidget.ui.updates.find_release", return_value=release) as check:
            ui.btn_check_update.click()
            self.wait(task, "available")
            self.assertEqual(check.call_args.args, (STABLE,))
        self.assertEqual(ui.btn_update_action.text(), "下载更新")

        def complete(release, name, folder, cancel, progress):
            progress(Progress("Gitee", 20, 40, 50000))
            return folder / name, Mock()

        with patch("stockwidget.ui.updates.download", side_effect=complete), patch(
            "stockwidget.ui.updates.updater.native_package", return_value="test.zip"
        ):
            win.set_update_options(automatic=True)
            self.wait(task, "ready")
        self.assertEqual(ui.btn_update_action.text(), "重启并更新")
        task._restart.assert_not_called()
        work = Path(task._directory.name)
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
        task.release = Release("v9-beta.1", "GitHub", True)
        task.state = "downloading"
        serial = task._serial
        task._receive(serial, "progress", Progress("Gitee", 12, 24, 60000))
        self.assertEqual(ui.update_progress.value(), 50)
        self.assertIn("Gitee", ui.label_update_status.text())
        self.assertFalse(ui.update_progress.isHidden())
        ui.btn_update_action.click()
        task._receive(serial, "downloading", (Mock(), Mock()))
        self.assertEqual(task.state, "available")
        self.assertTrue(ui.update_progress.isHidden())
        with patch.object(task, "check"):
            win.set_update_options(channel=DEVELOPMENT)
        task._receive(serial, "checking", Release("v99", "GitHub"))
        self.assertIsNone(task.release)
        self.assertFalse(task.available)

    def test_check_after_closing_settings_does_not_start_a_second_download(self):
        dialog, _, task = self.build(auto_update=True)
        dialog.close()
        with patch("stockwidget.ui.updates.find_release", return_value=Release("v99", "GitHub")), patch(
                "stockwidget.ui.updates.updater.native_package", return_value="test.zip"), patch(
                "stockwidget.ui.updates.download", return_value=(Path("test.zip"), Mock())) as download:
            task.check()
            task.check()
            self.wait(task, "ready")
            task.check()
            download.assert_called_once()

    def test_source_and_linux_check_without_automatic_install(self):
        dialog, _, task = self.build(supported=False, auto_update=True)
        with patch("stockwidget.ui.updates.find_release", return_value=Release("v99", "GitHub")), patch(
                "stockwidget.ui.updates.download") as download:
            task.check()
            self.wait(task, "available")
            download.assert_not_called()
        self.assertTrue(dialog.ui.btn_update_action.isHidden())
        self.assertFalse(dialog.ui.cb_auto_update.isEnabled())


class InstallConfirmationTests(unittest.TestCase):
    def test_save_failure_cancels_restart_without_quitting(self):
        app = SimpleNamespace(win=Mock(), save_now=Mock(return_value=False), tray=Mock(), quit=Mock())
        work = Mock()
        self.assertFalse(App._restart_for_update(app, work))
        app.quit.assert_not_called()
        app.tray.hide.assert_not_called()
