"""程序数据目录选择及缓存清理范围。"""

from datetime import datetime, timezone
from pathlib import Path
import platform
import threading
from unittest.mock import ANY, Mock, patch

from PySide6.QtCore import QEvent, QObject, QPoint, Qt, Signal, QTimer
from PySide6.QtGui import QHelpEvent, QPalette
from PySide6.QtWidgets import QApplication, QLabel, QLineEdit, QMessageBox
from shiboken6 import delete

from stockwidget.app import App
from stockwidget.constants import APP_VERSION, CONFIG_FILE, CODE_LIST_FILES
from stockwidget.core.config_store import CLEAR_BACKUP, data_cache_dir, format_byte_size, load_file, save_file, staged_update_dir
from stockwidget.data.bars import BarResult
from stockwidget.ui.history import HistoryDialog
from tests.data.test_bars import A_SHARE, sample_bars
from tests.support import SettingsTestCase


class StorageApp(QObject):
    save_state_changed = Signal()
    current_config = App.current_config
    backup_before_clear = App.backup_before_clear
    save_now = App.save_now
    change_data_directory = App.change_data_directory
    clear_history_cache = App.clear_history_cache

    def __init__(self):
        super().__init__()
        self.pending_data_directory = None
        self.save_error = ""
        self._save_error_reported = False
        self._icon_choice = None
        self._custom_icon_path = ""
        self._start_on_boot = False
        self.app_version = "1.0.0"
        self._has_update, self._latest_version = False, None
        self.code_data_state = Mock(return_value=("cached", ""))
        self.code_data_error = Mock(return_value="")
        self.tray, self.quit = Mock(), Mock()


class StorageSettingsTests(SettingsTestCase):
    def test_directory_tooltips_only_show_text_that_does_not_fit(self):
        dialog, _ = self._make_dialog()
        field = dialog.ui.data_directory
        field.resize(240, 28)
        pos = field.rect().center()
        with patch("stockwidget.ui.settings.groups.QToolTip.showText") as tip:
            for text in ("/data", "/history" * 50):
                field.setText(text)
                self.qt_app.sendEvent(field, QHelpEvent(QEvent.ToolTip, pos, field.mapToGlobal(pos)))
            tip.assert_called_once_with(field.mapToGlobal(pos), field.text(), field)

    def test_batch_clear_decline_and_backup_failure_preserve_config_and_holdings(self):
        owner = StorageApp()
        self.addCleanup(delete, owner)
        dialog, owner.win = self._make_dialog({"sh600519": {"checked": True, "cost": 3.25, "shares": 123}}, app=owner)
        owner.win.set_on_change(owner.save_now)
        before = owner.current_config()
        for button in (dialog.ui.btn_clear_holdings, dialog.ui.btn_clear_watchlist, dialog.ui.btn_reset_settings):
            with self.subTest(action=button.text()), patch.object(QMessageBox, "question", return_value=QMessageBox.No) as question:
                with patch.object(owner, "backup_before_clear") as backup:
                    button.click()
                    backup.assert_not_called()
                    self.assertIn("持仓", question.call_args.args[2])
                    self.assertIn(CLEAR_BACKUP, question.call_args.args[2])
                    self.assertEqual(question.call_args.args[-1], QMessageBox.No)
                    self.assertEqual(before, owner.current_config())
                with patch("stockwidget.app.save_file", side_effect=PermissionError()) as save, \
                        patch.object(QMessageBox, "warning") as error:
                    self.confirm_clear(button)
                    error.assert_called_once()
                    save.assert_called_once()
                    self.assertEqual(before, owner.current_config())

    def test_batch_clear_snapshot_uses_pending_directory_and_can_restore_exact_values(self):
        owner = StorageApp()
        self.addCleanup(delete, owner)
        dialog, owner.win = self._make_dialog({"sh600519": {"checked": False, "cost": .0123456, "shares": 3.456789}},
                                              app=owner)
        owner.win.set_on_change(owner.save_now)
        target = str(owner.win.history.cache.directory.parent.parent / "目标")
        owner.pending_data_directory = target
        before = owner.current_config()
        self.confirm_clear(dialog.ui.btn_clear_watchlist)
        self.assertEqual(load_file(CONFIG_FILE, directory=target)["watchlist"], {})
        snapshot = load_file(CLEAR_BACKUP, directory=target)
        self.assertEqual(snapshot["watchlist"], before["watchlist"])
        _, restored = self._make_dialog(**snapshot)
        self.assertEqual(restored.current_config()["watchlist"], before["watchlist"])
        self.assertEqual(load_file(CLEAR_BACKUP), {})

    def test_opacity_limits_match_sliders_saved_values_and_applied_windows(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True, opacity_pct=0,
                                           bg={"r": 0, "g": 0, "b": 0, "a": 0},
                                           chart_sync_opacity=False, chart_bg_blur=False,
                                           chart_bg_alpha_pct=0,
                                           chart_opacity_pct=0, taskbar_opacity_pct=0)
        controls = ((dialog.ui.slider_bg_alpha, lambda: round(window.bg.alpha() / 2.55), 1),
                    (dialog.ui.slider_all_alpha, lambda: window.opacity_pct, 10),
                    (dialog.ui.slider_chart_bg_alpha, lambda: window.view_options.chart_bg_alpha_pct, 1),
                    (dialog.ui.slider_chart_all_alpha, lambda: window.view_options.chart_opacity_pct, 10),
                    (dialog.ui.taskbar_opacity_pct, lambda: window.view_options.taskbar_opacity_pct, 10))
        for slider, read_value, minimum in controls:
            with self.subTest(control=slider.objectName()):
                self.assertEqual(read_value(), minimum)
                slider.setValue(55)
                slider.setSliderDown(True)
                slider.setSliderPosition(minimum)
                self.assertEqual(read_value(), 55)
                slider.setSliderDown(False)
                self.assertEqual(read_value(), minimum)
                slider.setValue(0)
                self.assertEqual(slider.value(), minimum)
        self.assertAlmostEqual(window.windowOpacity(), .1, delta=1 / 255)
        window.set_bg_alpha_percent(0)
        window.set_window_opacity_percent(0)
        self.assertEqual(round(window.bg.alpha() / 2.55), 1)
        self.assertEqual(window.current_config()["opacity_pct"], 10)
        popup = HistoryDialog(None)
        self.addCleanup(delete, popup)
        window.history.dialog = popup
        window.history._apply_theme()
        self.assertAlmostEqual(popup.windowOpacity(), .1, delta=1 / 255)
        self.assertEqual(round(popup.palette().color(QPalette.Base).alpha() / 2.55), 1)
        self.assertEqual(popup.ui.close_button.palette().color(QPalette.ButtonText), window.fg)

    def test_taskbar_font_is_editable_after_reset_and_new_defaults_are_applied(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True, taskbar_rows=4,
                                           taskbar_font_size=13, taskbar_opacity_pct=90,
                                           taskbar_auto_color=False)
        window.set_taskbar_geometry(88, 192)
        dialog.ui.btn_reset_appearance.click()
        self.confirm_clear(dialog.ui.btn_reset_settings)
        options = window.view_options
        self.assertEqual((options.taskbar_rows, options.taskbar_font_size, options.taskbar_opacity_pct), (3, 8, 50))
        self.assertTrue(options.taskbar_auto_color)
        dialog.bar_mode_settings.enabled.setChecked(True)
        self.assertTrue(dialog.ui.taskbar_font_size.isEnabled())
        original = window.font.pointSize()
        dialog.ui.taskbar_font_size.setSliderDown(True)
        dialog.ui.taskbar_font_size.setSliderPosition(10)
        self.assertEqual(options.taskbar_font_size, 8)
        dialog.ui.taskbar_font_size.setSliderDown(False)
        self.assertEqual(window.get_taskbar_appearance()[0].pointSize(), 10)
        self.assertEqual(window.font.pointSize(), original)
        self.assertEqual(window.current_config()["taskbar_font_size"], 10)

    def test_taskbar_font_limit_tracks_rows_and_dpi_without_losing_larger_preferences(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True, taskbar_rows=1)
        window.set_taskbar_geometry(88, 192)
        dialog.ui.taskbar_font_size.setValue(12)
        for rows, maximum in ((2, 15), (3, 10), (4, 7), (1, 15)):
            with self.subTest(rows=rows):
                dialog.ui.taskbar_rows.setValue(rows)
                self.assertEqual(dialog.ui.taskbar_font_size.maximum(), maximum)
                self.assertEqual(dialog.ui.taskbar_font_size.value(), min(12, maximum))
                self.assertEqual(dialog.ui.taskbar_font_size_label.text(), f"{min(12, maximum)} pt")
                self.assertEqual(window.current_config()["taskbar_font_size"], 12)
        dialog.ui.taskbar_rows.setValue(3)
        window.set_taskbar_geometry(44, 96)
        self.assertEqual(dialog.ui.taskbar_font_size.maximum(), 8)
        self.assertEqual(window.view_options.taskbar_font_size, 12)
        window.set_font_family("Arial")
        self.assertEqual(window.get_taskbar_appearance()[0].family(), window.font.family())

    def test_taskbar_size_control_and_saved_preferences_stay_within_five_to_fifteen_points(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True, taskbar_rows=1, taskbar_font_size=30)
        window.set_taskbar_geometry(88, 192)
        self.assertEqual(window.get_taskbar_appearance()[0].pointSize(), 15)
        for selected, expected in ((0, 5), (5, 5), (15, 15), (30, 15)):
            with self.subTest(selected=selected):
                dialog.ui.taskbar_font_size.setValue(selected)
                self.assertEqual(window.get_taskbar_appearance()[0].pointSize(), expected)
                self.assertEqual(window.current_config()["taskbar_font_size"], expected)

    def test_write_failure_does_not_block_settings_editing_or_exit(self):
        owner = StorageApp()
        self.addCleanup(delete, owner)
        with patch("stockwidget.app.save_file", side_effect=PermissionError()), \
                patch("stockwidget.ui.settings.dialog.QMessageBox.critical") as critical:
            dialog, window = self._make_dialog(app=owner)
            owner.win = window
            window.set_on_change(owner.save_now)
            self.assertEqual(owner.save_error, "")
            self.assertTrue(dialog.ui.btn_icon_lightClassic.isChecked())
            dialog.show()
            window.set_font_size(12)
            self.qt_app.processEvents()
            self.assertEqual(window.font.pointSize(), 12)
            self.assertIn("尚未保存", dialog.ui.data_directory_status.text())
            owner.tray.showMessage.assert_called_once()
            App.quit_app(owner)
            owner.quit.assert_called_once()
            critical.assert_not_called()

    def test_single_data_directory_chooser_copies_settings_codes_and_history(self):
        owner = StorageApp()
        self.addCleanup(delete, owner)
        dialog, owner.win = self._make_dialog(app=owner)
        group = dialog.ui.data_directory_settings
        self.assertEqual(group.title(), "数据目录")
        self.assertEqual(group.findChildren(QLineEdit), [dialog.ui.data_directory])
        self.assertIn("缓存", dialog.ui.data_directory_choice_description.text())
        history = owner.win.history.cache
        original = history.directory
        target = (original.parent.parent / "新数据目录").resolve()
        save_file({"codes": {"sh600519": {}}}, "stock_sh.json", directory=data_cache_dir())
        history.fetcher = Mock(return_value=BarResult(sample_bars()))
        history.get(A_SHARE, "daily")
        with (patch("stockwidget.core.config_store._save_location") as save,
              patch("stockwidget.ui.settings.groups.QFileDialog.getExistingDirectory", return_value=str(target)),
              patch.object(QMessageBox, "warning") as warning):
            dialog.ui.btn_data_directory.click()
            warning.assert_not_called()
            save.assert_called_once_with(target)
        self.assertEqual(Path(dialog.ui.data_directory.text()), target)
        self.assertIn("重启", dialog.ui.data_directory_status.text())
        self.assertEqual(history.directory, original)
        self.assertTrue((target / CONFIG_FILE).is_file())
        self.assertTrue((target / "data" / "stock_sh.json").is_file())
        self.assertTrue((target / "cache" / "history.sqlite3").is_file())
        self.assertTrue(history.database.is_file())

    def test_reselect_current_directory_consolidates_old_cache_and_allows_clear_before_restart(self):
        from stockwidget.core import config_store

        target = Path(config_store.config_paths()).resolve()
        legacy = target.parent / "旧缓存"
        self.enterContext(patch.object(config_store, "_active_cache_root", str(legacy)))
        self.enterContext(patch("stockwidget.app.config_paths", return_value=str(target)))
        owner = StorageApp()
        self.addCleanup(delete, owner)
        dialog, owner.win = self._make_dialog(app=owner)
        history = owner.win.history.cache
        self.assertEqual(history.directory, legacy / "cache")
        self.assertIn("旧版", dialog.ui.data_directory_status.text())
        history.fetcher = Mock(return_value=BarResult(sample_bars()))
        history.get(A_SHARE, "daily")
        with (patch.object(config_store, "_save_location") as save,
              patch("stockwidget.ui.settings.groups.QFileDialog.getExistingDirectory", return_value=str(target)),
              patch.object(QMessageBox, "warning") as warning):
            dialog.ui.btn_data_directory.click()
            warning.assert_not_called()
            save.assert_called_once_with(target)
        self.assertIn("重启", dialog.ui.data_directory_status.text())
        self.assertEqual(owner.pending_data_directory, str(target))
        self.assertTrue((target / "cache" / "history.sqlite3").is_file())
        self.assertTrue(history.database.is_file())
        dialog.ui.btn_clear_cache.click()
        self.assertFalse((target / "cache" / "history.sqlite3").exists())
        self.assertFalse(history.database.exists())

    def test_migration_runs_off_gui_and_commits_latest_preferences_after_copy(self):
        from stockwidget.core import config_store

        owner = StorageApp()
        self.addCleanup(delete, owner)
        dialog, owner.win = self._make_dialog(app=owner, font_size=10)
        owner.win.set_on_change(owner.save_now)
        dialog.show()
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
        destination = str(owner.win.history.cache.directory.parent.parent / "新目录")
        unblock = threading.Event()
        self.addCleanup(unblock.set)
        workers, events = [], []
        gui = threading.get_ident()
        copy = config_store._copy_managed_data

        def slow_copy(*args):
            workers.append(threading.get_ident())
            if not unblock.wait(2):
                raise OSError("复制期间界面没有响应")
            return copy(*args)

        def change_during_copy():
            events.append((dialog.ui.data_directory_status.text(), dialog.ui.btn_clear_cache.isEnabled()))
            owner.win.set_font_size(13)
            unblock.set()

        with (patch.object(config_store, "_copy_managed_data", side_effect=slow_copy),
              patch.object(config_store, "_save_location"),
              patch("stockwidget.ui.settings.groups.QFileDialog.getExistingDirectory", return_value=destination),
              patch.object(QMessageBox, "warning") as warning):
            QTimer.singleShot(20, dialog, change_during_copy)
            dialog.ui.btn_data_directory.click()
            warning.assert_not_called()
        self.assertTrue(workers)
        self.assertNotIn(gui, workers)
        self.assertIn("正在复制", events[0][0])
        self.assertFalse(events[0][1])
        self.assertTrue(dialog.ui.btn_clear_cache.isEnabled())
        self.assertEqual(load_file(CONFIG_FILE, directory=destination)["font_size"], 13)

    def test_migration_worker_failure_keeps_previous_location_and_restores_controls(self):
        owner = StorageApp()
        self.addCleanup(delete, owner)
        dialog, owner.win = self._make_dialog(app=owner)
        destination = str(owner.win.history.cache.directory.parent.parent / "新目录")
        with (patch("stockwidget.core.config_store._copy_managed_data", side_effect=OSError()),
              patch("stockwidget.core.config_store._save_location") as commit,
              patch("stockwidget.ui.settings.groups.QFileDialog.getExistingDirectory", return_value=destination),
              patch.object(QMessageBox, "warning") as warning):
            dialog.ui.btn_data_directory.click()
            warning.assert_called_once()
            commit.assert_not_called()
        self.assertIsNone(owner.pending_data_directory)
        self.assertFalse((Path(destination) / CONFIG_FILE).exists())
        self.assertTrue(dialog.ui.btn_data_directory.isEnabled())

    def test_directory_chooser_shows_pending_restart_and_handles_copy_errors(self):
        owner = StorageApp()
        self.addCleanup(delete, owner)
        dialog, owner.win = self._make_dialog(app=owner)
        target = str(Path(owner.win.history.cache.directory).parent.parent / "chosen")

        def select(path, **kwargs):
            owner.pending_data_directory = path
            owner.save_state_changed.emit()

        with patch.object(owner, "change_data_directory", side_effect=select) as change, \
                patch("stockwidget.ui.settings.groups.QFileDialog.getExistingDirectory", return_value=target):
            dialog.ui.btn_data_directory.click()
            change.assert_called_once_with(target, run_copy=ANY)
        self.assertEqual(dialog.ui.data_directory.text(), target)
        self.assertIn("重启", dialog.ui.data_directory_status.text())
        original = owner.win.history.cache.directory
        with patch.object(owner, "change_data_directory", side_effect=PermissionError()), \
                patch("stockwidget.ui.settings.groups.QFileDialog.getExistingDirectory", return_value="other"), \
                patch("stockwidget.ui.settings.groups.QMessageBox.warning") as warning:
            dialog.ui.btn_data_directory.click()
            warning.assert_called_once()
        self.assertEqual(dialog.ui.data_directory.text(), target)
        self.assertEqual(owner.win.history.cache.directory, original)

    def test_storage_actions_and_destructive_buttons_render_in_both_themes(self):
        def red_text_pixels(button):
            image = button.grab().toImage()
            # Account for translucent backgrounds and antialiased glyph edges.
            return sum(1 for y in range(image.height()) for x in range(image.width())
                       if ((color := image.pixelColor(x, y)).red()
                           - max(color.green(), color.blue())) * color.alphaF() > 60)

        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True)
        dialog.show()
        for mode in ("light", "dark"):
            window.set_view_options(color_mode=mode)
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
            self.qt_app.processEvents()
            dialog.ui.floating_scroll.ensureWidgetVisible(dialog.ui.taskbar_font_size)
            self.qt_app.processEvents()
            self.assertEqual(dialog.ui.floating_scroll.horizontalScrollBar().maximum(), 0)
            self.assertTrue(dialog.ui.floating_scroll.viewport().rect().contains(
                dialog.ui.taskbar_font_size.mapTo(dialog.ui.floating_scroll.viewport(),
                                                 dialog.ui.taskbar_font_size.rect().bottomRight())))
            self.assertEqual(dialog.ui.taskbar_font_size.width(), dialog.ui.taskbar_opacity_pct.width())
            self.assertEqual(dialog.ui.taskbar_font_size.x(), dialog.ui.taskbar_opacity_pct.x())
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
            dialog.ui.general_scroll.ensureWidgetVisible(dialog.ui.btn_clear_cache)
            self.qt_app.processEvents()
            group = dialog.ui.data_directory_settings
            positions = [button.mapTo(group, QPoint()) for button in (dialog.ui.btn_open_cache_dir, dialog.ui.btn_clear_cache)]
            self.assertEqual(positions[0].y(), positions[1].y())
            self.assertGreaterEqual(positions[0].y(), 25)
            self.assertGreaterEqual(positions[0].x(), 10)
            label = dialog.ui.cache_size_label
            button = dialog.ui.btn_clear_cache
            self.assertTrue(label.isVisible())
            self.assertGreater(label.geometry().left(), button.geometry().right())
            self.assertLessEqual(abs(label.geometry().center().y() - button.geometry().center().y()), 1)
            self.assertEqual(label.font().pixelSize(), 11)
            # QSS 半透明说明文字的最终颜色由背景合成，控件调色板仍可能是普通正文色。
            image = label.grab().toImage()
            levels = [image.pixelColor(x, y).lightness()
                      for x in range(image.width()) for y in range(image.height())]
            self.assertTrue(40 < max(levels) - min(levels) < 170)
            self.assertEqual(dialog.ui.general_scroll.horizontalScrollBar().maximum(), 0)
            for page, button in ((dialog.ui.watchlist, dialog.ui.btn_clear_watchlist),
                                 (dialog.ui.watchlist, dialog.ui.btn_clear_holdings),
                                 (dialog.ui.data, dialog.ui.btn_reset_data),
                                 (dialog.ui.floating, dialog.ui.btn_reset_appearance),
                                 (dialog.ui.general, dialog.ui.btn_reset_general),
                                 (dialog.ui.shortcuts, dialog.ui.btn_reset_shortcuts),
                                 (dialog.ui.about, dialog.ui.btn_reset_settings)):
                with self.subTest(mode=mode, button=button.objectName()):
                    dialog.ui.settings_pages.setCurrentWidget(page)
                    self.qt_app.processEvents()
                    self.assertGreater(red_text_pixels(button), 4)
                    original = button.styleSheet()
                    try:
                        button.setStyleSheet("color: #808080;")
                        self.assertEqual(red_text_pixels(button), 0)
                    finally:
                        button.setStyleSheet(original)

    def test_update_prompt_uses_native_message_box_without_icon_and_platform_copy(self):
        dialog, _ = self._make_dialog()
        observed = {}

        def inspect_and_update():
            box = QApplication.activeModalWidget()
            if not isinstance(box, QMessageBox):
                return
            buttons = {btn.text(): btn for btn in box.buttons()}
            observed.update(
                title=box.windowTitle(),
                text=box.text(),
                info=box.informativeText(),
                icon=box.icon(),
                icon_null=box.iconPixmap().isNull(),
                buttons=list(buttons),
            )
            buttons["立即更新"].click()

        with (
            patch("stockwidget.ui.settings.dialog.sys.platform", "darwin"),
            patch("stockwidget.ui.settings.dialog.platform_arch_label", return_value="macOS arm64"),
            patch("stockwidget.ui.settings.dialog.QDesktopServices.openUrl") as open_url,
        ):
            QTimer.singleShot(0, inspect_and_update)
            dialog._on_update_check_finished((True, "9.9.9"))
            open_url.assert_called_once()
        expected_title = "" if platform.system() == "Darwin" else "检查更新"
        self.assertEqual(observed["title"], expected_title)
        self.assertEqual(observed["text"], "Stock Widget 有更新可用")
        self.assertEqual(observed["info"], f"最新版本 v9.9.9，当前版本 v{APP_VERSION} (macOS arm64)")
        self.assertEqual(observed["icon"], QMessageBox.Icon.NoIcon)
        self.assertTrue(observed["icon_null"])
        self.assertCountEqual(observed["buttons"], ["立即更新", "好"])

        observed_win = {}

        def inspect_win_current():
            box = QApplication.activeModalWidget()
            if not isinstance(box, QMessageBox):
                return
            buttons = {btn.text(): btn for btn in box.buttons()}
            observed_win.update(
                title=box.windowTitle(),
                text=box.text(),
                info=box.informativeText(),
                icon=box.icon(),
                icon_null=box.iconPixmap().isNull(),
                buttons=list(buttons),
            )
            buttons["关闭"].click()

        with (
            patch("stockwidget.ui.settings.dialog.sys.platform", "win32"),
            patch("stockwidget.ui.settings.dialog.platform_arch_label", return_value="Windows x64"),
        ):
            QTimer.singleShot(0, inspect_win_current)
            dialog._on_update_check_finished((False, "2.2"))
        self.assertEqual(observed_win["title"], expected_title)
        self.assertEqual(observed_win["text"], "Stock Widget 已是最新版本")
        self.assertEqual(observed_win["info"], f"当前版本 v{APP_VERSION} (Windows x64)")
        self.assertEqual(observed_win["icon"], QMessageBox.Icon.NoIcon)
        self.assertTrue(observed_win["icon_null"])
        self.assertEqual(observed_win["buttons"], ["关闭"])

        observed_err = {}

        def inspect_error():
            box = QApplication.activeModalWidget()
            if not isinstance(box, QMessageBox):
                return
            buttons = {btn.text(): btn for btn in box.buttons()}
            observed_err.update(
                text=box.text(),
                info=box.informativeText(),
                icon=box.icon(),
                buttons=list(buttons),
            )
            buttons["好"].click()

        with patch("stockwidget.ui.settings.dialog.sys.platform", "linux"):
            QTimer.singleShot(0, inspect_error)
            dialog._on_update_check_finished((False, None, "网络超时"))
        self.assertEqual(observed_err["text"], "检查更新失败")
        self.assertEqual(observed_err["info"], "网络超时")
        self.assertEqual(observed_err["icon"], QMessageBox.Icon.NoIcon)
        self.assertEqual(observed_err["buttons"], ["好"])

    def test_cache_size_next_to_button_includes_logs_and_excludes_staged_updates(self):
        dialog, window = self._make_dialog(watchlist={"sh600519": {"checked": True}})
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
        dialog.show()
        self.qt_app.processEvents()
        label = dialog.ui.cache_size_label
        self.assertEqual(dialog.ui.btn_clear_cache.text(), "清理缓存")
        self.assertEqual(label.text(), "0 B")

        history = window.history.cache
        logs = history.directory.parent / "logs"
        private = history.directory / "私人资料" / "history.sqlite3"
        private.parent.mkdir(parents=True)
        private.write_bytes(b"p" * 4096)
        unrelated = history.directory / "notes.txt"
        unrelated.write_bytes(b"notes" * 1024)
        logs.mkdir(parents=True)
        (logs / "stockwidget.log").write_bytes(b"e" * 1024)
        (logs / "crash.log.1").write_bytes(b"c" * 1024)
        dialog.data_directory_settings.sync()
        self.assertEqual(label.text(), "2.0 KB")
        history.clock = lambda: datetime(2026, 9, 30, 2, tzinfo=timezone.utc)
        history.fetcher = Mock(return_value=BarResult(sample_bars(), "sina"))
        history.get(A_SHARE, "daily")
        staged = Path(staged_update_dir())
        staged.mkdir(parents=True, exist_ok=True)
        staged_pkg = staged / "StockWidget-macOS-arm64.dmg"
        staged_pkg.write_bytes(b"update-data" * 1024)

        dialog.data_directory_settings.sync()
        self.assertEqual(label.text(), format_byte_size(history.database.stat().st_size + 2048))
        self.assertEqual(dialog.ui.btn_clear_cache.text(), "清理缓存")
        dialog.ui.btn_clear_cache.click()
        self.assertEqual(label.text(), "0 B")
        self.assertFalse(list(logs.iterdir()))
        self.assertTrue(staged_pkg.is_file())
        self.assertEqual(private.stat().st_size, 4096)
        self.assertEqual(unrelated.stat().st_size, 5120)

    def test_log_cleanup_failure_still_clears_history_and_reports_partial_failure(self):
        owner = StorageApp()
        self.addCleanup(delete, owner)
        dialog, window = self._make_dialog(app=owner)
        owner.win = window
        with patch("stockwidget.ui.settings.groups.clear_logs", return_value=False), \
                patch.object(window.history, "clear_cache", return_value=True) as clear, \
                patch("stockwidget.ui.settings.groups.QToolTip.showText") as tooltip:
            dialog.ui.btn_clear_cache.click()
        clear.assert_called_once()
        self.assertIn("错误日志未能清理", tooltip.call_args.args[1])

    def test_open_data_directory_targets_configuration_parent_and_reset_keeps_cache_location(self):
        dialog, window = self._make_dialog()
        root = window.history.cache.directory.parent
        with patch("stockwidget.ui.settings.groups.QDesktopServices.openUrl", return_value=True) as open_url:
            dialog.ui.btn_open_cache_dir.click()
        self.assertEqual(Path(open_url.call_args.args[0].toLocalFile()), root)
        self.assertTrue(root.is_dir())
        window.reset_settings()
        self.assertEqual(window.history.cache.directory, root / "cache")

    def test_clear_cache_keeps_configuration_watchlist_and_market_codes(self):
        dialog, window = self._make_dialog(watchlist={"sh600519": {"checked": True, "cost": 42}})
        save_file(window.current_config(), CONFIG_FILE)
        payload = {"codes": {"sh600519": {"name": "贵州茅台"}}}
        save_file(payload, CODE_LIST_FILES[0], directory=data_cache_dir())
        history = window.history.cache
        history.clock = lambda: datetime(2026, 9, 30, 2, tzinfo=timezone.utc)
        history.fetcher = Mock(return_value=BarResult(sample_bars(), "sina"))
        history.get(A_SHARE, "daily")
        before = load_file(CONFIG_FILE)
        dialog.ui.btn_clear_cache.click()
        self.assertFalse((history.directory / "history.sqlite3").exists())
        self.assertEqual(load_file(CONFIG_FILE), before)
        self.assertEqual(load_file(CODE_LIST_FILES[0], directory=data_cache_dir()), payload)
        self.assertEqual(window.watchlist, before["watchlist"])

    def test_clear_cache_also_removes_the_copy_waiting_for_restart(self):
        owner = StorageApp()
        self.addCleanup(delete, owner)
        dialog, window = self._make_dialog(watchlist={"sh600519": {"checked": True}}, app=owner)
        owner.win = window
        history = window.history.cache
        history.clock = lambda: datetime(2026, 9, 30, 2, tzinfo=timezone.utc)
        history.fetcher = Mock(return_value=BarResult(sample_bars(), "sina"))
        history.get(A_SHARE, "daily")
        target = history.directory.parent.parent / "chosen"
        with patch("stockwidget.core.config_store._save_location"):
            owner.change_data_directory(str(target))
        self.assertTrue((target / "cache" / "history.sqlite3").exists())
        dialog.ui.btn_clear_cache.click()
        self.assertFalse(history.database.exists())
        self.assertFalse((target / "cache" / "history.sqlite3").exists())
        self.assertEqual(load_file(CONFIG_FILE, directory=str(target))["watchlist"], window.watchlist)
