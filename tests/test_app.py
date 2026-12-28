"""应用装配、代码同步调度、图标、版本检查和资源完整性。"""

from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch
from xml.etree import ElementTree as ET
import os
import tempfile
import unittest

from PySide6.QtCore import QSize, Qt, QTimer
from PySide6.QtGui import QColor, QIcon, QImage, QPalette, QPixmap
from shiboken6 import delete
import requests

from stockwidget.app import App, _load_custom_icon, _normalize_icon_choice, _read_startup_config, _tray_icon
from stockwidget.core import config_store
from stockwidget.constants import CONFIG_FILE, CODE_LIST_FILES
from stockwidget.data import update_check
from stockwidget.ui.controls.style import ApplicationTheme, is_dark_theme, theme_palette

from tests.support import QtTestCase, SettingsTestCase


class StartupConfigurationTests(SettingsTestCase):
    def test_retry_after_one_denied_read_recovers_original_before_any_auto_save(self):
        from PySide6.QtWidgets import QMessageBox
        root = Path(config_store.config_paths())
        self.enterContext(patch.object(config_store, "activate_data_directory", return_value=None))
        self.enterContext(patch.object(config_store.sys, "platform", "linux"))
        original = {"watchlist": {"usaapl": {"checked": True, "cost": 123.45678}}}
        config_store.save_file(original, CONFIG_FILE)
        saved_open = open
        denied = False

        def once(path, *args, **kwargs):
            nonlocal denied
            if path == root / CONFIG_FILE and not denied:
                denied = True
                raise PermissionError()
            return saved_open(path, *args, **kwargs)

        with patch("builtins.open", side_effect=once), patch.object(
                QMessageBox, "critical", return_value=QMessageBox.Retry) as prompt:
            self.assertEqual(_read_startup_config(), original)
            prompt.assert_called_once()
        self.assertEqual(config_store.load_file(CONFIG_FILE), original)
        self.assertEqual(config_store.load_file(config_store.CONFIG_BACKUP), original)
        with patch.object(config_store, "_read_configuration",
                          side_effect=config_store.ConfigurationReadError(root / CONFIG_FILE)), \
                patch.object(QMessageBox, "critical", return_value=QMessageBox.Close):
            with self.assertRaises(SystemExit):
                _read_startup_config()
        self.assertEqual(config_store.load_file(CONFIG_FILE), original)

    def test_invalid_optional_fields_do_not_prevent_window_creation(self):
        _, win = self._make_dialog(bg={"r": 1}, fg=[], font_size={}, font_family=False,
                                   line_extra_px=[], name_length=None, refresh_seconds=None)
        self.assertEqual(win.bg.getRgb(), (1, 0, 0, 191))
        self.assertEqual((win.refresh_seconds, win.line_extra_px, win.name_length), (2, 1, -1))


class ApplicationThemeTests(QtTestCase):
    def test_forced_theme_keeps_system_palette_current_and_taskbar_color_independent(self):
        app = self.qt_app
        original = app.palette()
        previous_theme = getattr(app, "theme", None)
        theme = ApplicationTheme(app)
        app.theme = theme
        try:
            light = theme_palette(False, original)
            app.setPalette(light)
            custom = QColor("#ffcd00")
            theme.set_mode("dark", accent=custom.name())
            self.assertLess(app.palette().color(QPalette.Window).lightness(), 128)
            self.assertEqual(app.palette().color(QPalette.Accent), custom)
            self.assertEqual(app.palette().color(QPalette.HighlightedText), QColor(Qt.black))
            with patch("stockwidget.ui.controls.style.QGuiApplication.styleHints") as hints:
                hints.return_value.colorScheme.return_value = Qt.ColorScheme.Unknown
                self.assertFalse(is_dark_theme())
                dark = theme_palette(True, original)
                dark.setColor(QPalette.Window, QColor("#18191a"))
                dark.setColor(QPalette.Accent, QColor("#045cd9"))
                app.setPalette(dark)
                theme.set_mode("light", accent=custom.name())
                self.assertGreater(app.palette().color(QPalette.Window).lightness(), 128)
                self.assertTrue(is_dark_theme())
                self.assertEqual(app.palette().color(QPalette.Highlight), custom)
                theme.set_mode("system")
                self.assertEqual(app.palette(), dark)
        finally:
            delete(theme)
            if previous_theme is None:
                del app.theme
            else:
                app.theme = previous_theme
            app.setPalette(original)


class AppIconTests(QtTestCase):

    def _write_icon(self, directory: str) -> str:
        path = os.path.join(directory, "custom.png")
        pixmap = QPixmap(24, 24)
        pixmap.fill(QColor("#3578e5"))
        self.assertTrue(pixmap.save(path))
        return path

    def test_load_custom_icon_accepts_image_and_rejects_invalid_path(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            path = self._write_icon(temp_dir)
            normalized, icon = _load_custom_icon(path)

            self.assertEqual(normalized, os.path.abspath(path))
            self.assertFalse(icon.isNull())

        normalized, icon = _load_custom_icon(path)
        self.assertEqual(normalized, "")
        self.assertTrue(icon.isNull())

    def test_set_custom_icon_applies_it_immediately(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            path = self._write_icon(temp_dir)
            for platform in ("win32", "darwin", "linux"):
                with self.subTest(platform=platform), patch("stockwidget.app.sys.platform", platform):
                    app = SimpleNamespace(
                        _icon_choice="default",
                        _custom_icon_path="",
                        setWindowIcon=Mock(),
                        tray=Mock(),
                    )
                    self.assertTrue(App.set_custom_icon(app, path))
                    self.assertEqual(app._icon_choice, "custom")
                    self.assertEqual(app._custom_icon_path, os.path.abspath(path))
                    app.setWindowIcon.assert_called_once()
                    app.tray.setIcon.assert_called_once()

    def test_builtin_icons_load_and_apply_on_each_platform(self):
        app = SimpleNamespace(_custom_icon_path="", setWindowIcon=Mock(), tray=Mock())
        app.find_icon = lambda choice: App.find_icon(app, choice)
        for platform in ("win32", "darwin", "linux"):
            for choice in ("Light_Classic", "Dark_Classic", "Light_Focus", "Dark_Focus",
                           "Light_Glass", "Dark_Glass"):
                with self.subTest(platform=platform, choice=choice), patch("stockwidget.app.sys.platform", platform):
                    app.setWindowIcon.reset_mock()
                    app.tray.reset_mock()
                    App.set_app_icon(app, choice)
                    self.assertEqual(app._icon_choice, choice)
                    icon = app.setWindowIcon.call_args.args[0]
                    self.assertFalse(icon.isNull())
                    self.assertFalse(icon.pixmap(24, 24).isNull())
                    self.assertFalse(icon.isMask())
                    if platform == "darwin":
                        mask = app.tray.setIcon.call_args.args[0]
                        self.assertTrue(mask.isMask())
                        self.assertFalse(mask.pixmap(18, 18).isNull())
                        self.assertEqual(mask.pixmap(QSize(18, 18), 2).width(), 36)
                    else:
                        app.tray.setIcon.assert_called_once_with(icon)

    def test_icon_migration_preserves_classic_and_maps_legacy_glass(self):
        for old, new in (("default", "Light_Classic"), ("dark", "Dark_Classic"),
                         ("lightG", "Light_Glass"), ("darkG", "Dark_Glass"),
                         (None, "Light_Classic"), ([], "Light_Classic"),
                         ("Light_Default", "Light_Classic"), ("Dark_Default", "Light_Classic"),
                         ("custom", "custom")):
            self.assertEqual(_normalize_icon_choice(old), new)
            if new != "Light_Classic" or old in ("default", "Light_Classic"):
                self.assertEqual(_normalize_icon_choice(new), new)

    def test_mac_template_alpha_and_family_are_independent_of_color_choice(self):
        with patch("sys.platform", "darwin"):
            signatures = set()
            for family, template in (("Classic", "ClassicTemplate"), ("Glass", "DefaultTemplate"), ("Focus", "FocusTemplate")):
                for scale in (1, 2):
                    name = f":/{template}" + ("@2x" if scale == 2 else "") + ".png"
                    im = QImage(name)
                    self.assertEqual(im.size(), QSize(18, 18) * scale)
                    colors = {im.pixel(x, y) for x in range(im.width()) for y in range(im.height())}
                    self.assertTrue(all((v & 0xffffff) == 0 for v in colors))
                    self.assertIn(0, colors)
                    self.assertGreater(max(colors) >> 24, 200)
                    self.assertGreater(len(colors), 3)
                for tone in ("Light", "Dark"):
                    icon = _tray_icon(f"{tone}_{family}", QIcon())
                    rendered = icon.pixmap(QSize(18, 18), 2).toImage()
                    self.assertEqual(rendered, im.convertToFormat(rendered.format()))
                    signatures.add(bytes(rendered.constBits()))
            self.assertEqual(len(signatures), 3)

    def test_new_icons_include_small_and_large_sizes_and_platform_specific_padding(self):
        for family in ("Default", "Focus"):
            for tone in ("Light", "Dark"):
                for ext, size in (("ico", 256), ("icns", 1024)):
                    icon = QIcon(f":/{tone}_{family}.{ext}")
                    sizes = {s.width() for s in icon.availableSizes()}
                    self.assertTrue({32, 64, 128, 256, size}.issubset(sizes))
                    im = icon.pixmap(QSize(size, size), 1).toImage()
                    self.assertEqual(im.width(), size)
                    self.assertEqual(im.pixelColor(0, 0).alpha(), 0)
                    self.assertEqual(im.pixelColor(size // 2, size // 2).alpha(), 255)
                    inset = next(x for x in range(size) if im.pixelColor(x, size // 2).alpha() > 128)
                    self.assertAlmostEqual(inset / size, .098 if ext == "icns" else 0, delta=.005)

    def test_save_now_writes_custom_choice_and_path(self):
        app = SimpleNamespace(
            win=Mock(),
            _icon_choice="custom",
            _custom_icon_path=r"C:\icons\mine.png",
            _start_on_boot=False,
            pending_data_directory=None,
            save_error="",
            _save_error_reported=False,
        )
        app.current_config = lambda: App.current_config(app)
        app.win.current_config.return_value = {"watchlist": {}}

        with patch("stockwidget.app.save_file") as save:
            App.save_now(app)

        saved_config, file_name = save.call_args.args
        self.assertEqual(file_name, CONFIG_FILE)
        self.assertEqual(saved_config["app_icon"], "custom")
        self.assertEqual(saved_config["custom_icon_path"], r"C:\icons\mine.png")

    def test_invalid_custom_path_falls_back_to_default(self):
        app = SimpleNamespace(
            _icon_choice="custom",
            _custom_icon_path=r"C:\missing\icon.png",
            find_icon=Mock(return_value=QIcon()),
            setWindowIcon=Mock(),
            tray=Mock(),
        )

        App.set_app_icon(app, "custom")

        self.assertEqual(app._icon_choice, "Light_Classic")
        self.assertEqual(app._custom_icon_path, "")
        app.setWindowIcon.assert_called_once()
        app.tray.setIcon.assert_called_once()


class AppCodeRefreshTests(unittest.TestCase):
    def test_tray_hide_preference_applies_on_windows_and_macos_and_keeps_the_saved_preference(self):
        from stockwidget.core.view_options import ViewOptions
        options = ViewOptions()
        app = SimpleNamespace(win=SimpleNamespace(view_options=options), tray=Mock(), theme=Mock())
        for platform, hidden, visible in (
            ("win32", False, True),
            ("win32", True, False),
            ("darwin", False, True),
            ("darwin", True, False),
            ("linux", True, True),
        ):
            options.hide_tray_icon = hidden
            with patch("sys.platform", platform):
                App._sync_application_options(app)
            app.tray.setVisible.assert_called_with(visible)
            self.assertEqual(options.hide_tray_icon, hidden)

    def test_quit_uses_qt_event_loop_shutdown(self):
        app = SimpleNamespace(tray=Mock(), save_now=Mock(), quit=Mock())
        App.quit_app(app)
        app.tray.hide.assert_called_once_with()
        app.save_now.assert_called_once_with()
        app.quit.assert_called_once_with()

    def test_schedule_refresh_converts_seconds_and_clamps_non_positive_delay(self):
        app = SimpleNamespace(_codes_retry_timer=Mock())
        for seconds, milliseconds in ((1800, 1800 * 1000), (0, 1000)):
            with self.subTest(seconds=seconds):
                app._codes_retry_timer.reset_mock()
                App._schedule_codes_refresh(app, seconds)
                app._codes_retry_timer.start.assert_called_once_with(milliseconds)

    def test_codes_loaded_updates_window_before_remote_sync(self):
        settings = Mock()
        settings.isVisible.return_value = True
        app = SimpleNamespace(
            _codes_local_ready=False,
            win=Mock(),
            settings_dlg=settings,
            save_now=Mock(),
            _start_codes_refresh=Mock(),
        )
        codes = {"sh600000": {"code": "600000", "market": "sh"}}

        App._on_codes_loaded(app, codes)

        self.assertTrue(app._codes_local_ready)
        app.win.set_codes_list.assert_called_once_with(codes)
        app.save_now.assert_called_once_with()
        settings.refresh_data_state.assert_called_once_with()
        settings.refresh_code_search.assert_called_once_with()
        app._start_codes_refresh.assert_called_once_with()

    def test_first_run_shows_watchlist_once_even_if_local_codes_missing(self):
        for missing, existing_dialog, expected in ((True, None, 1), (False, None, 0), (True, Mock(), 0)):
            with self.subTest(missing=missing, existing=existing_dialog is not None):
                app = SimpleNamespace(_open_initial_watchlist=missing, win=Mock(), settings_dlg=existing_dialog,
                                      save_now=Mock(), open_settings=Mock(), _start_codes_refresh=Mock())
                App._on_codes_loaded(app, {})
                App._on_codes_loaded(app, {"usaapl": {}})
                self.assertEqual(app.open_settings.call_count, expected)
                if expected:
                    app.open_settings.assert_called_once_with(page="watchlist")

    def test_refresh_marks_cached_before_starting_worker(self):
        settings = Mock()
        settings.isVisible.return_value = True
        app = SimpleNamespace(
            _codes_refresh_running=False,
            _codes_local_ready=True,
            code_manager=Mock(),
            settings_dlg=settings,
            codes_refresh_finished=Mock(),
        )

        with patch("stockwidget.app.threading.Thread") as thread:
            App._start_codes_refresh(app)

        self.assertTrue(app._codes_refresh_running)
        app.code_manager.begin_remote_check.assert_called_once_with()
        settings.refresh_data_state.assert_called_once_with()
        thread.assert_called_once()
        thread.return_value.start.assert_called_once_with()

    def test_refresh_finished_updates_window_and_schedules_retry(self):
        manager = Mock()
        manager.codes.return_value = {"sh600000": {}}
        settings = Mock()
        settings.isVisible.return_value = True
        app = SimpleNamespace(
            _codes_refresh_running=True,
            code_manager=manager,
            win=Mock(),
            settings_dlg=settings,
            _schedule_codes_refresh=Mock(),
        )

        App._on_codes_refresh_finished(app, {"retry_seconds": 1800})

        self.assertFalse(app._codes_refresh_running)
        app.win.set_codes_list.assert_called_once_with(manager.codes.return_value)
        settings.refresh_data_state.assert_called_once_with()
        settings.refresh_code_search.assert_called_once_with()
        app._schedule_codes_refresh.assert_called_once_with(1800)

        app.win.reset_mock()
        settings.reset_mock()
        manager.reset_mock()
        App._on_codes_refresh_finished(app, {"updated": (), "retry_seconds": 1800})
        app.win.set_codes_list.assert_not_called()
        manager.codes.assert_not_called()
        settings.refresh_data_state.assert_called_once_with()
        settings.refresh_code_search.assert_not_called()

    def test_network_finished_propagates_update_availability_to_window_and_settings(self):
        settings = Mock()
        settings.isVisible.return_value = True
        app = SimpleNamespace(
            _has_update=False,
            _latest_version=None,
            win=Mock(),
            settings_dlg=settings,
        )
        App._on_network_finished(app, {"has_update": True, "latest_version": "2.2.0"})
        self.assertTrue(app._has_update)
        self.assertEqual(app._latest_version, "2.2.0")
        app.win.set_has_update.assert_called_once_with(True)
        settings.refresh_about.assert_called_once_with()


class AppShutdownTests(SettingsTestCase):
    def test_quote_menu_exit_closes_unfocused_settings(self):
        dialog, window = self._make_dialog()
        app = SimpleNamespace(tray=Mock(), save_now=Mock(), quit=self.qt_app.quit)
        window.set_quit_callback(lambda: App.quit_app(app))
        window.show()
        dialog.show()
        self.qt_app.processEvents()
        window.activateWindow()
        self.qt_app.processEvents()
        self.assertTrue(dialog.isVisible())
        self.assertFalse(dialog.isActiveWindow())

        menu = window.build_context_menu()
        timeout = QTimer()
        timeout.setSingleShot(True)
        timeout.timeout.connect(lambda: self.qt_app.exit(1))
        try:
            quit_action = next(action for action in menu.actions() if action.text() == "退出")
            QTimer.singleShot(0, quit_action.trigger)
            timeout.start(1000)
            exit_code = self.qt_app.exec()
            self.assertFalse(dialog.isVisible())
            self.assertFalse(window.isVisible())
            self.assertEqual(exit_code, 0)
        finally:
            timeout.stop()
            delete(menu)

    def test_open_settings_remembers_last_page_in_session_and_supports_direct_page_jump(self):
        from stockwidget.ui.settings.dialog import SettingsDialog

        _, window = self._make_dialog()
        owner = SimpleNamespace(
            win=window,
            settings_dlg=None,
            _last_settings_page=0,
            _icon_choice="Light_Classic",
            _custom_icon_path="",
            pending_data_directory=None,
            save_error="",
            app_version="2.3.1",
            updates=None,
            _has_update=False,
            _latest_version=None,
            code_data_state=Mock(return_value=("current", "2026-12-24")),
            code_data_error=Mock(return_value=""),
            save_state_changed=Mock(connect=Mock()),
            find_icon=Mock(return_value=QIcon()),
        )
        with patch.object(SettingsDialog, "_start_github_check"):
            App.open_settings(owner)
            first_dlg = owner.settings_dlg
            self.addCleanup(lambda: delete(first_dlg) if first_dlg is not None else None)
            self.assertEqual(first_dlg.ui.settings_pages.currentIndex(), 0)

            # Switch to General (3), close, reopen -> restores General (3).
            first_dlg.ui.settings_navigation.setCurrentRow(3)
            self.qt_app.processEvents()
            first_dlg.close()
            self.qt_app.processEvents()
            self.assertEqual(owner._last_settings_page, 3)

            App.open_settings(owner)
            second_dlg = owner.settings_dlg
            self.assertIs(second_dlg, first_dlg)
            self.assertEqual(second_dlg.ui.settings_pages.currentIndex(), 3)

            # Explicit page="about" switches an already-open dialog to About (5).
            App.open_settings(owner, page="about")
            self.assertIs(owner.settings_dlg, second_dlg)
            self.assertEqual(second_dlg.ui.settings_pages.currentIndex(), 5)
            self.assertEqual(owner._last_settings_page, 5)
            second_dlg.close()
            self.qt_app.processEvents()

            # Closing after About remembers About (5) on next normal open.
            App.open_settings(owner)
            third_dlg = owner.settings_dlg
            self.assertIs(third_dlg, first_dlg)
            self.assertEqual(third_dlg.ui.settings_pages.currentIndex(), 5)
            third_dlg.close()

            editor = first_dlg.watchlist_editor
            with patch.object(editor, "set_quotes", wraps=editor.set_quotes) as render:
                for _ in range(20):
                    App.open_settings(owner, page="watchlist")
                    self.assertIs(owner.settings_dlg, first_dlg)
                    first_dlg.close()
                    self.qt_app.processEvents()
                self.assertEqual(render.call_count, 20)
                render.reset_mock()
                window.quotes.quotes_updated.emit()
                render.assert_not_called()
                App.open_settings(owner, page="about")
                window.quotes.quotes_updated.emit()
                render.assert_not_called()
                first_dlg.show_page("watchlist")
                render.assert_called_once()
                first_dlg.close()

            # A fresh app session starts back on page 0 (watchlist).
            fresh_owner = SimpleNamespace(**{**owner.__dict__, "settings_dlg": None, "_last_settings_page": 0})
            App.open_settings(fresh_owner)
            fresh_dlg = fresh_owner.settings_dlg
            self.addCleanup(lambda: delete(fresh_dlg) if fresh_dlg is not None else None)
            self.assertEqual(fresh_dlg.ui.settings_pages.currentIndex(), 0)
            fresh_dlg.close()


class AppSavingTests(unittest.TestCase):
    def make_owner(self):
        owner = SimpleNamespace(win=Mock(), _icon_choice="default", _custom_icon_path="",
                                _start_on_boot=False, pending_data_directory=None,
                                save_error="", _save_error_reported=False,
                                tray=Mock(), quit=Mock(), save_state_changed=Mock())
        owner.win.current_config.return_value = {"watchlist": {"sh600000": {"checked": True}}}
        owner.current_config = lambda: App.current_config(owner)
        owner.save_now = lambda: App.save_now(owner)
        return owner

    def test_save_errors_are_coalesced_and_success_clears_the_unsaved_state(self):
        owner = self.make_owner()
        with patch("stockwidget.app.save_file", side_effect=PermissionError()):
            for _ in range(3):
                self.assertFalse(owner.save_now())
        self.assertIn("尚未保存", owner.save_error)
        owner.tray.showMessage.assert_called_once()
        owner.save_state_changed.emit.assert_called_once()
        with patch("stockwidget.app.save_file"):
            self.assertTrue(owner.save_now())
        self.assertEqual(owner.save_error, "")
        self.assertEqual(owner.save_state_changed.emit.call_count, 2)
        with patch("stockwidget.app.save_file", side_effect=OSError("disk full")):
            self.assertFalse(owner.save_now())
        self.assertEqual(owner.tray.showMessage.call_count, 2)

    def test_save_failure_does_not_interrupt_quitting(self):
        owner = self.make_owner()
        with patch("stockwidget.app.save_file", side_effect=PermissionError()):
            App.quit_app(owner)
        owner.tray.hide.assert_called_once()
        owner.quit.assert_called_once()

    def test_unexpected_save_error_still_shuts_down_the_qt_event_loop(self):
        owner = self.make_owner()
        with patch("stockwidget.app.save_file", side_effect=RuntimeError("unexpected")):
            with self.assertRaises(RuntimeError):
                App.quit_app(owner)
        owner.quit.assert_called_once()

    def test_directory_change_keeps_active_cache_and_saves_subsequent_preferences_to_new_root(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary).resolve()
            source, target = root / "active", root / "chosen"
            with patch.object(config_store, "_active_directory", str(source)), \
                    patch.object(config_store, "default_data_directory", return_value=str(source)), \
                    patch.object(config_store, "program_directory", return_value=root / "program"):
                owner = self.make_owner()
                self.assertTrue(owner.save_now())
                original = (source / CONFIG_FILE).read_bytes()
                App.change_data_directory(owner, str(target))
                self.assertEqual(config_store.config_paths(), str(source))
                self.assertEqual(owner.pending_data_directory, str(target))
                owner.win.current_config.return_value["taskbar_font_size"] = 12
                self.assertTrue(owner.save_now())
                self.assertEqual(config_store.load_file(CONFIG_FILE, directory=str(target))["taskbar_font_size"], 12)
                self.assertEqual((source / CONFIG_FILE).read_bytes(), original)

    def test_failed_directory_selection_keeps_pending_location_and_icon(self):
        owner = self.make_owner()
        owner.pending_data_directory = "previous selection"
        owner._custom_icon_path = "custom.png"
        with patch("stockwidget.app.prepare_data_directory", side_effect=PermissionError()):
            with self.assertRaises(OSError):
                App.change_data_directory(owner, "new location")
        self.assertEqual(owner.pending_data_directory, "previous selection")
        self.assertEqual(owner._custom_icon_path, "custom.png")
        owner.save_state_changed.emit.assert_not_called()


ROOT = Path(__file__).parents[1]


class ResourceTests(unittest.TestCase):
    def test_us_alias_cache_is_not_a_client_download(self):
        self.assertNotIn("cache_us_cn_aliases.json", CODE_LIST_FILES)

    def test_packaged_resources_exist_and_preserve_virtual_names(self):
        root = ET.parse(ROOT / "resources" / "resources.qrc").getroot()
        aliases = {}
        for node in root.iter("file"):
            path = ROOT / "resources" / node.text
            self.assertTrue(path.is_file(), path)
            self.assertIn(path.parent.name, ("icons", "data"))
            self.assertEqual(node.attrib["alias"], path.name)
            aliases[node.attrib["alias"]] = path
        self.assertTrue(set(CODE_LIST_FILES).issubset(aliases))
        self.assertIn("StockWidget.ico", aliases)


class UpdateCheckTests(unittest.TestCase):
    def test_failed_release_sources_return_specific_diagnostics(self):
        errors = []
        with patch.object(update_check.requests, "get", side_effect=(
            requests.ConnectTimeout(), requests.exceptions.ProxyError()
        )):
            self.assertEqual(update_check.get_update_info("1.0.0", errors=errors), (False, None))
        self.assertEqual(errors, ["GitHub：连接超时", "Gitee：代理请求失败"])

    def test_release_fallback_succeeds_after_a_request_error(self):
        response = Mock(status_code=200)
        response.json.return_value = {"tag_name": "v1.5.0"}
        errors = []
        with patch.object(update_check.requests, "get", side_effect=(requests.ReadTimeout(), response)):
            self.assertEqual(update_check.get_update_info("1.0.0", errors=errors), (True, "1.5.0"))
        self.assertEqual(errors, ["GitHub：读取超时"])

    def test_http_and_response_errors_are_reported_without_changing_default_return(self):
        response = requests.Response()
        response.status_code = 403
        invalid = Mock(status_code=200)
        invalid.json.side_effect = requests.exceptions.JSONDecodeError("bad", "", 0)
        errors = []
        with patch.object(update_check.requests, "get", side_effect=(response, invalid)):
            self.assertIsNone(update_check.get_latest_release(errors=errors))
        self.assertEqual(errors, ["GitHub：HTTP 403：访问被拒绝", "Gitee：响应不是有效 JSON"])
        with patch.object(update_check.requests, "get", side_effect=requests.ConnectTimeout()):
            self.assertIsNone(update_check.get_latest_release())

    def test_two_part_version_compares_equivalently_with_zero_patch(self):
        cases = (
            ("2.1.0", "v2.2", (True, "2.2")),
            ("2.2", "v2.2", (False, "2.2")),
            ("2.2", "v2.2.0", (False, "2.2.0")),
            ("2.2", "v2.2.1", (True, "2.2.1")),
            ("2.2", "v2.3", (True, "2.3")),
        )
        for current, remote_tag, expected in cases:
            with self.subTest(current=current, remote_tag=remote_tag):
                response = Mock(status_code=200)
                response.json.return_value = {"tag_name": remote_tag}
                with patch.object(update_check.requests, "get", return_value=response):
                    self.assertEqual(update_check.get_update_info(current), expected)
