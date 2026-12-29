"""配置保存与分页 / 同步参数迁移。"""

import os
from pathlib import Path
import sqlite3
import tempfile
import unittest
from unittest.mock import patch

from stockwidget.constants import APP_NAME, CONFIG_FILE
from stockwidget.core import config_store as store
from stockwidget.core.config_store import config_paths, history_cache_dir, load_file, save_file
from stockwidget.core.view_options import (
    ViewOptions, page_slice, taskbar_font_pixels, taskbar_font_point_limit,
)


class ConfigStoreTests(unittest.TestCase):
    def setUp(self):
        self._tmp = self.enterContext(tempfile.TemporaryDirectory())
        self.enterContext(patch("stockwidget.core.config_store.sys.platform", "linux"))
        self.enterContext(patch("stockwidget.core.config_store.os.path.expanduser", return_value=self._tmp))

    def test_config_paths(self):
        self.assertEqual(config_paths(), os.path.join(self._tmp, APP_NAME))

    def test_history_directory_is_within_the_fixed_program_directory(self):
        self.assertEqual(history_cache_dir(), os.path.join(config_paths(), "cache"))

    def test_save_and_load_roundtrip(self):
        save_file({"a": 1, "中文": "值"}, "c.json")
        self.assertEqual(load_file("c.json"), {"a": 1, "中文": "值"})

    def test_load_missing_returns_fallback(self):
        self.assertEqual(load_file("nope.json"), {})
        self.assertEqual(load_file("nope.json", {"d": 1}), {"d": 1})

    def test_missing_file_does_not_share_mutable_default(self):
        first = load_file("missing.json")
        first["changed"] = True
        self.assertEqual(load_file("missing.json"), {})

    def test_non_object_json_returns_fallback(self):
        directory = config_paths()
        os.makedirs(directory, exist_ok=True)
        for content in ("[]", "null", '"text"', "123"):
            with self.subTest(content=content):
                with open(os.path.join(directory, "bad.json"), "w", encoding="utf-8") as file:
                    file.write(content)
                self.assertEqual(load_file("bad.json", {"default": True}), {"default": True})

    def test_load_corrupt_returns_fallback(self):
        directory = config_paths()
        os.makedirs(directory, exist_ok=True)
        with open(os.path.join(directory, "bad.json"), "w", encoding="utf-8") as file:
            file.write("{not valid json")
        self.assertEqual(load_file("bad.json"), {})

    def test_packaged_runtime_paths_support_pyinstaller_and_nuitka_modes(self):
        from types import SimpleNamespace
        from stockwidget.platform import autostart

        outer_exe = Path(self._tmp) / "release" / "StockWidget.exe"
        temp_exe = Path(self._tmp) / "onefile_temp" / "StockWidget.exe"
        standalone_exe = Path(self._tmp) / "StockWidget.dist" / "StockWidget.exe"

        with patch.object(store.sys, "frozen", True, create=True), \
                patch.object(store.sys, "executable", str(standalone_exe)), \
                patch.object(autostart.sys, "frozen", True, create=True), \
                patch.object(autostart.sys, "executable", str(standalone_exe)):
            self.assertEqual(store.program_directory(), standalone_exe.resolve().parent)
            self.assertEqual(autostart._launch_command(), f'"{standalone_exe}"')

        standalone_meta = SimpleNamespace(onefile=False, original_argv0=None)
        with patch.dict(store.__dict__, {"__compiled__": standalone_meta}), \
                patch.dict(autostart.__dict__, {"__compiled__": standalone_meta}), \
                patch.object(store.sys, "executable", str(standalone_exe)), \
                patch.object(autostart.sys, "executable", str(standalone_exe)):
            self.assertEqual(store.program_directory(), standalone_exe.resolve().parent)
            self.assertEqual(autostart._launch_command(), f'"{standalone_exe}"')

        onefile_meta = SimpleNamespace(onefile=True, original_argv0=str(outer_exe))
        with patch.dict(store.__dict__, {"__compiled__": onefile_meta}), \
                patch.dict(autostart.__dict__, {"__compiled__": onefile_meta}), \
                patch.object(store.sys, "executable", str(temp_exe)), \
                patch.object(autostart.sys, "executable", str(temp_exe)):
            self.assertEqual(store.program_directory(), outer_exe.resolve().parent)
            self.assertEqual(autostart._launch_command(), f'"{outer_exe.resolve()}"')


class DataDirectoryTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory())).resolve()
        self.default, self.program = self.root / "default", self.root / "program"
        self.target = self.root / "selected"
        self.enterContext(patch.object(store, "_active_directory", None))
        self.enterContext(patch.object(store, "_active_cache_root", None))
        self.enterContext(patch.object(store, "default_data_directory", return_value=str(self.default)))
        self.enterContext(patch.object(store, "program_directory", return_value=self.program))
        self.enterContext(patch.object(store.sys, "platform", "win32"))

    def test_corrupt_configuration_never_becomes_a_first_run_or_overwrites_backup(self):
        original = {"watchlist": {"usaapl": {"cost": 123.45678}}}
        save_file(original, CONFIG_FILE, directory=str(self.default))
        self.assertEqual(store.load_startup_configuration(), original)
        path = self.default / CONFIG_FILE
        for raw in ('{"watch', '[]', '{"watchlist":[]}', '{"watchlist":{"usaapl":false}}'):
            with self.subTest(raw=raw):
                path.write_text(raw, encoding="utf-8")
                with self.assertRaises(store.ConfigurationReadError):
                    store.load_startup_configuration()
                self.assertEqual(path.read_text(encoding="utf-8"), raw)
                self.assertEqual(load_file(store.CONFIG_BACKUP), original)

    def test_windows_fallback_does_not_commit_empty_configuration_after_read_failure(self):
        save_file({"watchlist": []}, CONFIG_FILE, directory=str(self.default))
        with patch.object(store, "_probe_directory", side_effect=[PermissionError(), None]):
            with self.assertRaises(store.ConfigurationReadError):
                store.activate_data_directory()
        self.assertFalse((self.program / CONFIG_FILE).exists())
        self.assertFalse((self.program / store._LOCATION_FILE).exists())

    def test_windows_prefers_appdata_even_when_program_directory_contains_configuration(self):
        save_file({"portable": True}, CONFIG_FILE, directory=str(self.program))
        self.assertIsNone(store.activate_data_directory())
        self.assertEqual(Path(config_paths()), self.default)
        self.assertFalse((self.program / store._LOCATION_FILE).exists())

    def test_legacy_installer_paths_merge_on_change_without_affecting_zip(self):
        self.program.mkdir()
        install = self.program / store.INSTALL_LOCATION
        cache = self.root / "独立 100%缓存"
        config = self.root / "用户设置"
        store._save_location(self.default)
        install.write_text(f"[StockWidget]\nConfiguration={config}\nCache={cache}\n", encoding="utf-16")
        self.assertEqual(store.load_startup_configuration(), {})
        self.assertEqual(Path(config_paths()), config)
        self.assertFalse((config / CONFIG_FILE).exists())
        self.assertEqual(Path(history_cache_dir()), cache / "cache")
        save_file({"codes": {"sh600000": {}}}, "stock_sh.json", directory=store.data_cache_dir())
        store.prepare_data_directory(str(self.target), {"watchlist": {"sh600000": {}}})
        self.assertNotIn("Cache=", install.read_text(encoding="utf-16"))
        self.assertEqual(store.load_startup_configuration()["watchlist"], {"sh600000": {}})
        self.assertEqual(Path(config_paths()), self.target)
        self.assertEqual(Path(store.cache_root()), self.target)
        self.assertEqual(Path(history_cache_dir()), self.target / "cache")
        self.assertEqual((self.target / "data" / "stock_sh.json").read_bytes(),
                         (cache / "data" / "stock_sh.json").read_bytes())
        self.assertEqual(load_file(store._LOCATION_FILE, directory=str(self.default))["directory"], str(self.default))
        install.write_text("[StockWidget]\nConfiguration=relative\nCache=\n", encoding="utf-16")
        with self.assertRaises(store.ConfigurationReadError):
            store.load_startup_configuration()
        self.assertFalse((self.default / CONFIG_FILE).exists())

    def test_windows_fallback_preserves_readable_configuration_and_survives_restart(self):
        config = {"watchlist": {"sh600000": {"checked": True}}}
        save_file(config, CONFIG_FILE, directory=str(self.default))
        probe, save = store._probe_directory, store.save_file

        def probe_writable(path):
            if path == self.default:
                raise PermissionError("read-only APPDATA")
            probe(path)

        def save_writable(data, name, *, directory=None):
            if directory == str(self.default):
                raise PermissionError("read-only APPDATA")
            save(data, name, directory=directory)

        with patch.object(store, "_probe_directory", side_effect=probe_writable), \
                patch.object(store, "save_file", side_effect=save_writable):
            self.assertEqual(store.activate_data_directory(), config)
        self.assertEqual(Path(config_paths()), self.program)
        self.assertEqual(load_file(CONFIG_FILE), config)
        self.assertEqual(load_file(CONFIG_FILE, directory=str(self.default)), config)
        self.assertTrue((self.program / store._LOCATION_FILE).is_file())
        store._active_directory = None
        store.activate_data_directory()
        self.assertEqual(Path(config_paths()), self.program)

    def test_both_locations_unwritable_and_non_windows_hosts_do_not_abort_startup(self):
        with patch.object(store, "_probe_directory", side_effect=PermissionError()):
            store.activate_data_directory()
        self.assertEqual(Path(config_paths()), self.default)
        for platform in ("darwin", "linux"):
            with self.subTest(platform=platform), patch.object(store.sys, "platform", platform), \
                    patch.object(store, "_probe_directory") as probe:
                store.activate_data_directory()
                probe.assert_not_called()
                self.assertEqual(Path(config_paths()), self.default)

    def test_location_record_write_failure_falls_back_only_on_windows(self):
        original_save = store.save_file

        def save_writable(data, name, *, directory=None):
            if directory == str(self.default):
                raise PermissionError("read-only default directory")
            original_save(data, name, directory=directory)

        for platform in ("win32", "darwin", "linux"):
            program = self.root / (platform + "-program")
            with self.subTest(platform=platform), patch.object(store.sys, "platform", platform), \
                    patch.object(store, "program_directory", return_value=program), \
                    patch.object(store, "save_file", side_effect=save_writable):
                if platform == "win32":
                    store._save_location(self.target)
                    record = load_file(store._LOCATION_FILE, directory=str(program))
                    self.assertEqual(record["directory"], str(self.target))
                else:
                    with self.assertRaises(OSError):
                        store._save_location(self.target)
                    self.assertFalse(program.exists())

    def test_default_location_records_survive_restart_on_all_platforms(self):
        configuration = {"watchlist": {"sh600000": {"checked": True}}}
        save_file(configuration, CONFIG_FILE, directory=str(self.target))
        for platform in ("win32", "darwin", "linux"):
            with self.subTest(platform=platform), patch.object(store.sys, "platform", platform), \
                    patch.object(store, "_active_directory", None):
                store._save_location(self.target)
                store.activate_data_directory()
                self.assertEqual(Path(config_paths()), self.target)
                self.assertEqual(load_file(CONFIG_FILE), configuration)
                self.assertFalse(self.program.exists())

    def test_legacy_program_location_records_remain_readable_on_non_windows_hosts(self):
        configuration = {"watchlist": {"sh600000": {"checked": True}}}
        for platform in ("darwin", "linux"):
            for portable in (False, True):
                selected = self.program if portable else self.target
                save_file(configuration, CONFIG_FILE, directory=str(selected))
                save_file({"version": 1, "directory": str(self.target), "portable": portable},
                          store._LOCATION_FILE, directory=str(self.program))
                record = self.program / store._LOCATION_FILE
                original = record.read_bytes()
                with self.subTest(platform=platform, portable=portable), \
                        patch.object(store.sys, "platform", platform), \
                        patch.object(store, "_active_directory", None):
                    store.activate_data_directory()
                    self.assertEqual(Path(config_paths()), selected)
                    self.assertEqual(load_file(CONFIG_FILE), configuration)
                    self.assertEqual(record.read_bytes(), original)
                    self.assertFalse(self.default.exists())

    def test_non_windows_location_write_failure_rolls_back_directory_selection(self):
        original_save = store.save_file

        def save_writable(data, name, *, directory=None):
            if name == store._LOCATION_FILE and directory == str(self.default):
                raise PermissionError("read-only default directory")
            original_save(data, name, directory=directory)

        save_file({"source": True}, CONFIG_FILE, directory=str(self.default))
        save_file({"destination": True}, CONFIG_FILE, directory=str(self.target))
        for root, value in ((self.default, "source"), (self.target, "destination")):
            (root / "data").mkdir()
            (root / "data" / "stock.json").write_text(value, encoding="utf-8")
        for platform in ("darwin", "linux"):
            with self.subTest(platform=platform), patch.object(store.sys, "platform", platform), \
                    patch.object(store, "save_file", side_effect=save_writable):
                store.activate_data_directory()
                with self.assertRaises(OSError):
                    store.prepare_data_directory(str(self.target), {"replacement": True})
                self.assertEqual(load_file(CONFIG_FILE, directory=str(self.target)), {"destination": True})
                self.assertEqual((self.target / "data" / "stock.json").read_text(), "destination")
                self.assertEqual((self.default / "data" / "stock.json").read_text(), "source")
                self.assertEqual(Path(config_paths()), self.default)
                self.assertFalse(self.program.exists())

    def test_failed_first_fallback_save_does_not_hide_the_readable_original_on_restart(self):
        config = {"watchlist": {"kept": {}}}
        save_file(config, CONFIG_FILE, directory=str(self.default))
        probe = store._probe_directory

        def probe_writable(path):
            if path == self.default:
                raise PermissionError()
            probe(path)

        with patch.object(store, "_probe_directory", side_effect=probe_writable), \
                patch.object(store, "save_file", side_effect=PermissionError()):
            for _ in range(2):
                self.assertEqual(store.activate_data_directory(), config)
                self.assertEqual(Path(config_paths()), self.program)
                self.assertFalse((self.program / store._LOCATION_FILE).exists())

    def test_invalid_location_records_do_not_change_the_default(self):
        for value in ("", "relative", "\0", None):
            with self.subTest(value=value):
                save_file({"version": 1, "directory": value}, store._LOCATION_FILE, directory=str(self.default))
                store.activate_data_directory()
                self.assertEqual(Path(config_paths()), self.default)

    def test_directory_probe_preserves_existing_files_and_cleans_failed_temporaries(self):
        self.default.mkdir()
        sentinel = self.default / ".stockwidget-write-test"
        sentinel.write_bytes(b"user file")
        store._probe_directory(self.default)
        with patch.object(store.os, "replace", side_effect=PermissionError()):
            with self.assertRaises(OSError):
                store._probe_directory(self.default)
        self.assertEqual(list(self.default.iterdir()), [sentinel])
        self.assertEqual(sentinel.read_bytes(), b"user file")

    def test_selection_copies_managed_data_and_wal_snapshot_without_deleting_source(self):
        store.activate_data_directory()
        (self.default / "data").mkdir()
        (self.default / "data" / "stock.json").write_text('{"codes":{}}', encoding="utf-8")
        (self.default / "unrelated.exe").write_bytes(b"program")
        (self.default / "cache").mkdir()
        database = sqlite3.connect(self.default / "cache" / "history.sqlite3")
        self.addCleanup(database.close)
        database.execute("PRAGMA journal_mode=WAL")
        database.execute("CREATE TABLE saved (value TEXT)")
        database.execute("INSERT INTO saved VALUES ('committed in WAL')")
        database.commit()
        config = {"watchlist": {"sh600000": {"cost": 15}}, "taskbar_font_size": 11}
        icon = self.root / "mine.png"
        icon.write_bytes(b"image")
        config["custom_icon_path"] = str(icon)
        copied = store.prepare_data_directory(str(self.target), config)
        self.assertEqual(Path(config_paths()), self.default)
        self.assertTrue((self.default / "cache" / "history.sqlite3").exists())
        self.assertEqual((self.target / "data" / "stock.json").read_bytes(), (self.default / "data" / "stock.json").read_bytes())
        self.assertFalse((self.target / "unrelated.exe").exists())
        self.assertEqual(Path(copied["custom_icon_path"]).read_bytes(), b"image")
        copy = sqlite3.connect(self.target / "cache" / "history.sqlite3")
        try:
            self.assertEqual(copy.execute("SELECT value FROM saved").fetchone(), ("committed in WAL",))
        finally:
            copy.close()
        self.assertFalse((self.target / "cache" / "history.sqlite3-wal").exists())
        store.activate_data_directory()
        self.assertEqual(Path(config_paths()), self.target)
        self.assertEqual(load_file(CONFIG_FILE), copied)
        self.assertEqual(Path(store.data_cache_dir()), self.target / "data")
        self.assertEqual(Path(history_cache_dir()), self.target / "cache")

    def test_reselecting_current_directory_merges_legacy_cache_after_successful_copy_only(self):
        cache_root = self.root / "缓存 目录"
        config = {"watchlist": {"sh600000": {}}}
        save_file(config, CONFIG_FILE, directory=self.target)
        save_file({"version": 1, "directory": str(self.target), "cache_directory": str(cache_root)},
                  store._LOCATION_FILE, directory=self.default)
        self.assertEqual(store.load_startup_configuration(), config)
        history = Path(store.history_cache_dir())
        codes = Path(store.data_cache_dir())
        self.assertEqual(history, cache_root / "cache")
        self.assertEqual(codes, cache_root / "data")
        codes.mkdir(parents=True)
        history.mkdir()
        (codes / "codes.json").write_text("data")
        db = sqlite3.connect(history / "history.sqlite3")
        self.addCleanup(db.close)
        db.execute("PRAGMA journal_mode=WAL")
        db.execute("CREATE TABLE test (value TEXT)")
        db.execute("INSERT INTO test VALUES ('ok')")
        db.commit()
        with patch.object(store, "_save_location", side_effect=PermissionError()), self.assertRaises(OSError):
            store.prepare_data_directory(str(self.target), {"watchlist": {"changed": {}}})
        self.assertFalse((self.target / "data").exists())
        self.assertFalse((self.target / "cache").exists())
        self.assertEqual(store.load_startup_configuration(), config)
        self.assertEqual(Path(store.cache_root()), cache_root)
        store.prepare_data_directory(str(self.target), config)
        self.assertEqual(Path(store.cache_root()), cache_root)
        self.assertNotIn("cache_directory", load_file(store._LOCATION_FILE, directory=self.default))
        self.assertEqual(store.load_startup_configuration(), config)
        self.assertEqual(Path(store.cache_root()), self.target)
        self.assertEqual((self.target / "data" / "codes.json").read_text(), "data")
        copy = sqlite3.connect(self.target / "cache" / "history.sqlite3")
        self.addCleanup(copy.close)
        self.assertEqual(copy.execute("SELECT * FROM test").fetchall(), [("ok",)])
        self.assertTrue((cache_root / "cache" / "history.sqlite3").exists())

    def test_existing_destination_is_backed_up_before_replacement(self):
        store.activate_data_directory()
        save_file({"old": True}, CONFIG_FILE, directory=str(self.target))
        (self.target / "data").mkdir()
        (self.target / "data" / "stock.json").write_text("old", encoding="utf-8")
        store.prepare_data_directory(str(self.target), {"watchlist": {"new": {}}})
        backup, = self.target.glob("previous-data-*")
        self.assertEqual(load_file(CONFIG_FILE, directory=str(backup)), {"old": True})
        self.assertEqual((backup / "data" / "stock.json").read_text(encoding="utf-8"), "old")

    def test_location_write_failure_rolls_back_installed_files(self):
        store.activate_data_directory()
        save_file({"old": True}, CONFIG_FILE, directory=str(self.target))
        for root, value in ((self.default, "source"), (self.target, "destination")):
            (root / "data").mkdir()
            (root / "data" / "stock.json").write_text(value, encoding="utf-8")
        with patch.object(store, "_save_location", side_effect=PermissionError()):
            with self.assertRaises(OSError):
                store.prepare_data_directory(str(self.target), {"new": True})
        self.assertEqual(load_file(CONFIG_FILE, directory=str(self.target)), {"old": True})
        self.assertEqual((self.target / "data" / "stock.json").read_text(encoding="utf-8"), "destination")
        self.assertEqual((self.default / "data" / "stock.json").read_text(encoding="utf-8"), "source")
        self.assertEqual(Path(config_paths()), self.default)

    def test_switching_back_to_an_old_directory_with_empty_history_keeps_only_the_backup(self):
        store.activate_data_directory()
        save_file({"old": True}, CONFIG_FILE, directory=str(self.target))
        cache = self.target / "cache"
        cache.mkdir()
        database = cache / "history.sqlite3"
        (cache / "mine").write_text("keep")
        with sqlite3.connect(database) as db:
            db.execute("CREATE TABLE previous (value TEXT)")
        db.close()
        with patch.object(store, "_save_location", side_effect=PermissionError()), self.assertRaises(OSError):
            store.prepare_data_directory(str(self.target), {"new": True})
        self.assertTrue(database.exists())
        store.prepare_data_directory(str(self.target), {"new": True})
        store.activate_data_directory()
        self.assertEqual(Path(history_cache_dir()), cache)
        self.assertFalse(database.exists())
        self.assertEqual((cache / "mine").read_text(), "keep")
        self.assertTrue(list(self.target.glob("previous-data-*/cache/history.sqlite3")))

    def test_selection_rejects_unknown_destination_and_recursive_paths(self):
        store.activate_data_directory()
        (self.target / "data").mkdir(parents=True)
        for path in (self.target, self.default / "data" / "nested", self.default.parent):
            with self.subTest(path=path), self.assertRaises(OSError):
                store.prepare_data_directory(str(path), {})
        self.assertEqual(Path(config_paths()), self.default)


os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")


class PageMathTests(unittest.TestCase):
    def test_independent_chart_opacity_preferences_roundtrip(self):
        defaults = ViewOptions.from_config({})
        self.assertTrue(defaults.chart_enabled)
        self.assertFalse(defaults.float_bg_blur)
        self.assertFalse(defaults.chart_sync_opacity)
        self.assertTrue(defaults.chart_bg_blur)
        options = ViewOptions.from_config({"chart_enabled": False, "chart_sync_opacity": True,
                                           "float_bg_blur": True, "chart_bg_blur": False,
                                           "chart_bg_alpha_pct": 35, "chart_opacity_pct": 45})
        self.assertEqual(ViewOptions.from_config(options.to_config()), options)

    def test_chart_sizes_migrate_presets_and_roundtrip_without_display_mode(self):
        legacy = ViewOptions.from_config({})
        self.assertTrue(legacy.chart_enabled)
        self.assertFalse(legacy.chart_popup_pinned)
        self.assertEqual(legacy.chart_popup_size, [480, 340])
        for mode in ("window", "large", "medium", "small", "floating", None, "invalid", True):
            with self.subTest(mode=mode):
                options = ViewOptions.from_config({"chart_display_mode": mode})
                expected = {"large": [560, 400], "floating": [560, 400], "medium": [420, 300], "small": [320, 230]}.get(mode, [480, 340])
                self.assertEqual(options.chart_popup_size, expected)
                self.assertNotIn("chart_display_mode", options.to_config())
                self.assertEqual(ViewOptions.from_config(options.to_config()), options)

    def test_saved_chart_sizes_validate_and_override_legacy_preset(self):
        options = ViewOptions.from_config({"chart_popup_size": [530, 385], "chart_display_mode": "small",
                                           "chart_window_size": [1030, 650], "chart_order_book_enabled": True,
                                           "chart_details_enabled": True, "chart_popup_pinned": True})
        self.assertEqual(options.chart_popup_size, [530, 385])
        self.assertNotIn("chart_window_size", options.to_config())
        self.assertTrue(options.chart_order_book_enabled)
        self.assertTrue(options.chart_details_enabled)
        self.assertTrue(options.chart_popup_pinned)
        self.assertFalse(ViewOptions.from_config({}).chart_details_enabled)
        self.assertEqual(ViewOptions.from_config(options.to_config()), options)
        for invalid in (None, True, "large", [400], {"w": 400}):
            self.assertEqual(ViewOptions.from_config({"chart_popup_size": invalid}).chart_popup_size, [480, 340])
        self.assertEqual(ViewOptions.from_config({"chart_popup_size": [None, -10]}).chart_popup_size, [480, 200])

    def test_chart_indicator_preferences_normalize_and_survive_disabled_chart(self):
        options = ViewOptions.from_config({"chart_enabled": False, "chart_ma_periods": [60, 5, 5, "10", -1],
                                           "chart_average_enabled": False, "chart_volume_enabled": False})
        self.assertEqual(options.chart_ma_periods, [5, 60])
        self.assertFalse(options.chart_average_enabled)
        self.assertFalse(options.chart_volume_enabled)
        self.assertEqual(ViewOptions.from_config(options.to_config()), options)
        self.assertEqual(ViewOptions.from_config({"chart_ma_periods": []}).chart_ma_periods, [])
        self.assertEqual(ViewOptions.from_config({"chart_ma_periods": None}).chart_ma_periods, [5, 10, 20, 30, 60])

    def test_taskbar_font_limit_matches_rows_and_physical_scale(self):
        for height, dpi, rows, expected in ((88, 192, 4, 7), (88, 192, 3, 10),
                                            (44, 96, 4, 6), (44, 96, 3, 8), (88, 192, 1, 15)):
            with self.subTest(height=height, dpi=dpi, rows=rows):
                self.assertEqual(taskbar_font_point_limit(height, dpi, rows), expected)
                self.assertLessEqual(taskbar_font_pixels(height, dpi, rows, 100), (height - 4) // rows - 2)

    def test_taskbar_font_range_clamps_saved_preferences_and_rendering(self):
        for stored, expected in ((0, 5), (5, 5), (8, 8), (15, 15), (30, 15), ("invalid", 8)):
            with self.subTest(stored=stored):
                options = ViewOptions.from_config({"taskbar_font_size": stored})
                self.assertEqual(options.taskbar_font_size, expected)
                self.assertEqual(ViewOptions.from_config(options.to_config()), options)
        self.assertEqual(taskbar_font_pixels(88, 192, 1, 0), 13)
        self.assertEqual(taskbar_font_pixels(88, 192, 1, 30), 40)

    def test_taskbar_size_roundtrip_does_not_reintroduce_independent_font_family(self):
        options = ViewOptions.from_config({"taskbar_font_family": "Arial", "taskbar_font_size": 12})
        self.assertEqual(ViewOptions.from_config(options.to_config()).taskbar_font_size, 12)
        self.assertNotIn("taskbar_font_family", options.to_config())

    def test_color_mode_and_tray_preference_defaults_validation_and_roundtrip(self):
        defaults = ViewOptions.from_config({})
        self.assertEqual(defaults.color_mode, "system")
        self.assertFalse(defaults.hide_tray_icon)
        for mode in ("system", "light", "dark", None, "invalid"):
            with self.subTest(mode=mode):
                options = ViewOptions.from_config({"color_mode": mode, "hide_tray_icon": True})
                self.assertEqual(options.color_mode, mode if mode in ("system", "light", "dark") else "system")
                self.assertTrue(options.hide_tray_icon)
                self.assertEqual(ViewOptions.from_config(options.to_config()), options)

    def test_taskbar_automatic_color_defaults_preserve_legacy_manual_color_and_roundtrip(self):
        legacy = ViewOptions.from_config({"taskbar_color": "#123456", "taskbar_unicolor": False})
        self.assertFalse(legacy.taskbar_auto_color)
        configured = ViewOptions.from_config({**legacy.to_config(), "taskbar_auto_color": True})
        self.assertEqual(ViewOptions.from_config(configured.to_config()), configured)
        self.assertEqual(configured.taskbar_color, "#123456")
        self.assertNotIn("taskbar_unicolor", configured.to_config())

    def test_float_row_and_interval_ranges_normalize_saved_configuration(self):
        for rows, seconds, expected in ((0, 0, (1, 1)), (1000, 3600, (20, 60)),
                                        (20, 60, (20, 60)), ("invalid", None, (3, 5))):
            with self.subTest(rows=rows, seconds=seconds):
                options = ViewOptions.from_config({"float_max_items": rows, "float_page_interval": seconds})
                self.assertEqual((options.float_max_items, options.float_page_interval), expected)
                self.assertEqual(ViewOptions.from_config(options.to_config()), options)

    def test_legacy_split_migrates_to_col_major_two_column_matrix(self):
        defaults = ViewOptions.from_config({})
        self.assertEqual(defaults.float_layout_mode, "vertical")
        options = ViewOptions.from_config({"float_split_enabled": True, "float_max_rows": 4})
        self.assertEqual(options.float_layout_mode, "matrix")
        self.assertEqual(options.float_matrix_rows, 4)
        self.assertEqual(options.float_matrix_cols, 2)
        self.assertEqual(options.float_matrix_order, "col_major")
        self.assertEqual(ViewOptions.from_config(options.to_config()), options)

    def test_unified_sync_preferences_migrate_legacy_appearance_and_paging(self):
        defaults = ViewOptions.from_config({})
        self.assertEqual(defaults.taskbar_opacity_pct, 50)
        self.assertEqual(defaults.taskbar_page_mode, "first")
        self.assertNotIn("taskbar_sync_paging", defaults.to_config())
        legacy = ViewOptions.from_config({"taskbar_sync_font": True, "taskbar_sync_color": False,
                                          "taskbar_page_mode": "auto"})
        self.assertEqual(legacy.taskbar_page_mode, "auto")
        explicit = ViewOptions.from_config({**legacy.to_config(), "taskbar_sync_appearance": True,
                                            "taskbar_sync_paging": True, "taskbar_auto_color": True,
                                            "float_limit_enabled": True, "float_page_mode": "manual",
                                            "float_page_interval": 12,
                                            "fg": "#123456", "opacity_pct": 42})
        self.assertEqual(explicit.taskbar_page_mode, "manual")
        self.assertEqual(explicit.taskbar_page_interval, 12)
        self.assertNotIn("taskbar_sync_paging", explicit.to_config())
        self.assertEqual(explicit.taskbar_opacity_pct, 42)
        self.assertEqual(explicit.taskbar_color, "#123456")
        self.assertFalse(explicit.taskbar_auto_color)
        self.assertNotIn("taskbar_sync_appearance", explicit.to_config())
        self.assertEqual(ViewOptions.from_config(explicit.to_config()), explicit)
        self.assertEqual(ViewOptions.from_config({"taskbar_opacity_pct": 150}).taskbar_opacity_pct, 100)
        self.assertEqual(ViewOptions.from_config({"taskbar_opacity_pct": -10}).taskbar_opacity_pct, 10)

    def test_legacy_enabled_modes_and_paging_migrate_without_overriding_explicit_switches(self):
        self.assertFalse(ViewOptions.from_config({}).taskbar_enabled)
        self.assertFalse(ViewOptions.from_config({}).float_limit_enabled)
        old = ViewOptions.from_config({"float_max_rows": 4, "display_mode": "taskbar"})
        self.assertTrue(old.float_limit_enabled)
        self.assertEqual(old.float_max_items, 4)
        self.assertTrue(old.taskbar_enabled)
        self.assertFalse(old.taskbar_sync_metrics)
        explicit = ViewOptions.from_config({"float_max_rows": 4, "display_mode": "both",
                                            "float_limit_enabled": False, "taskbar_enabled": False})
        self.assertFalse(explicit.float_limit_enabled)
        self.assertFalse(explicit.taskbar_enabled)

    def test_last_page_and_clamping(self):
        page = page_slice(5, 3, "manual", 1)
        self.assertEqual((page.start, page.stop, page.count, page.index), (3, 5, 2, 1))
        self.assertTrue(page.controls)
        self.assertEqual(page_slice(2, 3, "manual", 9).index, 0)
        self.assertFalse(page_slice(0, 3, "auto").controls)

    def test_first_rows_and_unlimited(self):
        page = page_slice(5, 3, "first", 8)
        self.assertEqual((page.start, page.stop, page.index), (0, 3, 0))
        self.assertFalse(page.controls)
        self.assertEqual(page_slice(5, 0, "auto", 1).stop, 5)
        self.assertFalse(page_slice(5, 0, "auto").controls)

    def test_options_normalize_and_migrate(self):
        opts = ViewOptions.from_config({"taskbar_rows": 99, "float_max_rows": -1,
            "taskbar_page_interval": "bad", "taskbar_metrics": ["name", "price", "name", "kline", "volume"],
            "display_mode": "both"})
        self.assertEqual(opts.taskbar_rows, 4)
        self.assertEqual(opts.float_max_items, 1)
        self.assertFalse(opts.float_limit_enabled)
        self.assertEqual(opts.taskbar_page_interval, 5)
        self.assertEqual(opts.taskbar_metrics, ["name", "price", "kline", "volume"])
        self.assertTrue(opts.taskbar_dual_open)
        self.assertTrue(opts.taskbar_enabled)
        self.assertFalse(opts.taskbar_sync_metrics)
        self.assertEqual(ViewOptions.from_config(opts.to_config()).to_config(), opts.to_config())

    def test_menubar_options_font_limits_split_metrics_and_popup_placement(self):
        from stockwidget.core.view_options import (
            menubar_font_pixels,
            menubar_font_point_limit,
            menubar_split_metrics,
        )
        from stockwidget.core.window_rules import adjacent_popup_position

        defaults = ViewOptions.from_config({})
        self.assertFalse(defaults.menubar_enabled)
        self.assertFalse(defaults.menubar_dual_open)
        self.assertEqual(defaults.menubar_max_items, 4)
        self.assertEqual(defaults.menubar_lines, 1)
        self.assertEqual(defaults.effective_menubar_lines, 1)
        self.assertEqual(defaults.menubar_page_mode, "first")
        self.assertEqual(defaults.menubar_page_interval, 5)
        self.assertFalse(defaults.menubar_sync_metrics)
        self.assertEqual(defaults.menubar_top_metrics, ["name"])
        self.assertEqual(defaults.menubar_bottom_metrics, ["price", "change_pct"])
        self.assertTrue(defaults.menubar_auto_color)
        self.assertEqual(defaults.menubar_font_size, 9)
        self.assertEqual(defaults.menubar_item_spacing, 4)
        self.assertEqual(defaults.page_settings("menubar"), ("first", 5))

        # 同步浮窗指标开启时跟随浮窗单/双行，不随 menubar_lines 变为双行
        synced_two = ViewOptions.from_config({"menubar_sync_metrics": True, "menubar_lines": 2})
        self.assertEqual(synced_two.menubar_lines, 2)
        self.assertEqual(synced_two.effective_menubar_lines, 1)
        self.assertEqual(synced_two.menubar_metric_rows(["name", "price"]), (["name", "price"], []))

        clamped = ViewOptions.from_config({
            "menubar_enabled": True,
            "menubar_max_items": 99,
            "menubar_lines": 5,
            "menubar_page_mode": "manual",
            "menubar_page_interval": 0,
            "menubar_font_size": 30,
            "menubar_opacity_pct": 1,
            "menubar_item_spacing": 99,
            "menubar_metrics": ["price", "change_pct", "price"],
            "float_split_enabled": True,
        })
        self.assertEqual(clamped.menubar_max_items, 4)
        self.assertEqual(clamped.menubar_lines, 2)
        self.assertEqual(clamped.effective_menubar_lines, 2)
        self.assertEqual(clamped.menubar_page_mode, "manual")
        self.assertEqual(clamped.menubar_page_interval, 1)
        self.assertEqual(clamped.menubar_font_size, 15)
        self.assertNotIn("menubar_opacity_pct", clamped.to_config())
        self.assertEqual(clamped.menubar_item_spacing, 20)
        self.assertEqual(clamped.menubar_metrics, ["price", "change_pct"])
        # 旧配置不含上下行字段时自动迁移拆分
        self.assertEqual(clamped.menubar_top_metrics, ["price"])
        self.assertEqual(clamped.menubar_bottom_metrics, ["change_pct"])
        self.assertFalse(clamped.menubar_sync_metrics)
        self.assertEqual(ViewOptions.from_config(clamped.to_config()), clamped)

        # 自定义双行指标去重并保持独立两行顺序
        custom_rows = ViewOptions.from_config({
            "menubar_lines": 2,
            "menubar_top_metrics": ["name", "price"],
            "menubar_bottom_metrics": ["price", "change_pct", "volume"],
        })
        self.assertFalse(custom_rows.menubar_sync_metrics)
        self.assertEqual(custom_rows.menubar_top_metrics, ["name", "price"])
        self.assertEqual(custom_rows.menubar_bottom_metrics, ["change_pct", "volume"])
        self.assertEqual(custom_rows.menubar_metrics, ["name", "price", "change_pct", "volume"])
        self.assertEqual(
            custom_rows.menubar_metric_rows(["name"]),
            (["name", "price"], ["change_pct", "volume"]),
        )

        self.assertEqual(menubar_font_point_limit(44, 2.0, 2), 10)
        self.assertEqual(menubar_font_point_limit(22, 1.0, 2), 10)
        self.assertEqual(menubar_font_point_limit(44, 2.0, 1), 15)
        self.assertEqual(menubar_font_pixels(44, 2.0, 2, 15), 20)
        self.assertEqual(menubar_font_pixels(44, 2.0, 1, 12), 24)

        self.assertEqual(menubar_split_metrics(["名称", "现价", "涨幅"], 2), ([0], [1, 2]))
        self.assertEqual(menubar_split_metrics(["现价", "名称", "涨幅"], 2), ([1], [0, 2]))
        self.assertEqual(menubar_split_metrics(["现价", "涨幅"], 2), ([0], [1]))
        self.assertEqual(menubar_split_metrics(["名称"], 2), ([0], []))
        self.assertEqual(menubar_split_metrics(["名称", "现价", "涨幅"], 1), ([0, 1, 2], []))

        x, y = adjacent_popup_position((1400, 0, 80, 28), (0, 28, 1920, 1052), 480, 340, prefer_below=True)
        self.assertEqual(x, 1400)
        self.assertEqual(y, 36)
        clamped_x, clamped_y = adjacent_popup_position(
            (1820, 0, 80, 28), (0, 28, 1920, 1052), 480, 340, prefer_below=True
        )
        self.assertEqual(clamped_x, 1920 - 480)
        self.assertEqual(clamped_y, 36)
        centered_x, centered_y = adjacent_popup_position(
            (1000, 0, 80, 28), (0, 28, 1920, 1052), 480, 340, prefer_below=True, center_horizontally=True
        )
        self.assertEqual(centered_x, 1000 + (80 - 480) // 2)
        self.assertEqual(centered_y, 36)

    def test_watchlist_holdings_normalization_pnl_currency_groups_and_cny_weight(self):
        from stockwidget.core.watchlist import (
            compute_watchlist_holdings,
            normalize_watchlist,
            parse_holding_shares,
        )

        self.assertEqual(parse_holding_shares("1,200"), 1200.0)
        self.assertEqual(parse_holding_shares("12.5"), 12.5)
        self.assertIsNone(parse_holding_shares("0"))
        self.assertIsNone(parse_holding_shares("-5"))
        self.assertIsNone(parse_holding_shares(""))
        self.assertIsNone(parse_holding_shares("abc"))

        codes = {
            "sh600519": {"code": "600519", "market": "sh", "name": "贵州茅台", "type": "沪"},
            "sh501001": {"code": "501001", "market": "sh", "name": "财通混合", "type": "基"},
            "hk00700": {"code": "00700", "market": "hk", "name": "腾讯控股", "type": "港"},
            "gb_aapl": {"code": "aapl", "market": "us", "name": "苹果", "type": "美"},
            "sh000001": {"code": "000001", "market": "sh", "name": "上证指数", "type": "指"},
        }
        normalized = normalize_watchlist({
            "sh600519": {"checked": True, "cost": 1500.0, "shares": 100.0},
            "sh501001": {"checked": False, "cost": 1.0, "shares": 50000},
            "hk00700": {"checked": True, "cost": 300, "shares": 200},
            "gb_aapl": {"checked": False, "cost": 200, "shares": 12.5},
            "sh000001": {"checked": True, "cost": 3000, "shares": 10},
        }, codes)
        self.assertEqual(normalized["sh600519"]["shares"], 100)
        self.assertEqual(normalized["gb_aapl"]["shares"], 12.5)
        self.assertIsNone(normalized["sh000001"]["cost"])
        self.assertIsNone(normalized["sh000001"]["shares"])

        quotes = {
            "sh600519": {"current_price": 1600.0, "prev_close": 1550.0},
            "sh501001": {"current_price": 0.0, "prev_close": 0.8},  # 盘前回退昨收
            "hk00700": {"current_price": 320.0, "prev_close": 330.0},
            "gb_aapl": {"current_price": 220.0, "prev_close": 210.0},
            "fxusdcny": {"current_price": 7.0},
            "fxhkdcny": {"current_price": 0.9},
        }
        rows, summaries = compute_watchlist_holdings(normalized, quotes)

        total = 200000 + 64000 * 0.9 + 2750 * 7
        self.assertAlmostEqual(rows["sh600519"].market_value, 160000.0)
        self.assertAlmostEqual(rows["sh600519"].total_pnl, 10000.0)
        self.assertAlmostEqual(rows["sh600519"].daily_pnl, 5000.0)
        self.assertAlmostEqual(rows["sh600519"].weight_pct, 160000 / total * 100)
        self.assertAlmostEqual(rows["sh501001"].market_value, 40000.0)
        self.assertAlmostEqual(rows["sh501001"].total_pnl, -10000.0)
        self.assertAlmostEqual(rows["sh501001"].daily_pnl, 0.0)
        self.assertAlmostEqual(rows["sh501001"].weight_pct, 40000 / total * 100)

        # 原币市值和盈亏保留，占比按折合人民币的市值计算。
        self.assertAlmostEqual(rows["hk00700"].weight_pct, 64000 * 0.9 / total * 100)
        self.assertAlmostEqual(rows["hk00700"].market_value, 64000.0)
        self.assertAlmostEqual(rows["hk00700"].total_pnl, 4000.0)
        self.assertAlmostEqual(rows["hk00700"].daily_pnl, -2000.0)
        self.assertAlmostEqual(rows["gb_aapl"].weight_pct, 2750 * 7 / total * 100)
        self.assertAlmostEqual(rows["gb_aapl"].market_value, 2750.0)
        self.assertAlmostEqual(rows["gb_aapl"].total_pnl, 250.0)
        self.assertAlmostEqual(rows["gb_aapl"].daily_pnl, 125.0)
        self.assertFalse(rows["sh000001"].has_holding)

        # 底部按币种分组（人民币 / 港币 / 美元）
        self.assertEqual([s.currency for s in summaries], ["CNY", "HKD", "USD", "TOTAL"])
        cny, hkd, usd, combined = summaries
        self.assertAlmostEqual(combined.market_value, total)
        self.assertAlmostEqual(combined.total_pnl, 4000 * 0.9 + 250 * 7)
        self.assertAlmostEqual(combined.daily_pnl, 5000 - 2000 * 0.9 + 125 * 7)
        self.assertAlmostEqual(sum(row.weight_pct or 0 for row in rows.values()), 100)
        self.assertEqual(cny.holding_count, 2)
        self.assertAlmostEqual(cny.market_value, 200000.0)
        self.assertAlmostEqual(cny.total_pnl, 0.0)
        self.assertAlmostEqual(cny.daily_pnl, 5000.0)
        self.assertEqual(hkd.label, "港币")
        self.assertAlmostEqual(hkd.total_pnl, 4000.0)
        self.assertEqual(usd.label, "美元")
        self.assertAlmostEqual(usd.total_pnl, 250.0)

        # 仅填成本或仅填持仓数量时，也能算出所有可计算的派生值
        partial = normalize_watchlist({
            "sh600519": {"checked": True, "cost": 100.0, "shares": None},
            "sh501001": {"checked": True, "cost": None, "shares": 1000},
        }, codes)
        partial_rows, partial_summaries = compute_watchlist_holdings(partial, {
            "sh600519": {"current_price": 120.0, "prev_close": 110.0},
            "sh501001": {"current_price": 1.5, "prev_close": 1.4},
        })
        self.assertTrue(partial_rows["sh600519"].has_position_info)
        self.assertIsNone(partial_rows["sh600519"].market_value)
        self.assertIsNone(partial_rows["sh600519"].total_pnl)
        self.assertAlmostEqual(partial_rows["sh600519"].total_pnl_pct, 20.0)
        self.assertEqual(partial_rows["sh600519"].total_pnl_role, "up")
        self.assertAlmostEqual(partial_rows["sh600519"].daily_pnl_pct, (120.0 / 110.0 - 1.0) * 100.0)
        self.assertEqual(partial_rows["sh600519"].daily_pnl_role, "up")

        self.assertTrue(partial_rows["sh501001"].has_holding)
        self.assertAlmostEqual(partial_rows["sh501001"].market_value, 1500.0)
        self.assertIsNone(partial_rows["sh501001"].total_pnl)
        self.assertIsNone(partial_rows["sh501001"].total_pnl_pct)
        self.assertAlmostEqual(partial_rows["sh501001"].daily_pnl, 100.0)
        self.assertAlmostEqual(partial_rows["sh501001"].weight_pct, 100.0)
        self.assertEqual(len(partial_summaries), 1)
        self.assertEqual(partial_summaries[0].holding_count, 1)
        self.assertAlmostEqual(partial_summaries[0].market_value, 1500.0)
