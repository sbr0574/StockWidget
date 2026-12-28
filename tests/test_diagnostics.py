"""隔离进程级异常钩子，验证本地错误日志的内容和故障恢复。"""

import logging
from pathlib import Path
import sys
import tempfile
import threading
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

import requests

from stockwidget import diagnostics
from stockwidget.core.config_store import load_file
from stockwidget.core.updates import Release, UpdateError
from stockwidget.data.bar_cache import BarCache
from stockwidget.data.bars import fetch_bars
from stockwidget.data.code_lists import CodeDownloadError, fetch_json_from_url
from stockwidget.data.quotes import fetch_quote_result, request_quote_details
from stockwidget.data.update_check import find_release, github_available
from stockwidget.data.update_download import download


class DiagnosticsTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.logs = self.folder / "logs"
        self.path = self.logs / "stockwidget.log"
        self.log = logging.Logger("test")
        self.enterContext(patch.object(diagnostics, "events", self.log))
        self.original = self.enterContext(patch.object(sys, "excepthook"))
        self.thread_hook = self.enterContext(patch.object(threading, "excepthook"))
        self.unraisable = self.enterContext(patch.object(sys, "unraisablehook"))
        self.fault = self.enterContext(patch.object(diagnostics, "faulthandler"))
        self.fault.is_enabled.return_value = False

    def tearDown(self):
        for handler in self.log.handlers:
            handler.close()

    def test_all_platforms_log_only_errors_and_leave_debugger_alone(self):
        self.fault.is_enabled.return_value = True
        for platform in ("win32", "darwin", "linux"):
            with self.subTest(platform=platform), patch.object(sys, "platform", platform), \
                    patch.object(diagnostics, "events", logging.Logger(platform)) as logger, \
                    patch.object(diagnostics, "_install_hooks"):
                diagnostics.enable_diagnostics(self.folder / platform)
                self.addCleanup(logger.handlers[0].close)
                path = self.folder / platform / "logs" / "stockwidget.log"
                logger.info("context popup")
                logger.warning("context hide")
                self.assertEqual(path.read_bytes(), b"")
                diagnostics.log_error("测试错误")
                self.assertIn("测试错误", path.read_text(encoding="utf-8"))
        self.fault.enable.assert_not_called()
        self.fault.disable.assert_not_called()

    def test_logs_locations_and_chains_hooks_without_recording_exception_text(self):
        diagnostics.enable_diagnostics(self.folder)
        diagnostics.enable_diagnostics(self.folder)
        self.fault.enable.assert_called_once()
        self.assertFalse(self.fault.enable.call_args.kwargs["file"].closed)
        try:
            raise ValueError("sensitive URL")
        except ValueError as exc:
            sys.excepthook(*sys.exc_info())
            args = SimpleNamespace(exc_type=ValueError, exc_traceback=exc.__traceback__)
            threading.excepthook(args)
            sys.unraisablehook(args)
        self.original.assert_called_once()
        self.thread_hook.assert_called_once()
        self.unraisable.assert_called_once()
        text = self.path.read_text(encoding="utf-8")
        self.assertIn("test_diagnostics.py", text)
        self.assertEqual(text.count("ValueError"), 3)
        self.assertNotIn("sensitive URL", text)
        self.assertNotIn(str(Path(__file__).parent), text)

    def test_startup_logs_bad_data_in_selected_directory_but_not_missing_defaults(self):
        with diagnostics.capture_startup_errors(lambda: self.folder):
            self.assertEqual(load_file("missing.json", directory=self.folder), {})
            (self.folder / "private.json").write_text("{broken", encoding="utf-8")
            self.assertEqual(load_file("private.json", directory=self.folder), {})
            self.assertFalse(self.logs.exists())
        text = self.path.read_text(encoding="utf-8")
        self.assertIn("JSONDecodeError", text)
        self.assertNotIn("private", text)
        self.assertNotIn("FileNotFoundError", text)

    def test_request_errors_include_safe_reasons_even_if_a_fallback_succeeds(self):
        diagnostics.enable_diagnostics(self.folder)
        secret = "https://user:secret@example.invalid/?token=sh600519"
        instrument = {"market": "sh", "code": "600519"}
        good = Mock(status_code=200)
        good.json.return_value = {"tag_name": "v3.0"}
        with patch("requests.get", side_effect=[
            requests.exceptions.ProxyError(secret), requests.ReadTimeout(secret),
            requests.ConnectTimeout(secret), requests.exceptions.SSLError(secret),
            requests.ConnectionError(secret), Mock(ok=False, status_code=503),
            requests.ReadTimeout(secret), good, requests.Timeout(secret), requests.Timeout(secret),
        ]):
            self.assertFalse(fetch_quote_result({"sh600519": instrument})[0])
            self.assertFalse(fetch_bars(instrument, "daily").bars)
            self.assertEqual(request_quote_details(instrument), ({}, {}))
            with self.assertRaises(CodeDownloadError):
                fetch_json_from_url(secret)
            self.assertFalse(github_available())
            self.assertEqual(find_release().source, "Gitee")
            with self.assertRaises(UpdateError):
                download(Release("v3.0", "GitHub"), "test.zip", self.folder, threading.Event(), Mock())
        text = self.path.read_text(encoding="utf-8")
        for reason in ("新浪行情 · 代理请求失败", "新浪历史行情 · 读取超时", "新浪财务资料 · 连接超时",
                       "腾讯内外盘 · 安全连接失败", "代码列表下载 · 连接失败", "HTTP 503",
                       "GitHub 更新检查 · 读取超时", "GitHub 更新清单 · 请求超时", "Gitee 更新清单 · 请求超时"):
            self.assertIn(reason, text)
        for sensitive in ("https://", "example.invalid", "secret", "token", "600519"):
            self.assertNotIn(sensitive, text)

    def test_caught_cache_errors_do_not_leak_paths_or_break_recovery(self):
        diagnostics.enable_diagnostics(self.folder)
        cache = BarCache(self.folder / "private")
        with patch.object(cache, "_remove_database", side_effect=PermissionError(str(cache.directory))):
            self.assertFalse(cache.clear())
        self.assertTrue(cache.clear())
        text = self.path.read_text(encoding="utf-8")
        self.assertIn("PermissionError", text)
        self.assertIn("bar_cache.py", text)
        self.assertNotIn("private", text)

    def test_unwritable_directory_leaves_default_hooks_untouched(self):
        self.logs.touch()
        diagnostics.enable_diagnostics(self.folder)
        diagnostics.log_error("测试错误")
        self.assertIs(sys.excepthook, self.original)
        self.fault.enable.assert_not_called()

    def test_clear_truncates_open_logs_removes_backups_and_keeps_logging(self):
        diagnostics.enable_diagnostics(self.folder)
        diagnostics.log_error("清理前错误")
        self.log.handlers[0].doRollover()
        diagnostics.log_error("另一个错误")
        crash = self.fault.enable.call_args.kwargs["file"]
        crash.write("old crash")
        crash.flush()
        (self.logs / "crash.log.1").write_bytes(b"previous crash")
        expected = sum(path.stat().st_size for path in self.logs.iterdir())
        (self.logs / "notes.txt").write_bytes(b"keep")
        (self.logs / "other.log").write_bytes(b"keep")
        (self.logs / "other.log.1").write_bytes(b"keep")
        self.assertEqual(diagnostics.log_size_bytes(self.folder), expected)
        self.assertTrue(diagnostics.clear_logs(self.folder))
        self.assertEqual(diagnostics.log_size_bytes(self.folder), 0)
        self.assertFalse((self.logs / "stockwidget.log.1").exists())
        self.assertFalse((self.logs / "crash.log.1").exists())
        self.assertTrue((self.logs / "notes.txt").exists())
        self.assertEqual((self.logs / "other.log").read_bytes(), b"keep")
        self.assertEqual((self.logs / "other.log.1").read_bytes(), b"keep")
        self.fault.disable.assert_not_called()
        crash.write("new crash")
        crash.flush()
        self.assertEqual((self.logs / "crash.log").read_bytes(), b"new crash")
        diagnostics.log_error("清理后错误")
        text = self.path.read_text(encoding="utf-8")
        self.assertIn("清理后错误", text)
        self.assertNotIn("另一个错误", text)

    def test_clear_does_not_follow_a_link_to_another_directory(self):
        other = self.folder / "other"
        other.mkdir()
        file = other / "stockwidget.log"
        file.write_bytes(b"unrelated")
        try:
            self.logs.symlink_to(other, target_is_directory=True)
        except OSError:
            self.skipTest("当前系统不允许创建目录链接")
        diagnostics.enable_diagnostics(self.folder)
        self.assertFalse(self.log.handlers)
        self.assertEqual(diagnostics.log_size_bytes(self.folder), 0)
        self.assertFalse(diagnostics.clear_logs(self.folder))
        self.assertEqual(file.read_bytes(), b"unrelated")
