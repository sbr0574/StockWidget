"""隔离进程级异常钩子，验证本地诊断不影响应用运行。"""

import logging
from pathlib import Path
import sys
import tempfile
import threading
from types import SimpleNamespace
import unittest
from unittest.mock import patch

from stockwidget import diagnostics


class DiagnosticsTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.log = logging.Logger("test")
        self.enterContext(patch.object(diagnostics, "events", self.log))
        self.enterContext(patch.object(sys, "platform", "win32"))
        self.enterContext(patch.object(sys, "getwindowsversion", return_value=SimpleNamespace(build=22631), create=True))
        self.original = self.enterContext(patch.object(sys, "excepthook"))
        self.thread_hook = self.enterContext(patch.object(threading, "excepthook"))
        self.fault = self.enterContext(patch.object(diagnostics, "faulthandler"))
        self.fault.is_enabled.return_value = False

    def tearDown(self):
        for handler in self.log.handlers:
            handler.close()
        if self.fault.enable.called:
            self.fault.enable.call_args.kwargs["file"].close()

    def test_logs_locations_and_chains_hooks_without_recording_exception_text(self):
        diagnostics.enable_windows_diagnostics(self.folder)
        diagnostics.enable_windows_diagnostics(self.folder)
        self.fault.enable.assert_called_once()
        self.assertFalse(self.fault.enable.call_args.kwargs["file"].closed)
        try:
            raise ValueError("sensitive URL")
        except ValueError as exc:
            sys.excepthook(*sys.exc_info())
            threading.excepthook(SimpleNamespace(exc_type=ValueError, exc_traceback=exc.__traceback__))
        self.original.assert_called_once()
        self.thread_hook.assert_called_once()
        text = (self.folder / "logs" / "stockwidget.log").read_text(encoding="utf-8")
        self.assertIn("PySide6", text)
        self.assertIn("test_diagnostics.py", text)
        self.assertEqual(text.count("ValueError"), 2)
        self.assertNotIn("sensitive URL", text)

    def test_unwritable_directory_leaves_default_hooks_untouched(self):
        (self.folder / "logs").touch()
        diagnostics.enable_windows_diagnostics(self.folder)
        self.assertIs(sys.excepthook, self.original)
        self.fault.enable.assert_not_called()
