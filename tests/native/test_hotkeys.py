"""快捷键解析、保留组合及 X11 原生适配。"""

from unittest.mock import Mock, patch
import ctypes
import unittest

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QWidget
from shiboken6 import delete

from stockwidget.platform import window as click_through
from stockwidget.platform.hotkeys import (
    GlobalHotkeyManager,
    HotkeyResult,
    is_reserved,
    _parse_hotkey,
    _parse_hotkey_macos,
    MOD_NOREPEAT,
    _XErrorHandler,
    _XErrorEvent,
    _XEvent,
    X_KEY_PRESS,
    X11_CONTROL_MASK,
    X11_MOD1_MASK,
    X11_LOCK_MASK,
)

from tests.support import QtTestCase


class HotkeyReservationTests(QtTestCase):

    def test_bare_function_keys_register_without_modifiers_on_windows(self):
        manager = GlobalHotkeyManager()
        manager._filter = Mock()  # 只验证原生注册参数，不安装 Windows 事件过滤器。
        user32 = Mock()
        user32.RegisterHotKey.return_value = 1
        try:
            with patch("stockwidget.platform.hotkeys.ctypes.WinDLL", return_value=user32, create=True):
                for number in range(1, 13):
                    with self.subTest(number=number):
                        self.assertEqual(_parse_hotkey(f" f{number} "), (0, 0x6F + number))
                        self.assertTrue(manager._register_windows(f"F{number}", Mock()))
                        self.assertEqual(user32.RegisterHotKey.call_args.args[2:],
                                         (MOD_NOREPEAT, 0x6F + number))
        finally:
            delete(manager)

    def test_macos_requires_modifiers_for_every_function_key(self):
        manager = GlobalHotkeyManager()
        try:
            for number in range(1, 13):
                with self.subTest(number=number):
                    self.assertIsNone(_parse_hotkey_macos(f"F{number}"))
                    self.assertEqual(manager._register_macos(f"F{number}", Mock()).reason, "invalid")
                    self.assertIsNotNone(_parse_hotkey_macos(f"Ctrl+F{number}"))
        finally:
            delete(manager)

    def test_other_bare_keys_remain_invalid(self):
        for key in ("A", "1", "Space", "Tab", "Delete", "F0", "F13", "F01", "Ctrl", ""):
            with self.subTest(key=key):
                self.assertIsNone(_parse_hotkey(key))
                self.assertIsNone(_parse_hotkey_macos(key))

    def test_common_combinations_reach_each_platform_registration(self):
        combinations = (
            "Ctrl+C", "Ctrl+9", "Ctrl+Space", "Alt+F", "Alt+1",
            "Ctrl+Shift+F", "Ctrl+Shift+S", "Meta+G", "Win+Alt+G",
            "Ctrl+Alt+S", "Ctrl+Alt+U", "Ctrl+Alt+[", "Ctrl+Alt+]",
            "Ctrl+Alt+PgUp", "Ctrl+Alt+PgDown",
            "Alt+Tab", "Alt+F4", "Alt+Esc", "Alt+Space", "Ctrl+Esc",
            "Ctrl+Shift+Esc", "Ctrl+Alt+Shift+Delete",
        )
        for combo in ("Ctrl+Alt+S", "Ctrl+Alt+U", "Ctrl+Alt+[", "Ctrl+Alt+]",
                      "Ctrl+Alt+PgUp", "Ctrl+Alt+PgDown"):
            with self.subTest(parse_combo=combo):
                self.assertIsNotNone(_parse_hotkey(combo))
                self.assertIsNotNone(_parse_hotkey_macos(combo))
        manager = GlobalHotkeyManager()
        callback = Mock()
        try:
            for system, backend in (("win32", "_register_windows"),
                                    ("darwin", "_register_macos"), ("linux", "_register_x11")):
                with patch("stockwidget.platform.hotkeys.sys.platform", system), patch(
                    "stockwidget.platform.hotkeys.session_type", return_value="x11"
                ), patch.object(manager, backend, return_value=HotkeyResult(True)) as register:
                    for combination in combinations:
                        with self.subTest(system=system, combination=combination):
                            self.assertTrue(manager.register(combination, callback))
                            register.assert_called_with(combination, callback)
                    # 放行只代表允许尝试注册，实际占用仍保留原生接口的失败结果。
                    conflict = HotkeyResult(False, "conflict")
                    register.return_value = conflict
                    self.assertIs(manager.register("Ctrl+Shift+F", callback), conflict)
        finally:
            delete(manager)

    def test_secure_sequence_is_exact_and_windows_only(self):
        for system in ("win32", "linux", "darwin"):
            with patch("stockwidget.platform.hotkeys.sys.platform", system):
                for combination in ("Ctrl+Alt+Del", "Alt+Control+Delete", " ctrl + alt + DEL "):
                    with self.subTest(system=system, combination=combination):
                        self.assertEqual(is_reserved(combination), system == "win32")
                self.assertFalse(is_reserved("Ctrl+Alt+Shift+Delete"))
                self.assertFalse(is_reserved("Ctrl+Delete"))
                self.assertFalse(is_reserved(""))

    def test_windows_secure_sequence_does_not_reach_native_registration(self):
        manager = GlobalHotkeyManager()
        try:
            with patch("stockwidget.platform.hotkeys.sys.platform", "win32"), patch.object(
                manager, "_register_windows"
            ) as register:
                self.assertEqual(manager.register("Ctrl+Alt+Delete", Mock()).reason, "reserved")
                register.assert_not_called()
        finally:
            delete(manager)


class X11HotkeyTests(QtTestCase):

    def setUp(self):
        self.manager = GlobalHotkeyManager()
        self.lib = Mock()
        self.lib.XStringToKeysym.return_value = 102
        self.lib.XKeysymToKeycode.return_value = 41
        self.lib.XGrabKey.return_value = 1  # 不是冲突标志
        self.lib.XPending.return_value = 0
        self.previous_errors = []
        self.previous = _XErrorHandler(
            lambda display, event: self.previous_errors.append(event.contents.error_code) or 0)
        self.handler = ctypes.cast(self.previous, ctypes.c_void_p).value
        self.original_handler = self.handler

        def set_handler(value):
            old = self.handler
            self.handler = value.value if isinstance(value, ctypes.c_void_p) else value
            return old

        self.lib.XSetErrorHandler.side_effect = set_handler
        self.manager._x11_lib = self.lib
        self.manager._x11_display = 1234
        self.manager._x11_root = 1
        self.manager._x11_notifier = Mock()

    def tearDown(self):
        self.manager.deleteLater()
        self.app.processEvents()

    def _error(self, code, display=1234):
        event = _XErrorEvent()
        event.error_code = code
        event.request_code = 33
        _XErrorHandler(self.handler)(display, ctypes.byref(event))

    def test_nonzero_return_registers_and_duplicate_is_rejected(self):
        self.assertTrue(self.manager._register_x11("Ctrl+Alt+F", Mock()))
        self.assertEqual(self.lib.XGrabKey.call_count, 8)
        self.assertEqual(self.handler, self.original_handler)
        self.assertEqual(self.manager._register_x11("Alt+Ctrl+F", Mock()).reason, "conflict")
        self.assertEqual(self.lib.XGrabKey.call_count, 8)
        for combo, expected_sym in (
            ("Ctrl+Alt+[", b"bracketleft"),
            ("Ctrl+Alt+]", b"bracketright"),
            ("Ctrl+Alt+PgUp", b"Page_Up"),
            ("Ctrl+Alt+PgDown", b"Page_Down"),
        ):
            with self.subTest(x11_combo=combo):
                self.manager._unregister_all_x11()
                self.lib.XStringToKeysym.reset_mock()
                self.assertTrue(self.manager._register_x11(combo, Mock()))
                self.lib.XStringToKeysym.assert_called_once_with(expected_sym)

    def test_bare_function_keys_register_but_other_bare_keys_do_not(self):
        for number in range(1, 13):
            with self.subTest(number=number):
                self.lib.XGrabKey.reset_mock()
                self.assertTrue(self.manager._register_x11(f"F{number}", Mock()))
                self.assertEqual(self.lib.XGrabKey.call_count, 8)
                self.assertEqual(self.lib.XGrabKey.call_args_list[0].args[2], 0)
                self.manager._unregister_all_x11()
        for key in ("A", "1", "Space", "Delete", "F0", "F13", "F01", "Ctrl", ""):
            with self.subTest(key=key):
                self.lib.XGrabKey.reset_mock()
                self.assertEqual(self.manager._register_x11(key, Mock()).reason, "invalid")
                self.lib.XGrabKey.assert_not_called()

    def test_async_conflict_releases_partial_grabs_and_restores_handler(self):
        def sync(*_):
            if self.lib.XGrabKey.call_count and not self.lib.XUngrabKey.call_count:
                self._error(10)

        self.lib.XSync.side_effect = sync
        result = self.manager._register_x11("Ctrl+Alt+F", Mock())
        self.assertEqual(result.reason, "conflict")
        self.assertEqual(self.lib.XUngrabKey.call_count, 8)
        self.assertFalse(self.manager._x11_grabs)
        self.assertEqual(self.handler, self.original_handler)
        self.manager._x11_notifier.setEnabled.assert_not_called()

    def test_other_connection_errors_are_forwarded(self):
        def sync(*_):
            if self.lib.XGrabKey.call_count:
                self._error(3, display=5678)

        self.lib.XSync.side_effect = sync
        self.assertTrue(self.manager._register_x11("Ctrl+Alt+F", Mock()))
        self.assertEqual(self.previous_errors, [3])
        self.assertEqual(self.handler, self.original_handler)

    def test_xlib_queue_dispatches_keypress_and_ignores_release(self):
        callback = Mock()
        self.assertTrue(self.manager._register_x11("Ctrl+Alt+F", callback))
        self.lib.XPending.side_effect = [2, 1, 0]
        event_types = iter([X_KEY_PRESS, 3])

        def next_event(display, pointer):
            self.assertEqual(display, 1234)
            event = ctypes.cast(pointer, ctypes.POINTER(_XEvent)).contents
            event.xkey.type = next(event_types)
            event.xkey.keycode = 41
            event.xkey.state = X11_CONTROL_MASK | X11_MOD1_MASK | X11_LOCK_MASK

        self.lib.XNextEvent.side_effect = next_event
        self.manager._read_x11_events()
        callback.assert_called_once_with()
        self.lib.XPending.side_effect = None
        self.manager._unregister_all_x11()
        self.assertEqual(self.lib.XUngrabKey.call_count, 8)
        self.manager._x11_notifier.setEnabled.assert_called_with(False)


class QtClickThroughTests(QtTestCase):
    def test_input_transparency_roundtrips_without_changing_topmost(self):
        widget = QWidget()
        widget.setWindowFlag(Qt.WindowStaysOnTopHint, True)
        try:
            for platform in ("linux", "darwin"):
                with patch.object(click_through.sys, "platform", platform), \
                        patch.object(click_through, "is_x11", return_value=platform == "linux"), \
                        patch.object(click_through, "is_cocoa", return_value=platform == "darwin"):
                    for enabled in (False, True, False, True):
                        with self.subTest(platform=platform, enabled=enabled):
                            click_through.apply_click_through(widget, enabled)
                            flags = widget.windowHandle().flags()
                            self.assertEqual(bool(flags & Qt.WindowTransparentForInput), enabled)
                            self.assertTrue(flags & Qt.WindowStaysOnTopHint)
        finally:
            delete(widget)
