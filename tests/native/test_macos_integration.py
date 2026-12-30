"""Opt-in Cocoa check of the actual NSWindow mouse-event state and restoration."""

import os
import sys
import unittest
from unittest.mock import Mock, patch

from PySide6.QtCore import QPoint
from shiboken6 import delete

from stockwidget.ui.floating.presenter import QuotePresenter
from stockwidget.ui.floating.widget import FloatLabel
from tests.support import QtTestCase


@unittest.skipUnless(sys.platform == "darwin" and os.environ.get("STOCKWIDGET_TEST_MACOS") == "1",
                     "Requires opt-in macOS Cocoa desktop session")
class CocoaClickThroughTests(QtTestCase):
    def test_native_mouse_transparency_survives_topmost_hide_and_restore(self):
        import ctypes
        import ctypes.util

        self.assertEqual(self.app.platformName(), "cocoa")
        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        send_pointer = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc))
        send_bool = ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc))

        def ignores_mouse(widget):
            native_window = send_pointer(int(widget.winId()), objc.sel_registerName(b"window"))
            self.assertTrue(native_window)
            return send_bool(native_window, objc.sel_registerName(b"ignoresMouseEvents"))

        with patch.object(QuotePresenter, "refresh"), \
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()):
            window = FloatLabel({}, {})
            try:
                window.move(self.app.primaryScreen().availableGeometry().topLeft() + QPoint(100, 100))
                window.show()
                self.app.processEvents()
                geometry = window.geometry()
                for enabled in (True, False, True):
                    window.set_click_through(enabled)
                    self.app.processEvents()
                    self.assertEqual(ignores_mouse(window), enabled)
                    for on_top in (False, True):
                        window.set_float_on_top(on_top)
                        self.app.processEvents()
                        self.assertEqual(ignores_mouse(window), enabled)
                        self.assertEqual(window.geometry(), geometry)
                    window.hide_widget()
                    window.set_float_on_top(False)
                    self.assertFalse(window.isVisible())
                    window.toggle_win()
                    self.app.processEvents()
                    self.assertEqual(ignores_mouse(window), enabled)
                    self.assertEqual(window.geometry(), geometry)
            finally:
                delete(window)
                self.app.processEvents()

    def test_floating_widget_clears_native_resizable_style_mask(self):
        import ctypes
        import ctypes.util

        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        send_ptr = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc))
        send_ulong = ctypes.CFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc))
        NSWindowStyleMaskResizable = 1 << 3

        def style_mask(widget):
            ns_win = send_ptr(int(widget.winId()), objc.sel_registerName(b"window"))
            self.assertTrue(ns_win)
            return send_ulong(ns_win, objc.sel_registerName(b"styleMask"))

        with patch.object(QuotePresenter, "refresh"), \
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()):
            window = FloatLabel({"float_bg_blur": True}, {})
            try:
                window.show()
                self.app.processEvents()
                self.assertEqual(style_mask(window) & NSWindowStyleMaskResizable, 0)
                self.assertEqual(window.minimumSize(), window.maximumSize())
                window.set_header_visible(True)
                self.app.processEvents()
                self.assertEqual(style_mask(window) & NSWindowStyleMaskResizable, 0)
                self.assertEqual(window.minimumSize(), window.size())
            finally:
                delete(window)
                self.app.processEvents()


@unittest.skipUnless(sys.platform == "darwin" and os.environ.get("STOCKWIDGET_TEST_MACOS") == "1",
                     "Requires opt-in macOS Cocoa desktop session")
class CocoaPopupCursorTests(QtTestCase):
    def test_popup_border_updates_nscursor_and_restores_arrow_on_child_or_leave(self):
        import ctypes
        import ctypes.util

        from PySide6.QtCore import QEvent, QPointF, Qt
        from PySide6.QtGui import QMouseEvent
        from PySide6.QtWidgets import QApplication

        from stockwidget.platform.window import _macos_cursor_bridge, set_macos_cursor
        from stockwidget.ui.history import HistoryDialog

        self.assertEqual(self.app.platformName(), "cocoa")
        bridge = _macos_cursor_bridge()
        self.assertIsNotNone(bridge)
        cursors, _, _ = bridge
        self.assertIn(Qt.ArrowCursor, cursors)
        self.assertIn(Qt.SizeHorCursor, cursors)

        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        objc.objc_getClass.argtypes = [ctypes.c_char_p]
        objc.objc_getClass.restype = ctypes.c_void_p
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        send_pointer = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc))

        class NSPoint(ctypes.Structure):
            _fields_ = [("x", ctypes.c_double), ("y", ctypes.c_double)]

        send_point = ctypes.CFUNCTYPE(NSPoint, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc))
        ns_cursor = objc.objc_getClass(b"NSCursor")

        def current_hotspot():
            cursor = send_pointer(ns_cursor, objc.sel_registerName(b"currentCursor"))
            point = send_point(cursor, objc.sel_registerName(b"hotSpot"))
            return point.x, point.y

        def hotspot(cursor):
            point = send_point(cursor, objc.sel_registerName(b"hotSpot"))
            return point.x, point.y

        dialog = HistoryDialog(None)
        dialog.resize(400, 300)
        try:
            dialog.show()
            self.app.processEvents()

            def move(widget, x, y):
                point = QPointF(x, y)
                QApplication.sendEvent(
                    widget, QMouseEvent(QEvent.MouseMove, point,
                                        QPointF(widget.mapToGlobal(point.toPoint())),
                                        Qt.NoButton, Qt.NoButton, Qt.NoModifier))

            self.addCleanup(set_macos_cursor, Qt.ArrowCursor)
            move(dialog, 2, dialog.height() // 2)
            self.assertEqual(dialog.cursor().shape(), Qt.SizeHorCursor)
            self.assertEqual(current_hotspot(), hotspot(cursors[Qt.SizeHorCursor]))

            move(dialog.chart, dialog.chart.width() // 2, dialog.chart.height() // 2)
            self.assertEqual(dialog.cursor().shape(), Qt.ArrowCursor)
            self.assertEqual(current_hotspot(), hotspot(cursors[Qt.ArrowCursor]))

            move(dialog, 2, dialog.height() // 2)
            QApplication.sendEvent(dialog, QEvent(QEvent.Leave))
            self.assertEqual(dialog.cursor().shape(), Qt.ArrowCursor)
            self.assertEqual(current_hotspot(), hotspot(cursors[Qt.ArrowCursor]))
        finally:
            dialog.close()
            delete(dialog)
            self.app.processEvents()


@unittest.skipUnless(sys.platform == "darwin" and os.environ.get("STOCKWIDGET_TEST_MACOS") == "1",
                     "Requires opt-in macOS Cocoa desktop session")
class CocoaBackgroundBlurTests(QtTestCase):
    @staticmethod
    def _glass_blur_radius(bridge, effect_ptr, key_name: bytes = b"inputBlurRadius"):
        import ctypes

        objc, sel, get_long = bridge["objc"], bridge["sel"], bridge["ulong"]
        utf8 = ctypes.CFUNCTYPE(ctypes.c_char_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc))
        idx_fn = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong)(
            ("objc_msgSend", objc)
        )

        def glass_filter_value(layer):
            if not layer:
                return None
            flts = bridge["ptr"](layer, sel(b"filters"))
            count = get_long(flts, sel(b"count")) if flts else 0
            for i in range(count):
                flt = idx_fn(flts, sel(b"objectAtIndex:"), i)
                name = bridge["ptr"](flt, sel(b"name"))
                if name and utf8(name, sel(b"UTF8String")).decode() == "glassBackground":
                    key = bridge["ptr_str"](bridge["cls"](b"NSString"), sel(b"stringWithUTF8String:"), key_name)
                    val = bridge["ptr_ptr"](flt, sel(b"valueForKey:"), key)
                    if val:
                        return utf8(bridge["ptr"](val, sel(b"description")), sel(b"UTF8String")).decode()
            subs = bridge["ptr"](layer, sel(b"sublayers"))
            if subs:
                for i in range(get_long(subs, sel(b"count"))):
                    res = glass_filter_value(idx_fn(subs, sel(b"objectAtIndex:"), i))
                    if res is not None:
                        return res
            return None

        return glass_filter_value(bridge["ptr"](effect_ptr, sel(b"layer")))

    def test_disabling_blur_removes_native_shadow_and_material(self):
        from stockwidget.platform.window import _MACOS_BLUR_VIEWS, _macos_blur_bridge
        from stockwidget.ui.history import HistoryDialog

        bridge = _macos_blur_bridge()
        sel = bridge["sel"]
        with patch.object(QuotePresenter, "refresh"), patch("stockwidget.ui.floating.widget.GlobalHotkeyManager"):
            window = FloatLabel({"float_bg_blur": False}, {})
            self.addCleanup(delete, window)
            chart = HistoryDialog(window)
            for widget in (window, chart):
                widget.show()
                for enabled in (False, True, False):
                    if widget is chart:
                        widget.set_background_blur(enabled)
                    else:
                        window.set_view_options(float_bg_blur=enabled)
                    self.app.processEvents()
                    native = bridge["ptr"](int(widget.winId()), sel(b"window"))
                    self.assertEqual(bridge["bool"](native, sel(b"hasShadow")), enabled)
                    self.assertEqual(widget in _MACOS_BLUR_VIEWS, enabled)

    def test_native_blur_uses_liquid_glass_on_macos_26_and_syncs_appearance_on_fallback(self):
        import ctypes
        import ctypes.util

        from stockwidget.platform.capabilities import macos_major_version
        from stockwidget.platform.window import _MACOS_BLUR_VIEWS, apply_background_blur

        self.assertEqual(self.app.platformName(), "cocoa")
        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        objc.object_getClassName.argtypes = [ctypes.c_void_p]
        objc.object_getClassName.restype = ctypes.c_char_p
        send_ptr = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc))
        send_utf8 = ctypes.CFUNCTYPE(ctypes.c_char_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc))

        def appearance_name(view_ptr):
            appearance = send_ptr(view_ptr, objc.sel_registerName(b"appearance"))
            self.assertTrue(appearance)
            ns_name = send_ptr(appearance, objc.sel_registerName(b"name"))
            return send_utf8(ns_name, objc.sel_registerName(b"UTF8String")).decode()

        with patch.object(QuotePresenter, "refresh"), \
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()):
            window = FloatLabel({"float_bg_blur": True}, {})
            try:
                window.show()
                self.app.processEvents()
                self.assertIn(window, _MACOS_BLUR_VIEWS)
                effect_ptr, kind = _MACOS_BLUR_VIEWS[window]
                if macos_major_version() >= 26:
                    self.assertEqual(kind, "glass")
                    self.assertIn("NSGlassEffectView", objc.object_getClassName(effect_ptr).decode())
                self.assertEqual(appearance_name(effect_ptr), "NSAppearanceNameDarkAqua")

                apply_background_blur(window, True, corner_radius=8, dark=False, tint=(240, 240, 240, 180))
                effect_ptr, _kind = _MACOS_BLUR_VIEWS[window]
                self.assertEqual(appearance_name(effect_ptr), "NSAppearanceNameAqua")

                with patch("stockwidget.platform.window.macos_liquid_glass_supported", return_value=False):
                    self.assertTrue(
                        apply_background_blur(window, True, corner_radius=5, dark=True, tint=(0, 0, 0, 191))
                    )
                    fallback_ptr, fallback_kind = _MACOS_BLUR_VIEWS[window]
                    self.assertEqual(fallback_kind, "vibrancy")
                    self.assertIn("NSVisualEffectView", objc.object_getClassName(fallback_ptr).decode())
                    self.assertEqual(appearance_name(fallback_ptr), "NSAppearanceNameDarkAqua")

                self.assertTrue(apply_background_blur(window, False))
                self.assertNotIn(window, _MACOS_BLUR_VIEWS)
            finally:
                delete(window)
                self.app.processEvents()

    def test_unfocused_liquid_glass_stays_active_and_material_switches_to_vibrancy(self):
        import ctypes
        from PySide6.QtCore import QEventLoop, QTimer
        from stockwidget.platform.capabilities import macos_liquid_glass_supported
        from stockwidget.platform.window import _MACOS_BLUR_VIEWS, _macos_blur_bridge

        if not macos_liquid_glass_supported():
            self.skipTest("Requires macOS 26+ NSGlassEffectView")

        bridge = _macos_blur_bridge()
        self.assertIsNotNone(bridge)
        objc = bridge["objc"]
        sel = bridge["sel"]
        get_bool = ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc))
        objc.object_getClassName.argtypes = [ctypes.c_void_p]
        objc.object_getClassName.restype = ctypes.c_char_p

        def wait_ms(ms):
            loop = QEventLoop()
            QTimer.singleShot(ms, loop.quit)
            loop.exec()

        with patch.object(QuotePresenter, "refresh"), \
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()):
            window = FloatLabel({"float_bg_blur": True, "float_blur_mode": "glass"}, {})
            try:
                window.show()
                wait_ms(80)
                ns_view = ctypes.c_void_p(int(window.winId()))
                ns_window = bridge["ptr"](ns_view, sel(b"window"))
                effect_ptr, kind = _MACOS_BLUR_VIEWS[window]
                self.assertEqual(kind, "glass")

                # AppKit 调整过活跃玻璃的参数（macOS 27.3 为 0.75）。
                # 以同一窗口真正处于焦点时的材质为基准，失焦不能改变它。
                bridge["void"](ns_window, sel(b"becomeKeyWindow"))
                wait_ms(80)
                self.assertTrue(get_bool(ns_window, sel(b"isKeyWindow")))
                active_radius = self._glass_blur_radius(bridge, effect_ptr)
                self.assertIsNotNone(active_radius)
                bridge["void"](ns_window, sel(b"resignKeyWindow"))
                wait_ms(120)
                self.assertFalse(get_bool(ns_window, sel(b"isKeyWindow")))
                self.assertTrue(get_bool(ns_window, sel(b"_hasActiveAppearance")))
                self.assertEqual(self._glass_blur_radius(bridge, effect_ptr), active_radius)

                # Switching material to "blur" mounts NSVisualEffectView and restores default non-key appearance.
                window.set_view_options(float_blur_mode="blur")
                wait_ms(60)
                blur_ptr, blur_kind = _MACOS_BLUR_VIEWS[window]
                self.assertEqual(blur_kind, "vibrancy")
                self.assertIn("NSVisualEffectView", objc.object_getClassName(blur_ptr).decode())
                self.assertFalse(get_bool(ns_window, sel(b"_hasActiveAppearance")))
            finally:
                delete(window)
                self.app.processEvents()

    def test_first_open_chart_blur_matches_superview_bounds_for_smaller_and_larger_saved_sizes(self):
        import ctypes
        import tempfile

        from stockwidget.platform.window import _MACOS_BLUR_VIEWS, _NSRect, _macos_blur_bridge
        from tests.support import CODES

        bridge = _macos_blur_bridge()
        self.assertIsNotNone(bridge)
        sel = bridge["sel"]
        get_rect = ctypes.CFUNCTYPE(_NSRect, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", bridge["objc"]))

        for saved_size in ([320, 230], [620, 430]):
            with self.subTest(saved_size=saved_size), tempfile.TemporaryDirectory() as tmp:
                cfg_dir = os.path.join(tmp, "StockWidget")
                with (
                    patch("stockwidget.core.config_store.config_paths", return_value=cfg_dir),
                    patch.object(QuotePresenter, "refresh"),
                    patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()),
                ):
                    cfg = {
                        "watchlist": {"sh600519": {"checked": True}},
                        "chart_bg_blur": True,
                        "chart_popup_size": list(saved_size),
                    }
                    window = FloatLabel(cfg, dict(CODES))
                    try:
                        window.show()
                        self.app.processEvents()
                        window.history._open(CODES["sh600519"])
                        for _ in range(4):
                            self.app.processEvents()
                        dialog = window.history.dialog
                        self.assertIsNotNone(dialog)
                        self.assertIn(dialog, _MACOS_BLUR_VIEWS)
                        effect_ptr = _MACOS_BLUR_VIEWS[dialog][0]
                        ns_view = ctypes.c_void_p(int(dialog.winId()))
                        superview = bridge["ptr"](ns_view, sel(b"superview"))
                        eff_frame = get_rect(effect_ptr, sel(b"frame"))
                        sv_bounds = get_rect(superview, sel(b"bounds"))
                        self.assertAlmostEqual(eff_frame.origin.x, 0.0, places=1)
                        self.assertAlmostEqual(eff_frame.origin.y, 0.0, places=1)
                        self.assertAlmostEqual(eff_frame.size.width, sv_bounds.size.width, places=1)
                        self.assertAlmostEqual(eff_frame.size.height, sv_bounds.size.height, places=1)
                        self.assertAlmostEqual(eff_frame.size.width, float(dialog.width()), places=1)
                        self.assertAlmostEqual(eff_frame.size.height, float(dialog.height()), places=1)
                        dialog.close()
                    finally:
                        delete(window)
                        self.app.processEvents()

    def test_settings_popups_mount_clipped_menu_material_and_reopen(self):
        from stockwidget.platform.capabilities import macos_liquid_glass_supported
        from stockwidget.platform.window import _MACOS_BLUR_VIEWS, _MACOS_GLASS_BACKDROPS, _macos_blur_bridge
        from stockwidget.ui.settings.dialog import SettingsDialog

        bridge = _macos_blur_bridge()
        sel = bridge["sel"]
        expected = "glass_menu" if macos_liquid_glass_supported() else "vibrancy_menu"
        with patch.object(QuotePresenter, "refresh"), patch("stockwidget.ui.floating.widget.GlobalHotkeyManager"), \
                patch.object(SettingsDialog, "_start_github_check"):
            window = FloatLabel({"float_blur_mode": "blur"}, {})
            self.addCleanup(delete, window)
            dialog = SettingsDialog(window)
            self.addCleanup(delete, dialog)
            dialog.show()
            # 命中测试使用 WindowServer 的全局坐标，避免默认居中时与系统弹窗重叠。
            self.app.processEvents()
            dialog.move(dialog.screen().availableGeometry().topLeft() + QPoint(20, 40))
            ui = dialog.ui
            for page, combo in ((ui.watchlist, None), (ui.data, ui.cmb_name_length), (ui.floating, ui.cmb_font)):
                ui.settings_pages.setCurrentWidget(page)
                self.app.processEvents()
                for mode in ("dark", "light"):
                    window.set_view_options(color_mode=mode)
                    if combo is None:
                        ui.btn_add.click()
                        popup = dialog.watchlist_editor.add_code_panel
                    else:
                        combo.showPopup()
                        popup = combo.view().window()
                    self.app.processEvents()
                    effect, kind = _MACOS_BLUR_VIEWS[popup]
                    native = bridge["ptr"](int(popup.winId()), sel(b"window"))
                    self.assertEqual(kind, expected)
                    self.assertFalse(bridge["bool"](native, sel(b"hasShadow")))
                    layer = bridge["ptr"](effect, sel(b"layer"))
                    if kind == "glass_menu":
                        self.assertIn(popup, _MACOS_GLASS_BACKDROPS)
                        glass_win = bridge["ptr"](effect, sel(b"window"))
                        self.assertEqual(bridge["ptr"](glass_win, sel(b"parentWindow")), native)
                        self.assertTrue(bridge["bool"](glass_win, sel(b"ignoresMouseEvents")))
                        self.assertFalse(bridge["bool"](glass_win, sel(b"hasShadow")))
                        self.assertFalse(bridge["bool"](layer, sel(b"masksToBounds")))
                    else:
                        self.assertTrue(bridge["bool"](layer, sel(b"masksToBounds")))
                    overlay = popup.grab().toImage()
                    self.assertEqual(overlay.pixelColor(0, 0).alpha(), 0)
                    self.assertEqual(overlay.pixelColor(overlay.width() // 2, 3).alpha(), 1 if kind == "glass_menu" else 0)
                    if kind == "glass_menu":
                        self.assertEqual(overlay.pixelColor(overlay.width() // 2, 0).alpha(), 0)
                        if combo is None:
                            import ctypes
                            from PySide6.QtCore import QEventLoop, QTimer
                            from stockwidget.platform.window import _NSPoint
                            win_at_pt = ctypes.CFUNCTYPE(
                                ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p, _NSPoint, ctypes.c_long
                            )(("objc_msgSend", bridge["objc"]))
                            wnum = bridge["long"](native, sel(b"windowNumber"))
                            # WindowServer 在弹窗显示动画和外观切换期间还可能命中父窗口。
                            # 等待命中稳定，背板和设置窗口都不能截获最终的点击。
                            consecutive = 0
                            for attempt in range(20):
                                loop = QEventLoop()
                                QTimer.singleShot(80 if attempt == 0 else 20, loop.quit)
                                loop.exec()
                                frame = bridge["rect"](native, sel(b"frame"))
                                mid_pt = _NSPoint(frame.origin.x + frame.size.width / 2.0,
                                                  frame.origin.y + frame.size.height / 2.0)
                                hit_win = win_at_pt(bridge["cls"](b"NSWindow"),
                                                  sel(b"windowNumberAtPoint:belowWindowWithWindowNumber:"), mid_pt, 0)
                                consecutive = consecutive + 1 if hit_win == wnum else 0
                                if consecutive == 3:
                                    break
                            self.assertEqual(consecutive, 3, (hit_win, wnum))
                    if combo is None:
                        popup.hide()
                    else:
                        combo.hidePopup()
                    self.app.processEvents()
                    if kind == "glass_menu":
                        self.assertIsNone(bridge["ptr"](glass_win, sel(b"parentWindow")))

    def test_settings_dialog_uses_full_size_content_view_without_top_titlebar_strip(self):
        from PySide6.QtCore import QPoint, Qt
        from stockwidget.platform.window import _macos_blur_bridge
        from stockwidget.ui.settings.dialog import SettingsDialog

        bridge = _macos_blur_bridge()
        self.assertIsNotNone(bridge)
        sel = bridge["sel"]
        with patch.object(QuotePresenter, "refresh"), patch("stockwidget.ui.floating.widget.GlobalHotkeyManager"), \
                patch.object(SettingsDialog, "_start_github_check"):
            window = FloatLabel({}, {})
            self.addCleanup(delete, window)
            dialog = SettingsDialog(window)
            self.addCleanup(delete, dialog)
            dialog.show()
            self.app.processEvents()

            self.assertEqual(dialog._titlebar_mode, "macos")
            self.assertTrue(bool(dialog.windowFlags() & Qt.WindowType.ExpandedClientAreaHint))
            self.assertTrue(bool(dialog.windowFlags() & Qt.WindowType.NoTitleBarBackgroundHint))
            self.assertEqual(dialog.ui.settings_sidebar.geometry().top(), 0)
            self.assertEqual(dialog.ui.settings_pages.geometry().top(), 0)
            self.assertGreaterEqual(dialog.ui.settings_sidebar_title.geometry().top(), 40)

            ns_win = bridge["ptr"](int(dialog.winId()), sel(b"window"))
            self.assertTrue(ns_win)
            self.assertTrue(bool(bridge["ulong"](ns_win, sel(b"styleMask")) & (1 << 15)))
            self.assertTrue(bridge["bool"](ns_win, sel(b"titlebarAppearsTransparent")))
            self.assertEqual(bridge["long"](ns_win, sel(b"titleVisibility")), 1)

            # Traffic light region & interactive header buttons are excluded from drag; empty header strip drags.
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
            self.app.processEvents()
            self.assertFalse(dialog._is_titlebar_drag_pos(QPoint(24, 16)))
            reset_center = dialog.ui.btn_reset_appearance.mapTo(dialog, dialog.ui.btn_reset_appearance.rect().center())
            self.assertFalse(dialog._is_titlebar_drag_pos(reset_center, dialog.ui.btn_reset_appearance))
            self.assertTrue(dialog._is_titlebar_drag_pos(QPoint(dialog.width() // 2, 14)))

            for mode in ("dark", "light"):
                window.set_view_options(color_mode=mode)
                self.app.processEvents()
                self.assertEqual(dialog.ui.settings_sidebar.geometry().top(), 0)

    def test_tray_repeatedly_opens_and_cancels_native_nsmenu(self):
        from PySide6.QtCore import QEventLoop, QTimer
        from PySide6.QtGui import QIcon
        from stockwidget.platform.macos_menu import NativeMacMenu
        from stockwidget.ui.menus import TrayIcon

        def wait_ms(ms):
            loop = QEventLoop()
            QTimer.singleShot(ms, loop.quit)
            loop.exec()

        with patch.object(QuotePresenter, "refresh"), patch("stockwidget.ui.floating.widget.GlobalHotkeyManager"):
            window = FloatLabel({}, {})
            self.addCleanup(delete, window)
            tray = TrayIcon(QIcon(), "Test", on_toggle=window.toggle_win,
                            on_open_settings=Mock(), on_quit=Mock(), source=window)
            self.addCleanup(delete, tray)
            menu = tray._menu
            self.addCleanup(delete, menu)

            for mode, reason in (("dark", TrayIcon.Trigger), ("light", TrayIcon.Context), ("system", TrayIcon.Trigger)):
                window.set_view_options(color_mode=mode)
                seen = []
                hidden = []
                conn = menu.aboutToHide.connect(lambda: hidden.append(True))
                try:
                    def _inspect_and_close(expected_mode=mode):
                        session = menu._native_session
                        seen.append((
                            menu.isVisible(),
                            isinstance(session, NativeMacMenu),
                            bool(session and session.ns_menu),
                            session.color_mode if session else None,
                        ))
                        menu.close()

                    QTimer.singleShot(120, _inspect_and_close)
                    tray.activated.emit(reason)
                    wait_ms(260)
                    self.assertEqual(seen, [(True, True, True, mode)])
                    self.assertEqual(hidden, [True])
                    self.assertFalse(menu.isVisible())
                    self.assertIsNone(menu._native_session)
                finally:
                    menu.aboutToHide.disconnect(conn)

    def test_quote_and_history_menus_build_and_run_native_nsmenu(self):
        from PySide6.QtCore import QEventLoop, QPoint, QTimer, Qt
        from PySide6.QtGui import QContextMenuEvent
        from stockwidget.platform.macos_menu import NativeMacMenu, _macos_menu_bridge
        from stockwidget.ui.history import HistoryDialog

        bridge = _macos_menu_bridge()
        self.assertIsNotNone(bridge)
        sel = bridge["sel"]

        def wait_ms(ms):
            loop = QEventLoop()
            QTimer.singleShot(ms, loop.quit)
            loop.exec()

        def ns_str_text(ns_obj):
            if not ns_obj:
                return ""
            raw = bridge["utf8"](ns_obj, sel(b"UTF8String"))
            return raw.decode("utf-8") if raw else ""

        def menu_items_by_title(ns_menu):
            count = bridge["long"](ns_menu, sel(b"numberOfItems"))
            items = {}
            for idx in range(count):
                item = bridge["ptr_long"](ns_menu, sel(b"itemAtIndex:"), idx)
                if bridge["bool"](item, sel(b"isSeparatorItem")):
                    continue
                title = ns_str_text(bridge["ptr"](item, sel(b"title")))
                items[title] = (idx, item)
            return items

        with patch.object(QuotePresenter, "refresh"), \
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()):
            quit_cb = Mock()
            window = FloatLabel(
                {
                    "visible_metrics": ["name", "price", "change_pct"],
                    "float_bg_blur": True,
                    "float_blur_mode": "blur",
                    "color_mode": "dark",
                    "unicolor": True,
                    "chart_popup_pinned": False,
                },
                {},
            )
            window._quit_cb = quit_cb
            window.quotes.set_sort("现价", Qt.SortOrder.DescendingOrder)
            self.addCleanup(delete, window)

            menu = window.build_context_menu("float")
            session = NativeMacMenu(menu, color_mode="dark")
            try:
                root = session.ns_menu
                self.assertTrue(root)
                self.assertFalse(bridge["bool"](root, sel(b"autoenablesItems")))
                root_items = menu_items_by_title(root)
                for title in ("显示指标", "排序", "显示表头", "统一颜色", "背景样式", "设置…", "隐藏", "退出"):
                    self.assertIn(title, root_items)

                # Checked & disabled states are preserved faithfully.
                self.assertEqual(bridge["long"](root_items["统一颜色"][1], sel(b"state")), 1)
                self.assertEqual(bridge["long"](root_items["显示表头"][1], sel(b"state")), 0)
                self.assertFalse(bridge["bool"](root_items["设置…"][1], sel(b"isEnabled")))

                # Destructive "退出" uses NSAttributedString with foreground color.
                quit_idx, quit_item = root_items["退出"]
                attr_title = bridge["ptr"](quit_item, sel(b"attributedTitle"))
                self.assertTrue(attr_title)
                self.assertEqual(ns_str_text(bridge["ptr"](attr_title, sel(b"string"))), "退出")

                # 3-level nested submenu: 排序 -> 现价 -> 升序 / 降序.
                sort_sub = bridge["ptr"](root_items["排序"][1], sel(b"submenu"))
                self.assertTrue(sort_sub)
                self.assertFalse(bridge["bool"](sort_sub, sel(b"autoenablesItems")))
                sort_items = menu_items_by_title(sort_sub)
                price_sub = bridge["ptr"](sort_items["现价"][1], sel(b"submenu"))
                self.assertTrue(price_sub)
                price_items = menu_items_by_title(price_sub)
                self.assertEqual(bridge["long"](price_items["降序"][1], sel(b"state")), 1)
                self.assertEqual(bridge["long"](price_items["升序"][1], sel(b"state")), 0)

                # Triggering a nested item dispatches to its QAction.
                bridge["void_long"](price_sub, sel(b"performActionForItemAtIndex:"), price_items["升序"][0])
                self.assertIsNotNone(session.selected_action)
                session.selected_action.trigger()
                self.assertEqual(window.quotes.sort_order, Qt.SortOrder.AscendingOrder)

                # Triggering an opacity QActionGroup item updates window opacity.
                opacity_sub = bridge["ptr"](root_items["背景样式"][1], sel(b"submenu"))
                self.assertTrue(opacity_sub)
                opacity_items = menu_items_by_title(opacity_sub)
                self.assertEqual(bridge["long"](opacity_items["背景模糊"][1], sel(b"state")), 1)
                bridge["void_long"](opacity_sub, sel(b"performActionForItemAtIndex:"), opacity_items["60%"][0])
                self.assertIsNotNone(session.selected_action)
                session.selected_action.trigger()
                self.assertEqual(window.opacity_pct, 60)
                self.assertFalse(window.view_options.float_bg_blur)

                # Triggering "退出" invokes quit callback.
                bridge["void_long"](root, sel(b"performActionForItemAtIndex:"), quit_idx)
                self.assertIsNotNone(session.selected_action)
                session.selected_action.trigger()
                quit_cb.assert_called_once_with()
            finally:
                session.close()
                delete(menu)

            # Live Cocoa exec() path (FloatLabel right-click) cancels cleanly via menu.close().
            exec_menu = window.build_context_menu("float")
            exec_seen = []
            try:
                def _verify_exec():
                    exec_seen.append((
                        exec_menu.isVisible(),
                        isinstance(exec_menu._native_session, NativeMacMenu),
                    ))
                    exec_menu.close()

                QTimer.singleShot(120, _verify_exec)
                exec_menu.exec(QPoint(360, 260))
                self.assertEqual(exec_seen, [(True, True)])
                self.assertFalse(exec_menu.isVisible())
                self.assertIsNone(exec_menu._native_session)
            finally:
                delete(exec_menu)

            # Live Cocoa popup() path on unpinned HistoryDialog keeps chart visible during and after menu.
            dialog = HistoryDialog(window)
            dialog.resize(380, 260)
            dialog.move(280, 220)
            try:
                dialog.show()
                wait_ms(80)
                history_seen = []

                def _verify_history_menu():
                    ctx = dialog._context_menu
                    history_seen.append((
                        dialog.isVisible(),
                        ctx is not None and ctx.isVisible(),
                        ctx is not None and isinstance(ctx._native_session, NativeMacMenu),
                    ))
                    if ctx is not None:
                        ctx.close()

                QTimer.singleShot(140, _verify_history_menu)
                ev = QContextMenuEvent(
                    QContextMenuEvent.Mouse,
                    QPoint(100, 100),
                    dialog.mapToGlobal(QPoint(100, 100)),
                )
                dialog.contextMenuEvent(ev)
                wait_ms(280)
                self.assertEqual(history_seen, [(True, True, True)])
                self.assertTrue(dialog.isVisible())
                self.assertIsNone(dialog._context_menu)
            finally:
                dialog.close()
                delete(dialog)
                self.app.processEvents()

    def test_real_right_click_native_nsmenu_keeps_chart_drag_close_and_float_click_responsive(self):
        import ctypes
        import time
        from datetime import datetime, timezone
        from PySide6.QtCore import QEventLoop, QPoint, Qt, QTimer
        from PySide6.QtWidgets import QApplication
        from stockwidget.data.bars import Bar, BarResult
        from stockwidget.platform.window import _NSPoint, _macos_blur_bridge
        from tests.support import CODES

        bridge = _macos_blur_bridge()
        self.assertIsNotNone(bridge)
        objc, sel = bridge["objc"], bridge["sel"]
        make_mouse_event = ctypes.CFUNCTYPE(
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_ulong,
            _NSPoint,
            ctypes.c_ulong,
            ctypes.c_double,
            ctypes.c_long,
            ctypes.c_void_p,
            ctypes.c_long,
            ctypes.c_long,
            ctypes.c_float,
        )(("objc_msgSend", objc))

        def wait_ms(ms):
            loop = QEventLoop()
            QTimer.singleShot(ms, loop.quit)
            loop.exec()

        def send_ns_mouse(widget, ev_type: int, local_qt_pt: QPoint, modifiers: int = 0, *, clicks=1):
            ns_view = ctypes.c_void_p(int(widget.winId()))
            ns_win = bridge["ptr"](ns_view, sel(b"window"))
            wnum = bridge["long"](ns_win, sel(b"windowNumber"))
            ev = make_mouse_event(
                bridge["cls"](b"NSEvent"),
                sel(
                    b"mouseEventWithType:location:modifierFlags:timestamp:"
                    b"windowNumber:context:eventNumber:clickCount:pressure:"
                ),
                ev_type,
                _NSPoint(float(local_qt_pt.x()), float(widget.height() - local_qt_pt.y())),
                modifiers,
                time.monotonic(),
                wnum,
                None,
                1,
                clicks,
                1.0,
            )
            bridge["void_ptr"](ns_win, sel(b"sendEvent:"), ev)

        with patch.object(QuotePresenter, "refresh"), \
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()):
            window = FloatLabel(
                {
                    "watchlist": {"sh600519": {"checked": True}},
                    "float_bg_blur": True,
                    "float_blur_mode": "glass",
                    "chart_bg_blur": True,
                    "chart_blur_mode": "glass",
                    "chart_details_enabled": True,
                    "chart_popup_pinned": True,
                },
                dict(CODES),
            )
            self.addCleanup(delete, window)
            window.quotes._last_keys = ["sh600519"]
            window.quotes._last_full_rows = [{"名称": "贵州茅台", "现价": "1500.00", "涨幅": "+1.00%"}]
            window.quotes._last_color_roles = [{"名称": "text", "现价": "up", "涨幅": "up"}]
            window.quotes._last_sort_values = [{"名称": "贵州茅台", "现价": 1500.0, "涨幅": 1.0}]
            window.quotes.project_rows(
                window.quotes._last_full_rows,
                window.quotes._last_color_roles,
                window.quotes._last_sort_values,
            )
            window._fit_to_contents()
            window.move(200, 200)
            window.show()
            wait_ms(80)

            bar = Bar("2026-09-30 09:31:00", 1500, 1510, 1490, 1500, 100)
            window.history.cache.clock = lambda: datetime(2026, 9, 30, 1, 31, tzinfo=timezone.utc)
            window.history.cache.get = Mock(
                side_effect=lambda instrument, view, **kwargs: BarResult((bar,)) if view == "five_day" else BarResult()
            )
            window.history._open(CODES["sh600519"])
            wait_ms(120)
            dialog = window.history.dialog
            self.assertIsNotNone(dialog)

            # HistoryDialog clears AppKit NSWindowStyleMaskResizable so OS edge handles do not hijack cursor/resize.
            dialog_win = bridge["ptr"](ctypes.c_void_p(int(dialog.winId())), sel(b"window"))
            self.assertEqual(bridge["ulong"](dialog_win, sel(b"styleMask")) & (1 << 3), 0)

            # Real NSEvent rightMouseDown -> NSMenu -> close must clear Qt/QNSView button state so drag & close work.
            QTimer.singleShot(120, lambda: dialog._context_menu.close() if dialog._context_menu else None)
            send_ns_mouse(dialog, 3, QPoint(120, 120))
            wait_ms(260)
            self.assertEqual(QApplication.mouseButtons(), Qt.MouseButton.NoButton)

            # After a drag, the release is still over the original control in the moved window.
            close_pt = dialog.close_button.mapTo(dialog, dialog.close_button.rect().center())
            axis = dialog.chart.mapTo(dialog, QPoint(10, round(dialog.chart._plot.center().y())))
            for start in (close_pt, axis):
                before_pos = dialog.pos()
                delta = QPoint(30, 15)
                finish = dialog.mapToGlobal(start + delta)
                send_ns_mouse(dialog, 1, start)
                send_ns_mouse(dialog, 6, start + delta)
                self.app.processEvents()
                send_ns_mouse(dialog, 2, dialog.mapFromGlobal(finish))
                wait_ms(60)
                self.assertTrue(dialog.isVisible())
                self.assertEqual(dialog.pos(), before_pos + delta)
                self.assertFalse(dialog.close_button.isDown())
                self.assertIsNone(dialog._gesture)

            before_pos = dialog.pos()
            plot = dialog.chart.mapTo(dialog, dialog.chart._plot.center().toPoint())
            send_ns_mouse(dialog, 1, plot)
            send_ns_mouse(dialog, 6, plot + QPoint(35, 25))
            self.app.processEvents()
            self.assertTrue(dialog.chart._tracking_price)
            self.assertIn("最新 1500.00", dialog.ui.chart_readout.text())
            dialog.chart.grab()
            badges = {key: text for key, _, text, *_ in dialog.chart._last_crosshair_badges}
            self.assertEqual(badges["time_bottom"], "09:31")
            send_ns_mouse(dialog, 2, plot + QPoint(35, 25))
            self.app.processEvents()
            self.assertFalse(dialog.chart._tracking_price)
            self.assertEqual(dialog.pos(), before_pos)

            title = dialog.title.mapTo(dialog, dialog.title.rect().center())
            send_ns_mouse(dialog, 1, title)
            send_ns_mouse(dialog, 6, title + QPoint(35, 25))
            send_ns_mouse(dialog, 2, title + QPoint(35, 25))
            wait_ms(60)
            self.assertNotEqual(dialog.pos(), before_pos)

            send_ns_mouse(dialog, 1, close_pt)
            send_ns_mouse(dialog, 2, close_pt)
            self.app.processEvents()  # Deliver the queued Cocoa events without waiting for a double click.
            self.assertFalse(dialog.isVisible())
            self.assertTrue(window.widget_visible)

            # Real rightMouseDown on FloatLabel (even when child QNSView `panel` is native!) must keep row clicks working.
            row_pt = window.table.viewport().mapTo(window, QPoint(20, 10))
            orig_build = window.build_context_menu

            def _wrapped_build(surface="float"):
                built = orig_build(surface)
                QTimer.singleShot(120, built.close)
                return built

            with patch.object(window, "build_context_menu", side_effect=_wrapped_build):
                send_ns_mouse(window, 3, row_pt)
                wait_ms(260)
            self.assertEqual(QApplication.mouseButtons(), Qt.MouseButton.NoButton)

            send_ns_mouse(window, 1, row_pt)
            send_ns_mouse(window, 2, row_pt)
            wait_ms(600)
            self.assertTrue(window.history.chart_visible)

            # Control + Left Click on HistoryDialog opens context menu without leaving a stuck drag gesture.
            QTimer.singleShot(120, lambda: dialog._context_menu.close() if dialog._context_menu else None)
            send_ns_mouse(dialog, 1, QPoint(120, 120), modifiers=1 << 18)
            wait_ms(260)
            self.assertIsNone(dialog._gesture)
            self.assertEqual(QApplication.mouseButtons(), Qt.MouseButton.NoButton)

            def double_click(control):
                point = control.mapTo(dialog, control.rect().center())
                for clicks in (1, 2):
                    if clicks == 2:
                        wait_ms(40)  # Qt distinguishes the two presses by their millisecond timestamps.
                    send_ns_mouse(dialog, 1, point, clicks=clicks)
                    send_ns_mouse(dialog, 2, point, clicks=clicks)
                    self.app.processEvents()

            double_click(dialog.view_buttons[dialog.view])
            self.assertTrue(dialog.isVisible())
            self.assertTrue(window.widget_visible)
            double_click(dialog.title)
            self.assertFalse(dialog.isVisible())
            self.assertFalse(window.widget_visible)

    def test_real_right_click_native_nsmenu_dismissed_while_dragging_keeps_float_draggable(self):
        import ctypes
        import time
        from PySide6.QtCore import QEventLoop, QPoint, Qt, QTimer
        from PySide6.QtWidgets import QApplication
        from stockwidget.platform.macos_menu import _collect_qnsviews, _macos_menu_bridge
        from stockwidget.platform.window import _NSPoint, _macos_blur_bridge
        from tests.support import CODES

        bridge = _macos_blur_bridge()
        menu_bridge = _macos_menu_bridge()
        self.assertIsNotNone(bridge)
        self.assertIsNotNone(menu_bridge)
        objc, sel = bridge["objc"], bridge["sel"]
        make_mouse_event = ctypes.CFUNCTYPE(
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_ulong,
            _NSPoint,
            ctypes.c_ulong,
            ctypes.c_double,
            ctypes.c_long,
            ctypes.c_void_p,
            ctypes.c_long,
            ctypes.c_long,
            ctypes.c_float,
        )(("objc_msgSend", objc))
        objc.class_getClassMethod.restype = ctypes.c_void_p
        objc.class_getClassMethod.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        objc.method_getImplementation.restype = ctypes.c_void_p
        objc.method_getImplementation.argtypes = [ctypes.c_void_p]
        objc.method_setImplementation.restype = ctypes.c_void_p
        objc.method_setImplementation.argtypes = [ctypes.c_void_p, ctypes.c_void_p]

        def wait_ms(ms):
            loop = QEventLoop()
            QTimer.singleShot(ms, loop.quit)
            loop.exec()

        def send_ns_mouse(widget, ev_type: int, local_qt_pt: QPoint, ev_num: int = 1):
            ns_view = ctypes.c_void_p(int(widget.winId()))
            ns_win = bridge["ptr"](ns_view, sel(b"window"))
            wnum = bridge["long"](ns_win, sel(b"windowNumber"))
            ev = make_mouse_event(
                bridge["cls"](b"NSEvent"),
                sel(
                    b"mouseEventWithType:location:modifierFlags:timestamp:"
                    b"windowNumber:context:eventNumber:clickCount:pressure:"
                ),
                ev_type,
                _NSPoint(float(local_qt_pt.x()), float(widget.height() - local_qt_pt.y())),
                0,
                time.monotonic(),
                wnum,
                None,
                ev_num,
                1,
                1.0,
            )
            bridge["void_ptr"](ns_win, sel(b"sendEvent:"), ev)

        ns_event_cls = bridge["cls"](b"NSEvent")
        pmb_method = objc.class_getClassMethod(ns_event_cls, sel(b"pressedMouseButtons"))
        orig_pmb_imp = objc.method_getImplementation(pmb_method)
        pmb_type = ctypes.CFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p, ctypes.c_void_p)
        orig_pmb_fn = pmb_type(orig_pmb_imp)
        sim_hw = [None]

        @pmb_type
        def hooked_pmb(cls_ptr, cmd_ptr):
            return sim_hw[0] if sim_hw[0] is not None else orig_pmb_fn(cls_ptr, cmd_ptr)

        objc.method_setImplementation(pmb_method, ctypes.cast(hooked_pmb, ctypes.c_void_p))
        try:
            with patch.object(QuotePresenter, "refresh"), \
                    patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()):
                window = FloatLabel(
                    {
                        "watchlist": {"sh600519": {"checked": True}},
                        "float_bg_blur": True,
                        "float_blur_mode": "glass",
                    },
                    dict(CODES),
                )
                self.addCleanup(delete, window)
                window.quotes._last_keys = ["sh600519"]
                window.quotes._last_full_rows = [{"名称": "贵州茅台", "现价": "1500.00", "涨幅": "+1.00%"}]
                window.quotes._last_color_roles = [{"名称": "text", "现价": "up", "涨幅": "up"}]
                window.quotes._last_sort_values = [{"名称": "贵州茅台", "现价": 1500.0, "涨幅": 1.0}]
                window.quotes.project_rows(
                    window.quotes._last_full_rows,
                    window.quotes._last_color_roles,
                    window.quotes._last_sort_values,
                )
                window._fit_to_contents()
                window.move(220, 220)
                window.show()
                wait_ms(80)

                # Opening HistoryDialog promotes FloatLabel's child `panel` to a native child QNSView.
                window.history._open(CODES["sh600519"])
                wait_ms(120)
                window.history.dialog.close()
                wait_ms(60)
                ns_win = bridge["ptr"](ctypes.c_void_p(int(window.winId())), sel(b"window"))
                root_view = bridge["ptr"](ns_win, sel(b"contentView"))
                qnsviews = _collect_qnsviews(
                    menu_bridge, root_view, sel(b"respondsToSelector:"), sel(b"resetMouseButtons")
                )
                self.assertGreaterEqual(len(qnsviews), 2)

                pt = window.table.viewport().mapTo(window, QPoint(20, 10))
                orig_build = window.build_context_menu

                # Dismiss NSMenu while LeftButton (hw=1) or RightButton (hw=2) is physically held.
                for idx, close_hw in enumerate((1, 2), start=1):
                    def _wrapped_build(surface="float", hw=close_hw):
                        built = orig_build(surface)

                        def _close():
                            sim_hw[0] = hw
                            built.close()

                        QTimer.singleShot(90, _close)
                        return built

                    sim_hw[0] = 2
                    with patch.object(window, "build_context_menu", side_effect=_wrapped_build):
                        send_ns_mouse(window, 3, pt, ev_num=10 * idx)
                        wait_ms(220)
                    self.assertEqual(QApplication.mouseButtons(), Qt.MouseButton.NoButton)

                    # Stray drag + up from the dismissing drag gesture must not corrupt subsequent drags.
                    sim_hw[0] = 1
                    send_ns_mouse(window, 6, pt + QPoint(24, 10), ev_num=10 * idx + 1)
                    wait_ms(10)
                    sim_hw[0] = 0
                    send_ns_mouse(window, 2, pt + QPoint(24, 10), ev_num=10 * idx + 1)
                    wait_ms(20)
                    self.assertEqual(QApplication.mouseButtons(), Qt.MouseButton.NoButton)

                    before_pos = window.pos()
                    sim_hw[0] = 1
                    send_ns_mouse(window, 1, pt, ev_num=10 * idx + 2)
                    wait_ms(10)
                    send_ns_mouse(window, 6, pt + QPoint(30, 12), ev_num=10 * idx + 2)
                    wait_ms(10)
                    sim_hw[0] = 0
                    send_ns_mouse(window, 2, pt + QPoint(30, 12), ev_num=10 * idx + 2)
                    wait_ms(30)
                    self.assertNotEqual(window.pos(), before_pos)
                    self.assertEqual(QApplication.mouseButtons(), Qt.MouseButton.NoButton)

                # Right-click arriving mid-drag cancels _drag_pos and keeps FloatLabel draggable after menu close.
                sim_hw[0] = 1
                send_ns_mouse(window, 1, pt, ev_num=90)
                wait_ms(20)
                self.assertIsNotNone(window._drag_pos)

                def _wrapped_build_mid_drag(surface="float"):
                    built = orig_build(surface)

                    def _close():
                        sim_hw[0] = 1
                        built.close()

                    QTimer.singleShot(90, _close)
                    return built

                sim_hw[0] = 3
                with patch.object(window, "build_context_menu", side_effect=_wrapped_build_mid_drag):
                    send_ns_mouse(window, 3, pt, ev_num=91)
                    wait_ms(220)
                self.assertIsNone(window._drag_pos)
                self.assertEqual(QApplication.mouseButtons(), Qt.MouseButton.NoButton)

                before_pos = window.pos()
                sim_hw[0] = 1
                send_ns_mouse(window, 1, pt, ev_num=92)
                wait_ms(10)
                send_ns_mouse(window, 6, pt + QPoint(28, 12), ev_num=92)
                wait_ms(10)
                sim_hw[0] = 0
                send_ns_mouse(window, 2, pt + QPoint(28, 12), ev_num=92)
                wait_ms(30)
                self.assertNotEqual(window.pos(), before_pos)
                self.assertEqual(QApplication.mouseButtons(), Qt.MouseButton.NoButton)
        finally:
            objc.method_setImplementation(pmb_method, orig_pmb_imp)

    def test_unfocused_history_dialog_retains_skylight_active_glass_and_shadow(self):
        import ctypes
        import tempfile
        from PySide6.QtCore import QEvent, QEventLoop, QTimer
        from stockwidget.platform.capabilities import macos_liquid_glass_supported
        from stockwidget.platform.window import _MACOS_BLUR_VIEWS, _macos_blur_bridge
        from tests.support import CODES

        if not macos_liquid_glass_supported():
            self.skipTest("Requires macOS 26+ NSGlassEffectView")

        bridge = _macos_blur_bridge()
        self.assertIsNotNone(bridge)
        objc = bridge["objc"]
        sel = bridge["sel"]
        get_bool = ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc))
        cgs_win_fn = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_uint32)(
            ("objc_msgSend", objc)
        )

        def wait_ms(ms):
            loop = QEventLoop()
            QTimer.singleShot(ms, loop.quit)
            loop.exec()

        cgs_cls = bridge["cls"](b"NSCGSWindow")
        with tempfile.TemporaryDirectory() as tmp:
            cfg_dir = os.path.join(tmp, "StockWidget")
            with (
                patch("stockwidget.core.config_store.config_paths", return_value=cfg_dir),
                patch.object(QuotePresenter, "refresh"),
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()),
            ):
                cfg = {
                    "watchlist": {"sh600519": {"checked": True}},
                    "float_bg_blur": True,
                    "float_blur_mode": "glass",
                    "chart_bg_blur": True,
                    "chart_blur_mode": "glass",
                    "chart_popup_pinned": True,
                }
                window = FloatLabel(cfg, dict(CODES))
                try:
                    window.show()
                    wait_ms(60)
                    window.history._open(CODES["sh600519"])
                    wait_ms(100)
                    dialog = window.history.dialog
                    self.assertIsNotNone(dialog)
                    self.assertIn(dialog, _MACOS_BLUR_VIEWS)
                    effect_ptr, kind = _MACOS_BLUR_VIEWS[dialog]
                    ns_window = bridge["ptr"](int(dialog.winId()), sel(b"window"))
                    self.assertEqual(kind, "glass")
                    self.assertTrue(get_bool(ns_window, sel(b"hasShadow")))

                    bridge["void"](ns_window, sel(b"becomeKeyWindow"))
                    wait_ms(40)
                    self.assertTrue(get_bool(ns_window, sel(b"isKeyWindow")))
                    active_radius = self._glass_blur_radius(bridge, effect_ptr)
                    self.assertIsNotNone(active_radius)
                    bridge["void"](ns_window, sel(b"resignKeyWindow"))
                    window.activateWindow()
                    wait_ms(120)

                    self.assertFalse(get_bool(ns_window, sel(b"isKeyWindow")))
                    self.assertTrue(get_bool(ns_window, sel(b"_hasActiveAppearance")))
                    self.assertTrue(get_bool(ns_window, sel(b"hasKeyAppearance")))
                    wnum = bridge["ulong"](ns_window, sel(b"windowNumber"))
                    self.assertGreater(wnum, 0)
                    cgs_win = cgs_win_fn(cgs_cls, sel(b"windowWithWindowID:"), wnum)
                    self.assertTrue(cgs_win)
                    self.assertTrue(get_bool(cgs_win, sel(b"hasKeyAppearance")))
                    self.assertTrue(get_bool(cgs_win, sel(b"hasMainAppearance")))
                    self.assertEqual(self._glass_blur_radius(bridge, effect_ptr), active_radius)

                    # Switching chart material to "blur" releases active appearance in AppKit and SkyLight.
                    window.set_view_options(chart_blur_mode="blur")
                    wait_ms(60)
                    self.assertFalse(get_bool(ns_window, sel(b"_hasActiveAppearance")))
                    self.assertFalse(get_bool(cgs_win, sel(b"hasKeyAppearance")))

                    # Unpinned HistoryDialog still dismisses on ApplicationDeactivate.
                    window.set_view_options(chart_blur_mode="glass", chart_popup_pinned=False)
                    wait_ms(40)
                    self.assertTrue(dialog.isVisible())
                    self.app.sendEvent(dialog, QEvent(QEvent.Type.ApplicationDeactivate))
                    wait_ms(40)
                    self.assertFalse(dialog.isVisible())
                finally:
                    delete(window)
                    self.app.processEvents()

    def test_history_extended_details_and_crosshair_mount_native_glass_and_blur_overlay(self):
        import ctypes
        import tempfile
        from PySide6.QtCore import QEvent, QEventLoop, QPoint, QTimer
        from PySide6.QtTest import QTest
        from stockwidget.data.bars import Bar, BarResult
        from stockwidget.platform.capabilities import macos_liquid_glass_supported
        from stockwidget.platform.window import _macos_blur_bridge
        from tests.support import CODES

        bridge = _macos_blur_bridge()
        self.assertIsNotNone(bridge)
        objc = bridge["objc"]
        sel = bridge["sel"]
        objc.object_getClassName.argtypes = [ctypes.c_void_p]
        objc.object_getClassName.restype = ctypes.c_char_p

        def wait_ms(ms):
            loop = QEventLoop()
            QTimer.singleShot(ms, loop.quit)
            loop.exec()

        bars = tuple(
            Bar(f"2026-09-30 09:{31 + i:02d}:00", 10 + i * 0.1, 10.2 + i * 0.1, 9.9 + i * 0.1, 10.1 + i * 0.1, 100, 1000)
            for i in range(15)
        )
        with tempfile.TemporaryDirectory() as tmp:
            cfg_dir = os.path.join(tmp, "StockWidget")
            with (
                patch("stockwidget.core.config_store.config_paths", return_value=cfg_dir),
                patch.object(QuotePresenter, "refresh"),
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()),
            ):
                cfg = {
                    "watchlist": {"sh600519": {"checked": True}},
                    "chart_bg_blur": True,
                    "chart_blur_mode": "glass",
                    "chart_details_enabled": True,
                    "chart_popup_pinned": True,
                }
                window = FloatLabel(cfg, dict(CODES))
                try:
                    window.show()
                    wait_ms(50)
                    window.history._open(CODES["sh600519"])
                    wait_ms(80)
                    dialog = window.history.dialog
                    self.assertIsNotNone(dialog)
                    dialog.chart.set_data(bars, "intraday", CODES["sh600519"], reference_price=10.0)
                    wait_ms(40)
                    overlay = dialog._surface_overlay
                    self.assertTrue(overlay.active)

                    # Expand extended details: aligned to metrics_rect and mounted on native NSWindowAbove overlay.
                    dialog.set_extended_details_visible(True)
                    wait_ms(60)
                    self.assertTrue(dialog.extended_details.isVisible())
                    metrics_box = dialog.quote_header.metrics_rect()
                    self.assertEqual(dialog.extended_details.width(), round(metrics_box.width()))
                    self.assertEqual(
                        dialog.extended_details.x(),
                        dialog.quote_header.x() + round(metrics_box.left()),
                    )
                    self.assertTrue(overlay._attached)
                    self.assertIsNotNone(overlay._overlay_win)
                    dialog_ns = bridge["ptr"](int(dialog.winId()), sel(b"window"))
                    self.assertEqual(bridge["ptr"](overlay._overlay_win, sel(b"parentWindow")), dialog_ns)
                    self.assertTrue(bridge["bool"](overlay._overlay_win, sel(b"ignoresMouseEvents")))
                    details_slot = overlay._slots[("details", "extended")]
                    self.assertTrue(details_slot["visible"])
                    expected_cls = "NSGlassEffectView" if macos_liquid_glass_supported() else "NSVisualEffectView"
                    self.assertIn(expected_cls, objc.object_getClassName(details_slot["view"]).decode())
                    if macos_liquid_glass_supported():
                        self.assertTrue(bridge["bool"](overlay._overlay_win, sel(b"_hasActiveAppearance")))

                    # Hover inside chart: crosshair axis badges mount as native rounded overlay slots.
                    from PySide6.QtCore import QPointF, Qt
                    from PySide6.QtGui import QMouseEvent
                    from PySide6.QtWidgets import QApplication
                    hover_pt = QPointF(dialog.chart._plot.left() + 20.0, dialog.chart._plot.center().y())
                    move_event = QMouseEvent(
                        QEvent.Type.MouseMove,
                        hover_pt,
                        QPointF(dialog.chart.mapToGlobal(hover_pt.toPoint())),
                        Qt.MouseButton.NoButton,
                        Qt.MouseButton.NoButton,
                        Qt.KeyboardModifier.NoModifier,
                    )
                    QApplication.sendEvent(dialog.chart, move_event)
                    dialog.chart.repaint()
                    wait_ms(60)
                    visible_badges = [
                        slot for (grp, _k), slot in overlay._slots.items() if grp == "crosshair" and slot["visible"]
                    ]
                    self.assertGreaterEqual(len(visible_badges), 3)
                    self.assertIn(expected_cls, objc.object_getClassName(visible_badges[0]["view"]).decode())

                    # Switching chart material to "blur" switches both overlay details and badges to NSVisualEffectView.
                    window.set_view_options(chart_blur_mode="blur")
                    dialog.chart.repaint()
                    wait_ms(60)
                    self.assertEqual(overlay.kind, "blur")
                    self.assertIn(
                        "NSVisualEffectView",
                        objc.object_getClassName(overlay._slots[("details", "extended")]["view"]).decode(),
                    )
                    blur_badges = [
                        slot for (grp, _k), slot in overlay._slots.items() if grp == "crosshair" and slot["visible"]
                    ]
                    self.assertGreaterEqual(len(blur_badges), 3)
                    self.assertIn("NSVisualEffectView", objc.object_getClassName(blur_badges[0]["view"]).decode())

                    # Leaving chart and collapsing details detaches the overlay window cleanly.
                    QApplication.sendEvent(dialog.chart, QEvent(QEvent.Type.Leave))
                    dialog.set_extended_details_visible(False)
                    wait_ms(40)
                    self.assertFalse(overlay._attached)
                finally:
                    delete(window)
                    self.app.processEvents()

    def test_history_overlay_and_backdrop_stay_aligned_near_menu_bar(self):
        import tempfile
        from PySide6.QtCore import QEvent, QEventLoop, QPoint, QPointF, Qt, QTimer
        from PySide6.QtGui import QMouseEvent
        from PySide6.QtWidgets import QApplication
        from stockwidget.data.bars import Bar
        from stockwidget.platform.window import _MACOS_GLASS_BACKDROPS, _macos_blur_bridge
        from tests.support import CODES

        bridge = _macos_blur_bridge()
        self.assertIsNotNone(bridge)
        sel = bridge["sel"]

        def wait_ms(ms):
            loop = QEventLoop()
            QTimer.singleShot(ms, loop.quit)
            loop.exec()

        bars = tuple(
            Bar(f"2026-09-30 09:{31 + i:02d}:00", 10 + i * 0.1, 10.2 + i * 0.1, 9.9 + i * 0.1, 10.1 + i * 0.1, 100, 1000)
            for i in range(15)
        )
        screen = self.app.primaryScreen()
        avail = screen.availableGeometry()
        with tempfile.TemporaryDirectory() as tmp:
            cfg_dir = os.path.join(tmp, "StockWidget")
            with (
                patch("stockwidget.core.config_store.config_paths", return_value=cfg_dir),
                patch.object(QuotePresenter, "refresh"),
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()),
            ):
                window = FloatLabel(
                    {
                        "watchlist": {"sh600519": {"checked": True}},
                        "chart_bg_blur": True,
                        "chart_blur_mode": "glass",
                        "chart_details_enabled": True,
                        "chart_popup_pinned": True,
                    },
                    dict(CODES),
                )
                try:
                    window.show()
                    wait_ms(40)
                    window.history._open(CODES["sh600519"])
                    wait_ms(80)
                    dialog = window.history.dialog
                    self.assertIsNotNone(dialog)
                    dialog.chart.set_data(bars, "intraday", CODES["sh600519"], reference_price=10.0)
                    dialog.set_extended_details_visible(True)
                    wait_ms(50)
                    overlay = dialog._surface_overlay
                    self.assertTrue(overlay.active)
                    dialog_ns = bridge["ptr"](int(dialog.winId()), sel(b"window"))

                    def send_hover():
                        hover_pt = QPointF(dialog.chart._plot.left() + 24.0, dialog.chart._plot.center().y())
                        move_event = QMouseEvent(
                            QEvent.Type.MouseMove,
                            hover_pt,
                            QPointF(dialog.chart.mapToGlobal(hover_pt.toPoint())),
                            Qt.MouseButton.NoButton,
                            Qt.MouseButton.NoButton,
                            Qt.KeyboardModifier.NoModifier,
                        )
                        QApplication.sendEvent(dialog.chart, move_event)
                        dialog.chart.repaint()
                        wait_ms(50)

                    for mode in ("glass", "blur"):
                        window.set_view_options(chart_blur_mode=mode)
                        wait_ms(40)
                        for dy in (60, 10, 0, 60):
                            with self.subTest(mode=mode, dy=dy):
                                dialog.move(QPoint(avail.left() + 120, avail.top() + dy))
                                wait_ms(50)
                                send_hover()
                                host_frame = bridge["rect"](dialog_ns, sel(b"frame"))
                                overlay_frame = bridge["rect"](overlay._overlay_win, sel(b"frame"))
                                visible_slots = [
                                    (grp_key, slot)
                                    for grp_key, slot in overlay._slots.items()
                                    if slot["visible"] and slot["rect"] is not None
                                ]
                                self.assertGreaterEqual(len(visible_slots), 4)
                                host_h = float(dialog.height())
                                for grp_key, slot in visible_slots:
                                    srect = slot["rect"]
                                    sframe = bridge["rect"](slot["view"], sel(b"frame"))
                                    expected_x = host_frame.origin.x + float(srect.x())
                                    expected_y = host_frame.origin.y + host_h - float(srect.y()) - float(srect.height())
                                    actual_x = overlay_frame.origin.x + sframe.origin.x
                                    actual_y = overlay_frame.origin.y + sframe.origin.y
                                    self.assertAlmostEqual(actual_x, expected_x, delta=0.5, msg=f"{grp_key}")
                                    self.assertAlmostEqual(actual_y, expected_y, delta=0.5, msg=f"{grp_key}")
                                backdrop_entry = _MACOS_GLASS_BACKDROPS.get(dialog)
                                if backdrop_entry is not None:
                                    glass_win, event_filter, _teardown = backdrop_entry
                                    gframe = bridge["rect"](glass_win, sel(b"frame"))
                                    eframe = bridge["rect"](event_filter._effect, sel(b"frame"))
                                    self.assertAlmostEqual(gframe.origin.x + eframe.origin.x, host_frame.origin.x, delta=0.5)
                                    self.assertAlmostEqual(gframe.origin.y + eframe.origin.y, host_frame.origin.y, delta=0.5)
                finally:
                    delete(window)
                    self.app.processEvents()


@unittest.skipUnless(sys.platform == "darwin" and os.environ.get("STOCKWIDGET_TEST_MACOS") == "1",
                     "Requires opt-in macOS Cocoa desktop session")
class CocoaMenuBarTests(QtTestCase):
    def test_native_menubar_groups_icon_and_quotes_with_independent_input(self):
        import ctypes
        import tempfile
        from PySide6.QtCore import QEventLoop, QTimer
        from PySide6.QtGui import QIcon
        from PySide6.QtWidgets import QSystemTrayIcon
        from stockwidget.app import App, _tray_icon
        from stockwidget.platform.menubar import _AUTOSAVE_NAME, _NSPoint, _ns_string
        from stockwidget.ui.floating.menubar import MenuBarController

        self.assertEqual(self.app.platformName(), "cocoa")
        watchlist = {
            "sh600519": {"code": "600519", "market": "sh", "name": "贵州茅台", "type": "股", "checked": True},
            "sz000001": {"code": "000001", "market": "sz", "name": "平安银行", "type": "股", "checked": True},
            "hk00700": {"code": "00700", "market": "hk", "name": "腾讯控股", "type": "股", "checked": True},
        }
        codes = {key: {k: v for k, v in entry.items() if k != "checked"} for key, entry in watchlist.items()}

        def wait_ms(ms):
            loop = QEventLoop()
            QTimer.singleShot(ms, loop.quit)
            loop.exec()

        with tempfile.TemporaryDirectory() as tmp:
            cfg_dir = os.path.join(tmp, "StockWidget")
            with (
                patch("stockwidget.core.config_store.config_paths", return_value=cfg_dir),
                patch.object(QuotePresenter, "refresh"),
                patch("stockwidget.ui.floating.widget.GlobalHotkeyManager", return_value=Mock()),
            ):
                window = FloatLabel(
                    {
                        "watchlist": watchlist,
                        "menubar_enabled": True,
                        "display_mode": "menubar",
                        "menubar_max_items": 4,
                        "menubar_lines": 2,
                    },
                    codes,
                )
                tray = QSystemTrayIcon(_tray_icon("Light_Classic", QIcon()))
                controller = MenuBarController(window, Mock(), tray=tray)
                def wait_for_bar():
                    for _ in range(50):
                        if window.menubar_visible:
                            return
                        wait_ms(30)
                    self.fail(window.menubar_status)

                try:
                    window._clear_message()
                    rows = [
                        {"名称": "贵州茅台", "现价": "1520.00", "涨幅": "+1.25%"},
                        {"名称": "平安银行", "现价": "11.50", "涨幅": "-0.43%"},
                        {"名称": "腾讯控股", "现价": "380.20", "涨幅": "+0.80%"},
                    ]
                    roles = [
                        {"名称": "text", "现价": "up", "涨幅": "up"},
                        {"名称": "text", "现价": "down", "涨幅": "down"},
                        {"名称": "text", "现价": "up", "涨幅": "up"},
                    ]
                    window.quotes._last_keys = list(watchlist)
                    window.quotes._last_full_rows = rows
                    window.quotes._last_color_roles = roles
                    window.quotes._last_sort_values = [{} for _ in rows]
                    window.quotes.project_rows(rows, roles)
                    controller.apply_mode()
                    wait_for_bar()

                    self.assertTrue(window.menubar_visible)
                    self.assertIsNotNone(controller.native)
                    host = controller.native
                    item = host._item
                    self.assertTrue(item)
                    self.assertFalse(tray.isVisible())
                    self.assertEqual(set(host._views), {-1, 0, 1, 2})
                    self.assertIsInstance(host.is_dark_menubar(), bool)

                    bridge = host._bridge
                    sel = bridge["sel"]
                    ns_name = bridge["ptr"](item, sel(b"autosaveName"))
                    self.assertEqual(bridge["utf8"](ns_name, sel(b"UTF8String")).decode(), _AUTOSAVE_NAME)
                    wait_ms(80)
                    x = 0
                    for view in host._views.values():
                        self.assertEqual(bridge["ptr"](view, sel(b"superview")), host._button)
                        self.assertTrue(bridge["ptr"](view, sel(b"image")))
                        frame = bridge["rect"](view, sel(b"frame"))
                        self.assertAlmostEqual(frame.origin.x, x, delta=1)
                        x += frame.size.width
                    self.assertAlmostEqual(x, bridge["double"](item, sel(b"length")), delta=1)

                    owner = Mock(tray=tray, menubar=controller)
                    owner.find_icon = lambda key: App.find_icon(owner, key)
                    icons = set()
                    for choice in ("Light_Classic", "Dark_Focus", "Light_Glass"):
                        App.set_app_icon(owner, choice)
                        self.assertTrue(tray.icon().isMask())
                        self.assertEqual(host._item, item)
                        for index, view in host._views.items():
                            image = bridge["ptr"](view, sel(b"image"))
                            self.assertEqual(bridge["bool"](image, sel(b"isTemplate")), index == -1)
                        icons.add(host._last_frames[-1][4])
                    self.assertEqual(len(icons), 3)

                    defaults = bridge["ptr"](bridge["cls"](b"NSUserDefaults"), sel(b"standardUserDefaults"))
                    obj_for_key = ctypes.CFUNCTYPE(
                        ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p
                    )(("objc_msgSend", bridge["objc"]))
                    for key in ("NSStatusItem VisibleCC Item-0", "NSStatusItem Visible Item-0"):
                        self.assertIsNone(obj_for_key(defaults, sel(b"objectForKey:"), _ns_string(bridge, key)))

                    # 将原生事件送入状态窗口，验证真实命中测试和独立的点击目标。
                    import time
                    make_event = ctypes.CFUNCTYPE(
                        ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong, _NSPoint,
                        ctypes.c_ulong, ctypes.c_double, ctypes.c_long, ctypes.c_void_p, ctypes.c_long,
                        ctypes.c_long, ctypes.c_float,
                    )(("objc_msgSend", bridge["objc"]))
                    ns_window = bridge["ptr"](host._button, sel(b"window"))

                    def send(slot, kind, dy=0):
                        view = host._views[slot]
                        frame = bridge["rect"](view, sel(b"frame"))
                        local = _NSPoint(frame.size.width / 2, frame.size.height / 2 + dy)
                        point = bridge["window_point"](view, sel(b"convertPoint:toView:"), local, None)
                        event = make_event(
                            bridge["cls"](b"NSEvent"),
                            sel(b"mouseEventWithType:location:modifierFlags:timestamp:"
                                b"windowNumber:context:eventNumber:clickCount:pressure:"),
                            kind, point, 0, time.monotonic(), bridge["long"](ns_window, sel(b"windowNumber")),
                            None, 1, 1, 1.,
                        )
                        bridge["void_ptr"](ns_window, sel(b"sendEvent:"), event)
                        wait_ms(20)

                    tray.show_cocoa_menu = Mock()
                    with patch.object(window.history, "_start"):
                        # 点击合并在菜单栏的程序图标时在图标下方弹出菜单
                        send(-1, 1)
                        send(-1, 2)
                        self.assertEqual(tray.show_cocoa_menu.call_count, 1)
                        icon_anchor = tray.show_cocoa_menu.call_args[0][0]
                        self.assertGreater(icon_anchor.width(), 0)

                        # 固定图表面板时：点击个股显示在对应个股下方、点他股重定位、再点同股关闭
                        window.set_view_options(chart_popup_pinned=True, chart_popup_pos=[40, 40])
                        send(0, 1)
                        send(0, 2)
                        self.assertTrue(window.history.chart_visible)
                        self.assertEqual(window.history.instrument["code"], "600519")
                        x0 = window.history.dialog.x()
                        self.assertNotEqual(x0, 40)

                        send(1, 1)
                        send(1, 2)
                        self.assertTrue(window.history.chart_visible)
                        self.assertEqual(window.history.instrument["code"], "000001")
                        self.assertGreaterEqual(window.history.dialog.x(), x0)

                        send(1, 1)
                        send(1, 2)
                        self.assertFalse(window.history.chart_visible)

                        # 模拟 macOS 26+ 远程状态项事件始终落在居中子视图（slot 1）时，
                        # 按实时屏幕光标位置仍可准确命中左侧图标以及左/中/右全部 3 只个股。
                        primary_h = float(self.app.primaryScreen().geometry().height())
                        slot_centers = {}
                        for target_slot, view in host._views.items():
                            rect = host._view_anchor(view, ns_window, primary_h)
                            slot_centers[target_slot] = (rect[0] + rect[2] // 2, rect[1] + rect[3] // 2)

                        with patch.object(host, "cursor_pos", return_value=slot_centers[-1]):
                            send(1, 1)
                            self.assertEqual(tray.show_cocoa_menu.call_count, 2)
                        with patch.object(host, "cursor_pos", return_value=slot_centers[0]):
                            send(1, 1)
                            self.assertTrue(window.history.chart_visible)
                            self.assertEqual(window.history.instrument["code"], "600519")
                        with patch.object(host, "cursor_pos", return_value=slot_centers[2]):
                            send(1, 1)
                            self.assertTrue(window.history.chart_visible)
                            self.assertEqual(window.history.instrument["code"], "00700")
                        with patch.object(host, "cursor_pos", return_value=slot_centers[2]):
                            send(1, 1)
                            self.assertFalse(window.history.chart_visible)

                        window.set_view_options(chart_popup_pinned=False)
                        self.app.processEvents()

                    # 开启统一分隔线并增大间距后，状态项总宽增加、各子视图保持连续且图标仍为模板图
                    base_length = bridge["double"](item, sel(b"length"))
                    window.set_grid_visible(True)
                    window.set_view_options(menubar_item_spacing=14)
                    self.app.processEvents()
                    wait_ms(40)
                    spaced_length = bridge["double"](item, sel(b"length"))
                    self.assertGreater(spaced_length, base_length)
                    x = 0
                    for idx, view in host._views.items():
                        frame = bridge["rect"](view, sel(b"frame"))
                        self.assertAlmostEqual(frame.origin.x, x, delta=1)
                        x += frame.size.width
                        image = bridge["ptr"](view, sel(b"image"))
                        self.assertEqual(bridge["bool"](image, sel(b"isTemplate")), idx == -1)
                    self.assertAlmostEqual(x, spaced_length, delta=1)
                    window.set_grid_visible(False)
                    window.set_view_options(menubar_item_spacing=4)
                    self.app.processEvents()

                    # 切换单行排布、关闭菜单栏模式并确认拖动浮窗至顶部不会开启菜单栏模式
                    window.set_view_options(menubar_lines=1)
                    self.app.processEvents()
                    window.set_view_options(hide_tray_icon=True, menubar_max_items=2)
                    self.app.processEvents()
                    self.assertEqual(host._item, item)
                    self.assertEqual(set(host._views), {0, 1})
                    window.set_view_options(hide_tray_icon=False, menubar_enabled=False)
                    wait_ms(80)
                    self.assertIsNone(host._item)
                    self.assertGreater(tray.geometry().height(), 0)
                    self.assertTrue(window.isVisible())

                    # 验证常驻程序坞图标切换与 Dock 点击回调安装不与 QCocoaApplicationDelegate 冲突
                    from stockwidget.platform.window import install_macos_dock_reopen_handler, sync_macos_dock_icon
                    reopen_mock = Mock()
                    self.assertTrue(install_macos_dock_reopen_handler(reopen_mock))
                    sync_macos_dock_icon(True)
                    sync_macos_dock_icon(False)
                    self.app.processEvents()

                    # 拖动浮窗至屏幕顶部不再触发菜单栏模式
                    from PySide6.QtCore import QEvent, QPointF, Qt
                    from PySide6.QtGui import QMouseEvent

                    target = window.table.viewport()
                    screen = self.app.primaryScreen()
                    area = screen.availableGeometry()
                    window.move(area.topLeft() + QPoint(100, 120))
                    start = target.mapToGlobal(target.rect().bottomLeft() + QPoint(6, -3))
                    end = screen.geometry().topLeft() + QPoint(300, 3)
                    for kind, point, button, buttons in (
                        (QEvent.MouseButtonPress, start, Qt.LeftButton, Qt.LeftButton),
                        (QEvent.MouseMove, end, Qt.NoButton, Qt.LeftButton),
                        (QEvent.MouseButtonRelease, end, Qt.LeftButton, Qt.NoButton),
                    ):
                        event = QMouseEvent(kind, QPointF(target.mapFromGlobal(point)), QPointF(point),
                                            button, buttons, Qt.NoModifier)
                        self.app.sendEvent(target, event)
                        wait_ms(30)
                    self.assertFalse(window.view_options.menubar_enabled)
                    self.assertFalse(window.menubar_visible)
                    self.assertTrue(window.isVisible())
                    self.assertIsNone(host._item)
                finally:
                    if tray is not None:
                        tray.setVisible(False)
                        delete(tray)
                    native_bridge = controller.native._bridge if controller.native is not None else None
                    controller.close()
                    if native_bridge is not None:
                        sel = native_bridge["sel"]
                        defaults = native_bridge["ptr"](
                            native_bridge["cls"](b"NSUserDefaults"), sel(b"standardUserDefaults")
                        )
                        for prefix in ("NSStatusItem VisibleCC ", "NSStatusItem Visible ",
                                       "NSStatusItem Preferred Position "):
                            native_bridge["void_ptr"](
                                defaults, sel(b"removeObjectForKey:"),
                                _ns_string(native_bridge, f"{prefix}{_AUTOSAVE_NAME}"),
                            )
                    delete(controller)
                    delete(window)
                    self.app.processEvents()
