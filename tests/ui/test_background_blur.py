"""跨平台背景模糊开关、整体不透明度锁定、鼠标穿透双向互斥与同步行为测试。"""

import sys
from unittest.mock import Mock, patch

from shiboken6 import delete

from stockwidget.core.view_options import ViewOptions
from stockwidget.data.bars import BarResult
from stockwidget.data.quotes import _new_entry
from stockwidget.platform import capabilities
from stockwidget.ui.menus import build_history_menu
from tests.data.test_bars import sample_bars
from tests.support import SettingsTestCase


def _menu_actions(menu):
    return {action.text(): action for action in menu.actions() if not action.isSeparator()}


class BackgroundBlurTests(SettingsTestCase):
    def test_blur_sync_locks_overall_opacity_and_preserves_saved_values(self):
        watchlist = {
            "sh600000": {"code": "600000", "market": "sh", "type": "沪", "name": "浦发银行", "checked": True},
        }
        quote = {
            "sh600000": _new_entry("浦发银行", 10.0, 9.9, 10.2, 10.3, 9.8,
                                   100000, 1000000, [1000] * 5, [10.1] * 5, [1000] * 5, [10.2] * 5,
                                   "2026-11-23", "14:45:04"),
        }
        with patch("stockwidget.ui.floating.widget.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.settings.dialog.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.menus.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.menus.macos_liquid_glass_supported", return_value=False), \
                patch("stockwidget.ui.floating.widget.apply_background_blur") as float_blur_call, \
                patch("stockwidget.ui.history.apply_background_blur") as chart_blur_call:
            dialog, window = self._make_dialog(watchlist=watchlist, opacity_pct=70, chart_sync_opacity=True, chart_enabled=True)
            window.history.cache.get = Mock(return_value=BarResult(sample_bars(), "sina"))
            window.quotes.accept_result((True, quote, None))
            window.show()
            window.history.open_row("float", 0)
            while window.history._busy:
                self.qt_app.processEvents()
            self.qt_app.processEvents()
            popup = window.history.dialog

            self.assertFalse(window.view_options.float_bg_blur)
            self.assertFalse(window.view_options.chart_bg_blur)
            self.assertTrue(dialog.ui.rb_float_bg_transparent.isChecked())
            self.assertTrue(dialog.ui.rb_chart_bg_transparent.isChecked())
            self.assertAlmostEqual(window.windowOpacity(), 0.70, delta=1 / 255)
            self.assertAlmostEqual(popup.windowOpacity(), 0.70, delta=1 / 255)
            self.assertTrue(dialog.ui.slider_all_alpha.isEnabled())
            self.assertFalse(dialog.ui.rb_chart_bg_transparent.isEnabled())
            self.assertFalse(dialog.ui.rb_chart_bg_blur.isEnabled())

            # Enabling main float blur locks both surfaces' overall opacity to 100% while synced.
            dialog.ui.rb_float_bg_blur.click()
            self.qt_app.processEvents()
            self.assertTrue(window.view_options.float_bg_blur)
            self.assertTrue(window.view_options.chart_bg_blur)
            self.assertTrue(dialog.ui.rb_chart_bg_blur.isChecked())
            self.assertFalse(dialog.ui.rb_chart_bg_blur.isEnabled())
            self.assertEqual(window.opacity_pct, 70)
            self.assertEqual(window.view_options.chart_opacity_pct, 70)
            self.assertEqual(window.windowOpacity(), 1.0)
            self.assertEqual(popup.windowOpacity(), 1.0)
            self.assertFalse(dialog.ui.slider_all_alpha.isEnabled())
            self.assertFalse(dialog.ui.slider_chart_all_alpha.isEnabled())
            self.assertTrue(float_blur_call.call_args.args[1])
            self.assertTrue(chart_blur_call.call_args.args[1])

            # Context menus offer "背景模糊" mutually exclusive with opacity presets; taskbar omits blur.
            float_menu = window.build_context_menu("float")
            taskbar_menu = window.build_context_menu("taskbar")
            chart_menu = build_history_menu(popup)
            try:
                float_opacity = _menu_actions(float_menu)["背景样式"]
                self.assertTrue(float_opacity.isEnabled())
                float_items = _menu_actions(float_opacity.menu())
                self.assertEqual(list(float_items), ["20%", "40%", "60%", "80%", "100%", "背景模糊"])
                self.assertTrue(float_items["背景模糊"].isChecked())
                self.assertFalse(any(float_items[f"{p}%"].isChecked() for p in (20, 40, 60, 80, 100)))

                taskbar_opacity = _menu_actions(taskbar_menu)["不透明度"]
                self.assertTrue(taskbar_opacity.isEnabled())
                self.assertNotIn("背景模糊", _menu_actions(taskbar_opacity.menu()))

                chart_opacity = _menu_actions(chart_menu)["背景样式"]
                self.assertTrue(chart_opacity.isEnabled())
                chart_items = _menu_actions(chart_opacity.menu())
                self.assertEqual(list(chart_items), ["同步主浮窗", "20%", "40%", "60%", "80%", "100%", "背景模糊"])
                self.assertTrue(chart_items["同步主浮窗"].isChecked())
            finally:
                for menu in (float_menu, taskbar_menu, chart_menu):
                    delete(menu)

            # Turning off sync keeps chart's synced blur state and lets both controls work independently.
            dialog.ui.cb_chart_sync_opacity.click()
            self.qt_app.processEvents()
            self.assertTrue(window.view_options.chart_bg_blur)
            self.assertTrue(dialog.ui.rb_chart_bg_transparent.isEnabled())
            self.assertTrue(dialog.ui.rb_chart_bg_blur.isEnabled())
            self.assertFalse(dialog.ui.slider_chart_all_alpha.isEnabled())

            # Selecting an opacity preset in float context menu turns off float blur and applies opacity.
            float_menu2 = window.build_context_menu("float")
            try:
                _menu_actions(_menu_actions(float_menu2)["背景样式"].menu())["60%"].trigger()
            finally:
                delete(float_menu2)
            self.qt_app.processEvents()
            self.assertFalse(window.view_options.float_bg_blur)
            self.assertTrue(dialog.ui.rb_float_bg_transparent.isChecked())
            self.assertEqual(window.opacity_pct, 60)
            self.assertAlmostEqual(window.windowOpacity(), 0.60, delta=1 / 255)
            self.assertTrue(dialog.ui.slider_all_alpha.isEnabled())
            self.assertTrue(window.view_options.chart_bg_blur)
            self.assertEqual(popup.windowOpacity(), 1.0)
            self.assertFalse(dialog.ui.slider_chart_all_alpha.isEnabled())

            # Chart menu shows "背景模糊" checked when unsynced; picking "80%" turns off chart blur.
            chart_menu2 = build_history_menu(popup)
            try:
                chart_items2 = _menu_actions(_menu_actions(chart_menu2)["背景样式"].menu())
                self.assertTrue(chart_items2["背景模糊"].isChecked())
                chart_items2["80%"].trigger()
            finally:
                delete(chart_menu2)
            self.qt_app.processEvents()
            self.assertFalse(window.view_options.chart_bg_blur)
            self.assertTrue(dialog.ui.rb_chart_bg_transparent.isChecked())
            self.assertEqual(window.view_options.chart_opacity_pct, 80)
            self.assertAlmostEqual(popup.windowOpacity(), 0.80, delta=1 / 255)
            self.assertTrue(dialog.ui.slider_chart_all_alpha.isEnabled())

            # Picking "背景模糊" in float & chart menus re-enables blur.
            float_menu3 = window.build_context_menu("float")
            chart_menu3 = build_history_menu(popup)
            try:
                _menu_actions(_menu_actions(float_menu3)["背景样式"].menu())["背景模糊"].trigger()
                _menu_actions(_menu_actions(chart_menu3)["背景样式"].menu())["背景模糊"].trigger()
            finally:
                delete(float_menu3)
                delete(chart_menu3)
            self.qt_app.processEvents()
            self.assertTrue(window.view_options.float_bg_blur)
            self.assertTrue(window.view_options.chart_bg_blur)
            self.assertEqual(window.view_options.float_blur_mode, "glass")
            self.assertEqual(window.view_options.chart_blur_mode, "glass")
            self.assertEqual(window.windowOpacity(), 1.0)
            self.assertEqual(popup.windowOpacity(), 1.0)

    def test_float_blur_and_click_through_are_mutually_exclusive_bidirectionally(self):
        with patch("stockwidget.ui.floating.widget.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.settings.dialog.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.menus.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.floating.widget.click_through_supported", return_value=True), \
                patch("stockwidget.ui.settings.dialog.click_through_supported", return_value=True):
            dialog, window = self._make_dialog(opacity_pct=60, click_through=True, chart_sync_opacity=True)
            self.assertTrue(window.click_through)
            self.assertFalse(window.view_options.float_bg_blur)

            # Enabling main float blur disables click-through.
            dialog.ui.rb_float_bg_blur.click()
            self.qt_app.processEvents()
            self.assertTrue(window.view_options.float_bg_blur)
            self.assertFalse(window.click_through)
            self.assertFalse(dialog.ui.cb_click_through.isChecked())
            self.assertTrue(dialog.ui.cb_click_through.isEnabled())
            self.assertEqual(window.windowOpacity(), 1.0)

            # Re-enabling click-through (e.g. via settings, menu, or hotkey) disables main float blur.
            window.toggle_click_through()
            self.qt_app.processEvents()
            self.assertTrue(window.click_through)
            self.assertTrue(dialog.ui.cb_click_through.isChecked())
            self.assertFalse(window.view_options.float_bg_blur)
            self.assertTrue(dialog.ui.rb_float_bg_transparent.isChecked())
            self.assertFalse(window.view_options.chart_bg_blur)
            self.assertAlmostEqual(window.windowOpacity(), 0.60, delta=1 / 255)
            self.assertTrue(dialog.ui.slider_all_alpha.isEnabled())

            # When chart style is unsynced, enabling click-through does not disable independent chart blur.
            dialog.ui.cb_chart_sync_opacity.click()
            dialog.ui.rb_chart_bg_blur.click()
            dialog.ui.rb_float_bg_blur.click()
            self.qt_app.processEvents()
            self.assertTrue(window.view_options.float_bg_blur)
            self.assertTrue(window.view_options.chart_bg_blur)
            dialog.ui.cb_click_through.click()
            self.qt_app.processEvents()
            self.assertTrue(window.click_through)
            self.assertFalse(window.view_options.float_bg_blur)
            self.assertTrue(window.view_options.chart_bg_blur)

            # Conflicting saved config resolves in favor of blur (disables click-through).
            _, conflict_window = self._make_dialog(float_bg_blur=True, click_through=True)
            self.assertTrue(conflict_window.view_options.float_bg_blur)
            self.assertFalse(conflict_window.click_through)

            # Reset appearance restores default blur/sync settings:
            # main float blur OFF, sync OFF, chart popup blur ON.
            dialog.ui.btn_reset_appearance.click()
            self.qt_app.processEvents()
            self.assertFalse(window.view_options.float_bg_blur)
            self.assertFalse(window.view_options.chart_sync_opacity)
            self.assertTrue(window.view_options.chart_bg_blur)

    def test_platform_blur_capabilities_and_disabled_tooltips(self):
        with patch("sys.platform", "win32"):
            self.assertTrue(capabilities.background_blur_supported())
        with patch("sys.platform", "darwin"), patch("stockwidget.platform.capabilities.is_cocoa", return_value=True):
            self.assertTrue(capabilities.background_blur_supported())
        with patch("sys.platform", "darwin"), patch("stockwidget.platform.capabilities.is_cocoa", return_value=False):
            self.assertFalse(capabilities.background_blur_supported())
        with patch("sys.platform", "linux"), patch("stockwidget.platform.capabilities.session_type", return_value="wayland"):
            self.assertFalse(capabilities.background_blur_supported())
            self.assertIn("Wayland", capabilities.background_blur_unsupported_tooltip())
            dialog, _ = self._make_dialog()
            self.assertTrue(dialog.ui.rb_float_bg_transparent.isEnabled())
            self.assertFalse(dialog.ui.rb_float_bg_blur.isEnabled())
            self.assertFalse(dialog.ui.rb_chart_bg_blur.isEnabled())
            self.assertIn("KDE", dialog.ui.rb_float_bg_blur.toolTip())
        with patch("sys.platform", "linux"), patch("stockwidget.platform.capabilities.session_type", return_value="x11"), \
                patch("stockwidget.platform.capabilities._x11_kwin_blur_supported", return_value=False):
            self.assertFalse(capabilities.background_blur_supported())
            self.assertIn("KDE", capabilities.background_blur_unsupported_tooltip())
            dialog, _ = self._make_dialog()
            self.assertFalse(dialog.ui.rb_float_bg_blur.isEnabled())
            self.assertFalse(dialog.ui.rb_chart_bg_blur.isEnabled())
        with patch("sys.platform", "linux"), patch("stockwidget.platform.capabilities.session_type", return_value="x11"), \
                patch("stockwidget.platform.capabilities._x11_kwin_blur_supported", return_value=True):
            self.assertTrue(capabilities.background_blur_supported())

    def test_view_options_blur_defaults_descriptions_and_windows_border_radius(self):
        defaults = ViewOptions.from_config({})
        self.assertFalse(defaults.float_bg_blur)
        self.assertFalse(defaults.chart_sync_opacity)
        self.assertTrue(defaults.chart_bg_blur)
        loaded = ViewOptions.from_config({"float_bg_blur": 1, "chart_sync_opacity": True, "chart_bg_blur": False})
        self.assertTrue(loaded.float_bg_blur)
        self.assertTrue(loaded.chart_sync_opacity)
        self.assertFalse(loaded.chart_bg_blur)
        with patch("stockwidget.ui.settings.dialog.macos_liquid_glass_supported", return_value=False):
            dialog, window = self._make_dialog()
            self.assertEqual(
                dialog.ui.float_bg_style_description.text(),
                "选择模糊时，浮窗整体不透明度不可调整，鼠标穿透功能将被关闭。",
            )
            self.assertEqual(
                dialog.ui.chart_bg_style_description.text(),
                "选择模糊时，图表浮窗整体不透明度不可调整。",
            )
        with patch("stockwidget.ui.settings.dialog.macos_liquid_glass_supported", return_value=True):
            dialog_glass, _ = self._make_dialog()
            self.assertEqual(
                dialog_glass.ui.float_bg_style_description.text(),
                "选择模糊或液态玻璃时，浮窗整体不透明度不可调整，鼠标穿透功能将被关闭。",
            )
            self.assertEqual(
                dialog_glass.ui.chart_bg_style_description.text(),
                "选择模糊或液态玻璃时，图表浮窗整体不透明度不可调整。",
            )
        if sys.platform == "win32":
            self.assertIn("border-radius: 5px;", window.panel.styleSheet())
            window.set_view_options(float_bg_blur=True)
            self.assertIn("border-radius: 0px;", window.panel.styleSheet())
            window.set_view_options(float_bg_blur=False)
            self.assertIn("border-radius: 5px;", window.panel.styleSheet())

    def test_macos_liquid_glass_capability_and_alpha_calibration(self):
        with patch("sys.platform", "win32"):
            self.assertEqual(capabilities.macos_major_version(), 0)
        with patch("sys.platform", "darwin"), patch("platform.mac_ver", return_value=("27.2.1", ("", "", ""), "arm64")):
            self.assertEqual(capabilities.macos_major_version(), 27)
        with patch("sys.platform", "darwin"), patch("platform.mac_ver", return_value=("15.4", ("", "", ""), "arm64")):
            self.assertEqual(capabilities.macos_major_version(), 15)
        with patch("stockwidget.platform.capabilities.is_cocoa", return_value=True), \
                patch("stockwidget.platform.capabilities.macos_major_version", return_value=26), \
                patch("stockwidget.platform.capabilities._has_ns_glass_effect_view", return_value=True):
            self.assertTrue(capabilities.macos_liquid_glass_supported())
            self.assertEqual(capabilities.effective_blur_bg_alpha(191, False), 191)
            self.assertEqual(capabilities.effective_blur_bg_alpha(191, True), round(191 * 0.26))
        with patch("stockwidget.platform.capabilities.is_cocoa", return_value=True), \
                patch("stockwidget.platform.capabilities.macos_major_version", return_value=15), \
                patch("stockwidget.platform.capabilities._has_ns_glass_effect_view", return_value=False):
            self.assertFalse(capabilities.macos_liquid_glass_supported())
            self.assertEqual(capabilities.effective_blur_bg_alpha(191, True), round(191 * 0.42))
        with patch("stockwidget.platform.capabilities.is_cocoa", return_value=False):
            self.assertEqual(capabilities.effective_blur_bg_alpha(191, True), 191)

    def test_macos_cocoa_blur_calibrates_painted_alpha_without_changing_saved_config(self):
        watchlist = {
            "sh600000": {"code": "600000", "market": "sh", "type": "沪", "name": "浦发银行", "checked": True},
        }
        quote = {
            "sh600000": _new_entry("浦发银行", 10.0, 9.9, 10.2, 10.3, 9.8,
                                   100000, 1000000, [1000] * 5, [10.1] * 5, [1000] * 5, [10.2] * 5,
                                   "2026-11-23", "14:45:04"),
        }
        with patch("stockwidget.platform.capabilities.is_cocoa", return_value=True), \
                patch("stockwidget.platform.capabilities.macos_major_version", return_value=27), \
                patch("stockwidget.platform.capabilities._has_ns_glass_effect_view", return_value=True), \
                patch("stockwidget.ui.floating.widget.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.floating.widget.macos_liquid_glass_supported", return_value=True), \
                patch("stockwidget.ui.history.macos_liquid_glass_supported", return_value=True), \
                patch("stockwidget.ui.floating.widget.apply_background_blur") as float_blur_call, \
                patch("stockwidget.ui.history.apply_background_blur") as chart_blur_call:
            _dialog, window = self._make_dialog(
                watchlist=watchlist, float_bg_blur=True, chart_bg_blur=True, chart_enabled=True,
            )
            window.history.cache.get = Mock(return_value=BarResult(sample_bars(), "sina"))
            window.quotes.accept_result((True, quote, None))
            window.show()
            window.history.open_row("float", 0)
            while window.history._busy:
                self.qt_app.processEvents()
            self.qt_app.processEvents()

            self.assertEqual(window.bg.alpha(), 191)
            self.assertEqual(window.bg_alpha_pct, 75)
            expected_alpha = round(191 * 0.26)
            self.assertIn(f"background: rgba(0,0,0,{expected_alpha});", window.panel.styleSheet())
            self.assertIn("border-radius: 8px;", window.panel.styleSheet())
            self.assertEqual(float_blur_call.call_args.kwargs["corner_radius"], 8)
            self.assertEqual(float_blur_call.call_args.kwargs["tint"], (0, 0, 0, 191))

            popup = window.history.dialog
            self.assertEqual(popup.palette().window().color().alpha(), expected_alpha)
            self.assertEqual(chart_blur_call.call_args.kwargs["corner_radius"], 12)
            self.assertEqual(chart_blur_call.call_args.kwargs["tint"], (0, 0, 0, 191))
            self.assertEqual(chart_blur_call.call_args.kwargs["material"], "glass")

    def test_macos_blur_material_selector_syncs_settings_menus_and_alpha(self):
        defaults = ViewOptions.from_config({})
        self.assertEqual(defaults.float_blur_mode, "glass")
        self.assertEqual(defaults.chart_blur_mode, "glass")
        invalid = ViewOptions.from_config({"float_blur_mode": "unknown", "chart_blur_mode": 123})
        self.assertEqual(invalid.float_blur_mode, "glass")
        self.assertEqual(invalid.chart_blur_mode, "glass")
        valid = ViewOptions.from_config({"float_blur_mode": "blur", "chart_blur_mode": "blur"})
        self.assertEqual(valid.float_blur_mode, "blur")
        self.assertEqual(valid.chart_blur_mode, "blur")

        watchlist = {
            "sh600000": {"code": "600000", "market": "sh", "type": "沪", "name": "浦发银行", "checked": True},
        }
        quote = {
            "sh600000": _new_entry("浦发银行", 10.0, 9.9, 10.2, 10.3, 9.8,
                                   100000, 1000000, [1000] * 5, [10.1] * 5, [1000] * 5, [10.2] * 5,
                                   "2026-11-23", "14:45:04"),
        }
        # Hidden on platforms without macOS 26+ Liquid Glass.
        with patch("stockwidget.ui.settings.dialog.macos_liquid_glass_supported", return_value=False), \
                patch("stockwidget.ui.menus.macos_liquid_glass_supported", return_value=False):
            dialog_hidden, window_hidden = self._make_dialog()
            self.assertTrue(dialog_hidden.ui.rb_float_bg_glass.isHidden())
            self.assertTrue(dialog_hidden.ui.rb_chart_bg_glass.isHidden())
            menu_hidden = window_hidden.build_context_menu("float")
            try:
                self.assertNotIn("背景材质", _menu_actions(menu_hidden))
                self.assertNotIn("液态玻璃", _menu_actions(_menu_actions(menu_hidden)["背景样式"].menu()))
            finally:
                delete(menu_hidden)

        with patch("stockwidget.platform.capabilities.is_cocoa", return_value=True), \
                patch("stockwidget.platform.capabilities.macos_major_version", return_value=27), \
                patch("stockwidget.platform.capabilities._has_ns_glass_effect_view", return_value=True), \
                patch("stockwidget.ui.floating.widget.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.floating.widget.macos_liquid_glass_supported", return_value=True), \
                patch("stockwidget.ui.history.macos_liquid_glass_supported", return_value=True), \
                patch("stockwidget.ui.settings.dialog.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.settings.dialog.macos_liquid_glass_supported", return_value=True), \
                patch("stockwidget.ui.menus.background_blur_supported", return_value=True), \
                patch("stockwidget.ui.menus.macos_liquid_glass_supported", return_value=True), \
                patch("stockwidget.ui.floating.widget.apply_background_blur") as float_blur_call, \
                patch("stockwidget.ui.history.apply_background_blur") as chart_blur_call:
            dialog, window = self._make_dialog(
                watchlist=watchlist,
                float_bg_blur=True,
                chart_sync_opacity=True,
                chart_enabled=True,
            )
            window.history.cache.get = Mock(return_value=BarResult(sample_bars(), "sina"))
            window.quotes.accept_result((True, quote, None))
            window.show()
            window.history.open_row("float", 0)
            while window.history._busy:
                self.qt_app.processEvents()
            self.qt_app.processEvents()
            popup = window.history.dialog

            self.assertFalse(dialog.ui.rb_float_bg_glass.isHidden())
            self.assertFalse(dialog.ui.rb_chart_bg_glass.isHidden())
            self.assertTrue(dialog.ui.rb_float_bg_glass.isChecked())
            self.assertTrue(dialog.ui.rb_chart_bg_glass.isChecked())
            self.assertTrue(dialog.ui.rb_float_bg_glass.isEnabled())
            self.assertFalse(dialog.ui.rb_chart_bg_glass.isEnabled())

            # Switching main float style to "blur" syncs chart when synced and adjusts alpha/radius.
            dialog.ui.rb_float_bg_blur.click()
            self.qt_app.processEvents()
            self.assertEqual(window.view_options.float_blur_mode, "blur")
            self.assertEqual(window.view_options.chart_blur_mode, "blur")
            self.assertTrue(dialog.ui.rb_chart_bg_blur.isChecked())
            expected_blur_alpha = round(191 * 0.42)
            self.assertIn(f"background: rgba(0,0,0,{expected_blur_alpha});", window.panel.styleSheet())
            self.assertIn("border-radius: 5px;", window.panel.styleSheet())
            self.assertEqual(float_blur_call.call_args.kwargs["material"], "blur")
            self.assertEqual(float_blur_call.call_args.kwargs["corner_radius"], 5)
            self.assertEqual(popup.palette().window().color().alpha(), expected_blur_alpha)
            self.assertEqual(chart_blur_call.call_args.kwargs["material"], "blur")
            self.assertEqual(chart_blur_call.call_args.kwargs["corner_radius"], 10)

            # 同一组中仅勾选当前生效的选项，图表同步时不重复勾选主浮窗的材质。
            float_menu = window.build_context_menu("float")
            chart_menu = build_history_menu(popup)
            try:
                self.assertNotIn("背景材质", _menu_actions(float_menu))
                self.assertNotIn("背景材质", _menu_actions(chart_menu))
                float_mat = _menu_actions(_menu_actions(float_menu)["背景样式"].menu())
                chart_mat = _menu_actions(_menu_actions(chart_menu)["背景样式"].menu())
                presets = ["20%", "40%", "60%", "80%", "100%", "液态玻璃", "背景模糊"]
                self.assertEqual(list(float_mat), presets)
                self.assertEqual(list(chart_mat), ["同步主浮窗", *presets])
                self.assertEqual([k for k, v in float_mat.items() if v.isChecked()], ["背景模糊"])
                self.assertEqual([k for k, v in chart_mat.items() if v.isChecked()], ["同步主浮窗"])
                float_mat["液态玻璃"].trigger()
                self.assertEqual(window.view_options.chart_blur_mode, "glass")
                chart_mat["背景模糊"].trigger()
                self.assertEqual([k for k, v in chart_mat.items() if v.isChecked()], ["背景模糊"])
            finally:
                delete(float_menu)
                delete(chart_menu)
            self.qt_app.processEvents()
            self.assertEqual(window.view_options.float_blur_mode, "glass")
            self.assertFalse(window.view_options.chart_sync_opacity)
            self.assertEqual(window.view_options.chart_blur_mode, "blur")
            self.assertTrue(dialog.ui.rb_chart_bg_glass.isEnabled())

            chart_menu = build_history_menu(popup)
            try:
                items = _menu_actions(_menu_actions(chart_menu)["背景样式"].menu())
                self.assertTrue(items["背景模糊"].isChecked())
                items["60%"].trigger()
                self.assertFalse(window.view_options.chart_bg_blur)
                self.assertEqual(window.view_options.chart_opacity_pct, 60)
                items["液态玻璃"].trigger()
                self.assertTrue(window.view_options.chart_bg_blur)
                self.assertEqual(window.view_options.chart_blur_mode, "glass")
                self.assertFalse(window.view_options.chart_sync_opacity)
                items["同步主浮窗"].trigger()
                self.assertTrue(window.view_options.chart_sync_opacity)
                self.assertEqual([k for k, v in items.items() if v.isChecked()], ["同步主浮窗"])
            finally:
                delete(chart_menu)

            float_menu = window.build_context_menu("float")
            try:
                items = _menu_actions(_menu_actions(float_menu)["背景样式"].menu())
                self.assertTrue(items["液态玻璃"].isChecked())
                items["背景模糊"].trigger()
                self.assertTrue(dialog.ui.rb_float_bg_blur.isChecked())
                self.assertTrue(dialog.ui.rb_chart_bg_blur.isChecked())
            finally:
                delete(float_menu)

            # Reset appearance restores float to transparent and chart to glass.
            dialog.ui.btn_reset_appearance.click()
            self.qt_app.processEvents()
            self.assertEqual(window.view_options.float_blur_mode, "glass")
            self.assertEqual(window.view_options.chart_blur_mode, "glass")
            self.assertTrue(dialog.ui.rb_float_bg_transparent.isChecked())
            self.assertTrue(dialog.ui.rb_chart_bg_glass.isChecked())
