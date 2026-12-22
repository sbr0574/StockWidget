"""设置加载、主题、重置和同步组框的编辑状态。"""

from types import SimpleNamespace
from unittest.mock import Mock, patch
import os
import tempfile
import time

from PySide6.QtCore import QEvent, QPoint, QPointF, QSize, Qt
from PySide6.QtGui import QColor, QFont, QIcon, QPalette, QPixmap, QTextDocument, QKeySequence, QWheelEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QScrollArea, QGroupBox, QSlider, QWidget
from shiboken6 import delete

import resources.resources_rc  # noqa: F401

from stockwidget.core.view_options import APPEARANCE_OPTION_KEYS, CHART_SHORTCUT_DEFAULTS
from stockwidget.platform.hotkeys import HotkeyResult
from stockwidget.ui.controls.style import COLOR_SWATCH_SIZE, color_swatch_icon
from stockwidget.ui.floating.presenter import QuotePresenter
from stockwidget.ui.floating.widget import HOTKEY_DEFAULTS
from stockwidget.ui.settings.dialog import SettingsDialog

from tests.support import SettingsTestCase, SignalRecorder


class SettingsDialogTests(SettingsTestCase):
    def test_opacity_sliders_commit_on_release_and_keep_synced_values_when_separated(self):
        dialog, window = self._make_dialog(chart_sync_opacity=True, chart_bg_blur=False)
        chart_sliders = (dialog.ui.slider_chart_bg_alpha, dialog.ui.slider_chart_all_alpha)
        self.assertTrue(window.view_options.chart_sync_opacity)
        self.assertTrue(all(not slider.isHidden() and not slider.isEnabled() for slider in chart_sliders))
        self.assertEqual(tuple(slider.value() for slider in chart_sliders), (75, 90))
        dialog.ui.cb_chart_sync_opacity.click()
        self.assertTrue(all(slider.isEnabled() for slider in chart_sliders))
        controls = ((dialog.ui.slider_bg_alpha, 25, lambda: round(window.bg.alpha() / 2.55)),
                    (dialog.ui.slider_all_alpha, 65, lambda: window.opacity_pct),
                    (dialog.ui.slider_chart_bg_alpha, 35, lambda: window.view_options.chart_bg_alpha_pct),
                    (dialog.ui.slider_chart_all_alpha, 45, lambda: window.view_options.chart_opacity_pct))
        for slider, value, read_value in controls:
            before = window.current_config()
            slider.setSliderDown(True)
            slider.setSliderPosition(value)
            self.assertEqual(window.current_config(), before)
            slider.setSliderDown(False)
            self.assertEqual(read_value(), value)
        dialog.ui.cb_chart_sync_opacity.click()
        self.assertTrue(all(not slider.isHidden() and not slider.isEnabled() for slider in chart_sliders))
        self.assertEqual((window.view_options.chart_bg_alpha_pct, window.view_options.chart_opacity_pct), (25, 65))
        window.set_bg_alpha_percent(80)
        window.set_window_opacity_percent(60)
        self.assertEqual(tuple(slider.value() for slider in chart_sliders), (80, 60))
        self.assertEqual((dialog.ui.label_chart_bg_alpha.text(), dialog.ui.label_chart_all_alpha.text()),
                         ("80%", "60%"))
        config = window.current_config()
        self.assertEqual((config["chart_bg_alpha_pct"], config["chart_opacity_pct"]), (80, 60))
        dialog.ui.cb_chart_sync_opacity.click()
        self.assertEqual(tuple(slider.value() for slider in chart_sliders), (80, 60))
        window.set_bg_alpha_percent(20)
        window.set_window_opacity_percent(30)
        self.assertEqual(tuple(slider.value() for slider in chart_sliders), (80, 60))

    def test_taskbar_adjustments_do_not_restyle_pages_without_a_theme_change(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True)
        with patch.object(dialog, "_apply_theme_stylesheet", wraps=dialog._apply_theme_stylesheet) as restyle:
            for opacity in (90, 80, 70):
                dialog.taskbar_settings.style.opacity.setValue(opacity)
            dialog.taskbar_settings.rows.setValue(3)
            self.qt_app.processEvents()
            restyle.assert_not_called()
            self.assertEqual(window.view_options.taskbar_opacity_pct, 70)
            dialog.ui.rb_color_dark.click()
            self.assertEqual(restyle.call_count, 1)
            self.assertLess(dialog.palette().color(QPalette.Window).lightness(), 128)

    def test_taskbar_font_family_follows_main_with_independent_size(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True, taskbar_color="#123456",
                                           taskbar_opacity_pct=42, taskbar_auto_color=False)
        window.set_taskbar_geometry(88, 192)
        for size, family in ((7, "Arial"), (10, "Courier New")):
            dialog.ui.taskbar_font_size.setValue(size)
            dialog.ui.slider_font_size.setValue(10)
            window.set_font_family(family)
            for unicolor in (False, True):
                window.set_unicolor(unicolor)
                font, color, opacity, unified = window.get_taskbar_appearance()
                self.assertEqual((font.family(), font.pointSize()), (family, size))
                self.assertEqual((color.name(), opacity, unified), ("#123456", 42, unicolor))
        window.set_fg_color(QColor("orange"))
        window.set_window_opacity_percent(65)
        self.assertEqual(window.get_taskbar_appearance()[1].name(), "#123456")
        self.assertEqual(window.get_taskbar_appearance()[2], 42)

    def test_platform_settings_show_only_available_features(self):
        for platform, session, edge_enabled in (("win32", None, False), ("linux", "x11", True),
                                                ("linux", "wayland", False), ("darwin", None, True)):
            with self.subTest(platform=platform, session=session), patch("sys.platform", platform), \
                    patch("stockwidget.platform.capabilities.session_type", return_value=session):
                app = self._make_icon_app()
                dialog, _ = self._make_dialog(app=app)
                self.assertEqual(dialog.ui.settings_navigation.item(5).isHidden(), platform not in ("win32", "darwin"))
                self.assertEqual(dialog.ui.settings_navigation.item(5).text(), "菜单栏" if platform == "darwin" else "任务栏")
                self.assertEqual(dialog.ui.taskbar_settings.isHidden(), platform != "win32")
                self.assertEqual(dialog.ui.menubar_settings.isHidden(), platform != "darwin")
                self.assertEqual(dialog.ui.cb_hide_tray_icon_row.isHidden(), platform not in ("win32", "darwin"))
                self.assertEqual(dialog.ui.cb_hotkey_taskbar.isHidden(), platform not in ("win32", "darwin"))
                self.assertEqual(dialog.ui.cb_force_top_row.isHidden(), platform != "win32")
                self.assertEqual(dialog.ui.cb_boundary_check_row.isHidden(), platform != "win32")
                self.assertFalse(dialog.ui.gb_icon.isHidden())
                dialog.ui.btn_icon_dark.click()
                app.set_app_icon.assert_called_once_with("Dark_Glass")
                app.save_now.assert_called_once_with()
                self.assertEqual(dialog.ui.cb_edge_hide.isEnabled(), edge_enabled)
                if session == "wayland":
                    self.assertIn("Wayland", dialog.ui.cb_edge_hide.toolTip())

    def test_inline_metric_options_preserve_configuration_and_apply_to_both_surfaces(self):
        dialog, window = self._make_dialog(name_length=3, unit_mode="cn")
        self.assertEqual(dialog.ui.cmb_name_length.currentData(), 3)
        dialog.ui.cmb_name_length.setCurrentIndex(dialog.ui.cmb_name_length.findData(0))
        self.assertEqual(window.name_length, 0)
        self.assertTrue(dialog.ui.cmb_name_length.isEnabled())
        dialog.ui.cmb_name_length.setCurrentIndex(dialog.ui.cmb_name_length.findData(3))
        self.assertEqual(window.name_length, 3)
        for value in (0, -1, 1, 2, 3, 4):
            dialog.ui.cmb_name_length.setCurrentIndex(dialog.ui.cmb_name_length.findData(value))
            self.assertEqual(window.current_config()["name_length"], value)
        dialog.ui.cb_code_visible.click()
        dialog.ui.cb_type_visible.click()
        dialog.ui.cmb_unit_mode.setCurrentIndex(dialog.ui.cmb_unit_mode.findData("en"))
        self.assertEqual((window.code_visible, window.type_visible, window.unit_mode), (True, True, "en"))
        window.set_name_length(2)
        self.assertEqual(dialog.ui.cmb_name_length.currentData(), 2)
        self.assertEqual(window.current_config()["unit_mode"], "en")

    def test_wheel_scrolls_page_without_changing_slider_or_combo_values(self):
        dialog, _ = self._make_dialog(chart_enabled=True)
        dialog.show()
        for page, controls in ((dialog.ui.data, (dialog.ui.cmb_name_length, dialog.ui.cmb_unit_mode)),
                               (dialog.ui.floating, (dialog.ui.cmb_font, dialog.ui.slider_font_size))):
            dialog.ui.settings_pages.setCurrentWidget(page)
            scroll = page.findChild(QScrollArea)
            for control in controls:
                self.qt_app.processEvents()
                scroll.ensureWidgetVisible(control)
                self.qt_app.processEvents()
                value = control.value() if isinstance(control, QSlider) else control.currentText()
                point = control.rect().center()
                before = scroll.verticalScrollBar().value()
                upwards = before == scroll.verticalScrollBar().maximum()
                event = QWheelEvent(QPointF(point), QPointF(control.mapToGlobal(point)), QPoint(),
                                    QPoint(0, 120 if upwards else -120), Qt.NoButton, Qt.NoModifier, Qt.ScrollUpdate, False)
                QApplication.sendEvent(control, event)
                self.assertEqual(control.value() if isinstance(control, QSlider) else control.currentText(), value)
                if upwards:
                    self.assertLess(scroll.verticalScrollBar().value(), before)
                else:
                    self.assertGreater(scroll.verticalScrollBar().value(), before)

    def test_manual_color_mode_overrides_system_and_can_return_to_system(self):
        dialog, window = self._make_dialog()
        self.assertTrue(dialog.ui.rb_color_system.isChecked())
        for button, mode, dark in ((dialog.ui.rb_color_light, "light", False),
                                   (dialog.ui.rb_color_dark, "dark", True)):
            button.click()
            self.assertEqual(window.view_options.color_mode, mode)
            for widget in (dialog, dialog.ui.floating_content, dialog.ui.gb_fcn,
                           dialog.ui.cb_float_on_top_title, dialog.ui.rb_color_dark, dialog.ui.btn_check_update):
                with self.subTest(mode=mode, control=widget.objectName()):
                    self.assertEqual(widget.palette().color(QPalette.Window).lightness() < 128, dark)
                    self.assertEqual(widget.palette().color(QPalette.WindowText).lightness() > 128, dark)
        dialog.ui.rb_color_system.click()
        self.assertEqual(window.view_options.color_mode, "system")
        self.assertEqual(dialog.palette(), QApplication.palette())

    def test_wheel_over_hide_schedule_scrolls_the_page_and_schedule_has_no_tooltips(self):
        dialog, _ = self._make_dialog(hide_enabled=True, scheduled_hide_times=["15:00", "16:00"])
        ui = dialog.ui
        dialog.show()
        ui.settings_pages.setCurrentWidget(ui.general)
        time_edit, times = ui.hide_time_edit, ui.list_hide_times
        time_edit.setFocus()
        before = time_edit.time(), times.currentRow()
        scroll = ui.general_scroll.verticalScrollBar()
        for target in (time_edit, time_edit.lineEdit(), times.viewport()):
            ui.general_scroll.ensureWidgetVisible(target)
            self.qt_app.processEvents()
            position = target.rect().center()
            start = scroll.value()
            delta = 120 if start == scroll.maximum() else -120
            event = QWheelEvent(QPointF(position), QPointF(target.mapToGlobal(position)), QPoint(),
                                QPoint(0, delta), Qt.NoButton, Qt.NoModifier, Qt.ScrollUpdate, False)
            QApplication.sendEvent(target, event)
            self.assertNotEqual(scroll.value(), start)
            self.assertEqual((time_edit.time(), times.currentRow()), before)
        group = ui.gb_scheduled_hide
        self.assertFalse(any(control.toolTip() for control in (group, *group.findChildren(QWidget))))

    def test_hide_status_describes_the_active_conditions(self):
        dialog, window = self._make_dialog()
        cases = ((False, [], False, "程序未启用自动隐藏"),
                 (True, ["15:00", "16:00"], False, "程序将在15:00，16:00自动隐藏"),
                 (True, [], True, "程序将在无数据更新时自动隐藏"),
                 (True, ["15:00", "16:00"], True, "程序将在15:00，16:00及无数据更新时自动隐藏"))
        for enabled, times, automatic, text in cases:
            window.set_hide_options(hide_enabled=enabled, scheduled_hide_enabled=enabled,
                                    scheduled_hide_times=times, auto_hide_enabled=automatic)
            self.assertEqual(dialog.ui.label_hide_status.text(), text)

    def test_about_status_text_follows_light_and_dark_palettes(self):
        dialog, _ = self._make_dialog()
        original = self.qt_app.palette()
        try:
            for foreground, background in (("#eeeeee", "#222222"), ("#222222", "#eeeeee")):
                palette = QPalette(original)
                palette.setColor(QPalette.WindowText, QColor(foreground))
                palette.setColor(QPalette.Window, QColor(background))
                self.qt_app.setPalette(palette)
                self.qt_app.processEvents()
                dialog.refresh_about()
                dialog.refresh_data_state()
                for label in (dialog.ui.label_version_state, dialog.ui.label_data_state,
                              dialog.ui.label_about_info):
                    self.assertEqual(label.palette().color(QPalette.WindowText), QColor(foreground))
        finally:
            self.qt_app.setPalette(original)

    def _apply_desktop_font_to(self, *windows):
        # 用父窗口限定测试样式的范围，避免重设 QApplication 的全局样式。
        parent = QWidget()
        self.addCleanup(delete, parent)
        parent.setStyleSheet("QWidget { font-size: 20px; }")
        for window in windows:
            window.setParent(parent, window.windowFlags())

    def test_linux_fonts_override_desktop_styles_for_controls_and_rich_text(self):
        with patch("stockwidget.ui.settings.dialog.sys", SimpleNamespace(platform="linux")):
            dialog, _ = self._make_dialog({"sh600519": {"checked": True}})
            self._apply_desktop_font_to(dialog)
            dialog.show()
            self.qt_app.processEvents()
            editor = self._start_code_editor(dialog)
            controls = (
                dialog.ui.btn_add, dialog.ui.cb_auto_start, dialog.ui.sb_interval,
                dialog.ui.cmb_font, dialog.ui.keyseq_hide,
                dialog.ui.list_codes, dialog.ui.list_codes.horizontalHeader(),
                dialog.metric_pool.displayed_pool, editor,
                dialog.ui.cmb_name_length, dialog.ui.cb_code_visible,
                dialog.watchlist_editor.add_code_panel.search_input,
                dialog.watchlist_editor.add_code_panel.result_list,
                dialog.watchlist_editor.add_code_panel.next_button,
            )
            for _ in range(2):
                # 切换主题后，以及延迟创建的表格编辑器，也必须使用同一字号。
                dialog._apply_theme_stylesheet()
                self.qt_app.processEvents()
                for control in controls:
                    with self.subTest(control=control.objectName() or type(control).__name__):
                        self.assertEqual(control.font().pixelSize(), 12)
                for title in (dialog.ui.label_interval, dialog.ui.label_font, dialog.metric_pool.available_label):
                    self.assertEqual(title.font().pixelSize(), 13)
                    self.assertEqual(title.font().weight(), QFont.Weight.Normal)
                self.assertEqual(dialog.metric_pool.ui.available_description.font().pixelSize(), 12)
                for control in (dialog.ui.label_about_info, dialog.ui.label_version_state,
                                dialog.ui.label_data_state, dialog.ui.btn_open_cache_dir):
                    with self.subTest(about_control=control.objectName()):
                        self.assertEqual(control.font().pixelSize(), 12)

            # 先结束自选编辑，再切页，避免切页恰好触发临时行的提交和移除。
            QTest.keyClick(editor, Qt.Key_Escape)
            self.qt_app.processEvents()
            self.assertEqual(dialog.ui.list_codes.rowCount(), 1)
            label = dialog.ui.label_about_info
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.about)
            self.qt_app.processEvents()
            document = QTextDocument()
            document.setDefaultFont(label.font())
            document.setDocumentMargin(0)
            document.setHtml(label.text())
            document.setTextWidth(label.contentsRect().width())
            self.assertLessEqual(document.size().height(), label.height())
            self.assertTrue(dialog.ui.about.findChildren(QScrollArea))
            # 具有独立设计字号的图形按钮、空列表提示仍保留原样。
            self.assertEqual(dialog.ui.btn_icon_custom.font().pixelSize(), 22)
            self.assertEqual(dialog.watchlist_editor.empty_watchlist_hint.font().pixelSize(), 18)

    def test_linux_font_rules_do_not_override_other_platforms_or_float_window(self):
        for system in ("win32", "darwin", "linux"):
            with self.subTest(system=system), patch(
                "stockwidget.ui.settings.dialog.sys", SimpleNamespace(platform=system)
            ):
                dialog, window = self._make_dialog()
                self._apply_desktop_font_to(dialog, window)
                dialog.show()
                self.qt_app.processEvents()
                self.assertEqual(window.table.font().pixelSize(), 20)
                if system != "linux":
                    self.assertEqual(dialog.ui.btn_add.font().pixelSize(), 20)
                    self.assertEqual(dialog.ui.label_about_info.font().pixelSize(), 20)

    def test_shortcut_defaults_round_trip_and_reset(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog()
        self.assertEqual(window._hotkeys.register.call_count, 1)
        self.assertEqual(window._hotkeys.register.call_args.args[0], "Ctrl+Alt+F")
        self.assertTrue(dialog.ui.cb_hotkey_hide.isChecked())
        self.assertTrue(dialog.ui.keyseq_hide.isEnabled())
        self.assertEqual(len(dialog._hotkey_rows), 11)
        dialog.ui.cb_hotkey_hide.click()
        for index, (key, checkbox, editor) in enumerate(dialog._hotkey_rows[1:], start=1):
            self.assertFalse(checkbox.isChecked())
            self.assertFalse(editor.isEnabled())
            checkbox.click()
            editor.setKeySequence(QKeySequence(f"Ctrl+F{index}"))
            editor.editingFinished.emit()
        saved = window.current_config()
        restored_dialog, restored = self._make_dialog(**saved)
        self.assertFalse(restored_dialog.ui.cb_hotkey_hide.isChecked())
        for index, (key, checkbox, editor) in enumerate(restored_dialog._hotkey_rows[1:], start=1):
            self.assertTrue(checkbox.isChecked())
            self.assertEqual(editor.keySequence().toString(), f"Ctrl+F{index}")
            self.assertTrue(restored.hotkey_results[key])
        restored_dialog.ui.btn_reset_settings.click()
        self.assertEqual(list(restored.hotkey_results), ["hotkey"])
        self.assertTrue(restored_dialog.ui.cb_hotkey_hide.isChecked())
        self.assertFalse(restored_dialog.ui.cb_hotkey_market_overview.isChecked())
        self.assertFalse(restored_dialog.ui.cb_hotkey_chart_open.isChecked())
        self.assertEqual(restored_dialog.ui.keyseq_chart_open.keySequence().toString(), "Ctrl+Alt+K")
        self.assertEqual(restored_dialog.ui.keyseq_market_overview.keySequence().toString(), "Ctrl+Alt+M")
        self.assertEqual(restored_dialog.ui.keyseq_unicolor.keySequence().toString(), "Ctrl+Alt+U")
        self.assertEqual(restored_dialog.ui.keyseq_prev_page.keySequence().toString(), "Ctrl+Alt+[")
        self.assertEqual(restored_dialog.ui.keyseq_next_page.keySequence().toString(), "Ctrl+Alt+]")
        self.assertEqual(restored_dialog.ui.keyseq_settings.keySequence().toString(), "Ctrl+Alt+S")

    def test_settings_unicolor_and_paging_hotkeys_trigger_actions(self):
        self.enable_windows_taskbar()
        codes = {f"sh60000{i}": {"code": f"60000{i}", "market": "sh", "type": "沪", "name": f"股票{i}"}
                 for i in range(6)}
        watchlist = {key: {**value, "checked": True} for key, value in codes.items()}
        callbacks = {}

        def capture_register(sequence, callback):
            callbacks[sequence] = callback
            return HotkeyResult(True)

        dialog, window = self._make_dialog(
            watchlist=watchlist, codes=codes, unicolor=True,
            float_paging_enabled=True, float_max_rows=2, float_page_mode="manual",
            taskbar_enabled=False, taskbar_rows=2, taskbar_sync_paging=False, taskbar_page_mode="manual",
            hotkey_unicolor_enabled=True, hotkey_prev_page_enabled=True,
            hotkey_next_page_enabled=True, hotkey_settings_enabled=True,
        )
        window._hotkeys.register.side_effect = capture_register
        window._register_current()
        open_settings = Mock()
        window.set_open_settings_callback(open_settings)

        # Open settings hotkey calls callback even when widget is hidden.
        window.hide_widget()
        callbacks["Ctrl+Alt+S"]()
        open_settings.assert_called_once_with()

        # Unicolor hotkey toggles both window state and open settings checkbox.
        self.assertTrue(window.unicolor)
        self.assertTrue(dialog.ui.cb_unicolor.isChecked())
        callbacks["Ctrl+Alt+U"]()
        self.assertFalse(window.unicolor)
        self.assertFalse(dialog.ui.cb_unicolor.isChecked())
        callbacks["Ctrl+Alt+U"]()
        self.assertTrue(window.unicolor)
        self.assertTrue(dialog.ui.cb_unicolor.isChecked())

        # Populate 6 rows -> 3 pages (2 rows per page) so reproject() keeps all rows.
        full_rows = [{"名称": f"股票{i}"} for i in range(6)]
        roles = [{} for _ in range(6)]
        window.quotes._last_keys = list(codes)
        window.quotes._last_full_rows = full_rows
        window.quotes._last_color_roles = roles
        window.quotes.project_rows(full_rows, roles)

        # Hidden widget ignores page hotkeys.
        callbacks["Ctrl+Alt+]"]()
        self.assertEqual(window.quotes.float_page, 0)

        # Visible float pages forward and backward with wrap-around.
        window.set_widget_visible(True)
        self.qt_app.processEvents()
        callbacks["Ctrl+Alt+]"]()
        self.assertEqual(window.quotes.float_page, 1)
        callbacks["Ctrl+Alt+]"]()
        self.assertEqual(window.quotes.float_page, 2)
        callbacks["Ctrl+Alt+]"]()
        self.assertEqual(window.quotes.float_page, 0)
        callbacks["Ctrl+Alt+["]()
        self.assertEqual(window.quotes.float_page, 2)

        # Taskbar-only mode pages taskbar only; dual-open pages both surfaces independently.
        window.set_taskbar_visibility_provider(lambda: True)
        window.set_view_options(taskbar_enabled=True, taskbar_dual_open=False)
        window.hide()
        window.widget_visible = True
        self.assertEqual(window.quotes.taskbar_page, 0)
        callbacks["Ctrl+Alt+]"]()
        self.assertEqual(window.quotes.taskbar_page, 1)
        self.assertEqual(window.quotes.float_page, 2)

        window.set_view_options(taskbar_enabled=True, taskbar_dual_open=True)
        window.show()
        self.qt_app.processEvents()
        float_before, taskbar_before = window.quotes.float_page, window.quotes.taskbar_page
        callbacks["Ctrl+Alt+]"]()
        self.assertEqual(window.quotes.float_page, (float_before + 1) % 3)
        self.assertEqual(window.quotes.taskbar_page, (taskbar_before + 1) % 3)

        # Non-paging mode ("first") safely ignores page hotkeys.
        window.set_view_options(float_page_mode="first", taskbar_page_mode="first")
        callbacks["Ctrl+Alt+]"]()
        self.assertEqual((window.quotes.float_page, window.quotes.taskbar_page), (0, 0))

    def test_shortcut_rows_respect_session_and_windows_taskbar_capabilities(self):
        with patch("sys.platform", "linux"), patch("stockwidget.platform.capabilities.session_type", return_value="wayland"):
            dialog, window = self._make_dialog(hotkey_market_overview_enabled=True, hotkey_taskbar_enabled=True)
            self.assertTrue(dialog.ui.cb_hotkey_taskbar.isHidden())
            self.assertTrue(dialog.ui.keyseq_taskbar.isHidden())
            self.assertTrue(window.current_config()["hotkey_taskbar_enabled"])
            self.assertTrue(window.current_config()["hotkey_market_overview_enabled"])
            for key, checkbox, editor in dialog._hotkey_rows:
                self.assertFalse(checkbox.isEnabled())
                self.assertFalse(editor.isEnabled())
                self.assertTrue(checkbox.toolTip())
            for action, checkbox, editor in dialog._chart_shortcut_rows:
                self.assertTrue(checkbox.isEnabled())
                self.assertTrue(checkbox.isChecked())
                self.assertTrue(editor.isEnabled())
            window.reset_settings()
            self.assertEqual(window.hotkey_results["hotkey"].reason, "unsupported")
            window._hotkeys.register.assert_not_called()

    def test_chart_shortcut_defaults_conflicts_roundtrip_and_reset(self):
        dialog, window = self._make_dialog()
        self.assertEqual(len(dialog._chart_shortcut_rows), len(CHART_SHORTCUT_DEFAULTS))
        for action, checkbox, editor in dialog._chart_shortcut_rows:
            status = dialog._chart_shortcut_status[action]
            self.assertTrue(checkbox.isChecked())
            self.assertTrue(editor.isEnabled())
            self.assertEqual(editor.keySequence().toString(QKeySequence.PortableText), CHART_SHORTCUT_DEFAULTS[action])
            self.assertTrue(status.active)
            self.assertEqual(status.toolTip(), "已生效")
        # Duplicate enabled chart shortcut reports conflict on the later action without breaking the first.
        dialog.ui.keyseq_chart_shortcut_pin.setKeySequence(QKeySequence("V"))
        dialog.ui.keyseq_chart_shortcut_pin.editingFinished.emit()
        self.assertTrue(dialog._chart_shortcut_status["volume"].active)
        self.assertFalse(dialog._chart_shortcut_status["pin"].active)
        self.assertIn("占用", dialog._chart_shortcut_status["pin"].toolTip())
        # Disabling the earlier action clears the conflict on the later action.
        dialog.ui.cb_chart_shortcut_volume.click()
        self.assertFalse(dialog.ui.keyseq_chart_shortcut_volume.isEnabled())
        self.assertTrue(dialog._chart_shortcut_status["volume"].isHidden())
        self.assertTrue(dialog._chart_shortcut_status["pin"].active)
        # Empty sequence while checked reports invalid.
        dialog.ui.keyseq_chart_shortcut_close.clear()
        dialog.ui.keyseq_chart_shortcut_close.editingFinished.emit()
        self.assertFalse(dialog._chart_shortcut_status["close"].active)
        self.assertIn("有效", dialog._chart_shortcut_status["close"].toolTip())
        # Custom single-key and combo bindings persist across restart and restore on reset.
        dialog.ui.keyseq_chart_shortcut_details.setKeySequence(QKeySequence("Ctrl+D"))
        dialog.ui.keyseq_chart_shortcut_details.editingFinished.emit()
        saved = window.current_config()
        restored_dialog, restored = self._make_dialog(**saved)
        self.assertFalse(restored_dialog.ui.cb_chart_shortcut_volume.isChecked())
        self.assertEqual(restored_dialog.ui.keyseq_chart_shortcut_pin.keySequence().toString(), "V")
        self.assertEqual(restored_dialog.ui.keyseq_chart_shortcut_details.keySequence().toString(), "Ctrl+D")
        self.assertEqual(restored_dialog.ui.keyseq_chart_shortcut_close.keySequence().toString(), "")
        self.assertFalse(restored_dialog._chart_shortcut_status["close"].active)
        restored_dialog.ui.btn_reset_settings.click()
        for action, checkbox, editor in restored_dialog._chart_shortcut_rows:
            self.assertTrue(checkbox.isChecked())
            self.assertEqual(editor.keySequence().toString(QKeySequence.PortableText), CHART_SHORTCUT_DEFAULTS[action])
            self.assertTrue(restored_dialog._chart_shortcut_status[action].active)
        self.assertEqual(restored.view_options.chart_shortcuts, CHART_SHORTCUT_DEFAULTS)

    def test_reset_shortcuts_button_restores_global_and_chart_shortcuts_only(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(
            refresh_seconds=9,
            opacity_pct=55,
            fg="#123456",
            chart_details_enabled=True,
            hotkey="Ctrl+Shift+Z",
            hotkey_enabled=False,
            hotkey_settings="Ctrl+Shift+S",
            hotkey_settings_enabled=True,
            chart_shortcuts={"volume": "Ctrl+V", "pin": "Ctrl+V"},
            chart_shortcuts_enabled={"close": False},
        )
        self.assertFalse(dialog.ui.cb_hotkey_hide.isChecked())
        self.assertTrue(dialog.ui.cb_hotkey_settings.isChecked())
        self.assertFalse(dialog._chart_shortcut_status["pin"].active)
        self.assertFalse(dialog.ui.cb_chart_shortcut_close.isChecked())

        dialog.ui.btn_reset_shortcuts.click()
        self.qt_app.processEvents()

        # All global hotkeys and chart in-window shortcuts return to defaults.
        for key, checkbox, editor in dialog._hotkey_rows:
            self.assertEqual(checkbox.isChecked(), key == "hotkey")
            self.assertEqual(editor.keySequence().toString(QKeySequence.PortableText), HOTKEY_DEFAULTS[key])
            self.assertEqual(getattr(window, key), HOTKEY_DEFAULTS[key])
            self.assertEqual(getattr(window, key + "_enabled"), key == "hotkey")
        for action, checkbox, editor in dialog._chart_shortcut_rows:
            self.assertTrue(checkbox.isChecked())
            self.assertEqual(editor.keySequence().toString(QKeySequence.PortableText), CHART_SHORTCUT_DEFAULTS[action])
            self.assertTrue(dialog._chart_shortcut_status[action].active)
        self.assertEqual(window.view_options.chart_shortcuts, CHART_SHORTCUT_DEFAULTS)
        self.assertEqual(window.view_options.chart_shortcuts_enabled, {k: True for k in CHART_SHORTCUT_DEFAULTS})
        self.assertEqual(list(window.hotkey_results), ["hotkey"])

        # Non-shortcut settings remain untouched.
        self.assertEqual(window.refresh_seconds, 9)
        self.assertEqual(window.opacity_pct, 55)
        self.assertEqual(window.fg.name(), "#123456")
        self.assertTrue(window.view_options.chart_details_enabled)

    def test_update_availability_updates_about_navigation_label(self):
        app = self._make_icon_app()
        app.app_version = "2.1.1"
        app._has_update = False
        app._latest_version = None
        app.code_data_state = Mock(return_value=("cached", "2026-09-30"))
        app.code_data_error = Mock(return_value="")
        dialog, window = self._make_dialog(app=app)
        about_item = dialog.ui.settings_navigation.item(6)
        self.assertEqual(about_item.text(), "关于")

        # Background/external update signal updates the sidebar label immediately.
        app._has_update = True
        app._latest_version = "2.2.0"
        window.set_has_update(True)
        dialog.refresh_about()
        self.assertEqual(about_item.text(), "关于（更新可用）")

        # Manual check returning up-to-date clears both sidebar and window update state.
        with patch("stockwidget.ui.settings.dialog.QMessageBox.information"):
            dialog._on_update_check_finished((False, "2.1.1", ""))
        self.assertFalse(window.has_update)
        self.assertEqual(about_item.text(), "关于")

        # Manual check finding a new version sets both sidebar and window update state.
        with patch("stockwidget.ui.settings.dialog.QMessageBox.information"):
            dialog._on_update_check_finished((True, "2.3.0", ""))
        self.assertTrue(window.has_update)
        self.assertEqual(about_item.text(), "关于（更新可用）")

    def test_failed_hotkeys_stay_editable_and_show_inline_result(self):
        self.enable_windows_taskbar()
        with patch("stockwidget.ui.settings.dialog.hotkeys_supported", return_value=True), patch(
            "stockwidget.ui.settings.dialog.click_through_supported", return_value=True
        ):
            dialog, window = self._make_dialog(hotkey_enabled=False)
        for key, checkbox, editor in dialog._hotkey_rows:
            with self.subTest(key=key), patch.object(window._hotkeys, "register") as register, patch(
                "stockwidget.ui.settings.dialog.QMessageBox.warning"
            ) as warning:
                register.return_value = HotkeyResult(False, "conflict")
                checkbox.setChecked(True)
                status = dialog._hotkey_status[key]
                self.assertTrue(checkbox.isChecked())
                self.assertTrue(editor.isEnabled())
                self.assertFalse(status.isHidden())
                self.assertFalse(status.active)
                self.assertIn("占用", status.toolTip())
                register.return_value = HotkeyResult(True)
                editor.setKeySequence(QKeySequence("Ctrl+Alt+X"))
                editor.editingFinished.emit()
                self.assertEqual(getattr(window, key), "Ctrl+Alt+X")
                self.assertTrue(status.active)
                checkbox.setChecked(False)
                self.assertTrue(status.isHidden())
                self.assertFalse(editor.isEnabled())
                warning.assert_not_called()

    def test_reset_appearance_preserves_settings_and_watchlist(self):
        app = self._make_icon_app(choice="Dark_Glass")
        dialog, window = self._make_dialog(
            {"sh600519": {"checked": False, "cost": 100}}, app=app,
            fg="#123456", bg={"r": 30, "g": 40, "b": 50, "a": 100},
            up_color="#123456", down_color="#abcdef", neutral_color="#654321",
            opacity_pct=45, font_family="Arial", font_size=14, line_extra_px=9,
            unicolor=False, header_visible=True, grid_visible=True,
            refresh_seconds=10, visible_metrics=["price"],
            hotkey="Ctrl+Alt+G",

            taskbar_color="#aabbcc", color_mode="dark", accent_follow_system=False, accent_color="#abcdef",
        )
        _, defaults = self._make_dialog()
        before = window.current_config()
        appearance_keys = (
            "fg", "bg", "up_color", "down_color", "neutral_color", "opacity_pct",
            "font_family", "font_size", "line_extra_px", "unicolor", "header_visible", "grid_visible",
        ) + APPEARANCE_OPTION_KEYS
        dialog.ui.btn_reset_appearance.click()
        expected = {**before, **{key: defaults.current_config()[key] for key in appearance_keys}}
        self.assertEqual(window.current_config(), expected)
        self.assertEqual(dialog.ui.slider_font_size.value(), 10)
        self.assertEqual(dialog.ui.slider_bg_alpha.value(), 75)
        self.assertEqual(dialog.ui.slider_all_alpha.value(), 90)
        self.assertTrue(dialog.ui.btn_icon_lightClassic.isChecked())
        self.assertEqual(app._icon_choice, "Light_Classic")
        self.assertEqual(app._custom_icon_path, "")
        app.save_now.assert_called()

    def test_reset_settings_preserves_appearance_and_watchlist(self):
        app = self._make_icon_app(choice="Dark_Glass")
        dialog, window = self._make_dialog(
            {"sh600519": {"checked": False, "cost": 100}}, app=app,
            fg="#123456", opacity_pct=45, font_size=14, header_visible=True,
            refresh_seconds=10, visible_metrics=["volume", "price"],
            code_visible=True, type_visible=True, name_length=3, unit_mode="en",
            start_on_boot=True, hotkey="Ctrl+Alt+G", hotkey_click_through="Ctrl+Alt+D",
            taskbar_rows=3, taskbar_page_mode="auto", taskbar_metrics=["price"],
            taskbar_color="#aabbcc", float_max_rows=4, color_mode="dark", hide_tray_icon=True,
            accent_follow_system=False, accent_color="#345678",
        )
        _, defaults = self._make_dialog()
        before = window.current_config()
        # 模拟已经启用的系统功能，避免测试实际注册全局快捷键或改变鼠标穿透。
        window.hotkey_enabled = window.hotkey_click_through_enabled = True
        window.force_top = window.click_through = True
        window._keep_top_timer.start()
        with (
            patch.object(window._hotkeys, "unregister_all") as unregister,
            patch("stockwidget.ui.floating.widget.apply_click_through") as click_through,
        ):
            dialog.ui.btn_reset_settings.click()
        settings_keys = (
            "refresh_seconds", "visible_metrics", "code_visible", "type_visible",
            "name_length", "unit_mode", "start_on_boot", "force_top", "click_through",
            "hotkey", "hotkey_click_through", "hotkey_enabled", "hotkey_click_through_enabled",
        )
        expected = {**before, **{key: defaults.current_config()[key] for key in settings_keys}}
        expected.update({key: defaults.current_config()[key] for key in defaults.view_options.to_config()
                         if key not in APPEARANCE_OPTION_KEYS})
        from stockwidget.core.quote_presentation import legacy_visibility
        expected.update(legacy_visibility(defaults.visible_metrics))
        self.assertEqual(window.current_config(), expected)
        self.assertEqual(window.timer.interval(), 2000)
        self.assertFalse(window._keep_top_timer.isActive())
        self.assertEqual(dialog.ui.keyseq_hide.isEnabled(), dialog.ui.cb_hotkey_hide.isEnabled())
        self.assertFalse(dialog.ui.cb_auto_start.isChecked())
        self.assertNotIn("data_source", window.current_config())
        self.assertEqual(dialog.metric_pool.visible_metrics, list(defaults.visible_metrics))
        self.assertEqual(app._icon_choice, "Dark_Glass")
        unregister.assert_called_once()
        click_through.assert_called_once_with(window, False)
        app.set_start_on_boot.assert_called_once_with(False)
        app.save_now.assert_called()

    def test_reloading_settings_does_not_save_or_round_opacity(self):
        dialog, window = self._make_dialog(bg={"r": 0, "g": 0, "b": 0, "a": 127}, opacity_pct=60,
                                           chart_sync_opacity=True,
                                           chart_bg_alpha_pct=35, chart_opacity_pct=45)
        changes = Mock()
        window.set_on_change(changes)
        for _ in range(2):
            dialog._load_settings()
        self.assertEqual(window.bg.alpha(), 127)
        self.assertEqual((window.view_options.chart_bg_alpha_pct, window.view_options.chart_opacity_pct), (50, 60))
        changes.assert_not_called()

    def test_float_topmost_checkbox_controls_force_top_and_stays_synced(self):
        with patch("stockwidget.ui.settings.dialog.force_top_supported", return_value=True), patch(
            "stockwidget.ui.floating.widget.force_top_supported", return_value=True
        ):
            dialog, window = self._make_dialog(force_top=True)
            self.assertTrue(dialog.ui.cb_float_on_top.isChecked())
            self.assertTrue(dialog.ui.cb_force_top.isChecked())
            self.assertTrue(dialog.ui.cb_force_top.isEnabled())
            dialog.show()
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
            self.qt_app.processEvents()
            dialog.ui.general_scroll.ensureWidgetVisible(dialog.ui.gb_fcn)
            QTest.mouseClick(dialog.ui.cb_float_on_top, Qt.LeftButton)
            self.assertFalse(window.float_on_top)
            self.assertFalse(window.force_top)
            self.assertFalse(dialog.ui.cb_force_top.isChecked())
            self.assertFalse(dialog.ui.cb_force_top.isEnabled())
            QTest.mouseClick(dialog.ui.cb_force_top, Qt.LeftButton)
            self.assertFalse(window.force_top)
            dialog._load_settings()
            dialog._apply_theme_stylesheet()
            self.assertFalse(dialog.ui.cb_force_top.isEnabled())
            QTest.mouseClick(dialog.ui.cb_float_on_top, Qt.LeftButton)
            self.assertTrue(window.float_on_top)
            self.assertTrue(dialog.ui.cb_force_top.isEnabled())
            self.assertFalse(dialog.ui.cb_force_top.isChecked())
            QTest.mouseClick(dialog.ui.cb_force_top, Qt.LeftButton)
            self.assertTrue(window.force_top)
            window.set_float_on_top(False)
            self.assertFalse(dialog.ui.cb_float_on_top.isChecked())
            self.assertFalse(dialog.ui.cb_force_top.isChecked())
            self.assertFalse(dialog.ui.cb_force_top.isEnabled())
            dialog.ui.btn_reset_settings.click()
            self.assertTrue(dialog.ui.cb_float_on_top.isChecked())
            self.assertTrue(dialog.ui.cb_force_top.isEnabled())
            self.assertFalse(dialog.ui.cb_force_top.isChecked())

    def test_disabled_float_topmost_loads_with_force_top_unchecked_and_disabled(self):
        dialog, window = self._make_dialog(float_on_top=False, force_top=True)
        self.assertFalse(window.force_top)
        self.assertFalse(dialog.ui.cb_float_on_top.isChecked())
        self.assertFalse(dialog.ui.cb_force_top.isChecked())
        self.assertFalse(dialog.ui.cb_force_top.isEnabled())

    def test_six_icon_buttons_have_distinct_previews_and_switch_exclusively(self):
        app = self._make_icon_app(choice="Dark_Classic")
        dialog, _ = self._make_dialog(app=app)
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
        dialog.show()
        self.qt_app.processEvents()
        self.assertTrue(dialog.icon_buttons["Dark_Classic"].isChecked())
        previews = set()
        for family in ("Classic", "Focus", "Glass"):
            for tone in ("Light", "Dark"):
                key = f"{tone}_{family}"
                button = dialog.icon_buttons[key]
                image = button.icon().pixmap(32, 32).toImage()
                self.assertFalse(image.isNull())
                previews.add(bytes(image.constBits()))
                button.click()
                self.assertEqual(app._icon_choice, key)
                self.assertEqual([k for k, b in dialog.icon_buttons.items() if b.isChecked()], [key])
        self.assertEqual(len(previews), 6)
        self.assertEqual(app.save_now.call_count, 6)
        self.assertEqual(dialog.ui.floating_scroll.horizontalScrollBar().maximum(), 0)

    def _make_icon_app(self, choice="Light_Classic", custom_path=""):
        app = Mock()
        app._icon_choice = choice
        app._custom_icon_path = custom_path
        app.app_version = "1.0.0"
        app._has_update = False
        app._latest_version = None
        app.pending_data_directory = None
        app.save_error = ""
        app.code_data_state.return_value = ("cached", "")
        app.code_data_error.return_value = ""

        def set_app_icon(icon_choice):
            app._icon_choice = icon_choice

        def set_custom_icon(path):
            icon = QIcon(path)
            if icon.isNull():
                return False
            app._custom_icon_path = os.path.abspath(path)
            app._icon_choice = "custom"
            return True

        def clear_custom_icon():
            app._custom_icon_path = ""
            app._icon_choice = "Light_Classic"

        app.set_app_icon.side_effect = set_app_icon
        app.set_custom_icon.side_effect = set_custom_icon
        app.clear_custom_icon.side_effect = clear_custom_icon
        return app

    @patch.object(QuotePresenter, "refresh")
    def test_data_state_tooltip_explains_failed_download_and_clears_on_success(self, refresh):
        app = self._make_icon_app()
        app.code_data_error.return_value = "stock_hk.json 更新失败；Gitee：HTTP 451"
        dialog, _window = self._make_dialog(app=app)
        self.assertIn("stock_hk.json", dialog.ui.label_data_state.toolTip())
        self.assertIn("30 分钟", dialog.ui.label_data_state.toolTip())
        app.code_data_state.return_value = ("current", "2026-09-09")
        app.code_data_error.return_value = ""
        dialog.refresh_data_state()
        self.assertEqual(dialog.ui.label_data_state.toolTip(), "")
        self.assertIn("最新", dialog.ui.label_data_state.text())

    def test_about_page_displays_code_list_category_stats_and_refreshes(self):
        from stockwidget.constants import CODE_LIST_FILES, CODE_LIST_LABELS

        app = self._make_icon_app()
        stats = [
            {
                "filename": name,
                "label": CODE_LIST_LABELS[name],
                "count": idx + 1,
                "last_update": "2026-10-27" if "index" in name else "2026-11-30",
            }
            for idx, name in enumerate(CODE_LIST_FILES)
        ]
        app.code_data_stats.return_value = stats
        dialog, _window = self._make_dialog(app=app)
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.about)
        dialog.show()
        self.qt_app.processEvents()

        table = dialog.ui.table_code_lists
        self.assertEqual(table.rowCount(), len(CODE_LIST_FILES) + 1)
        self.assertEqual(table.item(0, 0).text(), "沪市股票")
        self.assertEqual(table.item(0, 1).text(), "1")
        self.assertEqual(table.item(0, 2).text(), "2026-11-30")
        self.assertEqual(table.item(6, 0).text(), "国内指数")
        self.assertEqual(table.item(6, 2).text(), "2026-10-27")
        for row in range(len(CODE_LIST_FILES)):
            self.assertNotIn(".json", table.item(row, 0).text())
        total_row = len(CODE_LIST_FILES)
        self.assertEqual(table.item(total_row, 0).text(), "合计")
        self.assertEqual(table.item(total_row, 1).text(), f"{sum(range(1, len(CODE_LIST_FILES) + 1)):,}")
        self.assertEqual(table.item(total_row, 2).text(), "2026-11-30")
        self.assertEqual(table.horizontalScrollBar().maximum(), 0)
        self.assertEqual(dialog.ui.about_scroll.horizontalScrollBar().maximum(), 0)

        stats[0] = {**stats[0], "count": 2000, "last_update": "2026-12-01"}
        dialog.refresh_data_state()
        self.assertEqual(table.item(0, 1).text(), "2,000")
        self.assertEqual(table.item(total_row, 2).text(), "2026-12-01")

    def test_color_swatch_renders_at_device_pixel_ratio(self):
        icon = color_swatch_icon(QColor("#123456"), 2.0)
        pixmap = icon.pixmap(QSize(COLOR_SWATCH_SIZE, COLOR_SWATCH_SIZE), 2.0)

        self.assertEqual(pixmap.devicePixelRatio(), 2.0)
        self.assertEqual(pixmap.width(), COLOR_SWATCH_SIZE * 2)
        self.assertEqual(pixmap.height(), COLOR_SWATCH_SIZE * 2)
        image = pixmap.toImage()
        center = image.pixelColor(image.width() // 2, image.height() // 2)
        self.assertEqual(center.name(), "#123456")
        self.assertEqual(image.pixelColor(0, 0).alpha(), 0)

    def test_shared_paging_and_taskbar_style_groups_preserve_control_behavior(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog()
        floating, taskbar, style = (dialog.float_row_settings,
                                   dialog.taskbar_settings.paging, dialog.taskbar_settings.style)
        row_limit = dialog.float_row_settings
        self.assertFalse(floating.auto.isEnabled())
        row_limit.setChecked(True)
        dialog.taskbar_settings.enabled.setChecked(True)
        dialog.taskbar_settings.metrics.sync_toggle.setChecked(False)
        row_limit.rows.setValue(3)
        floating.auto.setChecked(True)
        floating.interval.setValue(10)
        taskbar.sync_toggle.setChecked(False)
        dialog.taskbar_settings.rows.setValue(1)
        taskbar.mode.setCurrentIndex(taskbar.mode.findData("manual"))
        self.assertEqual(window.view_options.float_max_rows, 3)
        self.assertEqual(window.view_options.float_page_mode, "auto")
        self.assertEqual(window.view_options.float_page_interval, 10)
        self.assertEqual(window.view_options.taskbar_rows, 1)
        self.assertTrue(floating.interval.isEnabled())
        self.assertFalse(taskbar.interval.isEnabled())
        self.assertEqual(dialog.taskbar_settings.rows.maximum(), 4)
        self.assertEqual(dialog.taskbar_settings.rows.minimum(), 1)
        dialog.ui.slider_font_size.setValue(14)
        self.assertEqual(window.get_taskbar_appearance()[0].pointSize(), 8)
        self.assertEqual(window.font.pointSize(), 14)
        style.auto_color.setChecked(False)
        self.assertTrue(style.color.isEnabled())
        window.set_view_options(taskbar_color="#aabbcc", taskbar_metrics=["price", "volume"])
        self.assertEqual(style.color.text().strip(), "#AABBCC")
        self.assertIn("#AABBCC", style.color.toolTip())
        self.assertEqual(dialog.taskbar_settings.metric_pool.visible_metrics, ["price", "volume"])
        row_limit.setChecked(False)
        self.assertFalse(row_limit.rows.isEnabled())
        self.assertFalse(floating.auto.isEnabled())
        self.assertFalse(floating.interval.isEnabled())

    def test_row_limit_preserves_saved_paging_mode_and_interval_until_auto_is_changed(self):
        for mode in ("first", "manual", "auto"):
            with self.subTest(mode=mode):
                dialog, window = self._make_dialog(float_paging_enabled=True,
                                                   float_page_mode=mode, float_page_interval=17)
                rows = dialog.float_row_settings
                self.assertEqual(rows.paging.isChecked(), mode != "first")
                self.assertEqual(rows.auto.isChecked(), mode == "auto")
                self.assertEqual(rows.interval.isEnabled(), mode == "auto")
                self.assertEqual(rows.interval.value(), 17)
                rows.setChecked(False)
                dialog._load_settings()
                self.assertFalse(rows.auto.isEnabled())
                self.assertEqual(window.view_options.float_page_mode, mode)
                self.assertEqual(window.view_options.float_page_interval, 17)
                rows.setChecked(True)
                rows.paging.setChecked(True)
                rows.auto.setChecked(True)
                self.assertEqual(window.view_options.float_page_mode, "auto")
                self.assertTrue(rows.interval.isEnabled())
                rows.auto.setChecked(False)
                self.assertEqual(window.view_options.float_page_mode, "manual")
                self.assertFalse(rows.interval.isEnabled())
                self.assertEqual(window.view_options.float_page_interval, 17)

    def test_nested_paging_switch_controls_first_manual_auto_and_synced_taskbar(self):
        dialog, window = self._make_dialog(float_paging_enabled=True, float_page_mode="first")
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
        dialog.show()
        self.qt_app.processEvents()
        rows = dialog.float_row_settings
        paging = rows.paging
        dialog.ui.general_scroll.ensureWidgetVisible(paging)
        self.assertTrue(rows.rows.isEnabled())
        self.assertFalse(rows.auto.isEnabled())

        def click_paging():
            dialog.ui.general_scroll.ensureWidgetVisible(paging)
            QTest.mouseClick(paging, Qt.LeftButton)
            self.qt_app.processEvents()

        click_paging()
        self.assertTrue(rows.auto.isEnabled())
        self.assertFalse(rows.interval.isEnabled())
        self.assertEqual(window.view_options.page_settings("float")[0], "manual")
        rows.auto.click()
        rows.interval.setValue(60)
        self.assertEqual(window.view_options.page_settings("float"), ("auto", 60))
        self.assertEqual(window.view_options.page_settings("taskbar"), ("auto", 60))
        click_paging()
        self.assertTrue(rows.rows.isEnabled())
        self.assertFalse(rows.auto.isEnabled())
        self.assertFalse(rows.interval.isEnabled())
        self.assertEqual(window.view_options.page_settings("float"), ("first", 60))
        self.assertEqual(window.view_options.page_settings("taskbar"), ("first", 60))
        dialog._apply_theme_stylesheet()
        self.qt_app.processEvents()
        self.assertFalse(rows.auto.isEnabled())
        click_paging()
        self.assertTrue(rows.auto.isEnabled())
        self.assertEqual(window.view_options.page_settings("float"), ("manual", 60))

    def test_taskbar_switches_hide_independent_settings_and_preserve_them_when_reopened(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True, taskbar_sync_metrics=False,
                                            taskbar_sync_paging=False,
                                           taskbar_sync_split=False)
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.taskbar)
        dialog.show()
        self.qt_app.processEvents()
        groups = (dialog.taskbar_settings.metrics, dialog.taskbar_settings.paging, dialog.taskbar_settings.split)
        for group in groups:
            with self.subTest(group=group.title()):
                self.assertTrue(group.body.isVisible())
                dialog.ui.taskbar_scroll.ensureWidgetVisible(group.sync_toggle)
                QTest.mouseClick(group.sync_toggle, Qt.LeftButton)
                self.qt_app.processEvents()
                self.assertTrue(group.body.isHidden())
                self.assertTrue(dialog.taskbar_settings.rows.isVisible())
                QTest.mouseClick(group.sync_toggle, Qt.LeftButton)
                self.qt_app.processEvents()
                self.assertTrue(group.body.isVisible())
        style = dialog.taskbar_settings.style
        style.opacity.setValue(43)
        self.assertIsInstance(style.opacity, QSlider)
        self.assertEqual(style.opacity_label.text(), "43%")
        window.set_unicolor(False)
        dialog.taskbar_settings.rows.setValue(4)
        self.assertEqual(window.view_options.taskbar_opacity_pct, 43)
        self.assertFalse(window.get_taskbar_appearance()[3])
        self.assertEqual(window.view_options.taskbar_rows, 4)
        dialog.taskbar_settings.enabled.setChecked(False)
        self.assertTrue(dialog.taskbar_settings.body.isHidden())
        self.assertTrue(all(not group.isVisible() for group in groups))
        dialog.taskbar_settings.enabled.setChecked(True)
        self.assertTrue(all(group.body.isVisible() for group in groups))
        self.assertEqual((style.opacity.value(), dialog.taskbar_settings.rows.value()), (43, 4))
        self.assertFalse(window.get_taskbar_appearance()[3])

    def test_taskbar_automatic_color_locks_manual_color_and_preserves_shared_color_mode(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True, taskbar_color="#123456", unicolor=False)
        style = dialog.taskbar_settings.style
        style.auto_color.click()
        self.assertTrue(window.view_options.taskbar_auto_color)
        self.assertFalse(style.color.isEnabled())
        self.assertEqual(window.view_options.taskbar_color, "#123456")
        for dark, color in ((True, "#FFFFFF"), (False, "#000000")):
            with patch("stockwidget.ui.floating.widget.is_dark_theme", return_value=dark):
                dialog._apply_theme_stylesheet()
                self.assertEqual(style.color.text().strip(), color)
                self.assertEqual(window.view_options.taskbar_color, "#123456")
                self.assertFalse(window.get_taskbar_appearance()[3])
        style.auto_color.click()
        self.assertTrue(style.color.isEnabled())
        self.assertEqual(style.color.text().strip(), "#123456")
        self.assertFalse(window.unicolor)

    def test_split_controls_use_native_groups_and_preserve_independent_taskbar_settings(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True, taskbar_sync_split=False,
                                           taskbar_split_enabled=True, taskbar_split_separator=False)
        floating = dialog.float_split_settings
        taskbar = dialog.taskbar_settings.split
        for group in (dialog.float_row_settings, floating,
                      dialog.taskbar_settings.metrics,
                      dialog.taskbar_settings.style, dialog.taskbar_settings.paging, taskbar):
            self.assertIs(type(group), QGroupBox)
        self.assertFalse(floating.isChecked())
        self.assertFalse(floating.separator.isEnabled())
        floating.setChecked(True)
        self.assertTrue(window.view_options.float_split_enabled)
        floating.separator.setChecked(True)
        self.assertTrue(taskbar.enabled.isEnabled())
        self.assertTrue(taskbar.enabled.isChecked())
        self.assertFalse(taskbar.separator.isChecked())
        taskbar.sync_toggle.setChecked(True)
        self.assertFalse(taskbar.enabled.isEnabled())
        self.assertTrue(taskbar.separator.isChecked())
        floating.setChecked(False)
        self.assertFalse(taskbar.enabled.isChecked())
        for _ in range(2):
            dialog._apply_theme_stylesheet()
            self.qt_app.processEvents()
            self.assertFalse(taskbar.body.isEnabled())
        dialog.taskbar_settings.enabled.setChecked(False)
        dialog.taskbar_settings.enabled.setChecked(True)
        self.assertFalse(taskbar.body.isEnabled())
        taskbar.sync_toggle.setChecked(False)
        self.assertTrue(taskbar.enabled.isEnabled())
        self.assertTrue(taskbar.enabled.isChecked())
        self.assertFalse(taskbar.separator.isChecked())
        taskbar.enabled.setChecked(False)
        self.assertFalse(taskbar.separator.isEnabled())
        taskbar.enabled.setChecked(True)
        self.assertTrue(taskbar.separator.isEnabled())
        dialog.show()
        for page, group in ((dialog.ui.general, floating), (dialog.ui.taskbar, taskbar)):
            dialog.ui.settings_pages.setCurrentWidget(page)
            self.qt_app.processEvents()
            scroll = page.findChild(QScrollArea)
            scroll.ensureWidgetVisible(group)
            viewport = scroll.viewport()
            bounds = group.rect().translated(group.mapTo(viewport, QPoint()))
            self.assertTrue(viewport.rect().contains(bounds))

    def test_sidebar_navigation_preserves_edits_and_reaches_scrolled_settings(self):
        dialog, window = self._make_dialog()
        dialog.resize(640, 400)
        dialog.show()
        self.qt_app.processEvents()
        navigation = dialog.ui.settings_navigation
        self.assertTrue(dialog.ui.watchlist.isVisible())
        pages = (dialog.ui.watchlist, dialog.ui.data, dialog.ui.general, dialog.ui.shortcuts,
                 dialog.ui.floating, dialog.ui.taskbar, dialog.ui.about)
        for index, page in enumerate(pages):
            item = navigation.item(index)
            if item.isHidden():
                continue
            QTest.mouseClick(navigation.viewport(), Qt.LeftButton,
                             pos=navigation.visualItemRect(item).center())
            self.qt_app.processEvents()
            self.assertTrue(page.isVisible())
            self.assertFalse(item.icon().isNull())
            self.assertEqual(dialog.ui.settings_pages.currentIndex(), index)
        navigation.setCurrentRow(1)
        dialog.ui.sb_interval.setValue(7)
        dialog.ui.cb_head.setChecked(True)
        navigation.setCurrentRow(4)
        self.qt_app.processEvents()
        scroll = dialog.ui.floating_scroll
        self.assertGreater(scroll.verticalScrollBar().maximum(), 0)
        rows = dialog.float_row_settings
        scroll.ensureWidgetVisible(rows)
        rows.setChecked(True)
        rows.rows.setValue(20)
        rows.paging.setChecked(True)
        rows.auto.setChecked(True)
        rows.interval.setValue(60)
        offset = scroll.verticalScrollBar().value()
        navigation.setCurrentRow(0)
        navigation.setFocus()
        QTest.keyClick(navigation, Qt.Key_Down)
        self.assertTrue(dialog.ui.data.isVisible())
        self.assertEqual(window.refresh_seconds, 7)
        self.assertTrue(window.header_visible)
        navigation.setCurrentRow(4)
        self.assertEqual(scroll.verticalScrollBar().value(), offset)
        self.assertEqual(window.view_options.float_max_rows, 20)
        self.assertEqual(window.view_options.page_settings("float"), ("auto", 60))

    def test_header_switch_supports_the_whole_track_keyboard_and_disabled_state(self):
        dialog, window = self._make_dialog(header_visible=False)
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.data)
        dialog.show()
        self.qt_app.processEvents()
        switch = dialog.ui.cb_head
        dialog.ui.data_scroll.ensureWidgetVisible(switch)
        point = QPoint(switch.width() - 3, switch.height() // 2)
        QTest.mouseClick(switch, Qt.LeftButton, pos=point)
        self.assertTrue(window.header_visible)
        switch.setFocus()
        QTest.keyClick(switch, Qt.Key_Space)
        self.assertFalse(window.header_visible)
        dialog._apply_theme_stylesheet()
        switch.setEnabled(False)
        QTest.mouseClick(switch, Qt.LeftButton, pos=point)
        QTest.keyClick(switch, Qt.Key_Space)
        self.assertFalse(window.header_visible)
        switch.setEnabled(True)
        switch.setFocus()
        QTest.keyClick(switch, Qt.Key_Space)
        self.assertTrue(window.header_visible)

    def test_custom_icon_can_be_selected_and_deleted_from_hover_action(self):
        app = self._make_icon_app()
        dialog, _window = self._make_dialog(app=app)

        with tempfile.TemporaryDirectory() as temp_dir:
            icon_path = os.path.join(temp_dir, "custom.png")
            pixmap = QPixmap(24, 24)
            pixmap.fill(QColor("#3578e5"))
            self.assertTrue(pixmap.save(icon_path))

            with patch(
                "stockwidget.ui.settings.dialog.QFileDialog.getOpenFileName",
                return_value=(icon_path, ""),
            ):
                dialog.ui.btn_icon_custom.click()

            self.assertEqual(app._icon_choice, "custom")
            self.assertEqual(app._custom_icon_path, os.path.abspath(icon_path))
            self.assertTrue(dialog.ui.btn_icon_custom.has_custom_icon())
            self.assertEqual(dialog.ui.btn_icon_custom.text(), "")
            self.assertTrue(dialog.ui.btn_icon_custom.isChecked())
            app.set_custom_icon.assert_called_once_with(icon_path)
            app.save_now.assert_called_once_with()

            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
            dialog.show()
            self.qt_app.processEvents()
            QTest.mouseMove(dialog.ui.btn_icon_custom, QPoint(35, 5))
            if self.qt_app.platformName() == "offscreen":
                # No native pointer enter delivery on a scaled headless screen.
                QApplication.sendEvent(dialog.ui.btn_icon_custom, QEvent(QEvent.Enter))
            # Windows delivers the native hover event asynchronously.
            deadline = time.monotonic() + 1
            while not dialog.ui.btn_icon_custom.underMouse() and time.monotonic() < deadline:
                QTest.qWait(10)
            self.assertTrue(dialog.ui.btn_icon_custom.underMouse())

            QTest.mouseClick(
                dialog.ui.btn_icon_custom,
                Qt.MouseButton.LeftButton,
                pos=QPoint(35, 5),
            )

        self.assertEqual(app._icon_choice, "Light_Classic")
        self.assertEqual(app._custom_icon_path, "")
        self.assertFalse(dialog.ui.btn_icon_custom.has_custom_icon())
        self.assertEqual(dialog.ui.btn_icon_custom.text(), "+")
        self.assertTrue(dialog.ui.btn_icon_lightClassic.isChecked())
        app.clear_custom_icon.assert_called_once_with()
        self.assertEqual(app.save_now.call_count, 2)

    def test_cancelling_custom_icon_picker_restores_previous_choice(self):
        app = self._make_icon_app(choice="Dark_Glass")
        dialog, _window = self._make_dialog(app=app)

        with patch(
            "stockwidget.ui.settings.dialog.QFileDialog.getOpenFileName",
            return_value=("", ""),
        ):
            dialog.ui.btn_icon_custom.click()

        self.assertTrue(dialog.ui.btn_icon_dark.isChecked())
        self.assertEqual(app._icon_choice, "Dark_Glass")
        app.set_custom_icon.assert_not_called()
        app.save_now.assert_not_called()

    def test_manual_update_check_shows_result(self):
        dialog, _window = self._make_dialog()

        with patch(
            "stockwidget.ui.settings.dialog.QMessageBox.information"
        ) as info:
            dialog._on_update_check_finished((True, "9.9.9"))
            info.assert_called_once()
            self.assertIn('<a href="https://github.com/sbr0574/StockWidget/releases">下载更新</a>', info.call_args.args[2])

        with patch(
            "stockwidget.ui.settings.dialog.QMessageBox.information"
        ) as info:
            dialog._on_update_check_finished((False, "1.4.1"))
            info.assert_called_once()

        with patch(
            "stockwidget.ui.settings.dialog.QMessageBox.warning"
        ) as warn:
            dialog._on_update_check_finished((False, None))
            warn.assert_called_once()

    def test_about_footer_actions_share_a_row_and_remain_visible_when_scrolled(self):
        dialog, window = self._make_dialog()
        dialog.show()
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.about)
        for mode in ("light", "dark"):
            window.set_view_options(color_mode=mode)
            self.qt_app.processEvents()
            buttons = (dialog.ui.btn_check_update, dialog.ui.btn_reset_settings)
            positions = [button.mapTo(dialog.ui.about_content, QPoint()) for button in buttons]
            self.assertEqual(len({position.y() for position in positions}), 1)
            self.assertGreater(positions[0].y(), dialog.ui.gb_about.geometry().bottom())
            for index, button in enumerate(buttons):
                self.assertTrue(dialog.ui.about_content.rect().contains(
                    button.mapTo(dialog.ui.about_content, button.rect().bottomRight())))
                self.assertEqual(button.size(), buttons[0].size())
                if index:
                    self.assertGreaterEqual(positions[index].x() - positions[index - 1].x()
                                            - buttons[index - 1].width(), 5)
            scroll = dialog.ui.about_scroll
            scroll.ensureWidgetVisible(dialog.ui.btn_reset_settings)
            self.qt_app.processEvents()
            self.assertEqual(scroll.horizontalScrollBar().maximum(), 0)
            for button in buttons:
                self.assertTrue(scroll.viewport().rect().contains(
                    button.mapTo(scroll.viewport(), button.rect().center())))

    def test_macos_click_through_requires_cocoa_and_remains_available_from_settings_and_hotkey(self):
        from stockwidget.platform.capabilities import click_through_supported
        with patch("sys.platform", "darwin"):
            with patch.object(QApplication, "platformName", return_value="offscreen"):
                self.assertFalse(click_through_supported())
            with patch.object(QApplication, "platformName", return_value="cocoa"):
                self.assertTrue(click_through_supported())

            # 创建窗口时让 Qt 保留实际后端，只模拟穿透所需的 Cocoa 能力。
            with (
                patch("stockwidget.platform.capabilities.is_cocoa", return_value=True),
                patch("stockwidget.ui.floating.widget.is_cocoa", return_value=True),
                patch("stockwidget.ui.floating.widget.apply_background_blur", return_value=False),
            ):
                dialog, window = self._make_dialog()
                self.assertTrue(dialog.ui.cb_click_through.isEnabled())
                self.assertTrue(dialog.ui.cb_hotkey_click_through.isEnabled())
                dialog.ui.cb_click_through.click()
                self.assertTrue(window.click_through)
                self.assertTrue(window.windowFlags() & Qt.WindowTransparentForInput)
                window.click_through_hotkey_triggered.emit()
                self.assertFalse(window.click_through)
                self.assertFalse(dialog.ui.cb_click_through.isChecked())
                self.assertFalse(window.windowFlags() & Qt.WindowTransparentForInput)

    def test_open_data_dir_button_opens_folder(self):
        dialog, window = self._make_dialog()
        directory = str(window.history.cache.directory.parent)
        with patch(
            "stockwidget.ui.settings.groups.QDesktopServices.openUrl"
        ) as open_url:
            dialog.ui.btn_open_cache_dir.click()
            open_url.assert_called_once()
            url = open_url.call_args[0][0]
            self.assertTrue(url.isLocalFile())
            self.assertEqual(os.path.normpath(url.toLocalFile()), os.path.normpath(directory))

    def test_general_clear_cache_reports_failure_in_tooltip(self):
        dialog, window = self._make_dialog()
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
        dialog.show()
        for mode in ("light", "dark"):
            with self.subTest(mode=mode):
                window.set_view_options(color_mode=mode)
                self.qt_app.processEvents()
                with patch.object(window.history, "clear_cache", return_value=False) as clear_cache, \
                        patch("stockwidget.ui.settings.groups.QToolTip.showText") as tooltip:
                    dialog.ui.btn_clear_cache.click()
                clear_cache.assert_called_once()
                self.assertIn("未能清理", tooltip.call_args.args[1])
                self.assertEqual(dialog.ui.general_scroll.horizontalScrollBar().maximum(), 0)

    def test_unicolor_defaults_on_and_direction_colors_remain_editable(self):
        dialog, window = self._make_dialog()

        self.assertTrue(window.unicolor)
        self.assertEqual(window.up_color.name(), "#dd2100")
        self.assertEqual(window.down_color.name(), "#019933")
        self.assertEqual(window.neutral_color.name(), "#494949")
        self.assertTrue(dialog.ui.cb_unicolor.isChecked())
        self.assertTrue(dialog.ui.btn_bg_color.isEnabled())
        self.assertTrue(dialog.ui.btn_fg_color.isEnabled())
        self.assertTrue(dialog.ui.btn_up_color.isEnabled())
        self.assertTrue(dialog.ui.btn_down_color.isEnabled())
        self.assertTrue(dialog.ui.btn_neutral_color.isEnabled())

        color_buttons = (
            (dialog.ui.btn_fg_color, "文字", window.fg),
            (dialog.ui.btn_bg_color, "背景", window.bg),
            (dialog.ui.btn_up_color, "上涨", window.up_color),
            (dialog.ui.btn_down_color, "下跌", window.down_color),
            (dialog.ui.btn_neutral_color, "中性", window.neutral_color),
        )
        for button, _text, color in color_buttons:
            self.assertEqual(button.text().strip(), QColor(color).name().upper())
            image = button.icon().pixmap(button.iconSize()).toImage()
            center = image.pixelColor(image.width() // 2, image.height() // 2)
            self.assertEqual(center.name(), QColor(color).name())
            self.assertEqual(center.alpha(), 255)
            self.assertEqual(image.pixelColor(0, 0).alpha(), 0)

        disabled_icon = dialog.ui.btn_up_color.icon().pixmap(
            dialog.ui.btn_up_color.iconSize(), QIcon.Mode.Disabled
        ).toImage()
        disabled_center = disabled_icon.pixelColor(
            disabled_icon.width() // 2, disabled_icon.height() // 2
        )
        self.assertEqual(disabled_center.name(), window.up_color.name())

        with patch(
            "stockwidget.ui.settings.dialog.QColorDialog.getColor",
            return_value=QColor("#123456"),
        ):
            dialog.ui.btn_fg_color.click()
            dialog.ui.btn_up_color.click()
        self.assertTrue(window.unicolor)
        self.assertEqual(window.up_color.name(), "#123456")
        updated_icon = dialog.ui.btn_fg_color.icon().pixmap(dialog.ui.btn_fg_color.iconSize()).toImage()
        updated_center = updated_icon.pixelColor(
            updated_icon.width() // 2, updated_icon.height() // 2
        )
        self.assertEqual(updated_center.name(), "#123456")
        self.assertIn("#123456", dialog.ui.btn_fg_color.toolTip())

        dialog.ui.cb_unicolor.setChecked(False)
        self.qt_app.processEvents()

        self.assertFalse(window.unicolor)
        self.assertTrue(dialog.ui.btn_up_color.isEnabled())
        self.assertTrue(dialog.ui.btn_down_color.isEnabled())
        self.assertTrue(dialog.ui.btn_neutral_color.isEnabled())
        config = window.current_config()
        self.assertFalse(config["unicolor"])
        self.assertEqual(config["up_color"], window.up_color.name())
        self.assertEqual(config["down_color"], window.down_color.name())
        self.assertEqual(config["neutral_color"], window.neutral_color.name())

    def test_accent_controls_follow_system_or_restore_the_custom_color(self):
        dialog, window = self._make_dialog(accent_color="#abcdef")
        follow, button = dialog.ui.cb_accent_follow_system, dialog.ui.btn_accent_color
        system_accent = self.qt_app.palette().color(QPalette.Accent).name().upper()
        self.assertTrue(follow.isChecked())
        self.assertFalse(button.isEnabled())
        self.assertEqual(button.text().strip(), system_accent)
        follow.click()
        self.assertTrue(button.isEnabled())
        self.assertEqual(button.text().strip(), "#ABCDEF")
        with patch("stockwidget.ui.settings.dialog.QColorDialog.getColor", return_value=QColor("#102030")):
            button.click()
        self.assertEqual(window.current_config()["accent_color"], "#102030")
        follow.click()
        self.assertFalse(button.isEnabled())
        self.assertEqual(button.text().strip(), system_accent)
        follow.click()
        self.assertEqual(button.text().strip(), "#102030")

    def test_github_check_does_not_block_dialog_thread(self):
        owner = type("Owner", (), {"github_check_finished": SignalRecorder()})()

        def slow_check(timeout):
            time.sleep(0.2)
            return False

        with patch(
            "stockwidget.ui.settings.dialog.github_available",
            side_effect=slow_check,
        ):
            started = time.perf_counter()
            SettingsDialog._start_github_check(owner)
            elapsed = time.perf_counter() - started
            self.assertLess(elapsed, 0.1)
            self.assertTrue(owner.github_check_finished.event.wait(1))

        self.assertTrue(owner.github_check_finished.value)
