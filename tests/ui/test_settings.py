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

from stockwidget.core.view_options import (
    APPEARANCE_OPTION_KEYS,
    CHART_SHORTCUT_DEFAULTS,
    DATA_DISPLAY_OPTION_KEYS,
    GENERAL_OPTION_KEYS,
)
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
                dialog.ui.taskbar_opacity_pct.setValue(opacity)
            dialog.ui.taskbar_rows.setValue(3)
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
                self.assertEqual(dialog.ui.settings_navigation.count(), 6)
                self.assertEqual(dialog.ui.settings_navigation.item(1).text(), "数据与显示")
                self.assertEqual(dialog.ui.settings_navigation.item(2).text(), "外观")
                self.assertEqual(dialog.ui.settings_navigation.item(3).text(), "常规")
                self.assertEqual(dialog.ui.settings_navigation.item(5).text(), "关于")
                self.assertEqual(dialog.metric_pool.right_panel.isHidden(), platform not in ("win32", "darwin"))
                self.assertEqual(dialog.ui.bar_enabled_row.isHidden(), platform not in ("win32", "darwin"))
                self.assertEqual(dialog.ui.bar_dual_open_row.isHidden(), platform not in ("win32", "darwin"))
                self.assertTrue(dialog.ui.gb_data.isAncestorOf(dialog.ui.float_metric_dir_row))
                self.assertTrue(dialog.ui.gb_layout.isAncestorOf(dialog.ui.bar_enabled_row))
                self.assertTrue(dialog.ui.gb_layout.isAncestorOf(dialog.ui.bar_dual_open_row))
                self.assertTrue(dialog.ui.gb_fcn.isAncestorOf(dialog.ui.taskbar_drag_enable_row))
                self.assertTrue(dialog.ui.gb_app.isAncestorOf(dialog.ui.cb_hide_tray_icon_row))
                self.assertEqual(dialog.ui.taskbar_font_size_row.isHidden(), platform != "win32")
                self.assertEqual(dialog.ui.taskbar_opacity_row.isHidden(), platform != "win32")
                self.assertEqual(dialog.ui.menubar_font_size_row.isHidden(), platform != "darwin")
                self.assertFalse(hasattr(dialog.ui, "menubar_opacity_row"))
                # 默认浮窗模式：隐藏任务栏布局子组、任务栏翻页与菜单栏数量/翻页设置项
                self.assertFalse(dialog.ui.float_layout_subgroup.isHidden())
                self.assertTrue(dialog.ui.taskbar_layout_subgroup.isHidden())
                self.assertTrue(dialog.ui.taskbar_paging_settings.isHidden())
                self.assertTrue(dialog.ui.menubar_max_items_row.isHidden())
                self.assertTrue(dialog.ui.menubar_paging_settings.isHidden())
                self.assertEqual(dialog.ui.cb_show_dock_icon_row.isHidden(), platform != "darwin")
                self.assertEqual(dialog.ui.taskbar_drag_enable_row.isHidden(), platform != "win32")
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
        time_edit, bar = ui.hide_time_edit, ui.hide_times_bar
        time_edit.clearFocus()
        self.assertEqual(time_edit.focusPolicy(), Qt.FocusPolicy.StrongFocus)
        before_time = time_edit.time()
        scroll = ui.general_scroll.verticalScrollBar()
        # 未选中时间编辑框时，滚轮滚动页面而不修改时间
        for target in (time_edit, time_edit.lineEdit()):
            ui.general_scroll.ensureWidgetVisible(target)
            self.qt_app.processEvents()
            position = target.rect().center()
            start = scroll.value()
            delta = 120 if start == scroll.maximum() else -120
            event = QWheelEvent(QPointF(position), QPointF(target.mapToGlobal(position)), QPoint(),
                                QPoint(0, delta), Qt.NoButton, Qt.NoModifier, Qt.ScrollUpdate, False)
            QApplication.sendEvent(target, event)
            self.assertNotEqual(scroll.value(), start)
            self.assertEqual(time_edit.time(), before_time)
        # 选中时间编辑框后，滚轮不再被页面拦截，可用于调整时间
        ui.general_scroll.ensureWidgetVisible(time_edit)
        time_edit.setFocus()
        self.qt_app.processEvents()
        self.assertTrue(time_edit.hasFocus())
        self.assertFalse(dialog.eventFilter(time_edit, QWheelEvent(
            QPointF(time_edit.rect().center()),
            QPointF(time_edit.mapToGlobal(time_edit.rect().center())),
            QPoint(), QPoint(0, 120), Qt.NoButton, Qt.NoModifier, Qt.ScrollUpdate, False,
        )))
        group = ui.gb_scheduled_hide
        self.assertFalse(any(control.toolTip() for control in (group, *group.findChildren(QWidget)) if control not in bar.chips()))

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
        self.assertEqual(len(dialog._hotkey_rows), 10)
        self.assertIsNone(dialog.findChild(QWidget, "cb_hotkey_chart_open"))
        self.assertEqual(dialog.ui.cb_hotkey_chart_close.text(), "打开 / 关闭图表浮窗")
        dialog.ui.cb_hotkey_hide.click()
        for index, (key, checkbox, editor) in enumerate(dialog._hotkey_rows[1:], start=1):
            self.assertFalse(checkbox.isChecked())
            self.assertFalse(editor.isEnabled())
            checkbox.click()
            editor.setKeySequence(QKeySequence(f"Ctrl+F{index}"))
            editor.editingFinished.emit()
        saved = window.current_config()
        self.assertNotIn("hotkey_chart_open", saved)
        restored_dialog, restored = self._make_dialog(**saved)
        self.assertFalse(restored_dialog.ui.cb_hotkey_hide.isChecked())
        for index, (key, checkbox, editor) in enumerate(restored_dialog._hotkey_rows[1:], start=1):
            self.assertTrue(checkbox.isChecked())
            self.assertEqual(editor.keySequence().toString(), f"Ctrl+F{index}")
            self.assertTrue(restored.hotkey_results[key])
        self.confirm_clear(restored_dialog.ui.btn_reset_settings)
        self.assertEqual(list(restored.hotkey_results), ["hotkey"])
        self.assertTrue(restored_dialog.ui.cb_hotkey_hide.isChecked())
        self.assertFalse(restored_dialog.ui.cb_hotkey_market_overview.isChecked())
        self.assertFalse(restored_dialog.ui.cb_hotkey_chart_close.isChecked())
        self.assertEqual(restored_dialog.ui.keyseq_chart_close.keySequence().toString(), "Ctrl+Alt+X")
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
        self.confirm_clear(restored_dialog.ui.btn_reset_settings)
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
        from PySide6.QtWidgets import QStyleOptionViewItem
        from stockwidget.ui.controls.settings_widgets import NavigationItemDelegate

        app = self._make_icon_app()
        app.app_version = "2.1.1"
        app._has_update = False
        app._latest_version = None
        app.code_data_state = Mock(return_value=("cached", "2026-09-30"))
        app.code_data_error = Mock(return_value="")
        dialog, window = self._make_dialog(app=app)
        dialog.show()
        self.qt_app.processEvents()
        nav = dialog.ui.settings_navigation
        about_item = nav.item(5)
        self.assertEqual(about_item.text(), "关于")

        def rendered_dot_color():
            idx = nav.model().index(5, 0)
            opt = QStyleOptionViewItem()
            opt.rect = nav.visualItemRect(about_item)
            opt.widget = nav
            opt.font = nav.font()
            opt.fontMetrics = nav.fontMetrics()
            opt.decorationSize = nav.iconSize()
            dot_rect = nav.itemDelegate().dot_rect(opt, idx)
            if dot_rect is None:
                return None
            img = nav.viewport().grab().toImage()
            dpr = img.devicePixelRatio()
            cx = int(round(dot_rect.center().x() * dpr))
            cy = int(round(dot_rect.center().y() * dpr))
            return img.pixelColor(cx, cy).name()

        # Background/external update signal shows a yellow dot without mutating the label text.
        app._has_update = True
        app._latest_version = "2.2.0"
        window.set_has_update(True)
        dialog.refresh_about()
        self.qt_app.processEvents()
        self.assertEqual(about_item.text(), "关于")
        self.assertEqual(about_item.data(NavigationItemDelegate.STATUS_DOT_ROLE), "yellow")
        self.assertEqual(rendered_dot_color(), "#f5a623")

        # Manual check returning up-to-date turns version dot green and hides the sidebar dot.
        with patch.object(dialog, "_exec_update_dialog", return_value="close"):
            dialog._on_update_check_finished((False, "2.1.1", ""))
        self.qt_app.processEvents()
        self.assertFalse(window.has_update)
        self.assertEqual(about_item.text(), "关于")
        self.assertIsNone(about_item.data(NavigationItemDelegate.STATUS_DOT_ROLE))
        self.assertIsNone(rendered_dot_color())

        # Manual check finding a new version restores the yellow sidebar dot.
        with patch.object(dialog, "_exec_update_dialog", return_value="close"):
            dialog._on_update_check_finished((True, "2.3.0", ""))
        self.qt_app.processEvents()
        self.assertTrue(window.has_update)
        self.assertEqual(about_item.text(), "关于")
        self.assertEqual(about_item.data(NavigationItemDelegate.STATUS_DOT_ROLE), "yellow")
        self.assertEqual(rendered_dot_color(), "#f5a623")

        # Manual check failing shows a red sidebar dot matching the version dot.
        with patch.object(dialog, "_exec_update_dialog", return_value="close"):
            dialog._on_update_check_finished((False, None, "网络错误"))
        self.qt_app.processEvents()
        self.assertEqual(about_item.text(), "关于")
        self.assertEqual(about_item.data(NavigationItemDelegate.STATUS_DOT_ROLE), "red")
        self.assertEqual(rendered_dot_color(), "#ff3b30")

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
            pos={"x": 120, "y": 140},
            fg="#123456", bg={"r": 30, "g": 40, "b": 50, "a": 100},
            up_color="#123456", down_color="#abcdef", neutral_color="#654321",
            opacity_pct=45, font_family="Arial", font_size=14, line_extra_px=9,
            unicolor=False, header_visible=True, grid_visible=True,
            refresh_seconds=10, visible_metrics=["price"],
            hotkey="Ctrl+Alt+G",
            taskbar_rows=2, menubar_item_spacing=12,
            taskbar_color="#aabbcc", color_mode="dark", accent_follow_system=False, accent_color="#abcdef",
        )
        _, defaults = self._make_dialog()
        before = window.current_config()
        appearance_keys = (
            "fg", "bg", "up_color", "down_color", "neutral_color", "opacity_pct",
            "font_family", "font_size", "unicolor",
        ) + APPEARANCE_OPTION_KEYS
        dialog.ui.btn_reset_appearance.click()
        expected = {**before, **{key: defaults.current_config()[key] for key in appearance_keys}}
        self.assertEqual(window.current_config(), expected)
        self.assertEqual(dialog.ui.slider_font_size.value(), 10)
        self.assertEqual(dialog.ui.slider_bg_alpha.value(), 75)
        self.assertEqual(dialog.ui.slider_all_alpha.value(), 90)
        # 数据与显示页的选项（表头、分隔线、行间距、栏排布）由外观重置保留。
        self.assertTrue(window.header_visible)
        self.assertTrue(window.grid_visible)
        self.assertEqual(window.line_extra_px, 9)
        self.assertEqual(window.view_options.taskbar_rows, 2)
        self.assertEqual(window.view_options.menubar_item_spacing, 12)
        self.assertTrue(dialog.ui.btn_icon_lightClassic.isChecked())
        self.assertEqual(app._icon_choice, "Light_Classic")
        self.assertEqual(app._custom_icon_path, "")
        app.save_now.assert_called()

    def test_reset_data_display_and_reset_general_only_affect_their_own_pages(self):
        app = self._make_icon_app(choice="Dark_Glass")
        dialog, window = self._make_dialog(
            {"sh600519": {"checked": False, "cost": 100}}, app=app,
            pos={"x": 120, "y": 140},
            fg="#123456", opacity_pct=45, font_size=14, color_mode="dark",
            refresh_seconds=10, visible_metrics=["volume", "price"],
            header_visible=True, grid_visible=True, line_extra_px=9,
            code_visible=True, type_visible=True, name_length=3, unit_mode="en",
            chart_enabled=False, mini_chart_type="trend", average_period=10,
            float_layout_mode="matrix", float_limit_enabled=True, float_max_items=6,
            taskbar_layout_mode="horizontal", taskbar_metric_direction="row",
            taskbar_rows=2, taskbar_max_items=5, taskbar_page_mode="auto", menubar_item_spacing=12,
            start_on_boot=True, hide_tray_icon=True, show_dock_icon=True, taskbar_drag_enable=False,
            float_on_top=False, boundary_check_enabled=True,
            hide_enabled=True, auto_hide_enabled=True, scheduled_hide_enabled=True,
            scheduled_hide_times=["11:30"],
            hotkey="Ctrl+Alt+G", update_channel="development",
        )
        _, defaults = self._make_dialog()
        default_cfg = defaults.current_config()

        # 1. 数据与显示页“恢复默认显示”仅重置本页配置，保留外观、常规、快捷键、更新与自选。
        before_data = window.current_config()
        dialog.ui.btn_reset_data.click()
        from stockwidget.core.quote_presentation import legacy_visibility
        data_keys = (
            "refresh_seconds", "visible_metrics", "header_visible", "grid_visible", "line_extra_px",
            "name_length", "code_visible", "type_visible", "unit_mode", "display_mode",
        ) + DATA_DISPLAY_OPTION_KEYS
        expected_after_data = {**before_data, **{key: default_cfg[key] for key in data_keys}}
        expected_after_data.update(legacy_visibility(defaults.visible_metrics))
        self.assertEqual(window.current_config(), expected_after_data)
        self.assertEqual(window.timer.interval(), 2000)
        self.assertEqual(app._icon_choice, "Dark_Glass")
        self.assertTrue(window.start_on_boot)
        self.assertEqual(window.hotkey, "Ctrl+Alt+G")

        # 2. 常规页“恢复默认配置”仅重置常规页选项，保留其他页配置与自选。
        before_general = window.current_config()
        window.force_top = window.click_through = True
        window._keep_top_timer.start()
        with patch("stockwidget.ui.floating.widget.apply_click_through") as click_through:
            dialog.ui.btn_reset_general.click()
        general_keys = (
            "start_on_boot", "float_on_top", "force_top", "click_through",
            "boundary_check_enabled", "edge_hide_enabled",
            "hide_enabled", "scheduled_hide_enabled", "scheduled_hide_times", "auto_hide_enabled",
        ) + GENERAL_OPTION_KEYS
        expected_after_general = {**before_general, **{key: default_cfg[key] for key in general_keys}}
        self.assertEqual(window.current_config(), expected_after_general)
        self.assertFalse(window._keep_top_timer.isActive())
        self.assertFalse(dialog.ui.cb_auto_start.isChecked())
        click_through.assert_called_once_with(window, False)
        app.set_start_on_boot.assert_called_once_with(False)
        self.assertEqual(window.fg.name(), "#123456")
        self.assertEqual(window.hotkey, "Ctrl+Alt+G")
        self.assertEqual(window.update_channel, "development")

    def test_clear_all_settings_resets_every_page_watchlist_icon_and_float_position(self):
        app = self._make_icon_app(choice="Dark_Glass")
        dialog, window = self._make_dialog(
            {"sh600519": {"checked": True, "cost": 100, "shares": 50}}, app=app,
            pos={"x": 45, "y": 55},
            fg="#123456", opacity_pct=45, font_size=14, header_visible=True, grid_visible=True,
            line_extra_px=9, unicolor=False,
            refresh_seconds=10, visible_metrics=["volume", "price"],
            code_visible=True, type_visible=True, name_length=3, unit_mode="en",
            start_on_boot=True, hotkey="Ctrl+Alt+G", hotkey_click_through="Ctrl+Alt+D",
            taskbar_rows=2, taskbar_page_mode="auto", taskbar_metrics=["price"],
            taskbar_color="#aabbcc", float_max_rows=4, color_mode="dark", hide_tray_icon=True,
            accent_follow_system=False, accent_color="#345678",
            update_channel="development", auto_download_update=False,
        )
        _, defaults = self._make_dialog()
        self.assertEqual(window.current_config()["pos"], {"x": 45, "y": 55})
        window.hotkey_enabled = window.hotkey_click_through_enabled = True
        window.force_top = window.click_through = True
        window._keep_top_timer.start()
        with (
            patch.object(window._hotkeys, "unregister_all") as unregister,
            patch("stockwidget.ui.floating.widget.apply_click_through") as click_through,
        ):
            self.confirm_clear(dialog.ui.btn_reset_settings)

        cfg = window.current_config()
        default_cfg = defaults.current_config()
        self.assertEqual(
            {k: v for k, v in cfg.items() if k != "pos"},
            {k: v for k, v in default_cfg.items() if k != "pos"},
        )
        avail = QApplication.primaryScreen().availableGeometry()
        full_geo = window.position_controller.full_geometry()
        self.assertTrue(avail.contains(full_geo))
        self.assertTrue(window.position_controller._anchored_default)
        self.assertEqual(window.watchlist, {})
        self.assertEqual(dialog.ui.list_codes.rowCount(), 0)
        self.assertEqual(window.timer.interval(), 2000)
        self.assertFalse(window._keep_top_timer.isActive())
        self.assertEqual(dialog.ui.keyseq_hide.isEnabled(), dialog.ui.cb_hotkey_hide.isEnabled())
        self.assertFalse(dialog.ui.cb_auto_start.isChecked())
        self.assertNotIn("data_source", window.current_config())
        self.assertEqual(dialog.metric_pool.visible_metrics, list(defaults.visible_metrics))
        self.assertEqual(app._icon_choice, "Light_Classic")
        self.assertEqual(app._custom_icon_path, "")
        self.assertNotEqual(window.current_config()["pos"], {"x": 45, "y": 55})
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
            self.confirm_clear(dialog.ui.btn_reset_settings)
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

    def test_code_status_only_colours_completed_checks_and_client_downloads(self):
        app = self._make_icon_app()
        app.code_data_state.return_value = ("cached", "2026-09-08")
        dialog, _window = self._make_dialog(app=app)
        label, dot = dialog.ui.label_data_state, dialog.ui.data_status_dot
        self.assertTrue(dot.isHidden())
        self.assertIn("正在检查", label.text())
        self.assertNotIn("2026-09-08", label.text())
        app.code_data_error.return_value = "GitHub：连接超时"
        dialog.refresh_data_state()
        self.assertFalse(dot.isHidden())
        self.assertEqual(dot.status, "red")
        self.assertIn("无法检查", label.text())
        self.assertIn("连接超时", label.toolTip())
        self.assertIn("30 分钟", label.toolTip())
        app.code_data_state.return_value = ("storage_error", "2026-09-08")
        app.code_data_error.return_value = "代码缓存保存失败，请检查目录权限和剩余空间。"
        dialog.refresh_data_state()
        self.assertTrue(dot.isHidden())
        self.assertIn("保存失败", label.text())
        app.code_data_state.return_value = ("partial", "2026-09-09")
        app.code_data_error.return_value = "上期所期货下载失败。GitHub：读取超时"
        app.code_data_stats.return_value = [{"label": "上期所期货", "count": 273, "error": True}]
        dialog.refresh_data_state()
        self.assertFalse(dot.isHidden())
        self.assertEqual(dot.status, "yellow")
        self.assertEqual(label.text(), "部分下载失败  ·  2026-09-09")
        self.assertEqual(label.toolTip(), dot.toolTip())
        self.assertIn("上期所期货", dot.toolTip())
        self.assertIn("30 分钟", dot.toolTip())
        self.assertEqual(dialog.ui.table_code_lists.item(0, 0).text(), "上期所期货（下载失败）")
        app.code_data_state.return_value = ("current", "2026-09-09")
        app.code_data_error.return_value = ""
        app.code_data_stats.return_value[0]["error"] = False
        dialog.refresh_data_state()
        self.assertEqual(label.toolTip(), "")
        self.assertNotIn("上期所期货", dot.toolTip())
        self.assertIn("最新", label.text())
        self.assertEqual(dot.status, "green")
        self.assertEqual(dialog.ui.table_code_lists.item(0, 0).text(), "上期所期货")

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
        self.assertTrue(table.isHidden())
        self.assertEqual(dialog.ui.btn_toggle_code_lists.text(), "展开详情")
        dialog.ui.btn_toggle_code_lists.click()
        self.qt_app.processEvents()
        self.assertFalse(table.isHidden())
        self.assertEqual(dialog.ui.btn_toggle_code_lists.text(), "收起详情")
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
        dialog.ui.btn_toggle_code_lists.click()
        self.qt_app.processEvents()
        self.assertTrue(table.isHidden())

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
        ui = dialog.ui
        self.assertFalse(ui.rb_float_page_manual.isEnabled())
        self.assertFalse(dialog.metric_pool.bar_sync_switch.isChecked())
        ui.cb_float_limit_enabled.setChecked(True)
        ui.bar_dual_open.setChecked(True)
        ui.bar_enabled.setChecked(True)
        ui.sb_float_max_items.setValue(3)
        ui.rb_float_page_auto.setChecked(True)
        ui.slider_page_interval.setValue(10)
        ui.taskbar_rows.setValue(1)
        ui.rb_taskbar_page_manual.setChecked(True)
        self.assertEqual(window.view_options.float_max_items, 3)
        self.assertEqual(window.view_options.float_page_mode, "auto")
        self.assertEqual(window.view_options.float_page_interval, 10)
        self.assertEqual(window.view_options.taskbar_page_interval, 10)
        self.assertEqual(window.view_options.taskbar_rows, 1)
        self.assertTrue(ui.page_interval_row.isEnabled())
        self.assertEqual(ui.label_page_interval.text(), "10 秒")
        self.assertEqual(ui.taskbar_rows.maximum(), 4)
        self.assertEqual(ui.taskbar_rows.minimum(), 1)
        ui.slider_font_size.setValue(14)
        self.assertEqual(window.get_taskbar_appearance()[0].pointSize(), 8)
        self.assertEqual(window.font.pointSize(), 14)
        ui.taskbar_auto_color.setChecked(False)
        self.assertTrue(ui.btn_taskbar_color.isEnabled())
        window.set_view_options(taskbar_color="#aabbcc", taskbar_metrics=["price", "volume"])
        self.assertEqual(ui.btn_taskbar_color.text().strip(), "#AABBCC")
        self.assertIn("#AABBCC", ui.btn_taskbar_color.toolTip())
        self.assertEqual(dialog.metric_pool.bar_visible_metrics, ["price", "volume"])
        ui.cb_float_limit_enabled.setChecked(False)
        self.assertFalse(ui.sb_float_max_items.isEnabled())
        self.assertFalse(ui.rb_float_page_auto.isEnabled())
        self.assertFalse(ui.page_interval_row.isEnabled())

    def test_row_limit_preserves_saved_paging_mode_and_interval_until_auto_is_changed(self):
        for mode in ("first", "manual", "auto"):
            with self.subTest(mode=mode):
                dialog, window = self._make_dialog(
                    float_limit_enabled=True, float_page_mode=mode, float_page_interval=17
                )
                ui = dialog.ui
                expected_btn = getattr(ui, f"rb_float_page_{mode}")
                self.assertTrue(expected_btn.isChecked())
                self.assertEqual(ui.page_interval_row.isEnabled(), mode == "auto")
                self.assertEqual(ui.slider_page_interval.value(), 17)
                ui.cb_float_limit_enabled.setChecked(False)
                dialog._load_settings()
                self.assertFalse(ui.rb_float_page_manual.isEnabled())
                self.assertEqual(window.view_options.float_page_mode, mode)
                self.assertEqual(window.view_options.float_page_interval, 17)
                ui.cb_float_limit_enabled.setChecked(True)
                ui.rb_float_page_auto.setChecked(True)
                self.assertEqual(window.view_options.float_page_mode, "auto")
                self.assertTrue(ui.page_interval_row.isEnabled())
                ui.rb_float_page_manual.setChecked(True)
                self.assertEqual(window.view_options.float_page_mode, "manual")
                self.assertFalse(ui.page_interval_row.isEnabled())
                self.assertEqual(window.view_options.float_page_interval, 17)

    def test_paging_mode_controls_independent_float_and_taskbar_with_shared_interval(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(
            taskbar_enabled=True,
            taskbar_dual_open=True,
            float_limit_enabled=True,
            float_page_mode="first",
            taskbar_page_mode="first",
        )
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.data)
        dialog.show()
        self.qt_app.processEvents()
        ui = dialog.ui
        self.assertIsNone(dialog.findChild(QWidget, "taskbar_sync_paging"))
        self.assertTrue(ui.sb_float_max_items.isEnabled())
        self.assertTrue(ui.rb_float_page_first.isEnabled())
        self.assertTrue(ui.rb_taskbar_page_first.isChecked())
        self.assertFalse(ui.page_interval_row.isEnabled())

        # 仅浮窗自动翻页时可调整时间间隔，任务栏保持独立。
        ui.rb_float_page_manual.setChecked(True)
        self.assertFalse(ui.page_interval_row.isEnabled())
        self.assertEqual(window.view_options.page_settings("float")[0], "manual")
        ui.rb_float_page_auto.setChecked(True)
        self.assertTrue(ui.page_interval_row.isEnabled())
        ui.slider_page_interval.setValue(60)
        self.assertEqual(window.view_options.page_settings("float"), ("auto", 60))
        self.assertEqual(window.view_options.page_settings("taskbar"), ("first", 60))

        # 仅任务栏自动翻页（浮窗关闭限行或不翻页）时同样可调整时间间隔。
        ui.rb_float_page_first.setChecked(True)
        self.assertFalse(ui.page_interval_row.isEnabled())
        ui.cb_float_limit_enabled.setChecked(False)
        ui.rb_taskbar_page_auto.setChecked(True)
        self.assertTrue(ui.page_interval_row.isEnabled())
        ui.slider_page_interval.setValue(15)
        self.assertEqual(window.view_options.page_settings("taskbar"), ("auto", 15))
        self.assertEqual(window.view_options.float_page_interval, 15)

        # 关闭任务栏模式后仅浮窗可见，未开启浮窗自动翻页时禁用间隔滑块。
        ui.bar_enabled.setChecked(False)
        self.assertFalse(ui.page_interval_row.isEnabled())
        ui.bar_enabled.setChecked(True)
        self.assertTrue(ui.page_interval_row.isEnabled())

        # 两边均非自动翻页时禁用时间间隔滑块。
        ui.rb_taskbar_page_manual.setChecked(True)
        self.assertFalse(ui.page_interval_row.isEnabled())
        self.assertEqual(window.view_options.page_settings("taskbar"), ("manual", 15))
        dialog._apply_theme_stylesheet()
        self.qt_app.processEvents()
        self.assertFalse(ui.page_interval_row.isEnabled())

    def test_taskbar_switches_dynamically_between_float_taskbar_and_dual_modes(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(
            taskbar_enabled=False,
            taskbar_sync_metrics=False,
        )
        ui = dialog.ui
        dialog.show()
        ui.settings_pages.setCurrentWidget(ui.data)
        self.qt_app.processEvents()

        # 1. 仅浮窗模式：显示“浮窗布局”子组，隐藏“任务栏行情布局”子组与任务栏翻页
        self.assertFalse(ui.bar_enabled_row.isHidden())
        self.assertFalse(ui.bar_dual_open_row.isHidden())
        self.assertFalse(ui.float_metric_dir_row.isHidden())
        self.assertEqual(ui.float_metric_dir_row_title.text(), "指标排列方向")
        self.assertFalse(ui.float_layout_subgroup.isHidden())
        self.assertEqual(ui.float_layout_subgroup_title.text(), "浮窗布局")
        self.assertEqual(ui.float_layout_row_title.text(), "排列方式")
        self.assertEqual(ui.cb_float_limit_enabled_title.text(), "限制显示数量")
        self.assertEqual(ui.float_paging_mode_label.text(), "翻页方式")
        self.assertFalse(ui.line_interval_row.isHidden())
        self.assertTrue(ui.taskbar_layout_subgroup.isHidden())
        self.assertTrue(ui.taskbar_paging_settings.isHidden())

        # 外观页任务栏样式行仍保持可见
        ui.settings_pages.setCurrentWidget(ui.floating)
        self.qt_app.processEvents()
        self.assertFalse(ui.taskbar_opacity_row.isHidden())
        self.assertFalse(ui.taskbar_font_size_row.isHidden())
        ui.taskbar_opacity_pct.setValue(43)
        self.assertIsInstance(ui.taskbar_opacity_pct, QSlider)
        self.assertEqual(ui.taskbar_opacity_pct_label.text(), "43%")
        window.set_unicolor(False)

        # 2. 仅任务栏模式：隐藏“浮窗布局”子组/浮窗翻页/行间距，显示“任务栏行情布局”子组与翻页
        ui.settings_pages.setCurrentWidget(ui.data)
        ui.bar_enabled.setChecked(True)
        self.qt_app.processEvents()
        self.assertTrue(ui.float_layout_subgroup.isHidden())
        self.assertTrue(ui.float_paging_settings.isHidden())
        self.assertTrue(ui.line_interval_row.isHidden())
        self.assertFalse(ui.cb_grid_row.isHidden())
        self.assertFalse(ui.taskbar_layout_subgroup.isHidden())
        self.assertEqual(ui.taskbar_layout_subgroup_title.text(), "任务栏行情布局")
        self.assertFalse(ui.taskbar_rows_row.isHidden())
        self.assertTrue(ui.taskbar_max_items_row.isHidden())
        self.assertTrue(ui.taskbar_matrix_container.isHidden())
        self.assertFalse(ui.taskbar_paging_settings.isHidden())
        self.assertEqual(ui.taskbar_layout_row_title.text(), "排列方式")
        self.assertEqual(ui.taskbarLimitsLayout_label_0.text(), "行数限制")
        self.assertEqual(ui.taskbar_paging_mode_label.text(), "翻页方式")
        ui.taskbar_rows.setValue(4)
        self.assertEqual(window.view_options.taskbar_rows, 4)

        # 任务栏切换横向 / 矩阵排列，以及通过共用“指标排列方向”切换纵向指标
        ui.rb_taskbar_layout_horizontal.click()
        self.qt_app.processEvents()
        self.assertEqual(window.view_options.taskbar_layout_mode, "horizontal")
        self.assertTrue(ui.taskbar_rows_row.isHidden())
        self.assertFalse(ui.taskbar_max_items_row.isHidden())
        self.assertEqual(ui.taskbar_max_items_title.text(), "显示数量")
        ui.sb_taskbar_max_items.setValue(6)
        self.assertEqual(window.view_options.taskbar_max_items, 6)

        ui.rb_metric_row.click()
        self.qt_app.processEvents()
        self.assertEqual(window.view_options.float_metric_direction, "row")
        self.assertEqual(window.view_options.taskbar_metric_direction, "row")
        self.assertTrue(dialog.metric_pool.vertical_orientation)
        self.assertEqual(dialog.metric_pool.ui.bar_two_line_label.text(), "双列")
        self.assertEqual(ui.float_dual_align_row_title.text(), "双列对齐")

        ui.rb_taskbar_layout_matrix.click()
        self.qt_app.processEvents()
        self.assertEqual(window.view_options.taskbar_layout_mode, "matrix")
        self.assertTrue(ui.taskbar_rows_row.isHidden())
        self.assertTrue(ui.taskbar_max_items_row.isHidden())
        self.assertFalse(ui.taskbar_matrix_container.isHidden())
        self.assertEqual(ui.taskbar_matrix_dims_label.text(), "矩阵行列")
        self.assertEqual(ui.taskbar_matrix_dims_x_label.text(), "×")
        self.assertEqual(ui.taskbar_matrix_order_row_title.text(), "排列顺序")
        # 纵向指标模式下任务栏矩阵上限 2 行 10 列，且默认 3 个指标触发红圈感叹号
        self.assertEqual((ui.sb_taskbar_matrix_rows.minimum(), ui.sb_taskbar_matrix_rows.maximum()), (2, 2))
        self.assertEqual((ui.sb_taskbar_matrix_cols.minimum(), ui.sb_taskbar_matrix_cols.maximum()), (2, 10))
        self.assertEqual(ui.sb_taskbar_matrix_rows.width(), 74)
        self.assertEqual(ui.sb_taskbar_matrix_cols.width(), 74)
        self.assertEqual(
            ui.sb_taskbar_matrix_rows.mapTo(ui.taskbar_matrix_dims_row, QPoint()).y(),
            ui.sb_taskbar_matrix_cols.mapTo(ui.taskbar_matrix_dims_row, QPoint()).y(),
        )
        self.assertTrue(dialog.metric_pool.bar_limit_badge.isVisible())
        ui.sb_taskbar_matrix_cols.setValue(4)
        ui.rb_taskbar_matrix_col_major.click()
        self.assertEqual(
            (window.view_options.taskbar_matrix_rows, window.view_options.taskbar_matrix_cols,
             window.view_options.taskbar_matrix_order),
            (2, 4, "col_major"),
        )
        # 切回横向指标后任务栏矩阵恢复 4 行 10 列上限并隐藏感叹号
        ui.rb_metric_col.click()
        self.qt_app.processEvents()
        self.assertEqual((ui.sb_taskbar_matrix_rows.minimum(), ui.sb_taskbar_matrix_rows.maximum()), (2, 4))
        self.assertFalse(dialog.metric_pool.bar_limit_badge.isVisible())

        # 3. 浮窗 + 任务栏双开：同时显示“浮窗布局”和“任务栏行情布局”两个子组，共享“显示分隔线”
        ui.bar_dual_open.setChecked(True)
        self.qt_app.processEvents()
        self.assertFalse(ui.float_layout_subgroup.isHidden())
        self.assertFalse(ui.taskbar_layout_subgroup.isHidden())
        self.assertFalse(ui.cb_grid_row.isHidden())
        self.assertFalse(ui.line_interval_row.isHidden())
        self.assertEqual(ui.float_paging_mode_label.text(), "浮窗翻页方式")
        self.assertEqual(ui.taskbar_paging_mode_label.text(), "任务栏翻页方式")

        # 切回浮窗模式后保留所有任务栏设置值
        ui.bar_enabled.setChecked(False)
        self.qt_app.processEvents()
        self.assertFalse(ui.taskbar_opacity_row.isHidden())
        self.assertEqual((ui.taskbar_opacity_pct.value(), ui.taskbar_rows.value()), (43, 4))
        self.assertEqual(window.view_options.taskbar_opacity_pct, 43)
        self.assertFalse(window.get_taskbar_appearance()[3])

    def test_taskbar_automatic_color_locks_manual_color_and_preserves_shared_color_mode(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=True, taskbar_color="#123456", unicolor=False)
        ui = dialog.ui
        ui.taskbar_auto_color.click()
        self.assertTrue(window.view_options.taskbar_auto_color)
        self.assertFalse(ui.btn_taskbar_color.isEnabled())
        self.assertEqual(window.view_options.taskbar_color, "#123456")
        for dark, color in ((True, "#FFFFFF"), (False, "#000000")):
            with patch("stockwidget.ui.floating.widget.is_dark_theme", return_value=dark):
                dialog._apply_theme_stylesheet()
                self.assertEqual(ui.btn_taskbar_color.text().strip(), color)
                self.assertEqual(window.view_options.taskbar_color, "#123456")
                self.assertFalse(window.get_taskbar_appearance()[3])
        ui.taskbar_auto_color.click()
        self.assertTrue(ui.btn_taskbar_color.isEnabled())
        self.assertEqual(ui.btn_taskbar_color.text().strip(), "#123456")
        self.assertFalse(window.unicolor)

    def test_float_layout_controls_and_dock_icon_are_bound_in_native_groups(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(taskbar_enabled=False, taskbar_drag_enable=True)
        ui = dialog.ui
        for group in (ui.gb_app, ui.gb_data_setting, ui.gb_layout):
            self.assertIs(type(group), QGroupBox)
        self.assertIsNone(dialog.findChild(QGroupBox, "gb_bar_mode"))
        self.assertEqual(ui.gb_layout.title(), "布局与翻页")
        self.assertIsNone(dialog.findChild(QGroupBox, "gb_paging"))
        self.assertTrue(ui.taskbar_drag_enable.isChecked())
        ui.taskbar_drag_enable.setChecked(False)
        self.assertFalse(window.view_options.taskbar_drag_enable)
        ui.rb_layout_matrix.setChecked(True)
        self.assertEqual(window.view_options.float_layout_mode, "matrix")
        self.assertFalse(ui.float_matrix_container.isHidden())
        self.assertTrue(ui.float_limit_container.isHidden())
        self.assertEqual((ui.sb_float_matrix_rows.minimum(), ui.sb_float_matrix_rows.maximum()), (2, 10))
        self.assertEqual((ui.sb_float_matrix_cols.minimum(), ui.sb_float_matrix_cols.maximum()), (2, 10))
        self.assertEqual(ui.sb_float_matrix_rows.width(), 74)
        self.assertEqual(ui.sb_float_matrix_cols.width(), 74)
        ui.sb_float_matrix_rows.setValue(4)
        ui.sb_float_matrix_cols.setValue(3)
        ui.rb_matrix_col_major.setChecked(True)
        self.assertEqual(window.view_options.float_matrix_rows, 4)
        self.assertEqual(window.view_options.float_matrix_cols, 3)
        self.assertEqual(window.view_options.float_matrix_order, "col_major")
        ui.rb_layout_vertical.setChecked(True)
        self.assertTrue(ui.float_matrix_container.isHidden())
        self.assertFalse(ui.float_limit_container.isHidden())
        # 限制显示数量开关与数量步进框同行显示
        self.assertTrue(ui.cb_float_limit_enabled_row.isAncestorOf(ui.cb_float_limit_enabled))
        self.assertTrue(ui.cb_float_limit_enabled_row.isAncestorOf(ui.sb_float_max_items))
        self.assertEqual(ui.cb_float_limit_enabled_title.text(), "限制显示数量")
        # 行间距与列间距不显示 "+"
        ui.slider_line_interval.setValue(3)
        self.assertEqual(ui.label_current_line_interval.text(), "3 px")
        ui.menubar_item_spacing.setValue(6)
        self.assertEqual(ui.menubar_item_spacing_label.text(), "6 px")
        # 已移除的冗余说明文字不再存在
        for removed in (
            "bar_sync_metrics_description", "cb_grid_description",
            "cb_show_dock_icon_description", "cb_float_limit_enabled_description",
            "menubar_auto_color_description", "btn_menubar_color_description",
            "taskbar_auto_color_description", "btn_taskbar_color_description",
        ):
            self.assertIsNone(dialog.findChild(QWidget, removed), removed)
        ui.cb_float_limit_enabled.setChecked(True)
        ui.sb_float_max_items.setValue(6)
        self.assertEqual(window.view_options.float_max_items, 6)

    def test_all_spinboxes_require_focus_before_wheel_adjustment_and_clear_focus_outside(self):
        self.enable_windows_taskbar()
        dialog, _ = self._make_dialog(float_limit_enabled=True, float_layout_mode="matrix", hide_enabled=True)
        ui = dialog.ui
        dialog.show()
        from PySide6.QtWidgets import QAbstractSpinBox
        spins = dialog.findChildren(QAbstractSpinBox)
        self.assertGreaterEqual(len(spins), 6)
        for spin in spins:
            with self.subTest(spin=spin.objectName()):
                self.assertEqual(spin.focusPolicy(), Qt.FocusPolicy.StrongFocus)
                spin.clearFocus()
                before = spin.value() if hasattr(spin, "value") else spin.time()
                event = QWheelEvent(
                    QPointF(spin.rect().center()),
                    QPointF(spin.mapToGlobal(spin.rect().center())),
                    QPoint(), QPoint(0, 120),
                    Qt.NoButton, Qt.NoModifier, Qt.ScrollUpdate, False,
                )
                self.assertTrue(dialog.eventFilter(spin, event))
                after = spin.value() if hasattr(spin, "value") else spin.time()
                self.assertEqual(after, before)
                spin.setFocus()
                self.qt_app.processEvents()
                if spin.isVisible():
                    self.assertFalse(dialog.eventFilter(spin, event))
                    dialog._handle_outside_press(dialog.ui.gb_app)
                    self.assertFalse(spin.hasFocus())

    def test_pill_toggle_button_distinguishes_inactive_hover_and_active_states(self):
        from PySide6.QtGui import QHoverEvent
        with patch("sys.platform", "darwin"):
            dialog, _ = self._make_dialog(menubar_auto_color=False)
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
            dialog.show()
            pill = dialog.ui.menubar_auto_color
            self.assertEqual(pill.text(), "自动")
            self.assertTrue(dialog.ui.btn_menubar_color_row.isAncestorOf(pill))
            self.assertTrue(dialog.ui.btn_menubar_color_row.isAncestorOf(dialog.ui.btn_menubar_color))
            self.assertFalse(pill.isChecked())
            self.assertEqual(pill.visual_state(), "inactive")
            inactive_img = pill.grab().toImage()
            self.qt_app.sendEvent(
                pill,
                QHoverEvent(QEvent.Type.HoverEnter, QPointF(pill.rect().center()),
                            QPointF(pill.rect().center()), QPointF(-1, -1)),
            )
            self.assertEqual(pill.visual_state(), "hover")
            hover_img = pill.grab().toImage()
            pill.setChecked(True)
            self.assertEqual(pill.visual_state(), "active_hover")
            self.qt_app.sendEvent(
                pill,
                QHoverEvent(QEvent.Type.HoverLeave, QPointF(-1, -1),
                            QPointF(-1, -1), QPointF(pill.rect().center())),
            )
            self.assertEqual(pill.visual_state(), "active")
            active_img = pill.grab().toImage()
            self.assertNotEqual(inactive_img, hover_img)
            self.assertNotEqual(hover_img, active_img)
            self.assertNotEqual(inactive_img, active_img)
            self.assertFalse(dialog.ui.btn_menubar_color.isEnabled())

    def test_sidebar_navigation_preserves_edits_and_reaches_scrolled_settings(self):
        dialog, window = self._make_dialog()
        dialog.resize(640, 400)
        dialog.show()
        self.qt_app.processEvents()
        navigation = dialog.ui.settings_navigation
        self.assertTrue(dialog.ui.watchlist.isVisible())
        pages = (
            dialog.ui.watchlist,
            dialog.ui.data,
            dialog.ui.floating,
            dialog.ui.general,
            dialog.ui.shortcuts,
            dialog.ui.about,
        )
        for index, page in enumerate(pages):
            item = navigation.item(index)
            QTest.mouseClick(navigation.viewport(), Qt.LeftButton,
                             pos=navigation.visualItemRect(item).center())
            self.qt_app.processEvents()
            self.assertTrue(page.isVisible())
            self.assertFalse(item.icon().isNull())
            self.assertEqual(dialog.ui.settings_pages.currentIndex(), index)
        navigation.setCurrentRow(1)
        dialog.ui.sb_interval.setValue(7)
        dialog.ui.cb_head.setChecked(True)
        navigation.setCurrentRow(1)
        self.qt_app.processEvents()
        scroll = dialog.ui.data_scroll
        self.assertGreater(scroll.verticalScrollBar().maximum(), 0)
        scroll.ensureWidgetVisible(dialog.ui.gb_layout)
        dialog.ui.cb_float_limit_enabled.setChecked(True)
        dialog.ui.sb_float_max_items.setValue(20)
        offset = scroll.verticalScrollBar().value()
        navigation.setCurrentRow(0)
        navigation.setFocus()
        QTest.keyClick(navigation, Qt.Key_Down)
        self.assertTrue(dialog.ui.data.isVisible())
        self.assertEqual(window.refresh_seconds, 7)
        self.assertTrue(window.header_visible)
        navigation.setCurrentRow(4)
        self.assertEqual(scroll.verticalScrollBar().value(), offset)
        self.assertEqual(window.view_options.float_max_items, 20)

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

        with (
            patch.object(dialog, "_exec_update_dialog", return_value="update") as prompt,
            patch("stockwidget.ui.settings.dialog.QDesktopServices.openUrl") as open_url,
        ):
            dialog._on_update_check_finished((True, "9.9.9"))
            prompt.assert_called_once()
            self.assertTrue(prompt.call_args.kwargs["has_update"])
            self.assertEqual(prompt.call_args.kwargs["latest_version"], "9.9.9")
            self.assertEqual(dialog.ui.version_status_dot.status, "yellow")
            open_url.assert_called_once()
            self.assertEqual(
                open_url.call_args.args[0].toString(),
                "https://github.com/sbr0574/StockWidget/releases",
            )

        with patch.object(dialog, "_exec_update_dialog", return_value="close") as prompt:
            dialog._on_update_check_finished((False, "1.4.1"))
            prompt.assert_called_once()
            self.assertFalse(prompt.call_args.kwargs["has_update"])
            self.assertEqual(prompt.call_args.kwargs["latest_version"], "1.4.1")
            self.assertEqual(dialog.ui.version_status_dot.status, "green")

        with patch.object(dialog, "_exec_update_dialog", return_value="close") as prompt:
            dialog._on_update_check_finished((False, None, "网络错误"))
            prompt.assert_called_once()
            self.assertEqual(prompt.call_args.kwargs["error"], "网络错误")
            self.assertEqual(dialog.ui.version_status_dot.status, "red")

    def test_about_sections_are_ordered_and_reachable_in_both_themes(self):
        dialog, window = self._make_dialog()
        dialog.show()
        ui = dialog.ui
        ui.settings_pages.setCurrentWidget(ui.about)
        for mode in ("light", "dark"):
            window.set_view_options(color_mode=mode)
            self.qt_app.processEvents()
            groups = (ui.gb_update, ui.gb_code_lists, ui.gb_about)
            self.assertEqual([group.title() for group in groups], ["更新", "证券数据", "软件信息"])
            self.assertTrue(ui.table_code_lists.isHidden())
            self.assertEqual(ui.label_about_info.minimumHeight(), 0)
            self.assertNotIn("<p", ui.label_about_info.text())
            self.assertNotIn("手动下载", ui.label_about_info.text())
            info_lines = ui.label_about_info.text().split("<br>")
            self.assertEqual(len(info_lines), 2)
            for token in ("StockWidget", "© 2026 sbr0574", "Apache-2.0 License"):
                self.assertIn(token, info_lines[0])
            for token in ("GitHub 仓库", "Gitee 镜像", "使用帮助", "问题反馈"):
                self.assertIn(token, info_lines[1])
            self.assertTrue(ui.about_version_row.isAncestorOf(ui.update_progress))
            self.assertTrue(ui.about_version_row.isAncestorOf(ui.update_status_row))
            self.assertLess(ui.about_version_row.geometry().bottom(), ui.update_channel_row.geometry().top())
            for first, second in zip(groups, groups[1:]):
                self.assertLess(first.geometry().bottom(), second.geometry().top())
            for widget in (ui.btn_reset_settings, ui.rb_update_development, ui.btn_manual_download,
                           ui.btn_check_update, ui.cb_auto_download, ui.cb_auto_install,
                           ui.label_data_state, ui.btn_toggle_code_lists, ui.label_about_info):
                ui.about_scroll.ensureWidgetVisible(widget)
                self.qt_app.processEvents()
                viewport = ui.about_scroll.viewport()
                self.assertTrue(viewport.rect().contains(widget.mapTo(viewport, widget.rect().center())))
                self.assertEqual(ui.about_scroll.horizontalScrollBar().maximum(), 0)
            self.assertTrue(ui.gb_code_lists.isAncestorOf(ui.label_data_state))
            self.assertTrue(ui.gb_about.isAncestorOf(ui.label_about_info))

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
