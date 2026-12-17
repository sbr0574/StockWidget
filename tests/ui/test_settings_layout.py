"""设置按操作顺序展示常用内容，滚动后仍能完整访问次要选项。"""

from unittest.mock import patch

from PySide6.QtCore import QPoint, Qt
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QSlider, QStyle, QStyleOptionSlider, QStyleOptionSpinBox, QWidget
from shiboken6 import delete

from stockwidget.ui.history import HistoryDialog

from tests.support import SettingsTestCase


class SettingsLayoutTests(SettingsTestCase):
    def test_combo_popups_keep_rounded_corners_and_keyboard_selection(self):
        dialog, window = self._make_dialog(name_length=0)
        dialog.show()
        ui = dialog.ui
        with patch("stockwidget.ui.controls.style.is_cocoa", return_value=False):
            for page, scroll, combo in ((ui.data, ui.data_scroll, ui.cmb_name_length),
                                        (ui.floating, ui.floating_scroll, ui.cmb_font)):
                ui.settings_pages.setCurrentWidget(page)
                self.qt_app.processEvents()
                scroll.ensureWidgetVisible(combo)
                for mode in ("light", "dark"):
                    window.set_view_options(color_mode=mode)
                    combo.showPopup()
                    self.qt_app.processEvents()
                    view = combo.view()
                    popup = view.window()
                    self.assertTrue(popup.isVisible())
                    self.assertTrue(popup.windowFlags() & Qt.NoDropShadowWindowHint)
                    image = popup.grab().toImage()
                    for x in (0, image.width() - 1):
                        for y in (0, image.height() - 1):
                            self.assertEqual(image.pixelColor(x, y).alpha(), 0)
                    background = image.pixelColor(image.width() // 2, round(3 * image.devicePixelRatio()))
                    self.assertGreater(background.alpha(), 230)
                    self.assertEqual(background.lightness() < 128, mode == "dark")
                    current = combo.currentIndex()
                    QTest.keyClick(view, Qt.Key_Down)
                    QTest.keyClick(view, Qt.Key_Escape)
                    self.assertEqual(combo.currentIndex(), current)
                    self.assertFalse(popup.isVisible())
                if combo is ui.cmb_name_length:
                    combo.showPopup()
                    QTest.keyClick(view, Qt.Key_Down)
                    QTest.keyClick(view, Qt.Key_Return)
                    self.assertEqual(window.current_config()["name_length"], -1)

    def test_stepper_arrows_and_color_segments_use_the_full_hit_area(self):
        dialog, window = self._make_dialog()
        dialog.show()
        ui = dialog.ui
        ui.settings_pages.setCurrentWidget(ui.data)
        self.qt_app.processEvents()
        spin = ui.sb_interval
        spin.setValue(4)
        option = QStyleOptionSpinBox()
        spin.initStyleOption(option)
        for part, expected in ((QStyle.SC_SpinBoxUp, 5), (QStyle.SC_SpinBoxDown, 4)):
            button = spin.style().subControlRect(QStyle.CC_SpinBox, option, part, spin)
            self.assertFalse(button.intersects(spin.lineEdit().geometry()))
            QTest.mouseClick(spin, Qt.LeftButton, pos=button.center())
            self.assertEqual(window.refresh_seconds, expected)
        ui.settings_pages.setCurrentWidget(ui.floating)
        self.qt_app.processEvents()
        for choice, mode in ((ui.rb_color_dark, "dark"), (ui.rb_color_light, "light")):
            QTest.mouseClick(choice, Qt.LeftButton, pos=QPoint(choice.width() - 4, choice.height() // 2))
            self.assertEqual(window.view_options.color_mode, mode)

    def test_settings_sliders_jump_accurately_when_clicking_track_and_support_drag(self):
        dialog, window = self._make_dialog(font_size=5, bg_alpha_pct=20, opacity_pct=40, menubar_opacity_pct=50)
        dialog.show()
        ui = dialog.ui
        ui.settings_pages.setCurrentWidget(ui.floating)
        self.qt_app.processEvents()

        def slider_x_for(slider: QSlider, value: int) -> int:
            opt = QStyleOptionSlider()
            slider.initStyleOption(opt)
            groove = slider.style().subControlRect(QStyle.CC_Slider, opt, QStyle.SC_SliderGroove, slider)
            handle = slider.style().subControlRect(QStyle.CC_Slider, opt, QStyle.SC_SliderHandle, slider)
            span = groove.right() - handle.width() + 1 - groove.x()
            left = groove.x() + QStyle.sliderPositionFromValue(slider.minimum(), slider.maximum(), value, span, opt.upsideDown)
            return left + handle.width() // 2

        # 小范围滑块（5~15）点击轨道中间应精准落到目标值，不再因 pageStep=10 跳到两端。
        font_slider = ui.slider_font_size
        for target, y in ((10, 4), (7, 24), (13, font_slider.height() // 2), (5, 14), (15, 14)):
            QTest.mouseClick(font_slider, Qt.LeftButton, pos=QPoint(slider_x_for(font_slider, target), y))
            self.qt_app.processEvents()
            self.assertEqual(font_slider.value(), target)
            self.assertEqual(window.current_config()["font_size"], target)
            self.assertEqual(ui.label_current_font_size.text(), f"{target} pt")

        # 点击轨道按住不放并拖动：按下和拖动时即时更新数字预览，松开后提交目标值。
        bg_slider = ui.slider_bg_alpha
        initial_bg = window.bg_alpha_pct
        QTest.mousePress(bg_slider, Qt.LeftButton, pos=QPoint(slider_x_for(bg_slider, 55), 14))
        self.qt_app.processEvents()
        self.assertEqual(ui.label_bg_alpha.text(), "55%")
        self.assertEqual(window.bg_alpha_pct, initial_bg)
        QTest.mouseMove(bg_slider, pos=QPoint(slider_x_for(bg_slider, 82), 14))
        self.qt_app.processEvents()
        self.assertEqual(ui.label_bg_alpha.text(), "82%")
        self.assertEqual(window.bg_alpha_pct, initial_bg)
        QTest.mouseRelease(bg_slider, Qt.LeftButton, pos=QPoint(slider_x_for(bg_slider, 82), 14))
        self.qt_app.processEvents()
        self.assertEqual(bg_slider.value(), 82)
        self.assertEqual(window.bg_alpha_pct, 82)
        self.assertEqual(ui.label_bg_alpha.text(), "82%")

        # 禁用状态的滑块点击轨道不改变值。
        ui.slider_all_alpha.setEnabled(False)
        QTest.mouseClick(ui.slider_all_alpha, Qt.LeftButton, pos=QPoint(slider_x_for(ui.slider_all_alpha, 90), 14))
        self.qt_app.processEvents()
        self.assertEqual(ui.slider_all_alpha.value(), 40)

        # 所有设置页滑块均已安装点击定位过滤器（包含任务栏与菜单栏页）。
        all_sliders = dialog.findChildren(QSlider)
        self.assertGreaterEqual(len(all_sliders), 10)
        for slider in all_sliders:
            self.assertTrue(hasattr(slider, "_click_filter"), slider.objectName())

    def test_appearance_reset_lives_in_header_and_update_actions_live_below_about_group(self):
        dialog, window = self._make_dialog()
        dialog.show()
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
        self.qt_app.processEvents()
        button, title = dialog.ui.btn_reset_appearance, dialog.ui.floating_title
        self.assertLessEqual(abs(button.geometry().center().y() - title.geometry().center().y()), 2)
        self.assertGreater(button.geometry().left(), title.geometry().right())
        self.assertTrue(dialog.ui.floating_scroll.viewport().rect().contains(
            button.mapTo(dialog.ui.floating_scroll.viewport(), button.rect().bottomRight())))
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.shortcuts)
        self.qt_app.processEvents()
        reset_btn, shortcuts_title = dialog.ui.btn_reset_shortcuts, dialog.ui.shortcuts_title
        self.assertTrue(reset_btn.property("destructive"))
        self.assertGreaterEqual(reset_btn.width(), reset_btn.sizeHint().width())
        self.assertLessEqual(abs(reset_btn.geometry().center().y() - shortcuts_title.geometry().center().y()), 2)
        self.assertGreater(reset_btn.geometry().left(), shortcuts_title.geometry().right())
        self.assertTrue(dialog.ui.shortcuts_scroll.viewport().rect().contains(
            reset_btn.mapTo(dialog.ui.shortcuts_scroll.viewport(), reset_btn.rect().bottomRight())))
        window.set_has_update(True)
        self.qt_app.processEvents()
        nav = dialog.ui.settings_navigation
        self.assertEqual(nav.item(6).text(), "关于（更新可用）")
        self.assertLessEqual(nav.sizeHintForColumn(0), nav.viewport().width())
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.about)
        dialog.ui.about_scroll.ensureWidgetVisible(dialog.ui.btn_reset_settings)
        self.qt_app.processEvents()
        for button in (dialog.ui.btn_check_update, dialog.ui.btn_reset_settings):
            self.assertIs(button.parentWidget(), dialog.ui.about_content)
            self.assertFalse(dialog.ui.gb_about.isAncestorOf(button))
            self.assertGreater(button.geometry().top(), dialog.ui.gb_about.geometry().bottom())
            self.assertTrue(dialog.ui.about_scroll.viewport().rect().contains(
                button.mapTo(dialog.ui.about_scroll.viewport(), button.rect().bottomRight())))
        self.assertEqual(dialog.ui.about_scroll.horizontalScrollBar().maximum(), 0)

    def test_settings_remains_an_independent_window_when_quotes_are_hidden_or_minimized(self):
        dialog, window = self._make_dialog(float_on_top=True)
        window.show()
        dialog.show()
        self.qt_app.processEvents()
        self.assertIsNone(dialog.windowHandle().transientParent())
        self.assertFalse(dialog.windowFlags() & Qt.WindowStaysOnTopHint)
        self.assertTrue(window.close())
        self.qt_app.processEvents()
        self.assertTrue(dialog.isVisible())
        dialog.showMinimized()
        self.qt_app.processEvents()
        self.assertFalse(window.isVisible())
        dialog.showNormal()
        dialog.close()
        self.assertFalse(window.isVisible())

    def test_dock_policy_follows_all_visible_normal_windows(self):
        from stockwidget.platform import window as window_platform

        dialog, window = self._make_dialog()
        extra = QWidget(None, Qt.Window)
        popup = HistoryDialog(window)
        self.addCleanup(delete, extra)

        def sync_dock_icon():
            # 让图表显示等其他窗口事件继续使用实际的 Qt 后端。
            with patch.object(window_platform, "is_cocoa", return_value=True):
                window_platform.sync_macos_dock_icon()

        with (
            patch("stockwidget.ui.settings.dialog.sync_macos_dock_icon", new=sync_dock_icon),
            patch.object(window_platform, "_set_macos_activation_policy") as policy,
        ):
            dialog.show()
            self.qt_app.processEvents()
            policy.assert_called_with(0)
            extra.show()
            popup.show()
            policy.reset_mock()
            dialog.hide()
            self.qt_app.processEvents()
            policy.assert_called_with(0)
            extra.hide()
            sync_dock_icon()
            policy.assert_called_with(1)
            popup.hide()
            self.qt_app.processEvents()

    def test_data_general_and_appearance_keep_controls_in_their_responsible_group(self):
        dialog, window = self._make_dialog(chart_enabled=True, name_length=2)
        dialog.show()
        for group, controls in (
            (dialog.ui.gb_data_setting, (dialog.ui.sb_interval, dialog.ui.cb_chart_enabled)),
            (dialog.ui.gb_data, (dialog.ui.float_metric_pool, dialog.ui.cb_head)),
            (dialog.ui.gb_metric_options, (dialog.ui.cmb_name_length, dialog.ui.cb_code_visible,
                                           dialog.ui.cb_type_visible, dialog.ui.cmb_unit_mode,
                                           dialog.ui.cmb_average_period, dialog.ui.mini_chart_options)),
            (dialog.ui.general, (dialog.ui.gb_fcn, dialog.ui.float_row_settings, dialog.ui.float_split_settings)),
            (dialog.ui.floating, (dialog.ui.gb_theme, dialog.ui.gb_text, dialog.ui.gb_background, dialog.ui.gb_icon)),
            (dialog.ui.gb_theme, (dialog.ui.rb_color_system, dialog.ui.rb_color_light, dialog.ui.rb_color_dark,
                                  dialog.ui.cb_accent_follow_system, dialog.ui.btn_accent_color)),
            (dialog.ui.gb_text, (dialog.ui.cmb_font, dialog.ui.slider_font_size, dialog.ui.slider_line_interval,
                                 dialog.ui.btn_fg_color, dialog.ui.cb_unicolor, dialog.ui.btn_up_color,
                                 dialog.ui.btn_down_color, dialog.ui.btn_neutral_color)),
            (dialog.ui.gb_background, (dialog.ui.btn_bg_color, dialog.ui.rb_float_bg_transparent,
                                       dialog.ui.rb_float_bg_blur, dialog.ui.rb_float_bg_glass,
                                       dialog.ui.slider_bg_alpha, dialog.ui.slider_all_alpha,
                                       dialog.ui.cb_chart_sync_opacity, dialog.ui.rb_chart_bg_transparent,
                                       dialog.ui.rb_chart_bg_blur, dialog.ui.rb_chart_bg_glass,
                                       dialog.ui.slider_chart_bg_alpha, dialog.ui.slider_chart_all_alpha)),
        ):
            for control in controls:
                self.assertTrue(group.isAncestorOf(control))
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
        self.qt_app.processEvents()
        self.assertLess(dialog.ui.gb_theme.geometry().bottom(), dialog.ui.gb_text.geometry().top())
        self.assertLess(dialog.ui.gb_text.geometry().bottom(), dialog.ui.gb_background.geometry().top())
        self.assertLess(dialog.ui.gb_background.geometry().bottom(), dialog.ui.gb_icon.geometry().top())
        for page, scroll in ((dialog.ui.data, dialog.ui.data_scroll), (dialog.ui.general, dialog.ui.general_scroll),
                             (dialog.ui.floating, dialog.ui.floating_scroll)):
            dialog.ui.settings_pages.setCurrentWidget(page)
            self.qt_app.processEvents()
            self.assertEqual(scroll.horizontalScrollBar().maximum(), 0)
        for title, control in ((dialog.ui.chart_enabled_title, dialog.ui.cb_chart_enabled),
                               (dialog.ui.cb_auto_hide_title, dialog.ui.cb_auto_hide),
                               (dialog.ui.cb_unicolor_title, dialog.ui.cb_unicolor)):
            with self.subTest(setting=title.objectName()):
                self.assertEqual(title.height(), 28)
                self.assertLessEqual(abs(title.geometry().center().y() - control.geometry().center().y()), 1)
        dialog.ui.cmb_name_length.setCurrentIndex(dialog.ui.cmb_name_length.findData(0))
        self.assertEqual(window.current_config()["name_length"], 0)
        window.set_name_length(-1)
        self.assertEqual(dialog.ui.cmb_name_length.currentData(), -1)
        dialog.ui.cb_chart_enabled.setChecked(False)
        self.assertFalse(window.view_options.chart_enabled)

    def test_taskbar_settings_remain_accessible_without_an_offset_control(self):
        self.enable_windows_taskbar()
        dialog, _ = self._make_dialog(taskbar_enabled=True, taskbar_offset=-80)
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.taskbar)
        dialog.show()
        self.qt_app.processEvents()
        self.assertIsNone(dialog.findChild(QWidget, "taskbar_offset_row"))
        self.assertTrue(dialog.ui.btn_taskbar_color.isVisible())
        self.assertEqual(dialog.ui.taskbar_scroll.horizontalScrollBar().maximum(), 0)

    def test_shortcut_labels_editors_and_status_fit_the_shortcuts_page(self):
        self.enable_windows_taskbar()
        dialog, _ = self._make_dialog()
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.shortcuts)
        dialog.show()
        scroll = dialog.ui.shortcuts_scroll
        for key, checkbox, editor in dialog._hotkey_rows:
            with self.subTest(shortcut=key):
                checkbox.setChecked(True)
                scroll.ensureWidgetVisible(editor)
                self.qt_app.processEvents()
                self.assertGreaterEqual(checkbox.width(), checkbox.sizeHint().width())
                status = dialog._hotkey_status[key]
                self.assertLess(checkbox.geometry().right(), editor.geometry().left())
                self.assertLess(editor.geometry().right(), status.geometry().left())
                for control in (checkbox, editor, status):
                    bounds = control.rect().translated(control.mapTo(scroll.viewport(), QPoint()))
                    self.assertTrue(scroll.viewport().rect().contains(bounds))
        global_editor_left = dialog.ui.keyseq_hide.mapTo(dialog.ui.shortcuts_content, QPoint()).x()
        for action, checkbox, editor in dialog._chart_shortcut_rows:
            with self.subTest(chart_shortcut=action):
                checkbox.setChecked(True)
                scroll.ensureWidgetVisible(editor)
                self.qt_app.processEvents()
                self.assertGreaterEqual(checkbox.width(), checkbox.sizeHint().width())
                status = dialog._chart_shortcut_status[action]
                self.assertLess(checkbox.geometry().right(), editor.geometry().left())
                self.assertLess(editor.geometry().right(), status.geometry().left())
                self.assertEqual(editor.mapTo(dialog.ui.shortcuts_content, QPoint()).x(), global_editor_left)
                for control in (checkbox, editor, status):
                    bounds = control.rect().translated(control.mapTo(scroll.viewport(), QPoint()))
                    self.assertTrue(scroll.viewport().rect().contains(bounds))
        self.assertEqual(scroll.horizontalScrollBar().maximum(), 0)

    def test_common_data_and_window_controls_are_reachable_without_scrolling(self):
        dialog, _window = self._make_dialog()
        dialog.show()
        for page, scroll, control in (
            (dialog.ui.data, dialog.ui.data_scroll, dialog.ui.float_metric_pool),
            (dialog.ui.general, dialog.ui.general_scroll, dialog.ui.gb_fcn),
        ):
            with self.subTest(page=page.objectName()):
                dialog.ui.settings_pages.setCurrentWidget(page)
                self.qt_app.processEvents()
                bounds = control.rect().translated(control.mapTo(scroll.viewport(), QPoint()))
                self.assertTrue(scroll.viewport().rect().intersects(bounds))
                self.assertEqual(scroll.verticalScrollBar().value(), 0)
                self.assertEqual(scroll.horizontalScrollBar().maximum(), 0)

    def test_preview_and_detailed_charts_remain_accessible_after_metric_options(self):
        dialog, _window = self._make_dialog()
        dialog.show()
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.data)
        self.qt_app.processEvents()
        scroll = dialog.ui.data_scroll
        for control in (dialog.ui.average_period_row, dialog.ui.mini_chart_options, dialog.ui.chart_enabled_row):
            scroll.ensureWidgetVisible(control)
            self.qt_app.processEvents()
            bounds = control.rect().translated(control.mapTo(scroll.viewport(), QPoint()))
            self.assertTrue(scroll.viewport().rect().contains(bounds))
        self.assertEqual(scroll.horizontalScrollBar().maximum(), 0)
