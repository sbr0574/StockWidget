"""设置按操作顺序展示常用内容，滚动后仍能完整访问次要选项。"""

import ctypes
from ctypes import wintypes
from unittest.mock import Mock, patch

from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QFont
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QCheckBox, QGroupBox, QLabel, QSlider, QStyle, QStyleOptionGroupBox, QStyleOptionSlider, QStyleOptionSpinBox, QWidget
from shiboken6 import delete

from stockwidget.platform import titlebar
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

    def test_page_reset_actions_live_in_headers_and_update_check_lives_in_update_group(self):
        dialog, window = self._make_dialog()
        dialog.show()
        ui = dialog.ui
        expected_headers = (
            (ui.watchlist, ui.watchlist_scroll, ui.watchlist_title, ui.btn_clear_watchlist, "清空自选列表"),
            (ui.data, ui.data_scroll, ui.data_title, ui.btn_reset_data, "恢复默认显示"),
            (ui.floating, ui.floating_scroll, ui.floating_title, ui.btn_reset_appearance, "恢复默认外观"),
            (ui.general, ui.general_scroll, ui.general_title, ui.btn_reset_general, "恢复默认配置"),
            (ui.shortcuts, ui.shortcuts_scroll, ui.shortcuts_title, ui.btn_reset_shortcuts, "恢复默认快捷键"),
            (ui.about, ui.about_scroll, ui.about_title, ui.btn_reset_settings, "清空所有设置"),
        )
        for page, scroll, title, button, text in expected_headers:
            with self.subTest(page=page.objectName()):
                ui.settings_pages.setCurrentWidget(page)
                scroll.ensureWidgetVisible(button)
                self.qt_app.processEvents()
                self.assertEqual(button.text(), text)
                self.assertEqual((button.width(), button.height()), (124, 28))
                self.assertTrue(button.property("destructive"))
                self.assertGreaterEqual(button.width(), button.sizeHint().width())
                self.assertLessEqual(abs(button.geometry().center().y() - title.geometry().center().y()), 2)
                self.assertGreater(button.geometry().left(), title.geometry().right())
                self.assertTrue(scroll.viewport().rect().contains(
                    button.mapTo(scroll.viewport(), button.rect().bottomRight())))
                self.assertEqual(scroll.horizontalScrollBar().maximum(), 0)

        # 自选列表工具栏：左侧添加/删除/置顶缩小为紧凑宽度，右侧“清空持仓信息”与页眉重置按钮同宽对齐。
        ui.settings_pages.setCurrentWidget(ui.watchlist)
        self.qt_app.processEvents()
        for compact_btn in (ui.btn_add, ui.btn_del, ui.btn_top):
            self.assertEqual((compact_btn.width(), compact_btn.height()), (72, 28))
        self.assertEqual(ui.btn_clear_holdings.text(), "清空持仓信息")
        self.assertEqual((ui.btn_clear_holdings.width(), ui.btn_clear_holdings.height()), (124, 28))
        self.assertTrue(ui.btn_clear_holdings.property("destructive"))
        self.assertGreater(ui.btn_clear_holdings.geometry().left(), ui.btn_top.geometry().right())

        window.set_has_update(True)
        self.qt_app.processEvents()
        nav = ui.settings_navigation
        from stockwidget.ui.controls.settings_widgets import NavigationItemDelegate
        self.assertEqual(nav.item(5).text(), "关于")
        self.assertEqual(nav.item(5).data(NavigationItemDelegate.STATUS_DOT_ROLE), "yellow")
        self.assertLessEqual(nav.sizeHintForColumn(0), nav.viewport().width())
        ui.settings_pages.setCurrentWidget(ui.about)
        ui.about_scroll.ensureWidgetVisible(ui.btn_reset_settings)
        self.qt_app.processEvents()
        self.assertTrue(ui.gb_update.isAncestorOf(ui.btn_check_update))
        self.assertLess(ui.btn_reset_settings.geometry().bottom(), ui.gb_update.geometry().top())
        for button in (ui.btn_check_update, ui.btn_reset_settings):
            self.assertTrue(ui.about_scroll.viewport().rect().contains(
                button.mapTo(ui.about_scroll.viewport(), button.rect().bottomRight())))
        self.assertEqual(ui.about_scroll.horizontalScrollBar().maximum(), 0)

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
            (dialog.ui.gb_data, (dialog.ui.float_metric_dir_row, dialog.ui.float_metric_pool,
                                 dialog.ui.float_dual_align_row, dialog.ui.cb_head)),
            (dialog.ui.gb_layout, (dialog.ui.bar_enabled_row, dialog.ui.bar_dual_open_row,
                                   dialog.ui.float_layout_subgroup, dialog.ui.taskbar_layout_subgroup,
                                   dialog.ui.rb_layout_vertical, dialog.ui.rb_layout_horizontal,
                                   dialog.ui.rb_layout_matrix, dialog.ui.taskbar_layout_row,
                                   dialog.ui.cb_grid, dialog.ui.cb_float_limit_enabled,
                                   dialog.ui.sb_float_max_items, dialog.ui.menubar_max_items,
                                   dialog.ui.taskbar_rows, dialog.ui.sb_taskbar_max_items,
                                   dialog.ui.taskbar_matrix_container, dialog.ui.float_paging_settings,
                                   dialog.ui.menubar_paging_settings, dialog.ui.taskbar_paging_settings,
                                   dialog.ui.page_interval_row, dialog.ui.slider_line_interval,
                                   dialog.ui.menubar_item_spacing)),
            (dialog.ui.gb_metric_options, (dialog.ui.cmb_name_length, dialog.ui.cb_code_visible,
                                           dialog.ui.cb_type_visible, dialog.ui.cmb_unit_mode,
                                           dialog.ui.cmb_average_period, dialog.ui.mini_chart_options)),
            (dialog.ui.gb_app, (dialog.ui.cb_auto_start, dialog.ui.cb_show_dock_icon,
                                dialog.ui.cb_hide_tray_icon_row)),
            (dialog.ui.gb_fcn, (dialog.ui.cb_float_on_top, dialog.ui.cb_force_top,
                                dialog.ui.cb_click_through, dialog.ui.cb_boundary_check,
                                dialog.ui.cb_edge_hide, dialog.ui.taskbar_drag_enable_row)),
            (dialog.ui.general, (dialog.ui.gb_app, dialog.ui.gb_fcn,
                                 dialog.ui.gb_scheduled_hide, dialog.ui.data_directory_settings)),
            (dialog.ui.gb_update, (dialog.ui.version_status_dot, dialog.ui.label_version_state,
                                   dialog.ui.label_latest_version, dialog.ui.btn_manual_download,
                                   dialog.ui.btn_check_update, dialog.ui.cb_auto_download,
                                   dialog.ui.cb_auto_install)),
            (dialog.ui.floating, (dialog.ui.gb_theme, dialog.ui.gb_text,
                                  dialog.ui.gb_background, dialog.ui.gb_icon)),
            (dialog.ui.gb_theme, (dialog.ui.rb_color_system, dialog.ui.rb_color_light, dialog.ui.rb_color_dark,
                                  dialog.ui.cb_accent_follow_system, dialog.ui.btn_accent_color)),
            (dialog.ui.gb_text, (dialog.ui.cmb_font, dialog.ui.slider_font_size,
                                 dialog.ui.menubar_font_size, dialog.ui.taskbar_font_size,
                                 dialog.ui.btn_fg_color, dialog.ui.menubar_auto_color, dialog.ui.btn_menubar_color,
                                 dialog.ui.taskbar_auto_color, dialog.ui.btn_taskbar_color,
                                 dialog.ui.cb_unicolor, dialog.ui.btn_up_color,
                                 dialog.ui.btn_down_color, dialog.ui.btn_neutral_color)),
            (dialog.ui.gb_background, (dialog.ui.btn_bg_color, dialog.ui.rb_float_bg_transparent,
                                       dialog.ui.rb_float_bg_blur, dialog.ui.rb_float_bg_glass,
                                       dialog.ui.slider_bg_alpha, dialog.ui.slider_all_alpha,
                                       dialog.ui.cb_chart_sync_opacity, dialog.ui.rb_chart_bg_transparent,
                                       dialog.ui.rb_chart_bg_blur, dialog.ui.rb_chart_bg_glass,
                                       dialog.ui.slider_chart_bg_alpha, dialog.ui.slider_chart_all_alpha,
                                       dialog.ui.menubar_opacity_pct, dialog.ui.taskbar_opacity_pct)),
        ):
            for control in controls:
                self.assertTrue(group.isAncestorOf(control), (group.objectName(), control.objectName()))
        self.assertIsNone(dialog.findChild(QGroupBox, "gb_bar_mode"))
        self.assertEqual(dialog.ui.chart_enabled_title.text(), "允许单击条目显示行情图表")
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
        self.qt_app.processEvents()
        self.assertEqual(
            dialog.ui.data_directory.mapTo(dialog.ui.data_directory_settings, QPoint()).y(),
            dialog.ui.btn_data_directory.mapTo(dialog.ui.data_directory_settings, QPoint()).y(),
        )
        self.assertGreater(
            dialog.ui.btn_data_directory.mapTo(dialog.ui.data_directory_settings, QPoint()).x(),
            dialog.ui.data_directory.mapTo(dialog.ui.data_directory_settings, QPoint()).x(),
        )
        self.assertEqual(
            dialog.ui.gb_appLayout.indexOf(dialog.ui.cb_hide_tray_icon_row),
            dialog.ui.gb_appLayout.indexOf(dialog.ui.cb_show_dock_icon_row) + 1,
        )
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.about)
        with patch.object(dialog, "app", Mock(app_version="2.3", _has_update=True, _latest_version="9.9.9")):
            window.set_has_update(True)
            dialog.refresh_about()
            self.qt_app.processEvents()
            self.assertFalse(dialog.ui.label_latest_version.isHidden())
            self.assertGreater(
                dialog.ui.label_latest_version.mapTo(dialog.ui.gb_update, QPoint()).y(),
                dialog.ui.label_version_state.mapTo(dialog.ui.gb_update, QPoint()).y(),
            )
            # 版本状态行应横跨整个更新卡片宽度，避免右侧留空而过早换行
            self.assertGreaterEqual(dialog.ui.label_latest_version.width(), 300)
            self.assertLessEqual(dialog.ui.label_latest_version.height(), 28)
            self.assertIn("发现新版本 v9.9.9", dialog.ui.label_latest_version.text())
            self.assertTrue(dialog.ui.update_status_row.isHidden())
            self.assertNotIn("手动下载", dialog.ui.label_about_info.text())
        window.set_has_update(False)
        dialog._manual_version_status = "green"
        dialog.refresh_about()
        self.qt_app.processEvents()
        self.assertEqual(dialog.ui.label_latest_version.text(), "当前已是最新版本")
        self.assertTrue(dialog.ui.update_status_row.isHidden())
        dialog._manual_version_status = None
        dialog.refresh_about()
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
        self.qt_app.processEvents()
        self.assertLess(dialog.ui.gb_theme.geometry().bottom(), dialog.ui.gb_text.geometry().top())
        self.assertLess(dialog.ui.gb_text.geometry().bottom(), dialog.ui.gb_background.geometry().top())
        self.assertLess(dialog.ui.gb_background.geometry().bottom(), dialog.ui.gb_icon.geometry().top())
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.data)
        self.qt_app.processEvents()
        self.assertLess(dialog.ui.gb_data.geometry().bottom(), dialog.ui.gb_layout.geometry().top())
        self.assertLess(dialog.ui.gb_layout.geometry().bottom(), dialog.ui.gb_metric_options.geometry().top())
        # 指标显示组首项为指标排列方向；原共用排布行与任务栏独立方向行已移除
        self.assertEqual(dialog.ui.gb_dataLayout.indexOf(dialog.ui.float_metric_dir_row), 0)
        self.assertEqual(dialog.ui.gb_dataLayout.indexOf(dialog.ui.float_metric_pool), 1)
        self.assertIsNone(dialog.findChild(QWidget, "bar_sync_metrics_row"))
        self.assertIsNone(dialog.findChild(QWidget, "taskbar_metric_dir_row"))
        # 布局与翻页内部顺序：系统栏两开关 -> 浮窗布局子组 -> 任务栏行情布局子组 -> 菜单栏数量 -> 显示分隔线 -> 翻页/间距
        layout = dialog.ui.gb_layoutLayout
        self.assertEqual(layout.indexOf(dialog.ui.bar_enabled_row), 0)
        self.assertEqual(layout.indexOf(dialog.ui.bar_dual_open_row), 1)
        self.assertEqual(layout.indexOf(dialog.ui.float_layout_subgroup), 2)
        self.assertEqual(layout.indexOf(dialog.ui.taskbar_layout_subgroup), 3)
        self.assertGreater(layout.indexOf(dialog.ui.cb_grid_row), layout.indexOf(dialog.ui.taskbar_layout_subgroup))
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
        dialog, _ = self._make_dialog(taskbar_enabled=False, taskbar_offset=-80)
        dialog.show()
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
        self.qt_app.processEvents()
        self.assertIsNone(dialog.findChild(QWidget, "taskbar_offset_row"))
        self.assertFalse(dialog.ui.taskbar_font_size_row.isHidden())
        self.assertFalse(dialog.ui.taskbar_opacity_row.isHidden())
        dialog.ui.floating_scroll.ensureWidgetVisible(dialog.ui.btn_taskbar_color)
        self.qt_app.processEvents()
        self.assertTrue(dialog.ui.btn_taskbar_color.isVisible())
        self.assertEqual(dialog.ui.floating_scroll.horizontalScrollBar().maximum(), 0)
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
        self.qt_app.processEvents()
        self.assertTrue(dialog.ui.cb_show_dock_icon_row.isHidden())
        self.assertFalse(dialog.ui.taskbar_drag_enable_row.isHidden())
        self.assertEqual(dialog.ui.general_scroll.horizontalScrollBar().maximum(), 0)

        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.data)
        self.qt_app.processEvents()
        self.assertFalse(dialog.ui.bar_enabled_row.isHidden())
        self.assertFalse(dialog.ui.float_layout_subgroup.isHidden())
        self.assertTrue(dialog.ui.taskbar_layout_subgroup.isHidden())
        self.assertTrue(dialog.ui.taskbar_paging_settings.isHidden())
        self.assertEqual(dialog.ui.data_scroll.horizontalScrollBar().maximum(), 0)

        # 切换到任务栏模式和双开模式后，布局子组与翻页控件立即可见且不溢出（横纵指标方向均不溢出）
        for dual_open in (False, True):
            for metric_dir in ("column", "row"):
                with self.subTest(dual_open=dual_open, metric_dir=metric_dir):
                    dialog.ui.bar_dual_open.setChecked(dual_open)
                    dialog.ui.bar_enabled.setChecked(True)
                    (dialog.ui.rb_metric_row if metric_dir == "row" else dialog.ui.rb_metric_col).click()
                    self.qt_app.processEvents()
                    self.assertFalse(dialog.ui.taskbar_layout_subgroup.isHidden())
                    self.assertFalse(dialog.ui.taskbar_rows_row.isHidden())
                    self.assertFalse(dialog.ui.taskbar_paging_settings.isHidden())
                    self.assertEqual(dialog.ui.float_layout_subgroup.isHidden(), not dual_open)
                    self.assertEqual(dialog.ui.data_scroll.horizontalScrollBar().maximum(), 0)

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
            (dialog.ui.data, dialog.ui.data_scroll, dialog.ui.gb_data),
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

    def test_page_titles_group_titles_and_setting_titles_align_left_and_titles_are_bold(self):
        dialog, _window = self._make_dialog(menubar_enabled=True, menubar_sync_metrics=False)
        dialog.show()
        ui = dialog.ui
        self.qt_app.processEvents()
        self.assertGreaterEqual(ui.settings_sidebar_title.font().weight(), QFont.Weight.Bold)
        self.assertEqual(ui.settings_sidebar_title.font().pixelSize(), ui.watchlist_title.font().pixelSize())
        pages = (
            (ui.watchlist, ui.watchlist_content, ui.watchlist_title),
            (ui.data, ui.data_content, ui.data_title),
            (ui.general, ui.general_content, ui.general_title),
            (ui.shortcuts, ui.shortcuts_content, ui.shortcuts_title),
            (ui.floating, ui.floating_content, ui.floating_title),
            (ui.about, ui.about_content, ui.about_title),
        )
        for page, content, page_title in pages:
            with self.subTest(page=page.objectName()):
                ui.settings_pages.setCurrentWidget(page)
                self.qt_app.processEvents()
                self.assertEqual(page_title.indent(), 0)
                self.assertGreaterEqual(page_title.font().weight(), QFont.Weight.Bold)
                expected_left = page_title.mapTo(content, QPoint()).x() + 14
                for group in page.findChildren(QGroupBox):
                    if not group.isVisibleTo(page):
                        continue
                    opt = QStyleOptionGroupBox()
                    group.initStyleOption(opt)
                    gx = group.mapTo(content, QPoint()).x()
                    part = QStyle.SC_GroupBoxCheckBox if group.isCheckable() else QStyle.SC_GroupBoxLabel
                    sub_rect = group.style().subControlRect(QStyle.CC_GroupBox, opt, part, group)
                    self.assertEqual(gx + sub_rect.left(), expected_left, group.objectName())
                for child in content.findChildren(QWidget):
                    if not isinstance(child, (QLabel, QCheckBox)):
                        continue
                    if not child.isVisibleTo(content):
                        continue
                    if child.property("subGroupTitle"):
                        self.assertEqual(child.mapTo(content, QPoint()).x(), expected_left, child.objectName())
                        continue
                    if not child.property("settingTitle"):
                        continue
                    if child.objectName() in (
                        "float_paging_settings_layout_label_1",
                        "bar_displayed_label",
                    ):
                        continue
                    parent = child.parentWidget()
                    in_subcard = None
                    while parent is not None and parent is not content:
                        if parent.property("settingsSubGroupCard"):
                            in_subcard = parent
                            break
                        parent = parent.parentWidget()
                    if in_subcard is not None:
                        card_expected = in_subcard.mapTo(content, QPoint()).x() + 11
                        self.assertEqual(child.mapTo(content, QPoint()).x(), card_expected, child.objectName())
                        continue
                    self.assertEqual(child.mapTo(content, QPoint()).x(), expected_left, child.objectName())

    def test_windows_integrated_titlebar_layout_nccalcsize_and_nchittest(self):
        fake_user32 = Mock()
        fake_user32.GetWindowLongW.return_value = 0
        fake_user32.IsZoomed.return_value = 0
        fake_user32.GetDpiForWindow.return_value = 144  # 150% DPI
        fake_user32.GetSystemMetricsForDpi.side_effect = lambda metric, _dpi: 6 if metric != 92 else 4

        def fake_get_window_rect(_hwnd, rect_ptr):
            rect = ctypes.cast(rect_ptr, ctypes.POINTER(wintypes.RECT)).contents
            rect.left, rect.top, rect.right, rect.bottom = -100, 50, 780, 630
            return 1

        fake_user32.GetWindowRect.side_effect = fake_get_window_rect
        fake_dwmapi = Mock()
        fake_dwmapi.DwmSetWindowAttribute.return_value = 0

        with (
            patch("stockwidget.ui.settings.dialog.integrated_titlebar_mode", return_value="windows"),
            patch("stockwidget.platform.titlebar.integrated_titlebar_mode", return_value="windows"),
            patch("stockwidget.platform.titlebar._get_windows_titlebar_apis", return_value=(fake_user32, fake_dwmapi)),
            patch("stockwidget.platform.titlebar.is_windows_11", return_value=True),
        ):
            dialog, window = self._make_dialog()
            dialog.show()
            self.qt_app.processEvents()

            self.assertEqual(dialog._titlebar_mode, "windows")
            self.assertIsNotNone(dialog._caption_bar)
            self.assertEqual(dialog.ui.settings_sidebar.geometry().top(), 0)
            self.assertEqual(dialog._caption_bar.geometry().top(), 0)
            self.assertGreaterEqual(fake_dwmapi.DwmExtendFrameIntoClientArea.call_count, 1)
            self.assertGreaterEqual(fake_dwmapi.DwmSetWindowAttribute.call_count, 2)

            window.set_view_options(color_mode="dark")
            self.qt_app.processEvents()
            self.assertTrue(dialog._caption_bar.btn_close._dark)

            # WM_NCCALCSIZE: normal keeps rect unchanged; maximized insets by frame + padded border.
            params = titlebar._NCCALCSIZE_PARAMS()
            params.rgrc[0] = wintypes.RECT(0, 0, 1920, 1080)
            msg = wintypes.MSG()
            msg.hWnd = int(dialog.winId())
            msg.message = titlebar.WM_NCCALCSIZE
            msg.wParam = 1
            msg.lParam = ctypes.addressof(params)
            self.assertEqual(dialog.nativeEvent(b"windows_generic_MSG", ctypes.addressof(msg)), (True, 0))
            self.assertEqual((params.rgrc[0].left, params.rgrc[0].top, params.rgrc[0].right, params.rgrc[0].bottom),
                             (0, 0, 1920, 1080))

            fake_user32.IsZoomed.return_value = 1
            self.assertEqual(dialog.nativeEvent(b"windows_generic_MSG", ctypes.addressof(msg)), (True, 0))
            self.assertEqual((params.rgrc[0].left, params.rgrc[0].top, params.rgrc[0].right, params.rgrc[0].bottom),
                             (10, 10, 1910, 1070))

            # WM_NCHITTEST: corners, edges, negative monitor coords, caption drag bar, and caption buttons.
            fake_user32.IsZoomed.return_value = 0

            def hit_test(gx: int, gy: int):
                hit_msg = wintypes.MSG()
                hit_msg.hWnd = int(dialog.winId())
                hit_msg.message = titlebar.WM_NCHITTEST
                hit_msg.lParam = ((gy & 0xFFFF) << 16) | (gx & 0xFFFF)
                return titlebar.handle_windows_titlebar_event(
                    dialog, b"windows_generic_MSG", ctypes.addressof(hit_msg),
                    is_drag_pos=dialog._is_titlebar_drag_pos,
                )

            self.assertEqual(hit_test(-99, 51), (True, titlebar.HTTOPLEFT))
            self.assertEqual(hit_test(779, 51), (True, titlebar.HTTOPRIGHT))
            self.assertEqual(hit_test(300, 51), (True, titlebar.HTTOP))
            self.assertEqual(hit_test(300, 629), (True, titlebar.HTBOTTOM))
            # Empty caption strip returns HTCAPTION; close button returns None (handled by Qt as HTCLIENT).
            self.assertEqual(hit_test(300, 66), (True, titlebar.HTCAPTION))
            self.assertIsNone(hit_test(760, 66))
            # Maximized disables resize borders so top-right corner clicks Close directly.
            fake_user32.IsZoomed.return_value = 1
            self.assertIsNone(hit_test(779, 51))
