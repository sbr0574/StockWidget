"""macOS 组框标题的原生边框、留白与勾选交互；可在 Cocoa 会话验证。"""

from unittest.mock import patch

from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QFontInfo
from PySide6.QtTest import QTest
from PySide6.QtWidgets import (
    QApplication,
    QGroupBox,
    QStyle,
    QStyleOptionButton,
    QStyleOptionGroupBox,
)

from tests.support import SettingsTestCase


class MacOSSettingsTests(SettingsTestCase):
    def test_group_titles_match_content_and_leave_space_for_frames_and_rows(self):
        with patch("sys.platform", "darwin"):
            dialog, window = self._make_dialog(menubar_enabled=True, menubar_sync_metrics=False)
            dialog.show()
            for mode in ("light", "dark"):
                window.set_view_options(color_mode=mode)
                for page, scroll in ((dialog.ui.general, dialog.ui.general_scroll),
                                     (dialog.ui.data, dialog.ui.data_scroll),
                                     (dialog.ui.floating, dialog.ui.floating_scroll)):
                    dialog.ui.settings_pages.setCurrentWidget(page)
                    self.qt_app.processEvents()
                    groups = [group for group in page.findChildren(QGroupBox) if group.isVisibleTo(page)]
                    for group in groups:
                        with self.subTest(mode=mode, group=group.title()):
                            option = QStyleOptionGroupBox()
                            group.initStyleOption(option)
                            label = group.style().subControlRect(
                                QStyle.CC_GroupBox, option, QStyle.SC_GroupBoxLabel, group)
                            frame = group.style().subControlRect(
                                QStyle.CC_GroupBox, option, QStyle.SC_GroupBoxFrame, group)
                            self.assertEqual(QFontInfo(group.font()).pixelSize(),
                                             QFontInfo(dialog.font()).pixelSize())
                            self.assertGreaterEqual(label.height(), group.fontMetrics().height())
                            self.assertTrue(group.rect().contains(label))
                            self.assertGreaterEqual(frame.top() - label.bottom(), 4)
                            self.assertFalse(group.isFlat())
                            item = group.layout().itemAt(0)
                            first = item.widget() or item.layout()
                            top = first.geometry().top()
                            self.assertGreaterEqual(top, 25)
                            self.assertGreaterEqual(top - frame.top(), 10)
                    for previous, current in zip(groups, groups[1:]):
                        if previous.parentWidget() is current.parentWidget():
                            self.assertGreaterEqual(current.y() - previous.geometry().bottom(), 10)
                    self.assertEqual(scroll.horizontalScrollBar().maximum(), 0)

    def test_checkable_title_and_checkbox_toggle_after_font_and_theme_changes(self):
        with patch("sys.platform", "darwin"):
            dialog, window = self._make_dialog()
            dialog.show()
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
            group = dialog.ui.gb_scheduled_hide
            self.assertFalse(group.isCheckable())
            toggle = dialog.ui.cb_hide_enabled
            for mode in ("light", "dark"):
                window.set_view_options(color_mode=mode)
                dialog.ui.general_scroll.ensureWidgetVisible(group)
                self.qt_app.processEvents()
                before = window.hide_enabled
                QTest.mouseClick(toggle, Qt.LeftButton, pos=toggle.rect().center())
                self.qt_app.processEvents()
                self.assertEqual(window.hide_enabled, not before)
                self.assertEqual(toggle.isChecked(), window.hide_enabled)
                self.assertEqual(dialog.ui.btn_add_hide_time.isEnabled(), window.hide_enabled)
                self.assertTrue(dialog.ui.cb_hide_enabled_row.isAncestorOf(dialog.ui.label_hide_status))
                self.assertGreater(dialog.ui.label_hide_status.geometry().top(), dialog.ui.cb_hide_enabled_title.geometry().bottom())

    def test_settings_controls_align_edges_and_center_indicators(self):
        with patch("sys.platform", "darwin"):
            dialog, _window = self._make_dialog()
            dialog.show()

            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
            self.qt_app.processEvents()
            general_content = dialog.ui.general_scroll.widget()
            auto_start_right = dialog.ui.cb_auto_start.mapTo(
                general_content, QPoint(dialog.ui.cb_auto_start.width(), 0)
            ).x()
            float_top_right = dialog.ui.cb_float_on_top.mapTo(
                general_content, QPoint(dialog.ui.cb_float_on_top.width(), 0)
            ).x()
            hide_tray_right = dialog.ui.cb_hide_tray_icon.mapTo(
                general_content, QPoint(dialog.ui.cb_hide_tray_icon.width(), 0)
            ).x()
            self.assertLessEqual(abs(auto_start_right - float_top_right), 1)
            self.assertLessEqual(abs(auto_start_right - hide_tray_right), 1)

            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.data)
            self.qt_app.processEvents()
            data_content = dialog.ui.data_scroll.widget()
            bar_enabled_right = dialog.ui.bar_enabled.mapTo(
                data_content, QPoint(dialog.ui.bar_enabled.width(), 0)
            ).x()
            grid_right = dialog.ui.cb_grid.mapTo(
                data_content, QPoint(dialog.ui.cb_grid.width(), 0)
            ).x()
            self.assertLessEqual(abs(bar_enabled_right - grid_right), 1)
            for label in (
                dialog.ui.label_current_line_interval,
                dialog.ui.menubar_item_spacing_label,
            ):
                self.assertTrue(bool(label.alignment() & Qt.AlignmentFlag.AlignRight))
                label_right = label.mapTo(data_content, QPoint(label.width(), 0)).x()
                self.assertLessEqual(abs(label_right - grid_right), 2)

            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
            self.qt_app.processEvents()
            self.assertFalse(dialog.ui.cmb_font.isEditable())
            floating_content = dialog.ui.floating_scroll.widget()
            fg_right = dialog.ui.btn_fg_color.mapTo(
                floating_content, QPoint(dialog.ui.btn_fg_color.width(), 0)
            ).x()
            unicolor_right = dialog.ui.cb_unicolor.mapTo(
                floating_content, QPoint(dialog.ui.cb_unicolor.width(), 0)
            ).x()
            self.assertLessEqual(abs(fg_right - unicolor_right), 2)
            for label in (
                dialog.ui.label_current_font_size,
                dialog.ui.menubar_font_size_label,
                dialog.ui.label_bg_alpha,
                dialog.ui.label_all_alpha,
                dialog.ui.label_chart_bg_alpha,
                dialog.ui.label_chart_all_alpha,
                dialog.ui.menubar_opacity_pct_label,
            ):
                self.assertTrue(bool(label.alignment() & Qt.AlignmentFlag.AlignRight))
                label_right = label.mapTo(floating_content, QPoint(label.width(), 0)).x()
                self.assertLessEqual(abs(label_right - fg_right), 2)

            app_style = QApplication.style()
            if app_style is not None and app_style.objectName().lower() == "macos":
                radio = dialog.ui.rb_color_light
                radio_opt = QStyleOptionButton()
                radio.initStyleOption(radio_opt)
                radio_ind = radio.style().subElementRect(
                    QStyle.SubElement.SE_RadioButtonIndicator, radio_opt, radio
                )
                self.assertLessEqual(abs(radio_ind.center().y() - radio.rect().center().y()), 1)

                dialog.ui.settings_pages.setCurrentWidget(dialog.ui.shortcuts)
                self.qt_app.processEvents()
                checkbox = dialog.ui.cb_hotkey_hide
                check_opt = QStyleOptionButton()
                checkbox.initStyleOption(check_opt)
                check_ind = checkbox.style().subElementRect(
                    QStyle.SubElement.SE_CheckBoxIndicator, check_opt, checkbox
                )
                self.assertLessEqual(abs(check_ind.center().y() - checkbox.rect().center().y()), 1)
