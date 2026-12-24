"""Menu actions follow the visible surface and retain shared state ownership."""

from unittest.mock import Mock, patch

from PySide6.QtCore import QEvent, QPoint, QRect, Qt
from PySide6.QtGui import QContextMenuEvent, QColor, QCursor, QIcon, QImage, QPalette
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QStyleOptionMenuItem
from shiboken6 import delete, isValid

from stockwidget.ui.controls.style import accent_color
from stockwidget.ui.history import HistoryDialog
from stockwidget.ui.menus import TrayIcon, build_history_menu
from tests.support import PagingTestCase


def visible_menu_structure(menu):
    return [
        "---" if action.isSeparator() else action.text()
        for action in menu.actions()
        if action.isSeparator() or action.isVisible()
    ]


def actions(menu):
    return {action.text(): action for action in menu.actions() if not action.isSeparator()}


class MenuBehaviorTests(PagingTestCase):
    def setUp(self):
        super().setUp()
        self.menus = []

    def tearDown(self):
        for menu in self.menus:
            delete(menu)
        super().tearDown()

    def menu(self, surface="float"):
        menu = self.win.build_context_menu(surface)
        self.menus.append(menu)
        return menu

    def test_windows_float_context_is_deferred_and_releases_submenus(self):
        self.win.show()
        self.app.processEvents()
        point = self.win.rect().center()
        with patch("sys.platform", "win32"), patch("stockwidget.ui.menus._QuoteMenu.exec") as execute:
            for _ in range(3):
                event = QContextMenuEvent(QContextMenuEvent.Mouse, point, self.win.mapToGlobal(point))
                self.app.sendEvent(self.win, event)
                self.assertTrue(event.isAccepted())
                self.assertIsNone(getattr(self.win, "_context_menu", None))
                self.app.processEvents()
                menu = self.win._context_menu
                self.assertTrue(menu.isVisible())
                sub = actions(menu)["排序"].menu()
                self.assertIs(menu.style(), sub.style())
                sub.popup(menu.pos())
                self.app.processEvents()
                sub.close()
                menu.close()
                self.assertIsNone(self.win._context_menu)
                self.app.sendPostedEvents(None, QEvent.DeferredDelete)
                self.assertFalse(isValid(menu))
                self.assertFalse(isValid(sub))
            execute.assert_not_called()

    def test_windows_hide_before_deferred_menu_suppresses_popup(self):
        self.win.show()
        point = self.win.rect().center()
        with patch("sys.platform", "win32"), patch.object(self.win, "build_context_menu") as build:
            self.win.contextMenuEvent(QContextMenuEvent(QContextMenuEvent.Mouse, point, self.win.mapToGlobal(point)))
            self.win.hide()
            self.app.processEvents()
            build.assert_not_called()

    def test_sort_menu_follows_visible_column_order_and_omits_unavailable_fields(self):
        self.win.set_visible_metrics(["change_pct", "kline", "price"])
        sort = actions(self.menu())["排序"].menu()
        self.assertEqual(list(actions(sort)), ["涨幅", "现价", "恢复自选顺序"])
        self.assertFalse(actions(sort)["恢复自选顺序"].isEnabled())

    def test_independent_taskbar_sort_changes_shared_rows_and_can_be_cleared_from_float(self):
        self.win.set_visible_metrics(["name"])
        self.win.set_view_options(taskbar_enabled=True, taskbar_sync_metrics=False, taskbar_metrics=["price"])
        sort = actions(self.menu("taskbar"))["排序"].menu()
        actions(actions(sort)["现价"].menu())["降序"].trigger()
        self.assertEqual(self.win.quotes.sort_header, "现价")
        self.assertEqual(self.win.quotes._ordered_rows[0]["现价"], "50")
        self.assertEqual(self.win.model._rows[0][0], "标的5")
        self.assertEqual(self.win.taskbar_model._rows[0][0], "50")

        float_sort = actions(actions(self.menu())["排序"].menu())
        current = float_sort["现价（当前排序，未显示）"].menu()
        self.assertTrue(actions(current)["降序"].isChecked())
        actions(current)["升序"].trigger()
        self.assertEqual(self.win.quotes._ordered_rows[0]["现价"], "10")
        float_sort["恢复自选顺序"].trigger()
        self.assertIsNone(self.win.quotes.sort_header)
        self.assertEqual(self.win.model._rows[0][0], "标的1")

    def test_chart_only_surface_disables_sort_until_a_shared_sort_needs_clearing(self):
        self.win.set_visible_metrics(["kline"])
        self.win.set_view_options(taskbar_enabled=True)
        self.assertFalse(actions(self.menu())["排序"].isEnabled())
        self.win.quotes.set_sort("现价", Qt.DescendingOrder)
        sort = actions(self.menu())["排序"]
        self.assertTrue(sort.isEnabled())
        actions(sort.menu())["恢复自选顺序"].trigger()
        self.assertIsNone(self.win.quotes.sort_header)
        self.assertFalse(actions(self.menu())["排序"].isEnabled())

    def test_removing_sort_metric_from_one_surface_preserves_it_until_neither_uses_it(self):
        self.win.set_visible_metrics(["name", "price"])
        self.win.set_view_options(taskbar_enabled=True, taskbar_metrics=["price"])
        self.win.quotes.set_sort("现价", Qt.DescendingOrder)
        self.win.set_visible_metrics(["name"])
        self.assertEqual(self.win.quotes.sort_header, "现价")
        self.assertEqual(self.win.model._rows[0][0], "标的5")
        self.win.quotes.float_page = self.win.quotes.taskbar_page = 1
        self.win.set_view_options(taskbar_metrics=["name"])
        self.assertIsNone(self.win.quotes.sort_header)
        self.assertEqual((self.win.quotes.float_page, self.win.quotes.taskbar_page), (0, 0))
        self.assertEqual(self.win.model._rows[0][0], "标的1")

    def test_inactive_independent_metrics_cannot_keep_or_start_a_sort(self):
        for changes in ({"taskbar_enabled": False}, {"taskbar_sync_metrics": True}):
            with self.subTest(changes=changes):
                self.win.set_visible_metrics(["name"])
                self.win.set_view_options(taskbar_enabled=True, taskbar_sync_metrics=False,
                                          taskbar_metrics=["price"])
                self.win.quotes.set_sort("现价", Qt.DescendingOrder)
                self.assertEqual(self.win.quotes.sort_header, "现价")
                self.win.set_view_options(**changes)
                self.assertIsNone(self.win.quotes.sort_header)
                self.win.quotes.set_sort("现价", Qt.DescendingOrder)
                self.assertIsNone(self.win.quotes.sort_header)
                self.assertEqual(self.win.view_options.taskbar_metrics, ["price"])

    def test_taskbar_metrics_and_dual_row_respect_sync_while_separator_and_color_are_shared(self):
        self.win.set_visible_metrics(["name"])
        self.win.set_unicolor(False)
        self.win.set_grid_visible(False)
        self.win.set_view_options(
            taskbar_sync_metrics=True,
            taskbar_metrics=["volume"],
            float_lines=1,
            taskbar_lines=1,
        )
        menu = actions(self.menu("taskbar"))
        self.assertNotIn("双行显示", menu)
        self.assertNotIn("双列显示", menu)
        self.assertNotIn("双行显示", actions(self.menu("float")))
        self.assertNotIn("双列显示", actions(self.menu("float")))
        actions(menu["显示指标"].menu())["现价"].trigger()
        menu["显示分隔线"].trigger()
        menu["统一颜色"].trigger()
        self.assertEqual(self.win.visible_metrics, ["name", "price"])
        self.assertTrue(self.win.grid_visible)
        self.assertTrue(self.win.unicolor)
        self.assertEqual(self.win.view_options.taskbar_metrics, ["volume"])
        self.win.set_view_options(taskbar_sync_metrics=False)
        menu = actions(self.menu("taskbar"))
        actions(menu["显示指标"].menu())["现价"].trigger()
        menu["显示分隔线"].trigger()
        menu["统一颜色"].trigger()
        self.assertEqual(self.win.view_options.taskbar_metrics, ["volume", "price"])
        self.assertFalse(self.win.grid_visible)
        self.assertFalse(self.win.unicolor)
        self.assertFalse(self.win.get_taskbar_appearance()[3])
        self.assertEqual(self.win.visible_metrics, ["name", "price"])
        # 开启双行后浮窗右键菜单中“显示表头”应置灰不可用。
        self.win.set_view_options(float_lines=2)
        self.assertFalse(actions(self.menu("float"))["显示表头"].isEnabled())

    def test_taskbar_auto_color_updates_saved_preference_without_changing_shared_color_mode(self):
        self.win.set_view_options(taskbar_auto_color=False)
        self.win.set_unicolor(False)
        self.assertNotIn("自动配色", actions(self.menu("float")))
        action = actions(self.menu("taskbar"))["自动配色"]
        self.assertTrue(action.isEnabled())
        self.assertFalse(action.isChecked())
        action.trigger()
        self.assertTrue(self.win.current_config()["taskbar_auto_color"])
        self.assertFalse(self.win.unicolor)
        self.win.set_fg_color(QColor("orange"))
        action = actions(self.menu("taskbar"))["自动配色"]
        self.assertTrue(action.isEnabled())
        self.assertTrue(action.isChecked())
        action.trigger()
        self.assertFalse(self.win.current_config()["taskbar_auto_color"])
        self.assertFalse(self.win.get_taskbar_appearance()[3])

    def test_quote_menus_apply_and_check_opacity_for_their_own_surfaces(self):
        self.enterContext(patch("stockwidget.ui.menus.macos_liquid_glass_supported", return_value=True))
        menu = actions(self.menu())["背景样式"].menu()
        self.assertEqual(list(actions(menu)), ["20%", "40%", "60%", "80%", "100%", "液态玻璃", "背景模糊"])
        self.assertFalse(any(action.isChecked() for action in menu.actions()))
        actions(menu)["40%"].trigger()
        self.assertEqual(self.win.current_config()["opacity_pct"], 40)
        self.assertAlmostEqual(self.win.windowOpacity(), .4, delta=1/255)
        self.assertTrue(actions(actions(self.menu())["背景样式"].menu())["40%"].isChecked())
        self.assertEqual(self.win.view_options.taskbar_opacity_pct, 50)

        taskbar = actions(self.menu("taskbar"))["不透明度"].menu()
        self.assertEqual(list(actions(taskbar)), ["20%", "40%", "60%", "80%", "100%"])
        actions(taskbar)["80%"].trigger()
        self.assertEqual(self.win.current_config()["taskbar_opacity_pct"], 80)
        self.assertEqual(self.win.current_config()["opacity_pct"], 40)
        reopened = actions(self.menu("taskbar"))["不透明度"].menu()
        self.assertTrue(actions(reopened)["80%"].isChecked())

    def test_quit_item_is_red_on_all_quote_menus(self):
        tray = TrayIcon(QIcon(), "Test", on_toggle=self.win.toggle_win,
                        on_open_settings=Mock(), on_quit=Mock(), source=self.win)
        try:
            for menu in (tray.contextMenu(), self.menu(), self.menu("taskbar")):
                for dark in (False, True):
                    palette = menu.palette()
                    palette.setColor(QPalette.Window, QColor("black" if dark else "white"))
                    menu.setPalette(palette)
                    item = QStyleOptionMenuItem()
                    menu.initStyleOption(item, actions(menu)["退出"])
                    color = item.palette.color(QPalette.Text)
                    self.assertGreater(color.red(), color.green() + 50)
        finally:
            delete(tray.contextMenu())
            delete(tray)

    def test_cocoa_tray_opens_the_styled_menu_from_either_mouse_button(self):
        with patch("stockwidget.ui.menus.is_cocoa", return_value=True), \
                patch("stockwidget.ui.menus.tray_click_toggles", return_value=False):
            toggle = Mock()
            tray = TrayIcon(QIcon(), "Test", on_toggle=toggle, on_open_settings=Mock(),
                            on_quit=Mock(), source=self.win)
            try:
                self.assertIsNone(tray.contextMenu())
                with patch.object(tray._menu, "popup") as popup:
                    tray.activated.emit(TrayIcon.Trigger)
                    tray.activated.emit(TrayIcon.Context)
                    self.assertEqual(popup.call_count, 2)
                toggle.assert_not_called()
            finally:
                delete(tray._menu)
                delete(tray)

    def test_cocoa_tray_first_popup_matches_size_hint_and_second_click_closes_menu(self):
        with patch("stockwidget.ui.menus.is_cocoa", return_value=True), \
                patch("stockwidget.ui.menus.tray_click_toggles", return_value=False):
            tray = TrayIcon(QIcon(), "Test", on_toggle=self.win.toggle_win,
                            on_open_settings=Mock(), on_quit=Mock(), source=self.win)
            try:
                with patch.object(tray, "geometry", return_value=QRect(100, 0, 24, 24)), \
                        patch.object(QCursor, "pos", return_value=QPoint(110, 10)):
                    tray.activated.emit(TrayIcon.Trigger)
                    self.assertTrue(tray._menu.isVisible())
                    self.assertEqual(tray._menu.size(), tray._menu.sizeHint())
                    self.assertLess(tray._menu.width(), 260)

                    tray.activated.emit(TrayIcon.Trigger)
                    self.assertFalse(tray._menu.isVisible())

                    # Simulate Qt Popup dismissing on status icon press immediately before activated fires.
                    tray.activated.emit(TrayIcon.Trigger)
                    self.assertTrue(tray._menu.isVisible())
                    tray._menu.close()
                    self.assertFalse(tray._menu.isVisible())
                    tray.activated.emit(TrayIcon.Trigger)
                    self.assertFalse(tray._menu.isVisible())
                    tray.activated.emit(TrayIcon.Trigger)
                    self.assertTrue(tray._menu.isVisible())
            finally:
                tray._menu.close()
                delete(tray._menu)
                delete(tray)
                self.app.processEvents()

    def test_tray_location_stops_on_pointer_press_and_keeps_the_same_drag(self):
        self.win.show()
        self.win.set_window_opacity_percent(40)
        self.app.processEvents()
        tray = TrayIcon(QIcon(), "Test", on_toggle=self.win.toggle_win,
                        on_open_settings=Mock(), on_quit=Mock(), source=self.win)
        try:
            menu = tray.contextMenu()
            locate = actions(menu)["显示浮窗位置"]
            before = self.win.current_config()
            locate.trigger()
            self.assertEqual(self.win.windowOpacity(), 1.0)
            image = self.win.grab().toImage()
            self.assertEqual(image.pixelColor(image.width() // 2, 1), accent_color())
            self.assertEqual(self.win.current_config(), before)

            menu.aboutToShow.emit()
            self.assertTrue(locate.isChecked())
            locate.trigger()
            self.assertFalse(self.win.position_controller.locating)
            self.assertAlmostEqual(self.win.windowOpacity(), .4, delta=1/255)

            locate.trigger()
            start = self.win.table.viewport().mapTo(self.win, QPoint(4, 4))
            window_handle = self.win.windowHandle()
            QTest.mousePress(window_handle, Qt.LeftButton, pos=start)
            self.assertFalse(self.win.position_controller.locating)
            self.assertAlmostEqual(self.win.windowOpacity(), .4, delta=1/255)
            self.assertIsNotNone(self.win._drag_pos)
            original = self.win.pos()
            delta = QPoint(22, 20)
            QTest.mouseMove(window_handle, start + delta)
            self.assertEqual(self.win.pos(), original + delta)
            QTest.mouseRelease(window_handle, Qt.LeftButton, pos=self.win.mapFromGlobal(original + start + delta))
            menu.aboutToShow.emit()
            self.assertFalse(locate.isChecked())
        finally:
            delete(tray.contextMenu())
            delete(tray)

    def test_tray_locates_the_taskbar_in_place_and_disables_location_when_hidden(self):
        controller = self.make_controller()
        self.win.set_view_options(taskbar_enabled=True)
        self.win.set_display_mode("taskbar")
        self.win.set_view_options(taskbar_opacity_pct=20)
        self.app.processEvents()
        self.assertTrue(controller._active)
        self.assertFalse(self.win.isVisible())
        location = self.win.position_controller
        tray = TrayIcon(QIcon(), "Test", on_toggle=self.win.toggle_win,
                        on_open_settings=Mock(), on_quit=Mock(), source=self.win)
        try:
            menu = tray.contextMenu()
            locate = actions(menu)["显示浮窗位置"]
            self.assertTrue(locate.isEnabled())
            before = self.win.current_config()
            original = self.native.present.call_args
            locate.trigger()
            self.app.processEvents()
            self.assertEqual(location.location_surface, "taskbar")
            self.assertFalse(self.win.isVisible())
            highlighted = self.native.present.call_args
            self.assertEqual(highlighted.args[:3], original.args[:3])
            self.assertEqual(highlighted.kwargs["x"], original.kwargs["x"])
            self.assertEqual(self.win.current_config(), before)
            width, height, pixels = highlighted.args[1:]
            image = QImage(pixels, width, height, QImage.Format_ARGB32_Premultiplied)
            self.assertEqual(image.pixelColor(width // 2, 0), accent_color())

            self.native_mouse("press", 4, 4, QPoint(600, 750), bar=1)
            self.assertFalse(location.locating)
            self.assertIsNotNone(self.win._drag_pos)
            self.app.processEvents()
            self.assertEqual(self.native.present.call_args.args, original.args)
            self.native_mouse("cancel", 4, 4, QPoint(600, 750), bar=1)

            self.win.hide_widget()
            self.assertFalse(locate.isEnabled())
            locate.trigger()
            location.set_locating(True)
            self.assertFalse(location.locating)
            self.assertFalse(self.win.isVisible())
            self.assertFalse(controller._active)
        finally:
            delete(tray.contextMenu())
            delete(tray)

    def test_tray_visibility_label_and_dual_row_follow_current_surface_each_time_it_opens(self):
        self.win.set_view_options(
            taskbar_enabled=True,
            taskbar_sync_metrics=False,
            float_lines=1,
            taskbar_lines=2,
        )
        with patch("sys.platform", "win32"):
            tray = TrayIcon(QIcon(), "Test", on_toggle=self.win.toggle_win,
                            on_open_settings=Mock(), on_quit=Mock(), source=self.win)
            try:
                self.win.set_widget_visible(True)
                tray.contextMenu().aboutToShow.emit()
                actions(tray.contextMenu())["隐藏行情"].trigger()
                self.assertFalse(self.win.widget_visible)
                tray.contextMenu().aboutToShow.emit()
                actions(tray.contextMenu())["显示行情"].trigger()
                self.assertTrue(self.win.widget_visible)
                for mode in ("float", "taskbar"):
                    self.win.set_display_mode(mode)
                    menu_items = actions(self.menu(mode))
                    self.assertNotIn("双行显示", menu_items)
                    self.assertNotIn("双列显示", menu_items)
            finally:
                delete(tray.contextMenu())
                delete(tray)

    def test_tray_menu_order_groups_reset_position_and_removes_help_links(self):
        for platform, bar_label in (("win32", "任务栏行情"), ("darwin", "菜单栏行情")):
            with self.subTest(platform=platform), patch("sys.platform", platform), \
                    patch("stockwidget.ui.menus.taskbar_supported", return_value=(platform == "win32")), \
                    patch("stockwidget.ui.menus.menubar_supported", return_value=(platform == "darwin")), \
                    patch("stockwidget.ui.menus.is_cocoa", return_value=(platform == "darwin")):
                self.win.set_widget_visible(True)
                tray = TrayIcon(QIcon(), "Test", on_toggle=self.win.toggle_win,
                                on_open_settings=Mock(), on_quit=Mock(), source=self.win)
                try:
                    menu = tray._menu
                    self.assertEqual(
                        visible_menu_structure(menu),
                        [
                            bar_label, "鼠标穿透",
                            "---",
                            "设置…",
                            "---",
                            "重置浮窗位置", "显示浮窗位置", "隐藏行情",
                            "---",
                            "退出",
                        ],
                    )
                    self.assertNotIn("使用帮助", actions(menu))
                    self.assertNotIn("问题反馈", actions(menu))
                    with patch.object(self.win.position_controller, "reset_to_default") as reset_pos:
                        actions(menu)["重置浮窗位置"].trigger()
                        reset_pos.assert_called_once_with()
                finally:
                    delete(tray._menu)
                    delete(tray)

    def test_update_availability_adds_view_update_action_in_all_context_and_tray_menus(self):
        open_settings = Mock()
        self.win.set_open_settings_callback(open_settings)
        tray = TrayIcon(QIcon(), "Test", on_toggle=self.win.toggle_win,
                        on_open_settings=open_settings, on_quit=Mock(), source=self.win)
        popup = HistoryDialog(self.win)
        try:
            self.assertIn("设置…", visible_menu_structure(tray.contextMenu()))
            self.assertNotIn("查看更新", visible_menu_structure(tray.contextMenu()))
            self.assertIn("设置…", visible_menu_structure(self.menu("float")))
            self.assertNotIn("查看更新", visible_menu_structure(self.menu("float")))
            self.assertIn("设置…", visible_menu_structure(self.menu("taskbar")))
            self.assertNotIn("查看更新", visible_menu_structure(self.menu("taskbar")))
            chart_menu = build_history_menu(popup)
            self.assertIn("设置", visible_menu_structure(chart_menu))
            self.assertNotIn("查看更新", visible_menu_structure(chart_menu))
            delete(chart_menu)

            self.win.set_has_update(True)
            for menu in (tray.contextMenu(), self.menu("float"), self.menu("taskbar")):
                items = visible_menu_structure(menu)
                self.assertIn("设置…", items)
                self.assertIn("查看更新", items)
                self.assertNotIn("设置（更新可用）", items)
                self.assertEqual(items.index("查看更新"), items.index("设置…") + 1)
            chart_menu_updated = build_history_menu(popup)
            chart_items = visible_menu_structure(chart_menu_updated)
            self.assertIn("设置", chart_items)
            self.assertIn("查看更新", chart_items)
            self.assertNotIn("设置（更新可用）", chart_items)
            self.assertEqual(chart_items.index("查看更新"), chart_items.index("设置") + 1)

            actions(tray.contextMenu())["查看更新"].trigger()
            open_settings.assert_called_once_with(page="about")
            open_settings.reset_mock()

            actions(self.menu("float"))["查看更新"].trigger()
            open_settings.assert_called_once_with(page="about")
            open_settings.reset_mock()

            actions(chart_menu_updated)["查看更新"].trigger()
            open_settings.assert_called_once_with(page="about")
            delete(chart_menu_updated)

            self.win.set_has_update(False)
            self.assertIn("设置…", visible_menu_structure(tray.contextMenu()))
            self.assertNotIn("查看更新", visible_menu_structure(tray.contextMenu()))
            self.assertNotIn("查看更新", visible_menu_structure(self.menu("float")))
            self.assertNotIn("查看更新", visible_menu_structure(self.menu("taskbar")))
            chart_menu_reset = build_history_menu(popup)
            self.assertIn("设置", visible_menu_structure(chart_menu_reset))
            self.assertNotIn("查看更新", visible_menu_structure(chart_menu_reset))
            delete(chart_menu_reset)
        finally:
            delete(popup)
            delete(tray.contextMenu())
            delete(tray)

    def test_failed_glass_uses_readable_rounded_menu_without_square_shadow(self):
        with patch("stockwidget.ui.controls.style.is_cocoa", return_value=True), \
                patch("stockwidget.ui.controls.style.apply_background_blur", return_value=False):
            menu = self.menu()
            menu.show()
            self.app.processEvents()
            self.assertTrue(menu.windowFlags() & Qt.NoDropShadowWindowHint)
            image = menu.grab().toImage()
            for x in (0, image.width() - 1):
                for y in (0, image.height() - 1):
                    self.assertEqual(image.pixelColor(x, y).alpha(), 0)
            self.assertGreater(image.pixelColor(image.width() // 2, image.height() // 2).alpha(), 230)

    def test_glass_menu_and_submenu_have_thin_edges_and_transparent_corners(self):
        with patch("stockwidget.ui.menus.apply_popup_material", return_value=True), \
                patch("stockwidget.ui.controls.style.macos_liquid_glass_supported", return_value=False):
            root = self.menu()
            for menu in (root, actions(root)["背景样式"].menu()):
                for dark in (False, True):
                    with self.subTest(title=menu.title(), dark=dark), patch.object(menu, "_is_dark", return_value=dark):
                        menu.show()
                        self.app.processEvents()
                        image = menu.grab().toImage()
                        menu.close()
                        right, bottom = image.width() - 1, image.height() - 1
                        for x in (0, right):
                            for y in (0, bottom):
                                self.assertEqual(image.pixelColor(x, y).alpha(), 0)
                        for x, y in ((0, bottom // 2), (right, bottom // 2), (right // 2, 0), (right // 2, bottom)):
                            edge = image.pixelColor(x, y)
                            self.assertGreater(edge.alpha(), 0)
                            self.assertLess(edge.alpha(), 100)
                            self.assertEqual(edge.lightness(), 255 if dark else 0)
                        self.assertEqual(image.pixelColor(right // 2, 1).alpha(), 0)

        # macOS 26+ 原生液态玻璃自带边缘高光，Qt 层不绘制平面细边。
        with patch("stockwidget.ui.menus.apply_popup_material", return_value=True), \
                patch("stockwidget.ui.controls.style.macos_liquid_glass_supported", return_value=True):
            menu = self.menu()
            menu.show()
            self.app.processEvents()
            image = menu.grab().toImage()
            menu.close()
            right, bottom = image.width() - 1, image.height() - 1
            for x, y in ((0, bottom // 2), (right, bottom // 2), (right // 2, 0), (right // 2, bottom)):
                self.assertEqual(image.pixelColor(x, y).alpha(), 0)

    def test_cocoa_menu_always_uses_native_menu_material_without_tint_or_gray_fill(self):
        from stockwidget.platform.capabilities import effective_blur_bg_alpha

        self.win.set_view_options(float_blur_mode="blur")
        with patch("stockwidget.platform.capabilities.is_cocoa", return_value=True):
            self.assertEqual(effective_blur_bg_alpha(215, True, "menu"), 0)
        with patch("stockwidget.platform.capabilities.is_cocoa", return_value=False):
            self.assertEqual(effective_blur_bg_alpha(215, True, "menu"), 215)

        with patch("stockwidget.ui.controls.style.is_cocoa", return_value=True), \
                patch("stockwidget.ui.controls.style.apply_background_blur") as blur_call, \
                patch("stockwidget.ui.controls.style.macos_liquid_glass_supported", return_value=True):
            menu = self.menu("float")
            menu.show()
            self.app.processEvents()
            try:
                self.assertGreaterEqual(blur_call.call_count, 1)
                kwargs = blur_call.call_args.kwargs
                self.assertEqual(kwargs["material"], "menu")
                self.assertIsNone(kwargs["tint"])
                self.assertEqual(kwargs["corner_radius"], 12)
                img = menu.grab().toImage()
                # Liquid glass interior paints alpha=1 so WindowServer hit-tests the popup while corner remains 0.
                self.assertEqual(img.pixelColor(0, 0).alpha(), 0)
                self.assertEqual(img.pixelColor(img.width() // 2, 4).alpha(), 1)
            finally:
                menu.close()

        # Non-Cocoa retains the opaque 248 rounded panel fill.
        with patch("stockwidget.ui.controls.style.is_cocoa", return_value=False):
            opaque_menu = self.menu("float")
            opaque_menu.show()
            self.app.processEvents()
            try:
                img = opaque_menu.grab().toImage()
                self.assertEqual(img.pixelColor(opaque_menu.width() // 2, 4).alpha(), 248)
            finally:
                opaque_menu.close()

    def test_macos_menu_helpers_strip_mnemonics_and_convert_coordinates(self):
        from stockwidget.platform.macos_menu import qt_point_to_cocoa, strip_qt_mnemonic

        self.assertEqual(strip_qt_mnemonic("&设置…"), "设置…")
        self.assertEqual(strip_qt_mnemonic("A && B"), "A & B")
        self.assertEqual(strip_qt_mnemonic("&A&&&B"), "A&B")
        self.assertEqual(strip_qt_mnemonic("退出"), "退出")
        self.assertEqual(qt_point_to_cocoa(300, 220, 1080), (300.0, 860.0))
        self.assertEqual(qt_point_to_cocoa(200, -1056, 1080), (200.0, 2136.0))
        self.assertEqual(qt_point_to_cocoa(50, 1280, 1080), (50.0, -200.0))

    def test_cocoa_quote_menu_delegates_exec_popup_close_and_fallback_to_native_nsmenu(self):
        self.win.set_view_options(color_mode="light")
        self.win.set_header_visible(False)

        with patch("stockwidget.ui.menus.is_cocoa", return_value=True), \
                patch("stockwidget.ui.menus.macos_native_menu_supported", return_value=True):
            menu = self.menu("float")
            events = []
            menu.aboutToShow.connect(lambda: events.append("show"))
            menu.aboutToHide.connect(lambda: events.append("hide"))
            header_action = actions(menu)["显示表头"]
            header_action.toggled.connect(lambda checked: events.append(("header", checked)))

            captured = {}
            fake_session = Mock()

            def fake_popup(qmenu, pos, *, color_mode="system", on_session=None):
                captured["qmenu"] = qmenu
                captured["pos"] = QPoint(pos)
                captured["color_mode"] = color_mode
                if on_session:
                    on_session(fake_session)
                self.assertTrue(qmenu.isVisible())
                qmenu.close()
                fake_session.cancel.assert_called_once_with()
                if on_session:
                    on_session(None)
                return True, header_action

            with patch("stockwidget.ui.menus.popup_native_menu", side_effect=fake_popup):
                result = menu.exec(QPoint(120, 240))

            self.assertIs(result, header_action)
            self.assertEqual(captured["pos"], QPoint(120, 240))
            self.assertEqual(captured["color_mode"], "light")
            self.assertFalse(menu.isVisible())
            self.assertTrue(self.win.header_visible)
            # Matches Qt QMenu ordering: aboutToShow -> aboutToHide -> action trigger.
            self.assertEqual(events, ["show", "hide", ("header", True)])

            # popup() defers execution via QTimer.singleShot(0); close() while pending cancels cleanly.
            pending_menu = self.menu("float")
            pending_hides = []
            pending_menu.aboutToHide.connect(lambda: pending_hides.append(True))
            with patch("stockwidget.ui.menus.popup_native_menu") as mocked_popup:
                pending_menu.popup(QPoint(80, 30))
                self.assertTrue(pending_menu.isVisible())
                pending_menu.close()
                self.assertFalse(pending_menu.isVisible())
                self.assertEqual(pending_hides, [True])
                self.app.processEvents()
                mocked_popup.assert_not_called()

            # TrayIcon._menu inherits color_mode from source even without app.theme.
            self.win.set_view_options(color_mode="dark")
            tray = TrayIcon(QIcon(), "Test", on_toggle=self.win.toggle_win,
                            on_open_settings=Mock(), on_quit=Mock(), source=self.win)
            try:
                self.assertEqual(tray._menu._color_mode(), "dark")
                self.win.set_view_options(color_mode="system")
                self.assertEqual(tray._menu._color_mode(), "system")
            finally:
                delete(tray._menu)
                delete(tray)

            # Fallback to Qt popup if popup_native_menu reports unavailable.
            fallback_menu = self.menu("float")
            with patch("stockwidget.ui.menus.popup_native_menu", return_value=(False, None)):
                fallback_menu.popup(QPoint(50, 50))
                self.app.processEvents()
                self.assertTrue(fallback_menu.isVisible())
                fallback_menu.close()

    def test_float_context_menu_event_cancels_active_drag(self):
        self.win.move(100, 100)
        self.win.show()
        self.app.processEvents()
        self.win.begin_drag(QPoint(120, 120))
        self.win.move_drag(QPoint(150, 150))
        self.assertIsNotNone(self.win._drag_pos)
        self.assertEqual(self.win.pos(), QPoint(130, 130))

        with patch.object(self.win, "show_context_menu") as show_menu:
            ev = QContextMenuEvent(QContextMenuEvent.Mouse, QPoint(20, 20), QPoint(150, 150))
            self.win.contextMenuEvent(ev)

        self.assertIsNone(self.win._drag_pos)
        self.assertEqual(self.win.pos(), QPoint(100, 100))
        show_menu.assert_called_once()

    def test_quote_menu_uses_uniform_compact_outer_margins(self):
        menu = self.menu("float")
        menu.ensurePolished()
        menu.resize(menu.sizeHint())
        items = [action for action in menu.actions() if not action.isSeparator() and action.isVisible()]
        self.assertGreaterEqual(len(items), 2)
        first = menu.actionGeometry(items[0])
        last = menu.actionGeometry(items[-1])
        margins = (
            first.left(),
            first.top(),
            menu.width() - first.right() - 1,
            menu.height() - last.bottom() - 1,
        )
        self.assertEqual(margins, (5, 5, 5, 5))
        # 验证选中胶囊填充与菜单四周边距一致，且不挤压左侧勾选与右侧子菜单箭头区域。
        menu.setActiveAction(items[0])
        img = menu.grab().toImage()
        dpr = img.devicePixelRatio()
        outer_bg = img.pixelColor(int(round(2 * dpr)), int(round(first.center().y() * dpr)))
        pill_left = img.pixelColor(int(round((first.left() + 2) * dpr)), int(round(first.center().y() * dpr)))
        pill_right = img.pixelColor(int(round((first.right() - 2) * dpr)), int(round(first.center().y() * dpr)))
        self.assertNotEqual(pill_left, outer_bg)
        self.assertEqual(pill_left, pill_right)


if __name__ == "__main__":
    import unittest
    unittest.main()
