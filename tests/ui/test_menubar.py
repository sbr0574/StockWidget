"""macOS 菜单栏行情渲染、槽位点击、右键菜单、翻页、双开与设置同步测试。"""

import unittest
from unittest.mock import Mock, call, patch

from PySide6.QtCore import QPoint, QRect, Qt
from PySide6.QtGui import QColor, QIcon, QPixmap
from PySide6.QtTest import QTest
from shiboken6 import delete

from stockwidget.core.quote_presentation import BidAskCell
from stockwidget.platform.menubar import NativeMenuBarHost, cocoa_rect_to_qt
from stockwidget.ui.floating.menubar import MenuBarController, menubar_message, render_menubar_pager_arrow, render_menubar_slots
from stockwidget.ui.floating.presenter import QuotePresenter
from stockwidget.ui.floating.widget import FloatLabel
from stockwidget.ui.menus import TrayIcon, build_quote_menu
from stockwidget.ui.settings.dialog import SettingsDialog
from tests.support import CODES, QtTestCase, SettingsTestCase


def _menu_actions(menu):
    return {action.text(): action for action in menu.actions() if not action.isSeparator()}


class _FakeNativeHost:
    def __init__(self, on_click, *, max_slots=4, thickness=22.0, dark=True):
        self.on_click = on_click
        self.max_slots = max_slots
        self._thickness = thickness
        self.dark = dark
        self.frames = []
        self.hidden = False
        self.closed = False
        self.activated = 0
        self.fail_present = False

    def thickness(self):
        return self._thickness

    def is_dark_menubar(self):
        return self.dark

    def active_rect(self):
        return (150, 0, 80, 24) if self.frames and not self.hidden else None

    def activate_app(self):
        self.activated += 1

    def present(self, frames):
        if self.fail_present:
            raise OSError("菜单栏不可用")
        self.hidden = False
        self.frames = list(frames)

    def hide(self):
        self.hidden = True
        self.frames = []

    def close(self):
        self.closed = True
        self.hide()


class MenuBarMouseTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(patch("sys.platform", "darwin"))
        self.enterContext(patch("stockwidget.platform.menubar._primary_screen_height", return_value=900))
        self.current_event = None
        bridge = {
            "sel": bytes, "cls": bytes,
            "ptr": lambda obj, key: self.current_event if key == b"currentEvent" else 1,
            "ulong": dict.__getitem__, "long": dict.__getitem__, "double": dict.__getitem__,
            "mouse_actions": {b"mouseDown:": "left", b"rightMouseDown:": "right"},
        }
        self.enterContext(patch("stockwidget.platform.menubar._macos_menubar_bridge", return_value=bridge))
        self.click = Mock()
        self.host = NativeMenuBarHost(self.click)
        self.host._button = 1
        self.host._views = {-1: 2, 0: 3}
        self.anchor = (100, 0, 24, 24)
        self.host._resolve_click_target = Mock(return_value=(-1, self.anchor))

    def button_action(self, kind, timestamp, number, modifiers=0):
        self.current_event = {b"type": kind, b"timestamp": timestamp, b"eventNumber": number,
                              b"modifierFlags": modifiers}
        self.host._handle_button_action(self.host._button)

    def test_button_release_after_view_press_does_not_toggle_the_menu_again(self):
        for slot, down, selector, button in ((-1, 1, b"mouseDown:", "left"), (0, 3, b"rightMouseDown:", "right")):
            with self.subTest(slot=slot):
                self.click.reset_mock()
                self.host._resolve_click_target.return_value = slot, self.anchor
                press = {b"type": down, b"timestamp": 10.0, b"eventNumber": 42, b"modifierFlags": 0}
                self.host._handle_mouse(self.host._views[slot], selector, press)
                self.button_action(down, 10.0, 42)
                self.button_action(down + 1, 10.06, 42)
                self.click.assert_called_once_with(slot, button, self.anchor)

                # 下一次真实点击即使紧随松开，也应能收起菜单。
                self.button_action(down, 10.07, 43)
                self.button_action(down + 1, 10.08, 43)
                self.assertEqual(self.click.call_args_list, [call(slot, button, self.anchor)] * 2)

    def test_remote_button_events_keep_release_only_clicks_and_control_click(self):
        self.button_action(1, 1.0, 0, 1 << 18)
        self.button_action(2, 1.0, 0)  # 合成事件可能同时间戳且没有有效编号
        self.button_action(2, 2.0, 0)
        self.button_action(4, 3.0, 23)
        self.button_action(4, 3.0, 23)
        self.button_action(4, 4.0, 23)  # 后续独立的松开可以复用事件编号
        self.assertEqual(self.click.call_args_list, [
            call(-1, "right", self.anchor), call(-1, "left", self.anchor),
            call(-1, "right", self.anchor), call(-1, "right", self.anchor),
        ])

    def test_command_click_and_hide_do_not_leak_pending_presses(self):
        self.button_action(1, 1.0, 15, 1 << 20)
        self.button_action(2, 1.1, 15)
        self.click.assert_not_called()
        self.button_action(1, 2.0, 16)
        self.host.hide()
        self.button_action(2, 3.0, 16)
        self.assertEqual(self.click.call_args_list, [call(-1, "left", self.anchor)] * 2)


class MenuBarRenderAndControllerTests(QtTestCase):
    def setUp(self):
        self.enterContext(patch("sys.platform", "darwin"))
        self.enterContext(patch.object(QuotePresenter, "refresh"))
        self.enterContext(patch("stockwidget.ui.floating.widget.GlobalHotkeyManager"))
        self.enterContext(patch("stockwidget.ui.floating.widget.apply_click_through"))
        watchlist = {
            f"sh60000{i}": {"code": f"60000{i}", "market": "sh", "name": f"标的{i}", "type": "股", "checked": True}
            for i in range(1, 7)
        }
        codes = {key: {k: v for k, v in entry.items() if k != "checked"} for key, entry in watchlist.items()}
        self.window = FloatLabel(
            {
                "watchlist": watchlist,
                "menubar_enabled": True,
                "display_mode": "menubar",
                "menubar_sync_metrics": False,
                "menubar_metrics": ["name", "price", "change_pct"],
            },
            codes,
        )
        self.window._clear_message()
        self.controller = None

    def tearDown(self):
        if self.controller is not None:
            self.controller.close()
            delete(self.controller)
        delete(self.window)
        self.app.processEvents()

    def _populate_quotes(self, count=6):
        keys = list(self.window.checked_codes)[:count]
        rows = [
            {"名称": f"标的{i + 1}", "现价": f"{100 + i * 10:.2f}", "涨幅": f"+{i + 1}.25%"}
            for i in range(count)
        ]
        roles = [{"名称": "text", "现价": "up", "涨幅": "up"} for _ in range(count)]
        values = [{"名称": f"标的{i + 1}", "现价": 100 + i * 10, "涨幅": i + 1.25} for i in range(count)]
        self.window.quotes._last_keys = keys
        self.window.quotes._last_full_rows = rows
        self.window.quotes._last_color_roles = roles
        self.window.quotes._last_sort_values = values
        self.window.quotes.project_rows(rows, roles, values)

    def test_cocoa_rect_to_qt_handles_primary_and_secondary_screens(self):
        self.assertEqual(cocoa_rect_to_qt(1400, 1050, 80, 30, 1080), (1400, 0, 80, 30))
        self.assertEqual(cocoa_rect_to_qt(200, 2130, 90, 30, 1080), (200, -1080, 90, 30))
        self.assertIsNone(cocoa_rect_to_qt(0, 0, 80, 0, 1080))

    def test_startup_and_missing_metrics_render_single_message_slot(self):
        for synced, floating, independent, expected in (
            (True, ["price"], [], "加载中…"),
            (False, [], ["price"], "加载中…"),
            (True, [], ["price"], "请选择菜单栏显示指标"),
            (False, ["price"], [], "请选择菜单栏显示指标"),
        ):
            with self.subTest(synced=synced, metrics=(floating, independent)):
                win = FloatLabel(
                    {
                        "menubar_enabled": True,
                        "display_mode": "menubar",
                        "visible_metrics": floating,
                        "name_visible": False,
                        "menubar_metrics": independent,
                        "menubar_sync_metrics": synced,
                    },
                    {},
                )
                try:
                    self.assertEqual(menubar_message(win), expected)
                    slots = render_menubar_slots(win, height_pt=22.0, dpr=2.0)
                    self.assertEqual(len(slots), 1)
                    self.assertEqual(slots[0][1], expected)
                    self.assertFalse(slots[0][0].isNull())
                finally:
                    delete(win)

    def test_renders_up_to_four_independent_slots_never_doubled_by_float_split(self):
        self._populate_quotes(6)
        self.window.set_view_options(float_split_enabled=True, menubar_max_items=4, menubar_lines=2)
        slots_two_line = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertEqual(len(slots_two_line), 4)
        self.assertEqual(slots_two_line[0][1], "标的1 100.00 +1.25%")
        self.assertEqual(slots_two_line[3][1], "标的4 130.00 +4.25%")
        for image, _tip in slots_two_line:
            self.assertEqual(image.height(), 44)
            self.assertEqual(image.devicePixelRatio(), 2.0)

        self.window.set_view_options(menubar_lines=1)
        slots_one_line = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertEqual(len(slots_one_line), 4)
        self.assertNotEqual(slots_one_line[0][0], slots_two_line[0][0])
        self.assertGreater(slots_one_line[0][0].width(), slots_two_line[0][0].width())

        self.window.set_view_options(menubar_max_items=2)
        self.assertEqual(len(render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)), 2)

    def test_menubar_separator_and_item_spacing_rendering(self):
        self._populate_quotes(3)
        self.window.set_grid_visible(False)
        self.window.set_view_options(menubar_max_items=3, menubar_item_spacing=0)
        tight = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0, has_leading_icon=True)
        self.window.set_view_options(menubar_item_spacing=12)
        spaced = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0, has_leading_icon=True)
        # 增大间距会同步拓宽项图像宽度（每侧增加 6pt = 12px）
        self.assertGreater(spaced[0][0].width(), tight[0][0].width())
        self.assertGreater(spaced[1][0].width(), tight[1][0].width())
        # 关闭分隔线时，最左侧像素列（分隔线槽位）应保持透明
        self.assertEqual(spaced[0][0].pixelColor(0, spaced[0][0].height() // 2).alpha(), 0)
        self.assertEqual(spaced[1][0].pixelColor(0, spaced[1][0].height() // 2).alpha(), 0)

        # 开启统一分隔线且存在程序图标时：第 0 只和后续个股左侧均绘制加粗高亮的竖向分隔线
        self.window.set_grid_visible(True)
        self.window.set_view_options(menubar_item_spacing=12)
        with_icon_sep = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0, has_leading_icon=True)
        mid_y = with_icon_sep[0][0].height() // 2
        self.assertGreaterEqual(with_icon_sep[0][0].pixelColor(0, mid_y).alpha(), 200)
        self.assertGreaterEqual(with_icon_sep[0][0].pixelColor(1, mid_y).alpha(), 200)
        self.assertGreaterEqual(with_icon_sep[1][0].pixelColor(0, mid_y).alpha(), 200)
        self.assertGreater(with_icon_sep[0][0].pixelColor(0, 6).alpha(), 0)
        self.assertEqual(with_icon_sep[0][0].pixelColor(0, 0).alpha(), 0)

        # 隐藏程序图标时：第 0 只无左邻项不画分隔线，第 1 只仍画分隔线
        no_icon_sep = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0, has_leading_icon=False)
        self.assertEqual(no_icon_sep[0][0].pixelColor(0, mid_y).alpha(), 0)
        self.assertGreater(no_icon_sep[1][0].pixelColor(0, mid_y).alpha(), 0)

    def test_custom_two_row_assignment_and_sync_follows_float_lines(self):
        self._populate_quotes(2)
        # 自定义上下两行：上行放「名称+现价」、下行放「涨幅」与默认「名称 / 现价+涨幅」绘制结果不同
        self.window.set_view_options(
            menubar_sync_metrics=False,
            menubar_lines=2,
            menubar_top_metrics=["name"],
            menubar_bottom_metrics=["price", "change_pct"],
        )
        default_split = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)

        self.window.set_view_options(
            menubar_top_metrics=["name", "price"],
            menubar_bottom_metrics=["change_pct"],
        )
        custom_split = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertNotEqual(custom_split[0][0], default_split[0][0])

        # 仅下行有指标、上行为空时自动退化为单行居中渲染，不崩溃
        self.window.set_view_options(
            menubar_top_metrics=[],
            menubar_bottom_metrics=["price", "change_pct"],
        )
        bottom_only = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertEqual(len(bottom_only), 2)
        self.assertFalse(bottom_only[0][0].isNull())

        # 开启同步指标后，菜单栏跟随浮窗单/双行设置（float_lines=1 -> 单行，float_lines=2 -> 双行）
        self.window.set_menubar_geometry(44, 2.0)
        self.window.set_view_options(menubar_sync_metrics=True, float_lines=1)
        self.assertEqual(self.window.view_options.effective_menubar_lines, 1)
        self.assertEqual(self.window.menubar_font_size_limit(), 15)
        synced_one = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertGreater(synced_one[0][0].width(), default_split[0][0].width())
        self.window.set_view_options(float_lines=2)
        self.assertEqual(self.window.view_options.effective_menubar_lines, 2)
        self.assertEqual(self.window.menubar_font_size_limit(), 10)
        synced_two = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertLess(synced_two[0][0].width(), synced_one[0][0].width())

    def test_dark_provider_color_modes_mini_chart_and_bid_ask_render(self):
        dark_state = [True]
        self.window.set_menubar_dark_provider(lambda: dark_state[0])
        self.window.set_unicolor(True)
        self.window.set_view_options(menubar_auto_color=True, menubar_color="#2266aa")
        self._populate_quotes(2)
        dark_slots = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertEqual(self.window.get_menubar_appearance()[1].name(), "#ffffff")

        dark_state[0] = False
        self.window._sync_colors_to_views()
        light_slots = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertEqual(self.window.get_menubar_appearance()[1].name(), "#000000")
        self.assertNotEqual(dark_slots[0][0], light_slots[0][0])

        self.window.set_view_options(menubar_auto_color=False)
        self.assertEqual(self.window.get_menubar_appearance()[1].name(), "#2266aa")

        # 迷你图与盘口单元格同样可安全绘制
        self.window.set_view_options(menubar_metrics=["name", "kline", "b1s1"], menubar_lines=2)
        self.window.quotes.project_rows(
            [{"名称": "茅台", "迷你图": {"k": (10, 12, 13, 9, 10)},
              "盘口": BidAskCell("10.00", "10.01", "up", "down")}],
            [{"名称": "text", "迷你图": "up", "盘口": "text"}],
        )
        special = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertEqual(len(special), 1)
        self.assertFalse(special[0][0].isNull())

    def test_grouped_icon_click_visibility_and_fallback(self):
        self._populate_quotes()
        host = _FakeNativeHost(Mock())
        tray = Mock()
        pm = QPixmap(20, 20)
        pm.fill(Qt.red)
        tray.icon.return_value = QIcon(pm)
        tray.toolTip.return_value = "StockWidget"
        with patch("stockwidget.ui.floating.menubar.is_cocoa", return_value=True), \
                patch("stockwidget.ui.floating.menubar.NativeMenuBarHost", return_value=host):
            self.controller = MenuBarController(self.window, Mock(), tray=tray)
            self.controller.apply_mode()
            tray.setVisible.assert_called_with(False)
            self.assertEqual([frame[0] for frame in host.frames], [-1, 0, 1, 2, 3])
            self.assertTrue(any(host.frames[0][4]))
            anchor = QRect(100, 0, 22, 24)
            self.controller._dispatch_click(-1, "left", anchor)
            tray.show_cocoa_menu.assert_called_once_with(anchor)
            self.assertEqual(host.activated, 1)
            self.controller._dispatch_click(-1, "right", anchor)
            self.assertEqual(tray.show_cocoa_menu.call_count, 2)
            self.assertEqual(host.activated, 2)
            self.window.set_view_options(hide_tray_icon=True)
            self.assertEqual([frame[0] for frame in host.frames], [0, 1, 2, 3])
            tray.setVisible.assert_called_with(False)
            host.fail_present = True
            self.window.set_view_options(hide_tray_icon=False)
            tray.setVisible.assert_called_with(True)
            host.fail_present = False
            self.controller.refresh()
            tray.setVisible.assert_called_with(False)
            self.window.hide_widget()
            tray.setVisible.assert_called_with(True)

    def _setup_controller(self):
        self._populate_quotes()
        self.enterContext(patch("stockwidget.ui.floating.menubar.is_cocoa", return_value=True))
        self.enterContext(patch("stockwidget.ui.floating.menubar.NativeMenuBarHost", _FakeNativeHost))
        self.controller = MenuBarController(self.window, Mock())
        self.controller.apply_mode()
        self.app.processEvents()

    def test_dragging_float_to_top_does_not_enable_menubar_and_float_menu_toggles_mode(self):
        self._setup_controller()
        win = self.window
        win.set_view_options(menubar_enabled=False)
        win.move(150, 150)
        win.begin_drag(win.pos() + QPoint(5, 5))
        win.move_drag(QPoint(240, 6))
        self.assertTrue(self.controller.native.hidden)
        self.assertFalse(win.view_options.menubar_enabled)
        win.finish_drag(global_pos=QPoint(240, 6))
        self.assertFalse(win.view_options.menubar_enabled)
        self.assertEqual(win.display_mode, "float")
        self.assertTrue(win.isVisible())
        self.assertTrue(self.controller.native.hidden)

        # 通过浮窗右键菜单切换开启与关闭菜单栏模式
        menu = build_quote_menu(win, "float")
        try:
            items = _menu_actions(menu)
            self.assertIn("菜单栏行情", items)
            self.assertFalse(items["菜单栏行情"].isChecked())
            items["菜单栏行情"].trigger()
            self.assertTrue(win.view_options.menubar_enabled)
            self.assertEqual(win.display_mode, "menubar")
            self.assertTrue(win.menubar_visible)
            self.assertFalse(win.isVisible())
        finally:
            delete(menu)

        win.set_view_options(menubar_enabled=False)
        self.assertTrue(win.isVisible())
        self.assertEqual(win.display_mode, "float")

    def test_enabling_menubar_keeps_float_until_appkit_finishes_layout(self):
        self._setup_controller()
        win = self.window
        win.set_view_options(menubar_enabled=False)
        rect = self.controller.native.active_rect = Mock(return_value=None)
        win.set_view_options(menubar_enabled=True)
        self.assertTrue(win.view_options.menubar_enabled)
        self.assertTrue(win.isVisible())
        self.assertFalse(win.menubar_visible)
        rect.return_value = (0, 5000, 150, 30)
        self.controller.refresh()
        self.assertTrue(win.isVisible())
        rect.return_value = (20, 0, 150, 30)
        self.controller.refresh()
        self.assertTrue(win.menubar_visible)
        self.assertFalse(win.isVisible())
        self.assertEqual(self.controller.timer.interval(), 1000)

    def test_restore_inaccessible_saved_position_and_preserve_valid_upper_screen(self):
        self._setup_controller()
        win = self.window
        for top in (0, -900):
            screen = Mock()
            screen.geometry.return_value = QRect(0, top, 1440, 900)
            available = QRect(0, top + 30, 1440, 840)
            screen.availableGeometry.return_value = available
            with patch.object(self.app.__class__, "screens", return_value=[screen]):
                win.position_controller.restore_config({"x": 998, "y": -75})
                win.set_view_options(menubar_enabled=False)
                self.assertTrue(win.isVisible())
                self.assertEqual(win.pos(), QPoint(998, 30 if top == 0 else -75))
                win.set_view_options(menubar_enabled=True)

    def test_menu_inset_does_not_restrict_drag_past_right_and_bottom_edges(self):
        self._setup_controller()
        win = self.window
        win.set_view_options(menubar_enabled=False)
        win.move(100, 100)
        edge = self.app.primaryScreen().availableGeometry().bottomRight()
        offset = QPoint(3, 3)
        win.begin_drag(win.pos() + offset)
        win.finish_drag(global_pos=edge)
        self.assertEqual(win.pos(), edge - offset)
        self.assertFalse(win.view_options.menubar_enabled)

    def test_controller_lifecycle_dual_open_click_chart_and_context_menu(self):
        self._populate_quotes(5)
        hosts = []

        def make_host(on_click, *, max_slots=4):
            host = _FakeNativeHost(on_click, max_slots=max_slots)
            hosts.append(host)
            return host

        with patch("stockwidget.ui.floating.menubar.is_cocoa", return_value=True), \
                patch("stockwidget.ui.floating.menubar.NativeMenuBarHost", side_effect=make_host):
            self.controller = MenuBarController(self.window, Mock())
            self.controller.apply_mode()
            self.app.processEvents()

            self.assertEqual(len(hosts), 1)
            host = hosts[0]
            self.assertEqual(len(host.frames), 4)
            self.assertTrue(self.window.menubar_visible)
            self.assertFalse(self.window.isVisible())
            self.assertTrue(self.window.timer.isActive())

            # 左键点击不同槽位打开对应个股图表浮窗，再次点击同一未固定个股则收起
            with patch.object(self.window.history, "_start"):
                host.on_click(1, "left", (1200, 0, 80, 24))
                self.app.processEvents()
                self.assertTrue(self.window.history.chart_visible)
                self.assertEqual(self.window.history.instrument["code"], "600002")
                self.assertGreaterEqual(self.window.history.dialog.y(), 24)
                self.assertEqual(host.activated, 1)

                # 点击第 3 个槽位切换至第 3 只标的
                host.on_click(2, "left", (1290, 0, 80, 24))
                self.app.processEvents()
                self.assertTrue(self.window.history.chart_visible)
                self.assertEqual(self.window.history.instrument["code"], "600003")

                # 再次点击同一未固定标的收起图表
                host.on_click(2, "left", (1290, 0, 80, 24))
                self.app.processEvents()
                self.assertFalse(self.window.history.chart_visible)

                # 固定图表面板时：点击个股在对应槽位下方显示、点其他个股重新定位、再点同一个股关闭
                self.window.set_view_options(chart_popup_pinned=True, chart_popup_pos=[10, 120])
                screen_rect = self.app.primaryScreen().availableGeometry()
                slot0_anchor = (screen_rect.left() + 260, 0, 80, 24)
                slot1_anchor = (screen_rect.left() + 420, 0, 80, 24)

                host.on_click(0, "left", slot0_anchor)
                self.app.processEvents()
                self.assertTrue(self.window.history.chart_visible)
                self.assertEqual(self.window.history.instrument["code"], "600001")
                x_slot0 = self.window.history.dialog.x()
                self.assertNotEqual(x_slot0, 10)
                self.assertLess(self.window.history.dialog.y(), 120)
                self.assertGreaterEqual(self.window.history.dialog.y(), 24)

                host.on_click(1, "left", slot1_anchor)
                self.app.processEvents()
                self.assertTrue(self.window.history.chart_visible)
                self.assertEqual(self.window.history.instrument["code"], "600002")
                self.assertGreater(self.window.history.dialog.x(), x_slot0)

                host.on_click(1, "left", slot1_anchor)
                self.app.processEvents()
                self.assertFalse(self.window.history.chart_visible)
                self.window.set_view_options(chart_popup_pinned=False)

            # 右键点击打开菜单栏专属右键菜单
            with patch.object(self.window, "build_context_menu", wraps=self.window.build_context_menu) as builder:
                host.on_click(0, "right", (1110, 0, 80, 24))
                self.app.processEvents()
                builder.assert_called_once_with("menubar")
                self.assertIsNotNone(self.controller._active_menu)
                self.controller._close_context_menu()

            # 双开模式同时显示浮窗与菜单栏，并同步隐藏与恢复
            self.window.set_view_options(menubar_dual_open=True)
            self.app.processEvents()
            self.assertEqual(self.window.display_mode, "both")
            self.assertTrue(self.window.isVisible())
            self.assertTrue(self.window.menubar_visible)

            self.window.hide_widget()
            self.app.processEvents()
            self.assertFalse(self.window.isVisible())
            self.assertFalse(self.window.menubar_visible)
            self.assertTrue(host.hidden)
            self.assertFalse(self.window.timer.isActive())

            self.window.toggle_win()
            self.app.processEvents()
            self.assertTrue(self.window.isVisible())
            self.assertTrue(self.window.menubar_visible)
            self.assertTrue(self.window.timer.isActive())

            # 关闭菜单栏模式恢复纯浮窗
            self.window.set_view_options(menubar_enabled=False)
            self.app.processEvents()
            self.assertEqual(self.window.display_mode, "float")
            self.assertTrue(self.window.isVisible())
            self.assertFalse(self.window.menubar_visible)
            self.assertTrue(host.hidden)

            # 失败时回退至浮窗并更新状态提示
            host.fail_present = True
            self.window.set_view_options(menubar_enabled=True, menubar_dual_open=False)
            self.app.processEvents()
            self.assertTrue(self.window.isVisible())
            self.assertFalse(self.window.menubar_visible)
            self.assertIn("暂用浮窗", self.window.menubar_status)

    def test_auto_paging_hotkey_paging_and_menubar_context_menu_actions(self):
        self._populate_quotes(6)
        self.window.set_menubar_visibility_provider(lambda: True)
        self.window.set_view_options(menubar_max_items=4, menubar_page_mode="auto", menubar_page_interval=10)
        self.assertTrue(self.window.quotes.page_timers["menubar"].isActive())
        self.assertEqual(self.window.menubar_model.rowCount(), 4)
        self.assertEqual(self.window.menubar_model.index(0, 0).data(), "标的1")

        self.window.step_page(1)
        self.assertEqual(self.window.quotes.menubar_page, 1)
        self.assertEqual(self.window.menubar_model.rowCount(), 2)
        self.assertEqual(self.window.menubar_model.index(0, 0).data(), "标的5")

        # 右键菜单项简化文案，并包含翻页按钮（自动/手动翻页时）
        menu = build_quote_menu(self.window, "menubar")
        try:
            items = _menu_actions(menu)
            for label in ("显示指标", "排序", "显示分隔线", "自动配色", "统一颜色",
                          "上一页", "下一页", "同时显示浮窗", "关闭菜单栏行情", "设置…", "隐藏", "退出"):
                self.assertIn(label, items)
            for absent in ("显示表头", "显示网格", "双行显示", "双列显示", "分栏", "鼠标穿透",
                           "不透明度", "保留浮窗", "关闭菜单栏", "关闭任务栏行情"):
                self.assertNotIn(absent, items)

            items["显示分隔线"].trigger()
            self.assertTrue(self.window.grid_visible)
            items["自动配色"].trigger()
            self.assertFalse(self.window.view_options.menubar_auto_color)
            items["上一页"].trigger()
            self.assertEqual(self.window.quotes.menubar_page, 0)
            items["下一页"].trigger()
            self.assertEqual(self.window.quotes.menubar_page, 1)
            self.assertFalse(items["同时显示浮窗"].isChecked())
            items["同时显示浮窗"].trigger()
            self.assertTrue(self.window.view_options.menubar_dual_open)
            items["关闭菜单栏行情"].trigger()
            self.assertFalse(self.window.view_options.menubar_enabled)
        finally:
            delete(menu)

        self.window.set_view_options(menubar_enabled=False)

        # 托盘菜单在 macOS 显示「菜单栏行情」开关
        tray = TrayIcon(QIcon(), "Test", on_toggle=self.window.toggle_win,
                        on_open_settings=Mock(), on_quit=Mock(), source=self.window)
        try:
            tray_items = _menu_actions(tray._menu)
            self.assertIn("菜单栏行情", tray_items)
            self.assertNotIn("任务栏行情", tray_items)
            tray_items["菜单栏行情"].trigger()
            self.assertTrue(self.window.view_options.menubar_enabled)
        finally:
            delete(tray._menu)
            delete(tray)

    def test_menubar_dual_row_alignment_follows_float_dual_row_align(self):
        self._populate_quotes(2)
        self.window.set_view_options(
            menubar_sync_metrics=False,
            menubar_lines=2,
            menubar_top_metrics=["name"],
            menubar_bottom_metrics=["price", "change_pct"],
            float_dual_row_align="left",
        )
        left_img = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)[0][0]
        self.window.set_view_options(float_dual_row_align="center")
        center_img = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)[0][0]
        self.window.set_view_options(float_dual_row_align="right")
        right_img = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)[0][0]
        self.assertNotEqual(left_img, center_img)
        self.assertNotEqual(center_img, right_img)
        self.assertNotEqual(left_img, right_img)

    def test_pager_chevrons_are_open_mirrored_and_keep_their_hit_areas(self):
        for dpr in (1, 2):
            for color in (QColor("#ffffff"), QColor("#000000")):
                left, right = (render_menubar_pager_arrow(direction, 22, dpr, color)
                               for direction in ("prev", "next"))
                self.assertEqual(left.width(), 8 * dpr + round(5.5 * dpr))
                self.assertEqual(left.devicePixelRatio(), dpr)
                self.assertEqual(left.size(), right.size())
                x, y = left.width() // 2, left.height() // 2
                for image, dx in ((left, -2), (right, 2)):
                    # 1 倍缩放时斜线抗锯齿可能覆盖中心旁的半个像素。
                    tip = x + dx * dpr
                    self.assertGreater(max(image.pixelColor(i, y).alpha() for i in range(tip - 1, tip + 2)), 20)
                    self.assertEqual(image.pixelColor(x - dx * dpr // 2, y).alpha(), 0)
                    self.assertEqual(image.pixelColor(x - dx * dpr, y).alpha(), 0)
                    self.assertTrue(any(image.pixelColor(i, y - 3 * dpr).alpha() for i in range(image.width())))
                    self.assertTrue(any(image.pixelColor(i, y + 3 * dpr).alpha() for i in range(image.width())))

    def test_menubar_manual_paging_shows_chevrons_and_pages_on_click(self):
        self._populate_quotes(6)
        host = _FakeNativeHost(Mock())
        tray = Mock()
        pm = QPixmap(20, 20)
        pm.fill(Qt.red)
        tray.icon.return_value = QIcon(pm)
        tray.toolTip.return_value = "StockWidget"
        with patch("stockwidget.ui.floating.menubar.is_cocoa", return_value=True), \
                patch("stockwidget.ui.floating.menubar.NativeMenuBarHost", return_value=host):
            self.controller = MenuBarController(self.window, Mock(), tray=tray)
            # 非手动模式或单页时不显示翻页箭头
            self.window.set_view_options(menubar_max_items=4, menubar_page_mode="first")
            self.controller.apply_mode()
            self.assertEqual([f[0] for f in host.frames], [-1, 0, 1, 2, 3])
            self.window.set_view_options(menubar_page_mode="auto")
            self.controller.refresh()
            self.assertEqual([f[0] for f in host.frames], [-1, 0, 1, 2, 3])
            self.window.set_view_options(menubar_max_items=4, menubar_page_mode="manual")
            self.controller.refresh()
            self.assertEqual([f[0] for f in host.frames], [-1, -2, 0, 1, 2, 3, -3])
            prev_frame = host.frames[1]
            next_frame = host.frames[-1]
            self.assertTrue(any(prev_frame[4]))
            self.assertTrue(any(next_frame[4]))
            self.assertIn("上一页", prev_frame[7])
            self.assertIn("下一页", next_frame[7])

            # 左键点击左右箭头翻页，右键点击箭头打开上下文菜单
            self.controller._dispatch_click(-3, "left", QRect(200, 0, 14, 22))
            self.assertEqual(self.window.quotes.menubar_page, 1)
            self.controller._dispatch_click(-2, "left", QRect(120, 0, 14, 22))
            self.assertEqual(self.window.quotes.menubar_page, 0)
            with patch.object(self.window, "build_context_menu", wraps=self.window.build_context_menu) as builder:
                self.controller._dispatch_click(-2, "right", QRect(120, 0, 14, 22))
                builder.assert_called_once_with("menubar")
                self.controller._close_context_menu()


class MenuBarSettingsTests(SettingsTestCase):
    def test_menubar_settings_controls_sync_font_limit_dock_icon_and_reset(self):
        with patch("sys.platform", "darwin"):
            dialog, window = self._make_dialog(menubar_enabled=False, menubar_font_size=12, menubar_lines=1)
            dialog.show()
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
            self.qt_app.processEvents()

            self.assertEqual(dialog.ui.settings_navigation.count(), 6)
            self.assertEqual(dialog.ui.settings_navigation.item(1).text(), "数据与显示")
            self.assertEqual(dialog.ui.settings_navigation.item(2).text(), "外观")
            self.assertEqual(dialog.ui.settings_navigation.item(3).text(), "常规")
            self.assertEqual(dialog.ui.settings_navigation.item(4).text(), "快捷键")
            self.assertEqual(dialog.ui.settings_navigation.item(5).text(), "关于")
            self.assertFalse(dialog.ui.gb_app.isHidden())
            self.assertTrue(dialog.ui.gb_app.isAncestorOf(dialog.ui.cb_auto_start))
            self.assertTrue(dialog.ui.gb_app.isAncestorOf(dialog.ui.cb_show_dock_icon))
            self.assertTrue(dialog.ui.gb_app.isAncestorOf(dialog.ui.cb_hide_tray_icon_row))
            self.assertGreater(
                dialog.ui.cb_hide_tray_icon_row.geometry().top(),
                dialog.ui.cb_show_dock_icon_row.geometry().top(),
            )
            self.assertTrue(dialog.ui.gb_layout.isAncestorOf(dialog.ui.bar_enabled_row))
            self.assertTrue(dialog.ui.gb_layout.isAncestorOf(dialog.ui.bar_dual_open_row))
            self.assertTrue(dialog.ui.gb_fcn.isAncestorOf(dialog.ui.taskbar_drag_enable_row))
            self.assertEqual(dialog.ui.gb_data_setting.title(), "行情数据")
            self.assertEqual(dialog.ui.bar_enabled_title.text(), "在菜单栏中显示行情")
            self.assertEqual(dialog.ui.cb_hide_tray_icon_title.text(), "隐藏菜单栏图标")
            self.assertEqual(dialog.ui.cb_hotkey_taskbar.text(), "切换菜单栏行情模式")
            self.assertTrue(dialog.ui.taskbar_drag_enable_row.isHidden())
            self.assertFalse(dialog.ui.cb_show_dock_icon_row.isHidden())
            self.assertFalse(dialog.ui.cb_show_dock_icon.isChecked())
            self.assertTrue(dialog.ui.taskbar_font_size_row.isHidden())
            self.assertTrue(dialog.ui.taskbar_opacity_row.isHidden())
            self.assertTrue(dialog.ui.taskbar_layout_subgroup.isHidden())
            self.assertTrue(dialog.ui.taskbar_paging_settings.isHidden())

            # 程序坞常驻图标开关
            dialog.ui.cb_show_dock_icon.click()
            self.assertTrue(window.view_options.show_dock_icon)
            dialog.ui.cb_show_dock_icon.click()
            self.assertFalse(window.view_options.show_dock_icon)

            # 外观页系统栏样式行始终可见；数据与显示页“布局与翻页”按当前模式自动切换
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.floating)
            self.qt_app.processEvents()
            self.assertFalse(dialog.ui.menubar_font_size_row.isHidden())
            self.assertFalse(hasattr(dialog.ui, "menubar_opacity_row"))
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.data)
            self.qt_app.processEvents()
            self.assertTrue(dialog.ui.gb_layout.isAncestorOf(dialog.ui.menubar_paging_settings))
            # 仅浮窗模式：隐藏菜单栏数量/翻页，显示浮窗布局子组
            self.assertFalse(dialog.ui.float_metric_dir_row.isHidden())
            self.assertFalse(dialog.ui.float_layout_subgroup.isHidden())
            self.assertFalse(dialog.ui.line_interval_row.isHidden())
            self.assertTrue(dialog.ui.menubar_max_items_row.isHidden())
            self.assertTrue(dialog.ui.menubar_paging_settings.isHidden())

            # 开启仅菜单栏模式：隐藏浮窗布局子组/浮窗翻页/行间距，macOS 菜单栏固定横向且不显示排列设置项
            dialog.ui.bar_enabled.click()
            self.qt_app.processEvents()
            self.assertTrue(window.view_options.menubar_enabled)
            self.assertEqual(window.display_mode, "menubar")
            self.assertTrue(dialog.ui.float_layout_subgroup.isHidden())
            self.assertTrue(dialog.ui.float_paging_settings.isHidden())
            self.assertTrue(dialog.ui.line_interval_row.isHidden())
            self.assertTrue(dialog.ui.taskbar_layout_subgroup.isHidden())
            self.assertFalse(dialog.ui.cb_grid_row.isHidden())
            self.assertFalse(dialog.ui.menubar_max_items_row.isHidden())
            self.assertEqual(dialog.ui.menubar_max_items_title.text(), "显示数量")
            self.assertFalse(dialog.ui.menubar_paging_settings.isHidden())
            self.assertEqual(dialog.ui.menubar_paging_mode_label.text(), "翻页方式")

            # 开启保留浮窗（浮窗 + 菜单栏双开）：显示浮窗布局子组，菜单栏仍无排列方式项
            dialog.ui.bar_dual_open.click()
            self.qt_app.processEvents()
            self.assertFalse(dialog.ui.float_layout_subgroup.isHidden())
            self.assertEqual(dialog.ui.float_layout_subgroup_title.text(), "浮窗布局")
            self.assertEqual(dialog.ui.menubar_max_items_title.text(), "菜单栏显示数量")
            self.assertEqual(dialog.ui.float_paging_mode_label.text(), "浮窗翻页方式")
            self.assertEqual(dialog.ui.menubar_paging_mode_label.text(), "菜单栏翻页方式")
            self.assertFalse(dialog.ui.line_interval_row.isHidden())
            dialog.ui.bar_dual_open.click()
            self.qt_app.processEvents()

            # 指标同步开关位于菜单栏池双行开关左侧，默认关闭同步，右侧池始终展示
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.data)
            self.qt_app.processEvents()
            pool = dialog.metric_pool
            self.assertEqual(pool.bar_sync_label.text(), "同步浮窗")
            self.assertFalse(pool.bar_sync_switch.isChecked())
            self.assertTrue(pool.split_mode)
            self.assertFalse(pool.right_panel.isHidden())
            self.assertEqual(pool.bar_displayed_label.text(), "菜单栏")
            self.assertFalse(pool.bar_two_row_mode)
            self.assertTrue(pool.bar_rows_divider.isHidden())
            window.set_menubar_geometry(44, 2.0)
            self.assertEqual(dialog.ui.menubar_font_size.maximum(), 15)
            self.assertEqual(dialog.ui.menubar_font_size.value(), 12)

            pool.bar_two_line_switch.click()
            self.qt_app.processEvents()
            self.assertEqual(window.view_options.menubar_lines, 2)
            self.assertTrue(pool.bar_two_row_mode)
            self.assertFalse(pool.bar_rows_divider.isHidden())
            self.assertFalse(pool.bar_displayed_bottom_pool.isHidden())
            self.assertEqual(dialog.ui.menubar_font_size.maximum(), 10)
            self.assertEqual(dialog.ui.menubar_font_size.value(), 10)
            self.assertEqual(dialog.ui.menubar_font_size_label.text(), "10 pt")
            self.assertEqual(window.current_config()["menubar_font_size"], 12)

            # 在右侧菜单栏双行指标池中将「现价」从下行拖到上行，配置立即同步保存
            pool.move_metric("bar_displayed_bottom", "bar_displayed_top", "price", 1)
            self.assertEqual(window.view_options.menubar_top_metrics, ["name", "price"])
            self.assertEqual(window.view_options.menubar_bottom_metrics, ["change_pct"])

            # 同步时右侧池展示浮窗单行配置，保留菜单栏独立的双行配置。
            pool.bar_sync_switch.click()
            self.qt_app.processEvents()
            self.assertTrue(window.view_options.menubar_sync_metrics)
            self.assertFalse(pool.split_mode)
            self.assertFalse(pool.right_panel.isHidden())
            self.assertFalse(pool.bar_displayed_container.isEnabled())
            self.assertFalse(pool.bar_two_line_switch.isEnabled())
            self.assertEqual(dialog.ui.menubar_font_size.maximum(), 15)
            self.assertEqual(window.view_options.effective_menubar_lines, 1)
            self.assertEqual(window.get_surface_metrics("menubar"), window.visible_metrics)
            self.assertEqual(window.view_options.menubar_lines, 2)
            self.assertFalse(pool.bar_two_line_switch.isChecked())
            pool.bar_sync_switch.click()
            self.assertTrue(pool.bar_two_line_switch.isChecked())
            self.assertEqual(pool.bar_metric_rows, (["name", "price"], ["change_pct"]))
            self.assertEqual(dialog.ui.menubar_font_size.maximum(), 10)
            pool.bar_sync_switch.click()

            dialog.ui.menubar_max_items.setValue(2)
            self.assertEqual(window.view_options.menubar_max_items, 2)
            dialog.ui.rb_menubar_page_manual.click()
            self.assertEqual(window.view_options.menubar_page_mode, "manual")
            self.assertFalse(dialog.ui.page_interval_row.isEnabled())
            dialog.ui.rb_menubar_page_auto.click()
            self.assertEqual(window.view_options.menubar_page_mode, "auto")
            self.assertTrue(dialog.ui.page_interval_row.isEnabled())
            dialog.ui.slider_page_interval.setValue(12)
            self.assertEqual(window.view_options.menubar_page_interval, 12)
            self.assertEqual(window.view_options.float_page_interval, 12)

            dialog.ui.cb_hide_tray_icon.click()
            self.assertTrue(window.view_options.hide_tray_icon)

            # 菜单栏外观间距滑块与统一分隔线开关
            self.assertFalse(dialog.ui.cb_grid.isChecked())
            self.assertEqual(dialog.ui.menubar_item_spacing.value(), 4)
            self.assertEqual(dialog.ui.menubar_item_spacing_label.text(), "4 px")
            dialog.ui.cb_grid.click()
            self.assertTrue(window.grid_visible)
            dialog.ui.menubar_item_spacing.setValue(14)
            self.assertEqual(window.view_options.menubar_item_spacing, 14)
            self.assertEqual(dialog.ui.menubar_item_spacing_label.text(), "14 px")

            # 恢复默认外观重置菜单栏外观项（保留数据与显示页的分隔线/间距/数量），恢复默认显示重置数据与显示页，清空所有设置重置全部项
            window.set_view_options(menubar_auto_color=False, menubar_color="#123456")
            dialog.ui.btn_reset_appearance.click()
            self.assertEqual(window.view_options.menubar_font_size, 9)
            self.assertTrue(window.view_options.menubar_auto_color)
            self.assertTrue(window.grid_visible)
            self.assertEqual(window.view_options.menubar_item_spacing, 14)

            dialog.ui.btn_reset_data.click()
            self.assertFalse(window.grid_visible)
            self.assertEqual(window.view_options.menubar_item_spacing, 4)
            self.assertEqual(window.view_options.menubar_max_items, 4)
            self.assertFalse(window.view_options.menubar_enabled)
            self.assertEqual(window.view_options.menubar_lines, 1)
            self.assertFalse(window.view_options.menubar_sync_metrics)
            self.assertEqual(window.display_mode, "float")

            self.confirm_clear(dialog.ui.btn_reset_settings)
            self.assertFalse(window.view_options.hide_tray_icon)
            self.assertEqual(dialog.ui.floating_scroll.horizontalScrollBar().maximum(), 0)
            self.assertEqual(dialog.ui.general_scroll.horizontalScrollBar().maximum(), 0)
            self.assertEqual(dialog.ui.data_scroll.horizontalScrollBar().maximum(), 0)
