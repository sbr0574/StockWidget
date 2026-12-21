"""macOS 菜单栏行情渲染、槽位点击、右键菜单、翻页、双开与设置同步测试。"""

from unittest.mock import Mock, patch

from PySide6.QtCore import QPoint, QRect, Qt
from PySide6.QtGui import QColor, QIcon, QPixmap
from PySide6.QtTest import QTest
from shiboken6 import delete

from stockwidget.core.quote_presentation import BidAskCell
from stockwidget.platform.menubar import cocoa_rect_to_qt
from stockwidget.ui.floating.menubar import MenuBarController, menubar_message, render_menubar_slots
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
        self.live_tracking = False
        self.poll_queue = []

    def stop_tracking(self):
        self.live_tracking = False

    def poll_pointer(self):
        return self.poll_queue.pop(0) if self.poll_queue else None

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
        self.window.set_view_options(menubar_max_items=3, menubar_show_separator=False, menubar_item_spacing=0)
        tight = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0, has_leading_icon=True)
        self.window.set_view_options(menubar_show_separator=False, menubar_item_spacing=12)
        spaced = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0, has_leading_icon=True)
        # 增大间距会同步拓宽项图像宽度（每侧增加 6pt = 12px）
        self.assertGreater(spaced[0][0].width(), tight[0][0].width())
        self.assertGreater(spaced[1][0].width(), tight[1][0].width())
        # 关闭分隔线时，最左侧像素列（分隔线槽位）应保持透明
        self.assertEqual(spaced[0][0].pixelColor(0, spaced[0][0].height() // 2).alpha(), 0)
        self.assertEqual(spaced[1][0].pixelColor(0, spaced[1][0].height() // 2).alpha(), 0)

        # 开启分隔线且存在程序图标时：第 0 只和后续个股左侧均绘制竖向分隔线
        self.window.set_view_options(menubar_show_separator=True, menubar_item_spacing=12)
        with_icon_sep = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0, has_leading_icon=True)
        mid_y = with_icon_sep[0][0].height() // 2
        self.assertGreater(with_icon_sep[0][0].pixelColor(0, mid_y).alpha(), 0)
        self.assertGreater(with_icon_sep[1][0].pixelColor(0, mid_y).alpha(), 0)
        self.assertEqual(with_icon_sep[0][0].pixelColor(0, 0).alpha(), 0)

        # 隐藏程序图标时：第 0 只无左邻项不画分隔线，第 1 只仍画分隔线
        no_icon_sep = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0, has_leading_icon=False)
        self.assertEqual(no_icon_sep[0][0].pixelColor(0, mid_y).alpha(), 0)
        self.assertGreater(no_icon_sep[1][0].pixelColor(0, mid_y).alpha(), 0)

    def test_custom_two_row_assignment_and_sync_forces_single_line(self):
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

        # 开启同步浮窗指标后固定单行，字号上限随之恢复单行上限（15 pt）
        self.window.set_menubar_geometry(44, 2.0)
        self.window.set_view_options(menubar_sync_metrics=True)
        self.assertEqual(self.window.view_options.effective_menubar_lines, 1)
        self.assertEqual(self.window.menubar_font_size_limit(), 15)
        synced_slots = render_menubar_slots(self.window, height_pt=22.0, dpr=2.0)
        self.assertGreater(synced_slots[0][0].width(), default_split[0][0].width())

    def test_dark_provider_color_modes_mini_chart_and_bid_ask_render(self):
        dark_state = [True]
        self.window.set_menubar_dark_provider(lambda: dark_state[0])
        self.window.set_unicolor(True)
        self.window.set_view_options(menubar_auto_color=True, menubar_color="#2266aa", menubar_opacity_pct=85)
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

        # 迷你图与买一/卖一单元格同样可安全绘制
        self.window.set_view_options(menubar_metrics=["name", "kline", "b1s1"], menubar_lines=2)
        self.window.quotes.project_rows(
            [{"名称": "茅台", "迷你图": {"k": (10, 12, 13, 9, 10)},
              "买一/卖一": BidAskCell("10.00", "10.01", "up", "down")}],
            [{"名称": "text", "迷你图": "up", "买一/卖一": "text"}],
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
            self.controller._pointer(-1, "press", anchor, anchor.center())
            self.controller._pointer(-1, "release", anchor, anchor.center())
            tray.show_cocoa_menu.assert_called_once_with(anchor)
            self.assertEqual(host.activated, 1)
            self.controller._pointer(-1, "right", anchor, anchor.center())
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

    def _setup_drag(self):
        self._populate_quotes()
        self.enterContext(patch("stockwidget.ui.floating.menubar.is_cocoa", return_value=True))
        self.enterContext(patch("stockwidget.ui.floating.menubar.NativeMenuBarHost", _FakeNativeHost))
        self.controller = MenuBarController(self.window, Mock())
        self.controller.apply_mode()
        self.app.processEvents()
        self.anchor = QRect(200, 0, 80, 22)
        self.down = self.anchor.center()
        self.outside = QPoint(340, 220)

    def test_drag_out_and_redock_preserve_enabled_preference_and_float_position(self):
        self._setup_drag()
        win = self.window
        pointer = self.controller._pointer
        with patch.object(win.history, "toggle_or_open_row") as chart:
            pointer(0, "press", self.anchor, self.down)
            pointer(0, "move", self.anchor, self.outside)
            self.assertTrue(win.isVisible())
            self.assertTrue(win.frameGeometry().contains(self.outside))
            pointer(0, "release", self.anchor, self.outside)
            chart.assert_not_called()
        self.assertTrue(win.view_options.menubar_enabled)
        self.assertEqual(win.current_config()["display_mode"], "float")
        self.assertFalse(win.menubar_visible)
        self.assertTrue(self.controller.native.hidden)
        saved = win.pos()
        win.begin_drag(self.outside)
        win.move_drag(self.down)
        self.assertFalse(self.controller.native.hidden)
        self.assertTrue(win.isVisible())
        self.assertEqual(win.display_mode, "float")
        win.finish_drag(global_pos=self.down)
        self.assertEqual(win.pos(), saved)
        self.assertTrue(win.menubar_visible)
        self.assertFalse(win.isVisible())
        self.assertEqual(win.current_config()["display_mode"], "menubar")

    def test_esc_return_to_bar_and_dual_open_never_trigger_click_or_change_mode(self):
        self._setup_drag()
        win = self.window
        pointer = self.controller._pointer
        before = win.pos()
        with patch.object(win.history, "toggle_or_open_row") as chart:
            for cancel in (True, False):
                pointer(0, "press", self.anchor, self.down)
                pointer(0, "move", self.anchor, self.outside)
                if cancel:
                    QTest.keyClick(win, Qt.Key_Escape)
                pointer(0, "release", self.anchor, self.down)
                self.assertFalse(win.isVisible())
                self.assertEqual(win.pos(), before)
                self.assertEqual(win.display_mode, "menubar")
                self.assertIsNone(win._drag_pos)
            win.set_view_options(menubar_dual_open=True)
            pointer(0, "press", self.anchor, self.down)
            pointer(0, "release", self.anchor, self.outside)
            self.assertEqual(win.pos(), before)
            win.begin_drag(before + QPoint(5, 5))
            win.finish_drag(global_pos=self.down)
            self.assertTrue(win.isVisible())
            self.assertTrue(win.menubar_visible)
            self.assertEqual(win.display_mode, "both")
            chart.assert_not_called()

    def test_live_poll_drag_out_restores_float_and_cancels_on_escape(self):
        self._setup_drag()
        win = self.window
        host = self.controller.native
        before = win.pos()

        # Esc cancel via poll_pointer restores menubar without switching to float
        host.live_tracking = True
        self.controller._pointer(0, "press", self.anchor, self.down)
        self.assertTrue(self.controller._drag_timer.isActive())
        host.poll_queue = [("move", (self.outside.x(), self.outside.y())), ("cancel", (self.outside.x(), self.outside.y()))]
        self.controller._poll_pointer()
        self.assertTrue(win.isVisible())
        self.assertTrue(win._dragging)
        self.controller._poll_pointer()
        self.assertFalse(self.controller._drag_timer.isActive())
        self.assertFalse(win.isVisible())
        self.assertEqual(win.pos(), before)
        self.assertEqual(win.display_mode, "menubar")

        # Drag out via poll_pointer even when AppKit sends no mouseDragged/mouseUp after leaving bar
        host.live_tracking = True
        self.controller._pointer(0, "press", self.anchor, self.down)
        self.assertTrue(self.controller._drag_timer.isActive())
        host.poll_queue = [("move", (self.outside.x(), self.outside.y())), ("release", (self.outside.x(), self.outside.y()))]
        self.controller._poll_pointer()
        self.assertTrue(win.isVisible())
        self.assertTrue(win.frameGeometry().contains(self.outside))
        self.controller._poll_pointer()
        self.assertFalse(self.controller._drag_timer.isActive())
        self.assertEqual(win.display_mode, "float")
        self.assertTrue(win.isVisible())
        self.assertTrue(host.hidden)

    def test_cancel_and_failed_preview_keep_float_at_original_position(self):
        self._setup_drag()
        win = self.window
        win.set_display_mode("float")
        win.move(150, 150)
        before = win.pos()
        win.begin_drag(before + QPoint(5, 5))
        win.move_drag(self.down)
        QTest.keyClick(win, Qt.Key_Escape)
        self.assertEqual(win.pos(), before)
        self.assertTrue(self.controller.native.hidden)
        self.controller.native.fail_present = True
        win.begin_drag(before + QPoint(5, 5))
        win.finish_drag(global_pos=self.down)
        self.assertTrue(win.isVisible())
        self.assertEqual(win.display_mode, "float")
        self.assertEqual(win.pos(), before)

    def test_first_drag_enables_mode_only_on_release_and_closing_restores_float(self):
        self._setup_drag()
        win = self.window
        win.set_view_options(menubar_enabled=False)
        win.move(150, 150)
        saved = win.pos()
        for cancel in (True, False):
            win.begin_drag(saved + QPoint(10, win.height() - 2))
            win.move_drag(self.down)
            self.assertFalse(win.view_options.menubar_enabled)
            self.assertFalse(self.controller.native.hidden)
            win.finish_drag(not cancel, global_pos=self.down)
            self.assertEqual(win.pos(), saved)
            self.assertEqual(win.menubar_visible, not cancel)
            self.assertEqual(win.isVisible(), cancel)
            self.assertEqual(win.current_config()["menubar_enabled"], not cancel)
        win.set_view_options(menubar_enabled=False)
        self.assertTrue(win.isVisible())
        self.assertEqual(win.pos(), saved)

    def test_disabled_drag_away_or_failed_mount_does_not_enable(self):
        self._setup_drag()
        win = self.window
        win.set_view_options(menubar_enabled=False)
        win.move(150, 150)
        win.begin_drag(win.pos() + QPoint(5, 5))
        win.move_drag(self.down)
        win.finish_drag(global_pos=self.outside)
        self.assertEqual(win.pos(), self.outside - QPoint(5, 5))
        before = win.pos()
        self.controller.native.fail_present = True
        win.begin_drag(before + QPoint(5, 5))
        win.finish_drag(global_pos=self.down)
        self.assertEqual(win.pos(), before)
        self.assertFalse(win.view_options.menubar_enabled)
        self.assertTrue(win.isVisible())

    def test_drop_keeps_float_until_appkit_finishes_layout(self):
        self._setup_drag()
        win = self.window
        win.set_view_options(menubar_enabled=False)
        before = win.pos()
        rect = self.controller.native.active_rect = Mock(return_value=None)
        win.begin_drag(before + QPoint(5, 5))
        win.finish_drag(global_pos=self.down)
        self.assertTrue(win.view_options.menubar_enabled)
        self.assertTrue(win.isVisible())
        self.assertEqual(win.pos(), before)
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
        self._setup_drag()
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
        self._setup_drag()
        win = self.window
        win.set_view_options(menubar_enabled=False)
        win.move(100, 100)
        edge = self.app.primaryScreen().availableGeometry().bottomRight()
        offset = QPoint(3, 3)
        win.begin_drag(win.pos() + offset)
        win.finish_drag(global_pos=edge)
        self.assertEqual(win.pos(), edge - offset)
        self.assertFalse(win.view_options.menubar_enabled)

    def test_secondary_screen_top_uses_its_own_menu_inset(self):
        self._setup_drag()
        screen = Mock()
        screen.geometry.return_value = QRect(-1000, -900, 1000, 900)
        screen.availableGeometry.return_value = QRect(-1000, -866, 1000, 866)
        with patch.object(self.app.__class__, "screenAt", return_value=screen):
            self.assertTrue(self.controller._over_bar(QPoint(-120, -867)))
            self.assertFalse(self.controller._over_bar(QPoint(-120, -866)))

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

        # 右键菜单项：有双行/自动配色/统一颜色/不透明度/同时显示浮窗/关闭菜单栏模式，无分栏/网格/鼠标穿透
        menu = build_quote_menu(self.window, "menubar")
        try:
            items = _menu_actions(menu)
            for label in ("显示指标", "排序", "双行显示", "自动配色", "统一颜色", "不透明度",
                          "同时显示浮窗", "关闭菜单栏模式", "设置…", "隐藏", "退出"):
                self.assertIn(label, items)
            for absent in ("显示表头", "显示网格", "分栏", "鼠标穿透"):
                self.assertNotIn(absent, items)

            self.assertTrue(items["双行显示"].isEnabled())
            self.assertFalse(items["双行显示"].isChecked())
            items["双行显示"].trigger()
            self.assertEqual(self.window.view_options.menubar_lines, 2)
            items["双行显示"].trigger()
            self.assertEqual(self.window.view_options.menubar_lines, 1)
            items["自动配色"].trigger()
            self.assertFalse(self.window.view_options.menubar_auto_color)
            _menu_actions(items["不透明度"].menu())["60%"].trigger()
            self.assertEqual(self.window.view_options.menubar_opacity_pct, 60)
            items["同时显示浮窗"].trigger()
            self.assertTrue(self.window.view_options.menubar_dual_open)
            items["关闭菜单栏模式"].trigger()
            self.assertFalse(self.window.view_options.menubar_enabled)
        finally:
            delete(menu)

        # 开启同步浮窗指标时，右键菜单“双行显示”置灰且未勾选
        self.window.set_view_options(menubar_enabled=True, menubar_sync_metrics=True, menubar_lines=2)
        synced_menu = build_quote_menu(self.window, "menubar")
        try:
            synced_items = _menu_actions(synced_menu)
            self.assertFalse(synced_items["双行显示"].isEnabled())
            self.assertFalse(synced_items["双行显示"].isChecked())
        finally:
            delete(synced_menu)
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


class MenuBarSettingsTests(SettingsTestCase):
    def test_menubar_settings_controls_sync_font_limit_and_reset(self):
        with patch("sys.platform", "darwin"):
            dialog, window = self._make_dialog(menubar_enabled=False, menubar_font_size=12, menubar_lines=1)
            dialog.show()
            dialog.ui.settings_pages.setCurrentWidget(dialog.ui.taskbar)
            self.qt_app.processEvents()

            self.assertEqual(dialog.ui.settings_navigation.item(5).text(), "菜单栏")
            self.assertEqual(dialog.ui.taskbar_title.text(), "菜单栏")
            self.assertEqual(dialog.ui.cb_hide_tray_icon_title.text(), "隐藏程序菜单栏图标")
            self.assertEqual(dialog.ui.cb_hotkey_taskbar.text(), "切换菜单栏行情模式")
            self.assertFalse(dialog.ui.menubar_settings.isHidden())
            self.assertTrue(dialog.ui.taskbar_settings.isHidden())
            self.assertTrue(dialog.ui.menubar_settings_body.isHidden())

            dialog.ui.menubar_enabled.click()
            self.qt_app.processEvents()
            self.assertTrue(window.view_options.menubar_enabled)
            self.assertEqual(window.display_mode, "menubar")
            self.assertFalse(dialog.ui.menubar_settings_body.isHidden())

            # 文字排布移至指标区：同步浮窗指标开启时固定单行，关闭同步后可开启双行并拖动到任意行
            self.assertFalse(hasattr(dialog.ui, "menubar_lines"))
            self.assertTrue(dialog.ui.menubar_metric_settings.isAncestorOf(dialog.ui.menubar_two_lines))
            self.assertTrue(dialog.ui.menubar_metric_settings_body.isHidden())
            window.set_menubar_geometry(44, 2.0)
            self.assertEqual(dialog.ui.menubar_font_size.maximum(), 15)
            self.assertEqual(dialog.ui.menubar_font_size.value(), 12)

            dialog.ui.menubar_sync_metrics.click()
            self.qt_app.processEvents()
            self.assertFalse(window.view_options.menubar_sync_metrics)
            self.assertFalse(dialog.ui.menubar_metric_settings_body.isHidden())
            self.assertFalse(dialog.ui.menubar_two_lines.isChecked())
            self.assertFalse(dialog.ui.menubar_metric_pool.two_row_mode)
            self.assertTrue(dialog.ui.menubar_metric_pool.rows_divider.isHidden())

            dialog.ui.menubar_two_lines.click()
            self.qt_app.processEvents()
            self.assertEqual(window.view_options.menubar_lines, 2)
            self.assertTrue(dialog.ui.menubar_metric_pool.two_row_mode)
            self.assertFalse(dialog.ui.menubar_metric_pool.rows_divider.isHidden())
            self.assertFalse(dialog.ui.menubar_metric_pool.displayed_bottom_pool.isHidden())
            self.assertEqual(dialog.ui.menubar_font_size.maximum(), 10)
            self.assertEqual(dialog.ui.menubar_font_size.value(), 10)
            self.assertEqual(dialog.ui.menubar_font_size_label.text(), "10 pt")
            self.assertEqual(window.current_config()["menubar_font_size"], 12)

            # 在双行指标池中将「现价」从下行拖到上行，配置立即同步保存
            dialog.ui.menubar_metric_pool.move_metric("displayed_bottom", "displayed_top", "price", 1)
            self.assertEqual(window.view_options.menubar_top_metrics, ["name", "price"])
            self.assertEqual(window.view_options.menubar_bottom_metrics, ["change_pct"])

            # 重新开启同步浮窗指标时，恢复单行字号上限且保留自定义双行配置
            dialog.ui.menubar_sync_metrics.click()
            self.qt_app.processEvents()
            self.assertTrue(window.view_options.menubar_sync_metrics)
            self.assertTrue(dialog.ui.menubar_metric_settings_body.isHidden())
            self.assertEqual(dialog.ui.menubar_font_size.maximum(), 15)
            self.assertEqual(window.view_options.menubar_top_metrics, ["name", "price"])
            self.assertEqual(window.view_options.menubar_bottom_metrics, ["change_pct"])

            dialog.ui.menubar_max_items.setValue(2)
            self.assertEqual(window.view_options.menubar_max_items, 2)
            dialog.ui.menubar_page_mode.setCurrentIndex(dialog.ui.menubar_page_mode.findData("auto"))
            self.assertEqual(window.view_options.menubar_page_mode, "auto")
            self.assertTrue(dialog.ui.menubar_page_interval.isEnabled())
            dialog.ui.menubar_page_interval.setValue(12)
            self.assertEqual(window.view_options.menubar_page_interval, 12)

            dialog.ui.cb_hide_tray_icon.click()
            self.assertTrue(window.view_options.hide_tray_icon)

            # 菜单栏外观中的分隔线开关与间距滑块同步并生效
            self.assertFalse(dialog.ui.menubar_show_separator.isChecked())
            self.assertEqual(dialog.ui.menubar_item_spacing.value(), 4)
            self.assertEqual(dialog.ui.menubar_item_spacing_label.text(), "4 px")
            dialog.ui.menubar_show_separator.click()
            self.assertTrue(window.view_options.menubar_show_separator)
            dialog.ui.menubar_item_spacing.setValue(14)
            self.assertEqual(window.view_options.menubar_item_spacing, 14)
            self.assertEqual(dialog.ui.menubar_item_spacing_label.text(), "14 px")

            # 恢复默认外观仅重置菜单栏外观项，恢复默认设置重置全部菜单栏功能项
            window.set_view_options(menubar_opacity_pct=40, menubar_auto_color=False, menubar_color="#123456")
            dialog.ui.btn_reset_appearance.click()
            self.assertEqual(window.view_options.menubar_opacity_pct, 100)
            self.assertEqual(window.view_options.menubar_font_size, 9)
            self.assertTrue(window.view_options.menubar_auto_color)
            self.assertFalse(window.view_options.menubar_show_separator)
            self.assertEqual(window.view_options.menubar_item_spacing, 4)
            self.assertEqual(window.view_options.menubar_max_items, 2)

            dialog.ui.btn_reset_settings.click()
            self.assertFalse(window.view_options.menubar_enabled)
            self.assertEqual(window.view_options.menubar_max_items, 4)
            self.assertEqual(window.view_options.menubar_lines, 1)
            self.assertTrue(window.view_options.menubar_sync_metrics)
            self.assertEqual(window.display_mode, "float")
            self.assertEqual(dialog.ui.taskbar_scroll.horizontalScrollBar().maximum(), 0)
