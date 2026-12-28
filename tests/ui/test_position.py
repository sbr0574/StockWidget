"""浮窗尺寸、屏幕边界、贴边恢复与拖动取消。"""

from unittest.mock import Mock, patch
import os
import unittest

from PySide6.QtCore import QEvent, QPoint, QPointF, QRect, Qt
from PySide6.QtGui import QColor, QEnterEvent, QKeyEvent, QMouseEvent
from PySide6.QtTest import QSignalSpy, QTest
from PySide6.QtWidgets import QApplication
from shiboken6 import delete

from stockwidget.data.quotes import _new_entry
from stockwidget.platform.taskbar import TaskbarArea
from stockwidget.ui.floating.presenter import QuotePresenter
from stockwidget.ui.floating.taskbar import TaskbarController, render_taskbar
from stockwidget.ui.floating.widget import FloatLabel
from stockwidget.ui.settings.dialog import SettingsDialog
from tests.support import PagingTestCase


os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")


class WidgetPositionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.app.setQuitOnLastWindowClosed(False)

    def setUp(self):
        # This suite exercises the Windows boundary policy; native calls remain isolated.
        self.enterContext(patch("sys.platform", "win32"))
        self.refresh = self.enterContext(patch.object(QuotePresenter, "refresh"))
        self.enterContext(patch("stockwidget.ui.floating.widget.GlobalHotkeyManager"))
        self.enterContext(patch("stockwidget.ui.floating.widget.apply_click_through"))
        self.pointer = self.enterContext(patch("stockwidget.ui.floating.interaction.QCursor.pos",
                                             return_value=QPoint(99999, 99999)))
        self.windows = []
        self.screen = self.app.primaryScreen().geometry()

    def tearDown(self):
        for window in reversed(self.windows):
            delete(window)
        self.app.processEvents()

    def window(self, **config):
        window = FloatLabel(config, {})
        self.windows.append(window)
        window.show()
        self.app.processEvents()
        self.refresh.reset_mock()
        return window

    def edge_position(self, window, edge):
        x, y = self.screen.left() + 80, self.screen.top() + 100
        if edge == "left":
            x = self.screen.left()
        elif edge == "right":
            x = self.screen.right() - window.width() + 1
        elif edge == "top":
            y = self.screen.top()
        else:
            y = self.screen.bottom() - window.height() + 1
        return QPoint(x, y)

    def test_default_off_restores_screen_overflow_verbatim_and_drag_allows_it(self):
        for point in (QPoint(self.screen.left() - 30, 100),
                      QPoint(self.screen.right() - 10, self.screen.bottom() - 10),
                      QPoint(-5000, -5000)):
            with self.subTest(point=point):
                window = self.window(pos={"x": point.x(), "y": point.y()})
                self.assertFalse(window.boundary_check_enabled)
                self.assertFalse(window.edge_hide_enabled)
                self.assertEqual(window.pos(), point)
                start = point + QPoint(10, 10)
                window.begin_drag(start)
                window.move_drag(start - QPoint(100, 100))
                window.finish_drag()
                self.assertEqual(window.pos(), point - QPoint(100, 100))

    def test_update_notice_stays_visible_and_does_not_save_its_temporary_position(self):
        window = self.window(boundary_check_enabled=True, edge_hide_enabled=True)
        window.move(self.edge_position(window, "right"))
        controller = window.position_controller
        controller.recheck()
        self.assertTrue(controller.collapsed)
        original = window.current_config()["pos"]
        window.set_installing_update(True)
        self.app.processEvents()
        controller.check_pointer()
        self.assertFalse(controller.collapsed)
        self.assertTrue(self.app.primaryScreen().availableGeometry().contains(window.geometry()))
        self.assertEqual(window.current_config()["pos"], original)
        window.set_installing_update(False)
        self.app.processEvents()
        self.assertEqual(window.current_config()["pos"], original)
        self.assertTrue(controller.collapsed)

    def test_locating_expands_the_edge_strip_until_dismissed(self):
        window = self.window(boundary_check_enabled=True, edge_hide_enabled=True)
        window.move(self.edge_position(window, "left"))
        controller = window.position_controller
        controller.recheck()
        self.assertTrue(controller.collapsed)
        before = controller.full_geometry()
        controller.set_locating(True)
        controller.check_pointer()
        self.assertFalse(controller.collapsed)
        self.assertEqual(window.geometry(), before)
        controller.set_locating(False)
        self.app.processEvents()
        self.assertTrue(controller.collapsed)
        self.assertEqual(controller.full_geometry(), before)

    def test_floating_window_locks_fixed_size_to_content_and_strip_states(self):
        window = self.window(boundary_check_enabled=True, edge_hide_enabled=True)
        self.assertEqual(window.minimumSize(), window.size())
        self.assertEqual(window.maximumSize(), window.size())
        window.set_header_visible(True)
        self.app.processEvents()
        self.assertEqual(window.minimumSize(), window.size())
        self.assertEqual(window.maximumSize(), window.size())
        window.move(self.edge_position(window, "left"))
        window.position_controller.recheck()
        self.assertTrue(window.position_controller.collapsed)
        self.assertEqual(window.minimumSize(), window.size())
        self.assertEqual(window.maximumSize(), window.size())
        window.position_controller.expand()
        self.assertEqual(window.minimumSize(), window.size())
        self.assertEqual(window.maximumSize(), window.size())

    def test_boundary_on_clamps_startup_and_contents_growth(self):
        window = self.window(boundary_check_enabled=True,
                             pos={"x": self.screen.right() - 10, "y": self.screen.bottom() - 10})
        self.assertTrue(self.screen.contains(window.geometry()))
        # Exercise growth while the content can still fit this logical screen.
        # The headless screen is only 400 pixels wide at 200% scaling.
        unit_width = window.message_label.fontMetrics().horizontalAdvance("窗口内容变宽")
        repeats = min(8, max(1, (self.screen.width() - 24) // (unit_width * 2)))
        window._show_message("窗口内容变宽" * repeats)
        self.app.processEvents()
        self.assertTrue(self.screen.contains(window.geometry()))
        window.set_font_size(15)
        self.app.processEvents()
        self.assertTrue(self.screen.contains(window.geometry()))

    def test_non_windows_edge_hide_can_start_without_the_boundary_setting(self):
        for platform in ("linux", "darwin"):
            with self.subTest(platform=platform), patch("sys.platform", platform), \
                    patch("stockwidget.platform.capabilities.session_type", return_value="x11"):
                window = self.window(edge_hide_enabled=True, boundary_check_enabled=False,
                                     pos={"x": self.screen.left(), "y": self.screen.top() + 100})
                self.assertFalse(window.boundary_check_enabled)
                self.assertTrue(window.edge_hide_enabled)
                self.assertTrue(window.position_controller.collapsed)
                window.position_controller.expand()
                self.assertTrue(self.screen.contains(window.position_controller.full_geometry()))
                self.assertTrue(window.current_config()["edge_hide_enabled"])
                window.set_position_options(edge_hide_enabled=False)
                self.assertFalse(window.position_controller.collapsed)
    def test_quotes_resize_immediately_for_longer_shorter_content_and_row_counts(self):
        for layout_mode in ("vertical", "matrix"):
            with self.subTest(layout_mode=layout_mode):
                window = self.window(
                    visible_metrics=["name", "price"],
                    name_visible=True,
                    float_layout_mode=layout_mode,
                    float_matrix_rows=3,
                    float_matrix_cols=2,
                )
                def quotes(count, name, price):
                    # A missing quote now keeps a placeholder; vary subscriptions to vary row count.
                    window.watchlist = {str(i): {"checked": True} for i in range(count)}
                    rows = {str(i): {"name": name, "price": price} for i in range(count)}
                    with patch("stockwidget.ui.floating.presenter.format_quote", side_effect=lambda data, *args, **kwargs: (
                            {"名称": data["name"], "现价": data["price"]}, {}, {})):
                        window.quotes.accept_result((True, rows, None))
                    view = window.card_view if layout_mode == "matrix" else window.table
                    bounds = view.rect().translated(view.mapTo(window, QPoint()))
                    self.assertTrue(window.rect().contains(bounds))
                    return window.size()

                compact = quotes(1, "A", "1.23")
                expanded = quotes(6, "A longer stock name", "123456.78")
                self.assertGreater(expanded.width(), compact.width())
                if layout_mode == "vertical":
                    self.assertGreater(expanded.height(), compact.height())
                else:
                    # Matrix mode reserves configured rows x cols capacity.
                    self.assertEqual(expanded.height(), compact.height())
                self.assertEqual(quotes(1, "A", "1.23"), compact)

    def test_error_and_recovery_resize_in_the_same_data_update(self):
        window = self.window(visible_metrics=["price"], name_visible=False)
        window.watchlist = {"test": {"checked": True}}
        with patch("stockwidget.ui.floating.presenter.format_quote", return_value=({"现价": "1.23"}, {}, {})):
            window.quotes.accept_result((True, {"test": {"current_price": 1.23}}, None))
            compact = window.size()
            window.quotes.accept_result((False, None, "Quote request failed; retrying the data source"))
            self.assertGreater(window.width(), compact.width())
            self.assertGreater(window.height(), compact.height())
            window.quotes.accept_result((True, {"test": {"current_price": 1.23}}, None))
            self.assertEqual(window.size(), compact)

    def test_default_initial_position_and_reset_keep_window_inside_primary_available_area(self):
        win_avail = QRect(0, 0, 1280, 720)
        mac_avail = QRect(0, 25, 1440, 875)
        for platform, avail, expect_top in (("win32", win_avail, False), ("darwin", mac_avail, True)):
            with self.subTest(platform=platform), patch("sys.platform", platform):
                screen = Mock()
                screen.geometry.return_value = QRect(0, 0, avail.width(), avail.bottom() + 48)
                screen.availableGeometry.return_value = avail
                with patch("stockwidget.ui.floating.interaction.QApplication.primaryScreen", return_value=screen), \
                        patch("stockwidget.ui.floating.interaction.QApplication.screens", return_value=[screen]):
                    window = self.window()
                    self.assertTrue(avail.contains(window.geometry()))
                    self.assertEqual(window.geometry().right(), avail.right())
                    if expect_top:
                        self.assertEqual(window.geometry().top(), avail.top())
                    else:
                        self.assertEqual(window.geometry().bottom(), avail.bottom())

                    # 内容从“加载中…”扩展为较长提示时，仍保持紧贴默认角落不越界。
                    window._show_message("请在设置面板中添加自选股票！", is_error=True)
                    self.app.processEvents()
                    self.assertTrue(avail.contains(window.geometry()))
                    self.assertEqual(window.geometry().right(), avail.right())
                    if expect_top:
                        self.assertEqual(window.geometry().top(), avail.top())
                    else:
                        self.assertEqual(window.geometry().bottom(), avail.bottom())

                    # 手动移动后不再自动吸附，点击重置浮窗位置后恢复默认角落并保存。
                    window.move(120, 150)
                    self.app.processEvents()
                    self.assertEqual(window.pos(), QPoint(120, 150))
                    changes = Mock()
                    window.set_on_change(changes)
                    window.position_controller.reset_to_default()
                    self.app.processEvents()
                    self.assertTrue(avail.contains(window.geometry()))
                    self.assertEqual(window.geometry().right(), avail.right())
                    if expect_top:
                        self.assertEqual(window.geometry().top(), avail.top())
                    else:
                        self.assertEqual(window.geometry().bottom(), avail.bottom())
                    self.assertEqual(window.current_config()["pos"], {"x": window.x(), "y": window.y()})
                    changes.assert_called()

    def test_right_edge_stays_attached_while_quotes_grow_and_shrink(self):
        window = self.window(visible_metrics=["name", "price"], name_visible=True,
                             boundary_check_enabled=True, edge_hide_enabled=True,
                             pos={"x": 80, "y": 100})
        window.watchlist = {"test": {"checked": True}}
        window.move(80, 100)
        def quotes(name, price):
            with patch("stockwidget.ui.floating.presenter.format_quote", return_value=(
                    {"名称": name, "现价": price}, {}, {})):
                window.quotes.accept_result((True, {"test": {"name": name, "current_price": float(price)}}, None))

        quotes("A", "1.23")
        compact = window.size()
        window.move(self.edge_position(window, "right"))
        controller = window.position_controller
        self.pointer.return_value = QPoint(self.screen.right(), controller.full_geometry().center().y())
        controller.check_pointer()
        quotes("Longer name", "1234.56")
        self.assertFalse(controller.collapsed)
        self.assertGreater(window.width(), compact.width())
        self.assertEqual(window.geometry().right(), self.screen.right())
        quotes("A", "1.23")
        self.assertFalse(controller.collapsed)
        self.assertEqual(window.size(), compact)
        self.assertEqual(window.geometry().right(), self.screen.right())
        self.pointer.return_value = QPoint(99999, 99999)
        controller.check_pointer()
        self.assertTrue(controller.collapsed)
        self.assertEqual(window.width(), 5)
        self.assertEqual(window.geometry().right(), self.screen.right())

    def test_boundary_drag_stays_unrestricted_and_escape_restores_position(self):
        window = self.window(boundary_check_enabled=True)
        origin = QPoint(100, 100)
        window.move(origin)
        start = origin + QPoint(10, 10)
        window.begin_drag(start)
        window.move_drag(QPoint(self.screen.right() + 100, self.screen.bottom() + 100))
        self.app.processEvents()
        window.position_controller.recheck()
        self.assertFalse(self.screen.contains(window.geometry()))
        QApplication.sendEvent(window, QKeyEvent(QEvent.KeyPress, Qt.Key_Escape, Qt.NoModifier))
        self.assertEqual(window.pos(), origin)
        self.assertIsNone(window._drag_pos)

    def test_boundary_checks_only_after_release_across_each_screen_edge(self):
        window = self.window(boundary_check_enabled=True)
        screens = [screen.geometry() for screen in self.app.screens()]
        left = min(screens, key=lambda rect: rect.left())
        right = max(screens, key=lambda rect: rect.right())
        top = min(screens, key=lambda rect: rect.top())
        bottom = max(screens, key=lambda rect: rect.bottom())
        for position in (QPoint(left.left() - 10, left.top() + 50),
                         QPoint(right.right() - 10, right.top() + 50),
                         QPoint(top.left() + 50, top.top() - 10),
                         QPoint(bottom.left() + 50, bottom.bottom() - 10)):
            with self.subTest(position=position):
                window.move(self.screen.topLeft() + QPoint(100, 100))
                start = window.pos() + QPoint(10, 10)
                window.begin_drag(start)
                pointer = position + QPoint(10, 10)
                window.move_drag(pointer)
                self.app.processEvents()
                window.position_controller.recheck()
                window.position_controller.fit(window.size())
                self.app.processEvents()
                self.assertEqual(window.pos(), position)
                self.assertFalse(any(screen.contains(window.geometry()) for screen in screens))
                window.finish_drag()
                self.app.processEvents()
                self.assertTrue(any(screen.contains(window.geometry()) for screen in screens))
                self.assertEqual(window.current_config()["pos"], {"x": window.x(), "y": window.y()})

    def test_drag_defers_fit_until_release_and_applies_new_size_after_drop(self):
        window = self.window(visible_metrics=["name", "price"], name_visible=True)
        window.watchlist = {"test": {"checked": True}}
        with patch("stockwidget.ui.floating.presenter.format_quote", return_value=({"名称": "A", "现价": "1.23"}, {}, {})):
            window.quotes.accept_result((True, {"test": {"current_price": 1.23}}, None))
        compact = window.size()
        start = window.pos() + QPoint(10, 10)
        window.begin_drag(start)
        window.move_drag(start + QPoint(40, 20))
        self.assertTrue(window._dragging)
        with patch("stockwidget.ui.floating.presenter.format_quote",
                   return_value=({"名称": "A much wider stock name", "现价": "123456.78"}, {}, {})):
            window.quotes.accept_result((True, {"test": {"current_price": 123456.78}}, None))
        # Geometry stays stable while dragging; model text still updates.
        self.assertEqual(window.size(), compact)
        self.assertEqual(window.model.index(0, 0).data(), "A much wider stock name")
        window.finish_drag()
        self.assertGreater(window.width(), compact.width())

    def test_four_edges_shrink_pause_hover_restore_and_save_full_position(self):
        for edge in ("left", "top", "right", "bottom"):
            with self.subTest(edge=edge):
                window = self.window(boundary_check_enabled=True, edge_hide_enabled=True,
                                     pos={"x": 80, "y": 100})
                window.move(self.edge_position(window, edge))
                controller = window.position_controller
                full = controller.full_geometry()
                self.assertTrue(controller.collapsed)
                self.assertEqual(window.height() if edge in ("top", "bottom") else window.width(), 5)
                self.assertTrue(window.widget_visible)
                self.assertTrue(self.screen.contains(window.geometry()))
                self.assertFalse(window.timer.isActive())
                self.assertEqual(window.current_config()["pos"], {"x": full.x(), "y": full.y()})
                self.pointer.return_value = window.geometry().center()
                controller.check_pointer()
                self.assertFalse(controller.collapsed)
                self.assertEqual(window.geometry(), full)
                self.assertTrue(window.timer.isActive())
                self.pointer.return_value = QPoint(99999, 99999)
                controller.check_pointer()
                self.assertTrue(controller.collapsed)
                self.assertFalse(window.timer.isActive())

    def test_bottom_strip_stays_above_reserved_taskbar_or_dock_space(self):
        window = self.window(boundary_check_enabled=True, edge_hide_enabled=True)
        available = self.screen.adjusted(0, 0, 0, -40)
        screen = Mock()
        screen.geometry.return_value = self.screen
        screen.availableGeometry.return_value = available
        with patch("stockwidget.ui.floating.interaction.QApplication.screens", return_value=[screen]):
            window.move(self.edge_position(window, "bottom"))
            self.app.processEvents()
            controller = window.position_controller
            self.assertTrue(controller.collapsed)
            self.assertEqual(window.geometry().bottom(), available.bottom())
            self.assertEqual(controller.full_geometry().bottom(), available.bottom())

    def test_bottom_hides_and_disabling_boundary_expands_and_disables_edge(self):
        window = self.window(boundary_check_enabled=True, edge_hide_enabled=True)
        window.move(self.edge_position(window, "bottom"))
        self.assertTrue(window.position_controller.collapsed)
        full = window.position_controller.full_geometry()
        window.set_position_options(boundary_check_enabled=False)
        self.assertFalse(window.edge_hide_enabled)
        self.assertFalse(window.position_controller.collapsed)
        self.assertEqual(window.geometry(), full)
        self.assertTrue(window.timer.isActive())
        window.move(-30, -20)
        self.assertEqual(window.pos(), QPoint(-30, -20))
        window.set_position_options(edge_hide_enabled=True)
        self.assertFalse(window.edge_hide_enabled)

    def test_collapsed_image_exposes_opposite_edge_and_expansion_restores_content(self):
        for edge in ("left", "top", "right", "bottom"):
            with self.subTest(edge=edge):
                window = self.window(boundary_check_enabled=True, edge_hide_enabled=True,
                                     pos={"x": 80, "y": 100})
                window.panel.setStyleSheet(
                    "QWidget#panel { border-radius: 5px; background: #123456; "
                    "border-left: 5px solid #ff0000; border-right: 5px solid #0000ff; "
                    "border-top: 5px solid #ffff00; border-bottom: 5px solid #00ff00; }")
                window.move(80, 100)
                origin = window.panel.pos()
                complete = window.grab().toImage()
                window.move(self.edge_position(window, edge))
                self.assertTrue(window.position_controller.collapsed)
                # At fractional DPI the translated panel has a different
                # antialiasing phase. Check the exposed edge's colour directly.
                strip = window.grab().toImage()
                color = {"left": "#0000ff", "top": "#00ff00", "right": "#ff0000", "bottom": "#ffff00"}[edge]
                self.assertEqual(strip.pixelColor(strip.width() // 2, strip.height() // 2), QColor(color))
                self.pointer.return_value = window.geometry().center()
                window.position_controller.check_pointer()
                self.assertEqual(window.panel.pos(), origin)
                self.assertEqual(window.grab().toImage(), complete)
                self.pointer.return_value = QPoint(99999, 99999)

    def test_screen_extreme_hover_stays_expanded_until_pointer_leaves_full_window(self):
        for edge in ("left", "top", "right"):
            with self.subTest(edge=edge):
                window = self.window(boundary_check_enabled=True, edge_hide_enabled=True,
                                     pos={"x": 80, "y": 100})
                window.move(self.edge_position(window, edge))
                controller = window.position_controller
                full = controller.full_geometry()
                extreme = full.center()
                if edge == "left":
                    extreme.setX(full.left() - 1)
                elif edge == "top":
                    extreme.setY(full.top() - 1)
                else:
                    extreme.setX(full.right() + 1)
                self.pointer.return_value = extreme
                controller.check_pointer()
                for _ in range(3):
                    QApplication.sendEvent(window, QEvent(QEvent.Leave))
                    window._defer_fit()
                    self.app.processEvents()
                    controller.check_pointer()
                    self.assertFalse(controller.collapsed)
                    self.assertEqual(window.geometry(), full)
                    self.assertTrue(window.timer.isActive())
                self.pointer.return_value = full.center()
                controller.check_pointer()
                self.assertFalse(controller.collapsed)
                self.pointer.return_value = QPoint(99999, 99999)
                controller.check_pointer()
                self.assertTrue(controller.collapsed)
                self.assertFalse(window.timer.isActive())

    def test_visible_strip_shares_drag_cancel_double_click_and_restore(self):
        def mouse(target, kind, point, button, buttons):
            event = QMouseEvent(kind, QPointF(target.mapFromGlobal(point)), QPointF(point),
                                button, buttons, Qt.NoModifier)
            QApplication.sendEvent(target, event)

        for edge in ("left", "top", "right"):
            with self.subTest(edge=edge):
                window = self.window(boundary_check_enabled=True, edge_hide_enabled=True)
                window.move(self.edge_position(window, edge))
                controller = window.position_controller
                full, strip = controller.full_geometry(), window.geometry()
                start = strip.center()
                target = window.childAt(window.rect().center())
                self.assertIs(target, window.panel)
                mouse(target, QEvent.MouseButtonPress, start, Qt.LeftButton, Qt.LeftButton)
                mouse(target, QEvent.MouseMove, start + QPoint(1, 0), Qt.NoButton, Qt.LeftButton)
                mouse(target, QEvent.MouseButtonRelease, start + QPoint(1, 0), Qt.LeftButton, Qt.NoButton)
                self.assertEqual(window.geometry(), strip)
                delta = QPoint(-40 if edge == "right" else 40, 25)
                mouse(target, QEvent.MouseButtonPress, start, Qt.LeftButton, Qt.LeftButton)
                mouse(target, QEvent.MouseMove, start + delta, Qt.NoButton, Qt.LeftButton)
                self.assertEqual(window.pos(), full.topLeft() + delta)
                QApplication.sendEvent(window, QKeyEvent(QEvent.KeyPress, Qt.Key_Escape, Qt.NoModifier))
                mouse(target, QEvent.MouseButtonRelease, start, Qt.LeftButton, Qt.NoButton)
                self.assertEqual(window.geometry(), strip)
                mouse(target, QEvent.MouseButtonDblClick, start, Qt.LeftButton, Qt.LeftButton)
                self.assertFalse(window.widget_visible)
                window.toggle_win()
                self.app.processEvents()
                self.assertEqual(window.geometry(), strip)
                self.assertEqual(controller.full_geometry(), full)

    def test_shrunk_geometry_survives_deferred_fit_topmost_hide_and_restore(self):
        self.enterContext(patch("sys.platform", "win32"))
        for mode in ("float", "both"):
            with self.subTest(mode=mode):
                window = self.window(boundary_check_enabled=True, edge_hide_enabled=True,
                                     taskbar_enabled=True, display_mode=mode)
                window.set_taskbar_visibility_provider(lambda: True)
                window.move(self.edge_position(window, "right"))
                full = window.position_controller.full_geometry()
                window._defer_fit()
                self.app.processEvents()
                self.assertEqual(window.width(), 5)
                self.assertEqual(window.position_controller.full_geometry(), full)
                window.set_float_on_top(False)
                self.app.processEvents()
                self.assertEqual(window.width(), 5)
                window.hide_widget()
                self.assertFalse(window.widget_visible)
                window.toggle_win()
                self.app.processEvents()
                self.assertEqual(window.width(), 5)
                self.assertEqual(window.display_mode, mode)
                self.assertEqual(window.timer.isActive(), mode == "both")

    def test_dragging_strip_expands_without_jumping_and_cancel_restores_strip(self):
        window = self.window(boundary_check_enabled=True, edge_hide_enabled=True)
        window.move(self.edge_position(window, "right"))
        controller = window.position_controller
        full = controller.full_geometry()
        strip = window.geometry()
        start = strip.center()
        window.begin_drag(start)
        self.assertEqual(window.geometry(), full)
        window.move_drag(start - QPoint(60, 0))
        self.assertEqual(window.pos(), full.topLeft() - QPoint(60, 0))
        self.assertFalse(controller.collapsed)
        window.finish_drag(False)
        self.assertTrue(controller.collapsed)
        self.assertEqual(window.geometry(), strip)
        window.begin_drag(start)
        window.move_drag(start - QPoint(60, 0))
        window.finish_drag()
        self.assertFalse(controller.collapsed)
        self.assertEqual(window.pos(), full.topLeft() - QPoint(60, 0))

    def test_collapsed_float_keeps_taskbar_polling_and_accepting_quotes(self):
        codes = {f"sh60000{i}": {"market": "sh", "code": f"60000{i}", "checked": True} for i in range(2)}
        for edge in ("left", "top", "right", "bottom"):
            with self.subTest(edge=edge):
                window = self.window(boundary_check_enabled=True, edge_hide_enabled=True,
                                     pos={"x": 80, "y": 100},
                                     taskbar_enabled=True, display_mode="both", watchlist=codes,
                                     visible_metrics=["price"], taskbar_sync_metrics=True,
                                     float_paging_enabled=True, float_max_rows=1, float_page_mode="auto",
                                     taskbar_sync_paging=False, taskbar_rows=1, taskbar_page_mode="auto")
                window.set_taskbar_visibility_provider(lambda: True)

                def accept(price):
                    quote = _new_entry("测试", 10, 10, price, 12, 9, 100, 1000,
                                       [0] * 5, [0] * 5, [0] * 5, [0] * 5, "2026-11-11", "10:00:00")
                    window.quotes.accept_result((True, {key: dict(quote) for key in codes}, None))

                accept(10)
                window.move(self.edge_position(window, edge))
                window.quotes.change_page("taskbar", 1)
                before = render_taskbar(window, 44)
                self.assertTrue(window.position_controller.collapsed)
                self.assertEqual(window.position_controller.edge, edge)
                self.assertTrue(window.timer.isActive())
                self.assertFalse(window.quotes.page_timers["float"].isActive())
                self.assertTrue(window.quotes.page_timers["taskbar"].isActive())
                self.refresh.reset_mock()
                timeout = QSignalSpy(window.timer.timeout)
                window.timer.setInterval(20)
                self.assertTrue(timeout.wait(1000))
                self.refresh.assert_called()
                accept(111)
                self.app.processEvents()
                self.assertNotEqual(before, render_taskbar(window, 44))
                self.assertEqual(window.quotes.quote_for(codes["sh600000"])["current_price"], 111)
                self.assertEqual(window.quotes.taskbar_page, 1)
                self.assertTrue(window.position_controller.collapsed)
                self.assertEqual(window.height() if edge in ("top", "bottom") else window.width(), 5)
                window.hide_widget()
                self.assertFalse(window.timer.isActive())
                self.assertFalse(window.quotes.page_timers["taskbar"].isActive())
                accept(112)
                self.assertEqual(window.quotes.quote_for(codes["sh600000"])["current_price"], 111)
                window.toggle_win()
                self.assertTrue(window.timer.isActive())
                window.set_display_mode("float")
                self.assertFalse(window.timer.isActive())

    def test_collapsed_taskbar_allows_direct_fetch_only_while_visible(self):
        window = self.window(boundary_check_enabled=True, edge_hide_enabled=True,
                             taskbar_enabled=True, display_mode="both",
                             watchlist={"sh600519": {"checked": True}})
        window.set_taskbar_visibility_provider(lambda: True)
        window.move(self.edge_position(window, "left"))
        for visible in (True, False):
            with self.subTest(visible=visible), patch("stockwidget.ui.floating.presenter.threading.Thread") as thread:
                window.set_widget_visible(visible)
                window.quotes._refresh_thread = None
                ORIGINAL_REFRESH(window.quotes)
                self.assertEqual(thread.return_value.start.called, visible)

    def test_collapsed_fallback_pauses_quotes_and_resumes_after_taskbar_recovery(self):
        for mode in ("taskbar", "both"):
            with self.subTest(mode=mode):
                window = self.window(boundary_check_enabled=True, edge_hide_enabled=True,
                                     taskbar_enabled=True, display_mode=mode,
                                     watchlist={"sh600519": {"checked": True}})
                native = Mock()
                native.present.side_effect = OSError("taskbar unavailable")
                with patch("stockwidget.ui.floating.taskbar.QApplication.platformName", return_value="windows"), \
                        patch("stockwidget.ui.floating.taskbar.find_taskbar", return_value=TaskbarArea(1, 1280, 48, 900)), \
                        patch("stockwidget.ui.floating.taskbar.NativeTaskbarWindow", return_value=native):
                    controller = TaskbarController(window, Mock(), window)
                    try:
                        controller.apply_mode()
                        for available in (False, True, False, True):
                            native.present.side_effect = None if available else OSError("taskbar unavailable")
                            controller.refresh()
                            if not available:
                                window.move(self.edge_position(window, "left"))
                            self.assertTrue(window.position_controller.collapsed)
                            self.assertEqual(window.taskbar_visible, available)
                            self.assertEqual(window.timer.isActive(), available)
                            self.assertTrue(controller.timer.isActive())
                            with patch("stockwidget.ui.floating.presenter.threading.Thread") as thread:
                                window.quotes._refresh_thread = None
                                ORIGINAL_REFRESH(window.quotes)
                                self.assertEqual(thread.return_value.start.called, available)
                    finally:
                        controller.close()

    def test_collapsed_blocks_direct_fetch_and_late_data_and_resumes_on_enter(self):
        window = self.window(boundary_check_enabled=True, edge_hide_enabled=True)
        window.move(self.edge_position(window, "left"))
        with patch("stockwidget.ui.floating.presenter.threading.Thread") as thread:
            window.watchlist = {"sh600519": {"checked": True}}
            # 调用未被 setUp 替换的原入口，验证直接刷新也不会绕过暂停。
            ORIGINAL_REFRESH(window.quotes)
            thread.assert_not_called()
        before = window.message_label.text()
        window.quotes.accept_result((False, None, "不应显示的迟到错误"))
        self.assertEqual(window.message_label.text(), before)
        self.pointer.return_value = window.geometry().center()
        event = QEnterEvent(QPointF(2, 2), QPointF(2, 2), QPointF(self.pointer.return_value))
        QApplication.sendEvent(window, event)
        self.assertFalse(window.position_controller.collapsed)
        self.assertTrue(window.timer.isActive())

    def test_function_controls_defaults_dependency_reset_and_theme(self):
        window = self.window()
        with patch.object(SettingsDialog, "_start_github_check"):
            dialog = SettingsDialog(window)
        self.windows.append(dialog)
        dialog.show()
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
        self.app.processEvents()
        dialog.ui.general_scroll.ensureWidgetVisible(dialog.ui.gb_fcn)
        self.assertFalse(dialog.ui.cb_boundary_check.isChecked())
        self.assertFalse(dialog.ui.cb_edge_hide.isEnabled())
        QTest.mouseClick(dialog.ui.cb_boundary_check, Qt.LeftButton)
        self.assertTrue(window.boundary_check_enabled)
        self.assertTrue(dialog.ui.cb_edge_hide.isEnabled())
        QTest.mouseClick(dialog.ui.cb_edge_hide, Qt.LeftButton)
        self.assertTrue(window.edge_hide_enabled)
        dialog._apply_theme_stylesheet()
        self.assertTrue(dialog.ui.cb_edge_hide.isEnabled())
        QTest.mouseClick(dialog.ui.cb_boundary_check, Qt.LeftButton)
        self.assertFalse(dialog.ui.cb_edge_hide.isChecked())
        self.assertFalse(dialog.ui.cb_edge_hide.isEnabled())
        window.set_position_options(boundary_check_enabled=True, edge_hide_enabled=True)
        self.assertTrue(dialog.ui.cb_edge_hide.isChecked())
        window.reset_settings()
        self.assertFalse(dialog.ui.cb_boundary_check.isChecked())
        self.assertFalse(dialog.ui.cb_edge_hide.isChecked())
        self.assertFalse(dialog.ui.cb_edge_hide.isEnabled())
        for control in (dialog.ui.cb_boundary_check, dialog.ui.cb_edge_hide):
            self.assertTrue(dialog.ui.general.isAncestorOf(control))
            self.assertTrue(dialog.ui.gb_fcn.rect().contains(control.geometry()))


class TaskbarDragTests(PagingTestCase):
    def test_float_docks_at_the_grab_point_and_saves_the_release_position(self):
        controller = self.make_controller()
        self.win.move(100, 100)
        origin = self.win.pos()
        self.win.begin_drag(origin + QPoint(35, 14))
        self.over.return_value, self.pointer_x = 1, 430
        self.win.move_drag(QPoint(430, 760))
        self.assertEqual(self.native.present.call_args.kwargs["x"], 395)
        self.assertIsNone(self.win.taskbar_x)
        self.assertFalse(self.win.isVisible())

        self.native.present.reset_mock()
        self.native_mouse("move", 35, 20, QPoint(540, 760), 1)
        self.native.move.assert_called_once_with(505, 2)
        self.native.present.assert_not_called()
        self.native_mouse("release", 45, 20, QPoint(550, 760), 1)
        self.assertEqual(self.win.display_mode, "taskbar")
        self.assertEqual(self.win.pos(), origin)
        self.assertEqual(self.win.current_config()["taskbar_x"], 515)

        controller.refresh()
        self.assertEqual(self.native.present.call_args.kwargs["x"], 515)
        restored = FloatLabel(self.win.current_config(), {})
        try:
            self.assertEqual(restored.taskbar_x, 515)
        finally:
            delete(restored)

    def test_legacy_taskbar_offset_is_kept_until_a_horizontal_drag_commits(self):
        controller = self.make_controller()
        self.win._load_settings_config({**self.win.current_config(), "taskbar_offset": -150})
        self.win.set_view_options(taskbar_enabled=True)
        self.win.set_display_mode("taskbar")
        start_x = min(1280, 900 + 150) - controller._frame.width()
        self.assertEqual(self.native.present.call_args.kwargs["x"], start_x)
        self.assertEqual(self.win.current_config()["taskbar_offset"], -150)
        press = QPoint(start_x + 10, 760)
        end = press - QPoint(80, 0)
        self.native_mouse("press", 10, 20, press, 1)
        self.native_mouse("move", 10, 20, end, 1)
        self.assertEqual(self.win.current_config()["taskbar_offset"], -150)
        self.native_mouse("release", 10, 20, end, 1)
        self.assertEqual(self.win.current_config()["taskbar_x"], start_x - 80)
        self.assertNotIn("taskbar_offset", self.win.current_config())

    def test_dual_mode_taskbar_drag_is_horizontal_and_escape_restores_position(self):
        controller = self.make_controller()
        self.win.taskbar_x = 210
        self.win.set_view_options(taskbar_enabled=True)
        self.win.set_display_mode("both")
        origin = self.win.pos()
        press = QPoint(250, 760)
        for kind, expected in (("cancel", 210), ("release", 360)):
            with self.subTest(kind=kind):
                self.native_mouse("press", 40, 20, press, 1)
                end = press + QPoint(150, -90)
                self.native_mouse("move", 40, -70, end)
                self.native.move.assert_called_with(360, 2)
                self.assertTrue(self.win.isVisible())
                self.assertEqual(self.win.pos(), origin)
                self.assertEqual(self.win.taskbar_x, 210)
                self.native_mouse(kind, 40, -70, end)
                self.assertTrue(controller._active)
                self.assertEqual(self.win.display_mode, "both")
                self.assertEqual(self.win.current_config()["taskbar_x"], expected)
                self.assertEqual(self.native.present.call_args.kwargs["x"], expected)
                self.assertFalse(controller.input_timer.isActive())

    def test_dropping_over_taskbar_without_a_final_move_cleans_the_input_handoff(self):
        controller = self.make_controller()
        start = self.win.pos() + QPoint(5, 5)
        self.win.begin_drag(start)
        self.win.move_drag(start + QPoint(100, 50))
        self.over.return_value = 1
        self.win.finish_drag()
        self.assertEqual(self.win.display_mode, "taskbar")
        self.assertTrue(controller._active)
        self.assertFalse(controller.input_timer.isActive())
        self.assertIsNone(controller._native_press)

    def test_dual_preference_keeps_float_drag_free_in_both_and_float_locations(self):
        controller = self.make_controller()
        self.win.set_view_options(taskbar_enabled=True, taskbar_dual_open=True)
        for mode in ("both", "float"):
            with self.subTest(mode=mode):
                self.win.set_display_mode(mode)
                self.win.move(100, 100)
                origin = self.win.pos()
                start = origin + QPoint(5, 5)
                self.over.reset_mock()
                self.over.return_value = 1
                self.win.begin_drag(start)
                for delta in (QPoint(70, 30), QPoint(90, 650), QPoint(170, 50)):
                    self.win.move_drag(start + delta)
                    self.assertEqual(self.win.pos(), origin + delta)
                    self.assertTrue(self.win.isVisible())
                    self.assertTrue(self.win.widget_visible)
                    self.assertFalse(controller._dragging)
                    self.assertFalse(self.win.taskbar_preview_active)
                self.win.finish_drag()
                self.assertEqual(self.win.display_mode, mode)
                self.over.assert_not_called()

    def test_redocking_in_one_gesture_does_not_treat_capture_handoff_as_cancellation(self):
        controller = self.make_controller()
        self.win.move(100, 100)
        start = self.win.pos() + QPoint(5, 5)
        captured = [False]
        self.native.capture_pointer.side_effect = lambda: captured.__setitem__(0, True)
        self.native.release_pointer.side_effect = lambda: captured.__setitem__(0, False)
        hide = self.win.hide

        def hide_with_capture_change():
            if captured[0]:
                controller._native_pointer("cancel", 0, 0)
            hide()

        with patch.object(self.win, "hide", side_effect=hide_with_capture_change):
            self.win.begin_drag(start)
            self.over.return_value = 1
            self.win.move_drag(start + QPoint(30, 600))
            self.assertTrue(captured[0])
            for _ in range(3):
                for over, point in ((None, start + QPoint(100, 50)), (1, start + QPoint(100, 600))):
                    self.native_mouse("move", 100, 20, point, over)
                    self.app.processEvents()
                    self.assertTrue(self.win._dragging)
                    self.assertTrue(self.win.widget_visible)
                    self.assertEqual(self.win.isVisible(), not over)
                    self.assertTrue(captured[0])
            point = start + QPoint(180, 50)
            self.native_mouse("move", 100, 20, point)
            self.native_mouse("release", 100, 20, point)
        self.assertEqual(self.win.pos(), point - QPoint(5, 5))
        self.assertEqual(self.win.display_mode, "float")
        self.assertIsNone(self.win._drag_pos)
        self.assertFalse(controller.input_timer.isActive())
        self.assertFalse(captured[0])


ORIGINAL_REFRESH = QuotePresenter.refresh
