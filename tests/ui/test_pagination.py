"""两处独立分页、矩阵分页、水平紧凑分页器、自动翻页和全区域拖动。"""

from unittest.mock import Mock, patch
import os

from PySide6.QtCore import QEvent, QPoint, QRect, Qt
from PySide6.QtGui import QColor, QFont, QKeyEvent, QPainter
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from stockwidget.ui.floating.taskbar import render_taskbar, taskbar_pager_rect

from tests.support import PagingTestCase


os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")


class PagingInteractionTests(PagingTestCase):
    def test_last_page_reserves_the_configured_height_in_table_mode(self):
        w = self.win
        w.show()
        for header in (False, True):
            for font_size in (5, 10, 15):
                with self.subTest(header=header, font_size=font_size):
                    self.populate(7)
                    w.set_header_visible(header)
                    w.set_font_size(font_size)
                    w.set_view_options(
                        float_layout_mode="vertical",
                        float_metric_direction="column",
                        float_limit_enabled=True,
                        float_max_items=3,
                        float_page_mode="manual",
                    )
                    w.quotes.float_page = 0
                    w.quotes.reproject()
                    self.app.processEvents()
                    height, table_size, pager_size = w.height(), w.table.size(), w.pager.size()
                    w.quotes.change_page("float", 2)
                    self.app.processEvents()
                    self.assertEqual(len(w.model._rows), 1)
                    self.assertEqual(w.model.rowCount(), 3)
                    self.assertEqual(w.height(), height)
                    self.assertEqual(w.table.height(), table_size.height())
                    self.assertEqual(w.pager.size(), pager_size)
                    # 空槽位仍可拖动。
                    target = w.table.viewport()
                    start = target.mapToGlobal(QPoint(3, target.height() - 3))
                    origin = w.pos()
                    self.mouse(target, QEvent.MouseButtonPress, start, Qt.LeftButton, Qt.LeftButton)
                    self.mouse(target, QEvent.MouseMove, start + QPoint(40, 25), Qt.NoButton, Qt.LeftButton)
                    self.mouse(target, QEvent.MouseButtonRelease, start + QPoint(40, 25), Qt.LeftButton, Qt.NoButton)
                    self.assertEqual(w.pos(), origin + QPoint(40, 25))
                    w.set_view_options(float_limit_enabled=False)
                    self.assertTrue(w.pager.isHidden())
                    self.assertGreater(w.table.height(), table_size.height())
                    w.set_view_options(float_limit_enabled=True)

    def test_pager_keeps_size_and_quote_font_when_page_number_gains_a_digit(self):
        w = self.win
        self.populate(34)
        w.set_view_options(float_max_items=3, taskbar_rows=3, taskbar_page_mode="manual")
        w.set_font_size(15)
        w.show()
        self.app.processEvents()
        size = w.pager.size()
        calls = []

        class Recorder(QPainter):
            def drawText(self, *args):
                calls.append((args[-1], QFont(self.font())))
                return super().drawText(*args)

        native_size = None
        for index in (0, 8, 9, 11):
            w.quotes.change_page("float", index - w.quotes.float_page)
            w.quotes.change_page("taskbar", index - w.quotes.taskbar_page)
            self.app.processEvents()
            with self.subTest(page=index + 1):
                self.assertEqual(w.pager.size(), size)
                with patch("stockwidget.ui.controls.quote_view.QPainter", Recorder):
                    w.pager.grab()
                self.assertEqual(calls[-1], (f"{index + 1}/12", w.font))
                calls.clear()
                with patch("stockwidget.ui.floating.taskbar.QPainter", Recorder):
                    render_taskbar(w, 90, max_width=1000)
                self.assertEqual(calls[0][0], f"{index + 1}/12")
                self.assertEqual(calls[0][1], calls[1][1])
                controller_rect = taskbar_pager_rect(w, 90, 96)
                if native_size is None:
                    native_size = controller_rect.size()
                self.assertEqual(controller_rect.size(), native_size)

    def test_independent_pages_and_incomplete_last_page(self):
        self.win.set_view_options(
            float_max_items=2,
            float_page_mode="manual",
            taskbar_rows=3,
            taskbar_page_mode="manual",
        )
        self.win.quotes.change_page("taskbar", 1)
        self.assertEqual(self.win.taskbar_model.rowCount(), 2)
        self.assertEqual(self.win.taskbar_model.index(0, 0).data(), "标的4")
        self.assertEqual(self.win.model.index(0, 0).data(), "标的1")
        self.win.quotes.change_page("float", 1)
        self.assertEqual(self.win.model.index(0, 0).data(), "标的3")
        self.assertEqual(self.win.quotes.taskbar_page, 1)
        self.populate()
        self.assertEqual((self.win.quotes.float_page, self.win.quotes.taskbar_page), (1, 1))
        self.populate(2)
        self.assertEqual((self.win.quotes.float_page, self.win.quotes.taskbar_page), (0, 0))

    def test_matrix_pages_reserve_card_size_for_row_and_col_major(self):
        w = self.win
        self.populate(5)
        for order in ("row_major", "col_major"):
            with self.subTest(order=order):
                w.set_view_options(
                    float_layout_mode="matrix",
                    float_matrix_rows=2,
                    float_matrix_cols=2,
                    float_matrix_order=order,
                    float_page_mode="manual",
                )
                w.show()
                self.app.processEvents()
                self.assertEqual(w.quotes.get_page("float").count, 2)
                self.assertFalse(w.card_view.isHidden())
                self.assertTrue(w.table.isHidden())
                size_p0 = w.card_view.size()
                w.quotes.change_page("float", 1)
                self.app.processEvents()
                self.assertEqual(len(w.card_view._rows), 1)
                self.assertEqual(w.card_view.size().height(), size_p0.height())
                layout = w.card_view._cached_layout
                self.assertEqual(len(layout["row_heights"]), 2)
                self.assertEqual(len(layout["col_widths"]), 2)
                self.assertEqual(layout["col_widths"][1], layout["col_widths"][0])
                self.assertLessEqual(abs(w.card_view.size().width() - size_p0.width()), 8)
                w.quotes.change_page("float", -1)

    def test_horizontal_layout_uses_compact_horizontal_pager(self):
        w = self.win
        self.populate(6)
        w.set_view_options(
            float_layout_mode="horizontal",
            float_metric_direction="row",
            float_limit_enabled=True,
            float_max_items=2,
            float_page_mode="manual",
        )
        w.show()
        self.app.processEvents()
        self.assertFalse(w.pager.isHidden())
        self.assertEqual(w.pager.orientation, Qt.Horizontal)
        self.assertGreater(w.pager.width(), w.pager.height())
        # 点击右侧箭头翻至下一页。
        QTest.mouseClick(w.pager, Qt.LeftButton, pos=QPoint(w.pager.width() - 4, w.pager.height() // 2))
        self.assertEqual(w.quotes.float_page, 1)

    def test_all_matrix_and_table_regions_share_click_drag_cancel_double_click_and_restore(self):
        w = self.win
        self.populate(9)
        controller = self.make_controller()
        w.set_header_visible(True)
        w.set_grid_visible(True)
        w.set_view_options(
            float_layout_mode="matrix",
            float_matrix_rows=2,
            float_matrix_cols=2,
            taskbar_enabled=True,
        )
        for display in ("float", "both"):
            w.set_display_mode(display)
            w.set_view_options(float_page_mode="manual")
            w.show()
            self.app.processEvents()
            regions = [
                (w.panel, QPoint(1, 1)),
                (w.card_view, QPoint(5, 5)),
                (w.pager, QPoint(w.pager.width() // 2, w.pager.height() // 2)),
            ]
            for target, point in regions:
                with self.subTest(display=display, region=target.objectName()):
                    origin = w.pos()
                    start = target.mapToGlobal(point)
                    self.mouse(target, QEvent.MouseButtonPress, start, Qt.LeftButton, Qt.LeftButton)
                    self.mouse(target, QEvent.MouseMove, start + QPoint(40, 25), Qt.NoButton, Qt.LeftButton)
                    self.assertEqual(w.pos(), origin + QPoint(40, 25))
                    QApplication.sendEvent(w, QKeyEvent(QEvent.KeyPress, Qt.Key_Escape, Qt.NoModifier))
                    self.assertEqual(w.pos(), origin)
                    self.mouse(target, QEvent.MouseButtonRelease, start, Qt.LeftButton, Qt.NoButton)
                    QTest.mouseDClick(target, Qt.LeftButton, pos=point)
                    self.assertFalse(w.widget_visible)
                    self.assertFalse(controller._active)
                    w.toggle_win()
                    self.app.processEvents()
                    self.assertEqual(w.pos(), origin)
                    self.assertEqual(w.display_mode, display)
                    self.assertEqual(controller._active, display == "both")

    def test_first_only_ignores_manual_navigation(self):
        self.win.set_view_options(
            float_limit_enabled=True,
            float_max_items=2,
            float_page_mode="first",
            taskbar_rows=1,
        )
        for surface in ("float", "taskbar"):
            self.win.quotes.change_page(surface, 1)
            self.assertEqual(getattr(self.win.quotes, f"{surface}_page"), 0)
        self.assertEqual(self.win.model.rowCount(), 2)
        self.assertEqual(self.win.taskbar_model.rowCount(), 1)
        self.assertTrue(self.win.pager.isHidden())

    def test_taskbar_and_float_paging_are_independent_with_own_row_limits(self):
        w = self.win
        w.set_taskbar_visibility_provider(lambda: True)
        w.show()
        with patch("sys.platform", "win32"):
            w.set_view_options(taskbar_enabled=True)
            w.set_display_mode("both")
        w.set_view_options(
            taskbar_rows=4,
            taskbar_page_mode="auto",
            taskbar_page_interval=11,
            float_limit_enabled=True,
            float_max_items=2,
            float_page_mode="manual",
            float_page_interval=11,
        )
        self.assertEqual(w.view_options.page_settings("taskbar"), ("auto", 11))
        self.assertEqual(w.view_options.page_settings("float"), ("manual", 11))
        self.assertEqual(w.taskbar_model.rowCount(), 4)
        self.assertEqual(w.quotes.page_timers["taskbar"].interval(), 11000)
        self.assertTrue(w.quotes.page_timers["taskbar"].isActive())
        self.assertFalse(w.quotes.page_timers["float"].isActive())
        w.quotes.change_page("taskbar", 1)
        self.assertEqual(w.taskbar_model.index(0, 0).data(), "标的5")
        self.assertEqual(w.quotes.float_page, 0)
        # 关闭浮窗行数限制不影响任务栏独立自动翻页及当前页码（仍在第 2 页显示标的5）。
        w.set_view_options(float_limit_enabled=False)
        self.assertEqual(w.view_options.page_settings("float"), ("first", 11))
        self.assertEqual(w.view_options.page_settings("taskbar"), ("auto", 11))
        self.assertEqual(w.model.rowCount(), 5)
        self.assertEqual(w.taskbar_model.rowCount(), 1)
        self.assertEqual(w.taskbar_model.index(0, 0).data(), "标的5")
        self.assertTrue(w.quotes.page_timers["taskbar"].isActive())
        w.set_view_options(taskbar_page_mode="manual")
        self.assertEqual(w.view_options.page_settings("taskbar"), ("manual", 11))
        self.assertTrue(w.quotes.get_page("taskbar").controls)
        self.assertFalse(w.quotes.page_timers["taskbar"].isActive())
        self.assertEqual(w.taskbar_model.rowCount(), 4)
        self.assertEqual(w.current_config()["taskbar_rows"], 4)

    def test_taskbar_dual_row_render_caps_rows_at_two_and_draws_separator(self):
        w = self.win
        self.populate(5)
        w.set_view_options(
            taskbar_sync_metrics=False,
            taskbar_lines=2,
            taskbar_rows=4,
            taskbar_top_metrics=["name"],
            taskbar_bottom_metrics=["price", "change_pct"],
        )
        self.assertEqual(w.view_options.effective_taskbar_rows, 2)
        self.assertEqual(w.taskbar_model.rowCount(), 2)
        hits = []
        lines = []

        class Recorder(QPainter):
            def drawPath(self, path):
                lines.append(path)
                return super().drawPath(path)

        w.set_grid_visible(False)
        img_no_sep = render_taskbar(w, 60, dpi=96, max_width=480, hit_regions=hits)
        self.assertFalse(img_no_sep.isNull())
        self.assertEqual(len(hits), 2)
        w.set_grid_visible(True)
        with patch("stockwidget.ui.floating.taskbar.QPainter", Recorder):
            img_sep = render_taskbar(w, 60, dpi=96, max_width=480, hit_regions=hits)
        self.assertFalse(img_sep.isNull())
        self.assertTrue(lines)

    def test_taskbar_opacity_applies_to_data_pager_and_message(self):
        w = self.win
        w.set_view_options(taskbar_page_mode="manual", taskbar_opacity_pct=100)
        for message in (False, True):
            if message:
                w._show_message("暂无行情")

            def alpha(opacity):
                w.set_view_options(taskbar_opacity_pct=opacity)
                frame = render_taskbar(w, 64)
                return max(frame.pixelColor(x, y).alpha()
                           for y in range(frame.height()) for x in range(frame.width()))

            opaque, half, faint = alpha(100), alpha(50), alpha(10)
            self.assertGreater(opaque, 150)
            self.assertGreater(half, 60)
            self.assertLessEqual(half, 129)
            self.assertGreater(faint, 15)
            self.assertLessEqual(faint, 26)

    def test_taskbar_preserves_independent_font_color_and_opacity(self):
        w = self.win
        w.set_unicolor(False)
        w.set_view_options(taskbar_color="#55bbdd", taskbar_opacity_pct=42, taskbar_font_size=9)
        font, color, opacity, unicolor = w.get_taskbar_appearance()
        self.assertEqual(font.pointSize(), 9)
        self.assertEqual((color.name(), opacity, unicolor), ("#55bbdd", 42, False))
        self.assertEqual(w.taskbar_model.index(0, 1).data(Qt.ForegroundRole), w.up_color)
        w.set_fg_color(QColor("#ffaa11"))
        w.set_font_size(12)
        w.set_window_opacity_percent(65)
        self.assertEqual(w.get_taskbar_appearance(), (font, color, 42, False))
        w.set_unicolor(True)
        self.assertEqual(w.get_taskbar_appearance(), (font, color, 42, True))
        self.assertEqual(w.taskbar_model.index(0, 1).data(Qt.ForegroundRole), color)

    def test_disabling_float_limit_displays_all_rows_stops_timer_and_remembers_preferences(self):
        self.win.show()
        self.win.set_view_options(
            float_limit_enabled=True,
            float_max_items=2,
            float_page_mode="auto",
            float_page_interval=20,
        )
        self.win.quotes.change_page("float", 1)
        self.assertTrue(self.win.quotes.page_timers["float"].isActive())
        self.win.set_view_options(float_limit_enabled=False)
        self.assertEqual(self.win.model.rowCount(), 5)
        self.assertFalse(self.win.quotes.get_page("float").controls)
        self.assertTrue(self.win.pager.isHidden())
        self.assertFalse(self.win.quotes.page_timers["float"].isActive())
        self.win.quotes.change_page("float", 1)
        self.assertEqual(self.win.quotes.float_page, 0)
        self.assertEqual(self.win.view_options.float_max_items, 2)
        self.assertEqual(self.win.view_options.float_page_mode, "auto")
        self.assertEqual(self.win.view_options.float_page_interval, 20)
        self.win.set_view_options(float_limit_enabled=True)
        self.assertEqual(self.win.model.rowCount(), 2)
        self.assertTrue(self.win.quotes.page_timers["float"].isActive())

    def test_all_taskbar_metrics_and_live_sync_keep_independent_order(self):
        from stockwidget.core.quote_presentation import METRIC_SPECS
        all_metrics = [spec.metric_id for spec in METRIC_SPECS]
        self.win.set_view_options(taskbar_metrics=all_metrics)
        self.assertEqual(self.win.view_options.taskbar_metrics, all_metrics)
        self.assertEqual(self.win.taskbar_model.columnCount(), len(all_metrics))
        self.assertFalse(render_taskbar(self.win, 44).isNull())
        independent = ["volume", "price", "name", "change"]
        self.win.set_view_options(taskbar_metrics=independent, taskbar_sync_metrics=True)
        self.win.set_visible_metrics(["change_pct", "name", "price", "volume"])
        self.assertEqual(self.win.taskbar_model._headers, self.win.model._headers)
        self.win.set_visible_metrics(["price", "change_pct"])
        self.assertEqual(self.win.get_surface_metrics("taskbar"), ["price", "change_pct"])
        self.assertEqual(self.win.taskbar_model._headers, ["现价", "涨幅"])
        self.win.set_view_options(taskbar_sync_metrics=False)
        self.assertEqual(self.win.get_surface_metrics("taskbar"), independent)
        self.assertEqual(self.win.taskbar_model._headers, ["成交量", "现价", "名称", "涨跌"])
        self.assertFalse(self.win.current_config()["taskbar_sync_metrics"])

    def test_sort_resets_pages_and_shared_order(self):
        self.win.set_view_options(float_max_items=2, taskbar_page_mode="manual")
        self.win.quotes.change_page("float", 1)
        self.win.quotes.change_page("taskbar", 1)
        self.win.quotes.set_sort("现价", Qt.DescendingOrder)
        self.assertEqual((self.win.quotes.float_page, self.win.quotes.taskbar_page), (0, 0))
        self.assertEqual(self.win.taskbar_model.index(0, 0).data(), "标的5")
        self.win.quotes.change_page("float", 1)
        self.win.quotes.change_page("taskbar", 1)
        self.win.set_watchlist({"sh600000": {"checked": True}})
        self.assertEqual((self.win.quotes.float_page, self.win.quotes.taskbar_page), (0, 0))

    def test_independent_metrics_color_and_font_render(self):
        before = render_taskbar(self.win, 44)
        self.win.set_view_options(
            taskbar_metrics=["change", "price", "name", "kline"],
            taskbar_color="#55bbdd",
            taskbar_font_size=9,
        )
        self.win.set_font_size(6)
        self.assertEqual(self.win.taskbar_model._headers, ["涨跌", "现价", "名称", "迷你图"])
        self.assertEqual(self.win.model._headers, ["名称", "现价", "涨幅"])
        self.assertEqual(self.win.taskbar_model.index(0, 0).data(Qt.ForegroundRole), QColor("#55bbdd"))
        self.assertNotEqual(before, render_taskbar(self.win, 44))
        self.win.set_fg_color(QColor("#ffaa11"))
        self.assertEqual(self.win.taskbar_model.index(0, 0).data(Qt.ForegroundRole), QColor("#55bbdd"))
        self.assertEqual(self.win.get_taskbar_appearance()[0].pointSize(), 9)
        self.win.set_visible_metrics([])
        self.assertEqual(self.win.taskbar_model.columnCount(), 4)
        self.assertFalse(render_taskbar(self.win, 44).isNull())

    def test_auto_timers_do_not_restart_on_quotes_and_stop_when_hidden(self):
        self.win.set_taskbar_visibility_provider(lambda: True)
        self.win.set_view_options(
            float_max_items=2,
            float_page_mode="auto",
            float_page_interval=1,
            taskbar_enabled=True,
            taskbar_page_mode="auto",
            taskbar_page_interval=2,
        )
        self.win.show()
        with patch("sys.platform", "win32"):
            self.win.set_display_mode("both")
        self.assertTrue(self.win.quotes.page_timers["float"].isActive())
        self.assertTrue(self.win.quotes.page_timers["taskbar"].isActive())
        for _ in range(4):
            QTest.qWait(300)
            self.populate()
        self.assertEqual(self.win.quotes.float_page, 1)
        self.assertEqual(self.win.quotes.taskbar_page, 0)
        self.win.hide_widget()
        self.assertFalse(self.win.quotes.page_timers["float"].isActive())
        self.assertFalse(self.win.quotes.page_timers["taskbar"].isActive())
        self.win.toggle_win()
        self.assertTrue(self.win.quotes.page_timers["taskbar"].isActive())
        self.win.set_display_mode("float")
        self.assertFalse(self.win.quotes.page_timers["taskbar"].isActive())

    def test_float_page_buttons_click_to_page_and_double_click_to_hide(self):
        self.win.set_view_options(float_max_items=2)
        self.win.show()
        self.app.processEvents()
        position = self.win.pos()
        if self.win.pager.orientation == Qt.Horizontal:
            next_pos = QPoint(self.win.pager.width() - 4, self.win.pager.height() // 2)
        else:
            next_pos = QPoint(15, self.win.pager.height() - 4)
        QTest.mouseClick(self.win.pager, Qt.LeftButton, pos=next_pos)
        self.assertEqual(self.win.quotes.float_page, 1)
        self.assertEqual(self.win.pos(), position)
        self.assertIsNone(self.win._drag_pos)
        self.assertTrue(self.win.isVisible())
        QTest.mouseDClick(self.win.pager, Qt.LeftButton)
        self.assertFalse(self.win.widget_visible)

    def test_every_pager_region_drags_without_paging_in_manual_and_auto_modes(self):
        self.win.show()
        for mode in ("manual", "auto"):
            self.win.set_view_options(float_max_items=2, float_page_mode=mode, float_page_interval=60)
            self.app.processEvents()
            pager = self.win.pager
            for y in (3, pager.height() // 2, pager.height() - 3):
                with self.subTest(mode=mode, y=y):
                    origin, page = self.win.pos(), self.win.quotes.float_page
                    start = pager.mapToGlobal(QPoint(15, y))
                    end = start + QPoint(45, 30)
                    self.mouse(pager, QEvent.MouseButtonPress, start, Qt.LeftButton, Qt.LeftButton)
                    self.mouse(pager, QEvent.MouseMove, end, Qt.NoButton, Qt.LeftButton)
                    self.mouse(pager, QEvent.MouseButtonRelease, end, Qt.LeftButton, Qt.NoButton)
                    self.assertEqual(self.win.pos(), origin + QPoint(45, 30))
                    self.assertEqual(self.win.quotes.float_page, page)
                    self.assertIsNone(self.win._drag_pos)

    def test_message_regions_drag_and_cancel_without_a_taskbar_controller(self):
        self.win.set_view_options(float_layout_mode="matrix")
        self.win.set_grid_visible(True)
        self.win.show()
        for text, kind in (("加载中…", "loading"), ("自选列表为空", "empty"), ("网络请求失败", "error")):
            with self.subTest(kind=kind):
                self.win._show_message(text, kind=kind)
                self.app.processEvents()
                target, origin = self.win.message_label, self.win.pos()
                start = target.mapToGlobal(QPoint(6, 6))
                self.mouse(target, QEvent.MouseButtonPress, start, Qt.LeftButton, Qt.LeftButton)
                self.mouse(target, QEvent.MouseMove, start + QPoint(40, 25), Qt.NoButton, Qt.LeftButton)
                self.assertEqual(self.win.pos(), origin + QPoint(40, 25))
                QApplication.sendEvent(self.win, QKeyEvent(QEvent.KeyPress, Qt.Key_Escape, Qt.NoModifier))
                self.assertEqual(self.win.pos(), origin)
                self.mouse(target, QEvent.MouseButtonRelease, start, Qt.LeftButton, Qt.NoButton)
