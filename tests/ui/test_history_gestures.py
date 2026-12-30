"""图表浮窗按鼠标按下的位置区分查价、平移、缩放和移动窗口。"""

from PySide6.QtCore import QEvent, QPoint, QPointF, Qt
from PySide6.QtGui import QWheelEvent
from PySide6.QtTest import QSignalSpy, QTest
from PySide6.QtWidgets import QAbstractButton, QApplication

from stockwidget.data.bars import BarResult
from tests.data.test_bars import sample_bars
from tests.ui.test_history import HistoryTestCase


class HistoryGestureTests(HistoryTestCase):
    def open_popup(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        popup.resize(popup.minimumSize())
        popup.move(popup.screen().availableGeometry().topLeft() + QPoint(25, 25))
        self.app.processEvents()
        return window, popup

    def drag_window(self, popup, start, delta=QPoint(30, 20)):
        original = popup.geometry()
        handle = popup.windowHandle()
        finish = popup.mapToGlobal(start + delta)
        QTest.mousePress(handle, Qt.LeftButton, pos=start)
        try:
            self.assertFalse(popup.chart.panning)
            self.assertFalse(popup.chart._tracking_price)
            QTest.mouseMove(handle, start + delta)
        finally:
            QTest.mouseRelease(handle, Qt.LeftButton, pos=popup.mapFromGlobal(finish))
        self.app.processEvents()
        self.assertEqual(popup.geometry(), original.translated(delta))
        self.assertIsNone(popup._gesture)
        self.assertTrue(popup.isVisible())
        popup.move(original.topLeft())
        self.app.processEvents()

    @staticmethod
    def wheel(chart, point):
        pos = QPointF(point)
        event = QWheelEvent(pos, chart.mapToGlobal(pos), QPoint(), QPoint(0, -120),
                            Qt.NoButton, Qt.NoModifier, Qt.NoScrollPhase, False)
        QApplication.sendEvent(chart, event)
        QApplication.processEvents()
        return event.isAccepted()

    def test_axes_and_space_between_plots_move_window_in_every_period(self):
        window, popup = self.open_popup()
        chart = popup.chart
        for view in ("intraday", "five_day", "daily", "weekly", "monthly"):
            if view == "daily":
                window.history.cache.get.side_effect = None
                window.history.cache.get.return_value = BarResult(sample_bars(1300), expanded=True)
            popup.set_view(view)
            self.wait_ready(window)
            chart.grab()
            plot, volume = chart._plot, chart._volume_plot
            original = chart.bars
            calls = window.history.cache.get.call_count
            for name, x, y in (
                ("price", plot.left() / 2, plot.center().y()),
                ("right", (plot.right() + chart.width()) / 2, plot.center().y()),
                ("time", volume.center().x(), (volume.bottom() + chart.height()) / 2),
                ("volume", plot.left() / 2, volume.center().y()),
                ("gap", plot.center().x(), (plot.bottom() + volume.top()) / 2),
                ("top", plot.center().x(), plot.top() / 2),
            ):
                with self.subTest(view=view, area=name):
                    point = QPoint(round(x), round(y))
                    start = chart.mapTo(popup, point)
                    QTest.mouseMove(popup.windowHandle(), start)
                    self.assertIsNone(chart._cursor_pos)
                    self.assertEqual(chart.cursor().shape(), Qt.ArrowCursor)
                    self.assertFalse(self.wheel(chart, point))
                    self.drag_window(popup, start)
                    self.assertEqual(chart.bars, original)
                    self.assertEqual(window.history.cache.get.call_count, calls)

    def test_price_and_volume_keep_gesture_when_pointer_leaves_plot(self):
        window, popup = self.open_popup()
        chart = popup.chart
        handle = popup.windowHandle()
        for view in ("intraday", "five_day", "daily"):
            popup.set_view(view)
            self.wait_ready(window)
            for volume in (False, True):
                with self.subTest(view=view, volume=volume):
                    chart.grab()
                    geometry = popup.geometry()
                    center = (chart._volume_plot if volume else chart._plot).center().toPoint()
                    start = chart.mapTo(popup, center)
                    axis = chart.mapTo(popup, QPoint(chart.width() - 4, center.y()))
                    QTest.mouseMove(handle, start)
                    if view == "daily":
                        self.assertEqual(chart.cursor().shape(), Qt.OpenHandCursor)
                        self.assertTrue(self.wheel(chart, center))
                    QTest.mousePress(handle, Qt.LeftButton, pos=start)
                    try:
                        self.assertEqual(chart.panning, view == "daily")
                        self.assertEqual(chart._tracking_price, view != "daily")
                        QTest.mouseMove(handle, axis)
                    finally:
                        QTest.mouseRelease(handle, Qt.LeftButton, pos=axis)
                    self.assertEqual(popup.geometry(), geometry)
                    self.assertFalse(chart.panning)
                    self.assertIsNone(chart._cursor_pos)
                    if view == "daily":
                        self.assertLess(chart.bars[-1].time, chart.viewport.source[-1].time)
                        chart.reset_viewport()

    def test_double_click_hides_all_windows_across_plots_and_axes(self):
        window, popup = self.open_popup()
        history = window.history
        chart = popup.chart
        popup.pin_button.setChecked(True)
        for view in ("intraday", "five_day", "daily", "weekly", "monthly"):
            if view == "daily":
                history.cache.get.side_effect = None
                history.cache.get.return_value = BarResult(sample_bars(1300), expanded=True)
            popup.set_view(view)
            self.wait_ready(window)
            for area in ("price", "volume", "axis"):
                with self.subTest(view=view, area=area):
                    chart.grab()
                    if chart.navigable:
                        self.assertTrue(self.wheel(chart, chart._plot.center()))
                        self.assertTrue(chart.reset_button.isVisible())
                    point = {"price": chart._plot.center().toPoint(),
                             "volume": chart._volume_plot.center().toPoint(),
                             "axis": QPoint(chart.width() // 2, chart.height() - 5)}[area]
                    hidden = QSignalSpy(popup.hide_quotes_requested)
                    QTest.mouseDClick(popup.windowHandle(), Qt.LeftButton, pos=chart.mapTo(popup, point))
                    self.assertEqual(hidden.count(), 1)
                    self.assertFalse(window.widget_visible)
                    self.assertFalse(window.isVisible())
                    self.assertFalse(popup.isVisible())
                    self.assertIsNone(popup._gesture)
                    self.assertFalse(chart.panning)
                    window.set_widget_visible(True)
                    self.wait_ready(window)
                    self.assertTrue(popup.isVisible())
                    self.assertEqual(popup.view, view)
                    self.assertTrue(chart.reset_button.isHidden())

    def test_empty_or_loading_chart_can_move_the_window(self):
        window, popup = self.open_popup()
        chart = popup.chart
        for view in ("intraday", "daily"):
            chart.set_data((), view, window.history.instrument)
            for loading in (False, True):
                chart.set_loading(loading)
                chart.grab()
                self.drag_window(popup, chart.mapTo(popup, chart.rect().center()))

    def test_drag_from_any_button_never_invokes_it_even_when_released_over_it(self):
        window, popup = self.open_popup()
        for pinned in (False, True):
            popup.pin_button.setChecked(pinned)
            for view in ("intraday", "daily"):
                popup.set_view(view)
                self.wait_ready(window)
                chart = popup.chart
                chart.grab()
                if view == "daily":
                    self.assertTrue(self.wheel(chart, chart._plot.center()))
                    self.assertTrue(chart.reset_button.isVisible())
                popup.set_status("历史行情更新失败")
                self.app.processEvents()
                bars = chart.bars
                for button in popup.findChildren(QAbstractButton):
                    if not button.isVisible():
                        continue
                    with self.subTest(pinned=pinned, view=view, button=button.objectName()):
                        clicked = QSignalSpy(button.clicked)
                        start = button.mapTo(popup, button.rect().center())
                        self.assertIs(popup.childAt(start), button)
                        self.drag_window(popup, start)
                        self.assertEqual(clicked.count(), 0)
                        self.assertFalse(button.isDown())
                        self.assertTrue(window.widget_visible)
                        self.assertEqual(chart.bars, bars)

    def test_button_click_with_small_motion_and_double_click_stay_local(self):
        window, popup = self.open_popup()
        handle, button = popup.windowHandle(), popup.pin_button
        start = button.mapTo(popup, button.rect().center())
        geometry = popup.geometry()
        pinned = button.isChecked()
        clicked = QSignalSpy(button.clicked)
        QTest.mousePress(handle, Qt.LeftButton, pos=start)
        self.assertTrue(button.isDown())
        finish = start + QPoint(min(2, QApplication.startDragDistance() - 1), 0)
        QTest.mouseMove(handle, finish)
        QTest.mouseRelease(handle, Qt.LeftButton, pos=finish)
        self.assertEqual(clicked.count(), 1)
        self.assertEqual(button.isChecked(), not pinned)
        self.assertFalse(button.isDown())
        self.assertTrue(popup.isVisible())
        self.assertTrue(window.widget_visible)
        self.assertEqual(popup.geometry(), geometry)
        hidden = QSignalSpy(popup.hide_quotes_requested)
        QTest.mouseDClick(handle, Qt.LeftButton, pos=start)
        self.assertEqual(hidden.count(), 0)
        self.assertEqual(clicked.count(), 2)
        self.assertTrue(popup.isVisible())
        self.assertTrue(window.widget_visible)
        self.assertFalse(button.isDown())
        self.assertIsNone(popup._gesture)

    def test_close_button_immediately_closes_only_the_chart(self):
        window, popup = self.open_popup()
        popup.pin_button.setChecked(True)
        button = popup.close_button
        clicked = QSignalSpy(button.clicked)
        QTest.mouseClick(popup.windowHandle(), Qt.LeftButton, pos=button.mapTo(popup, button.rect().center()))
        self.assertEqual(clicked.count(), 1)
        self.assertFalse(popup.isVisible())
        self.assertTrue(window.widget_visible)

    def test_double_click_ignores_disabled_button_but_hides_on_clickable_header(self):
        window, popup = self.open_popup()
        popup.set_view("daily")
        popup.details_button.click()
        self.wait_ready(window)
        button, header = popup.order_book_button, popup.quote_header
        self.assertTrue(button.isVisible())
        self.assertFalse(button.isEnabled())
        point = button.mapTo(popup, button.rect().center())
        QTest.mouseDClick(popup.windowHandle(), Qt.LeftButton, pos=point)
        self.assertTrue(popup.isVisible())
        self.assertTrue(window.widget_visible)

        point = header.metrics_rect().center().toPoint()
        self.assertTrue(header.is_interactive_pos(point))
        QTest.mouseDClick(popup.windowHandle(), Qt.LeftButton, pos=header.mapTo(popup, point))
        self.assertFalse(popup.isVisible())
        self.assertFalse(window.widget_visible)

    def test_double_click_on_disappearing_reset_button_does_not_hide_windows(self):
        window, popup = self.open_popup()
        popup.set_view("daily")
        self.wait_ready(window)
        chart = popup.chart
        chart.grab()
        self.assertTrue(self.wheel(chart, chart._plot.center()))
        button = chart.reset_button
        self.assertTrue(button.isVisible())
        point = button.mapTo(popup, button.rect().center())
        hidden = QSignalSpy(popup.hide_quotes_requested)
        QTest.mouseDClick(popup.windowHandle(), Qt.LeftButton, pos=point)
        self.assertTrue(button.isHidden())
        self.assertEqual(hidden.count(), 0)
        self.assertTrue(popup.isVisible())
        self.assertTrue(window.widget_visible)
        self.assertIsNone(popup._gesture)
        QTest.mouseDClick(popup.windowHandle(), Qt.LeftButton, pos=point)
        self.assertEqual(hidden.count(), 1)
        self.assertFalse(popup.isVisible())
        self.assertFalse(window.widget_visible)

    def test_escape_cancels_close_button_drag_and_next_click_works(self):
        _, popup = self.open_popup()
        handle, button = popup.windowHandle(), popup.close_button
        start = button.mapTo(popup, button.rect().center())
        geometry = popup.geometry()
        QTest.mousePress(handle, Qt.LeftButton, pos=start)
        QTest.mouseMove(handle, start + QPoint(35, 25))
        self.assertFalse(button.isDown())
        self.assertEqual(popup.geometry(), geometry.translated(35, 25))
        QTest.keyClick(button, Qt.Key_Escape)
        QTest.mouseRelease(handle, Qt.LeftButton, pos=start)
        self.assertTrue(popup.isVisible())
        self.assertEqual(popup.geometry(), geometry)
        self.assertIsNone(popup._gesture)
        QTest.mouseClick(handle, Qt.LeftButton, pos=start)
        self.assertFalse(popup.isVisible())

    def test_button_release_outside_or_after_focus_loss_is_not_a_click(self):
        _, popup = self.open_popup()
        handle, button = popup.windowHandle(), popup.volume_button
        start = button.mapTo(popup, QPoint(1, button.height() // 2))
        clicked = QSignalSpy(button.clicked)
        QTest.mousePress(handle, Qt.LeftButton, pos=start)
        QTest.mouseRelease(handle, Qt.LeftButton, pos=start - QPoint(2, 0))
        self.assertEqual(clicked.count(), 0)
        QTest.mousePress(handle, Qt.LeftButton, pos=start)
        self.assertTrue(button.isDown())
        self.app.sendEvent(popup, QEvent(QEvent.WindowDeactivate))
        self.assertFalse(button.isDown())
        QTest.mouseRelease(handle, Qt.LeftButton, pos=start)
        self.assertEqual(clicked.count(), 0)
        self.assertIsNone(popup._gesture)
        QTest.mouseClick(handle, Qt.LeftButton, pos=button.mapTo(popup, button.rect().center()))
        self.assertEqual(clicked.count(), 1)
