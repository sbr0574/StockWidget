"""图表浮窗按鼠标按下的位置区分查价、平移、缩放和移动窗口。"""

from PySide6.QtCore import QPoint, QPointF, Qt
from PySide6.QtGui import QWheelEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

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

    def test_double_clicking_time_axis_does_not_reset_or_close_candles(self):
        window, popup = self.open_popup()
        popup.set_view("daily")
        self.wait_ready(window)
        chart = popup.chart
        chart.grab()
        self.assertTrue(self.wheel(chart, chart._plot.center()))
        before = chart.bars
        axis = QPoint(chart.width() // 2, chart.height() - 5)
        QTest.mouseDClick(popup.windowHandle(), Qt.LeftButton, pos=chart.mapTo(popup, axis))
        self.assertTrue(popup.isVisible())
        self.assertEqual(chart.bars, before)
        self.assertIsNone(popup._gesture)

    def test_empty_or_loading_chart_can_move_the_window(self):
        window, popup = self.open_popup()
        chart = popup.chart
        for view in ("intraday", "daily"):
            chart.set_data((), view, window.history.instrument)
            for loading in (False, True):
                chart.set_loading(loading)
                chart.grab()
                self.drag_window(popup, chart.mapTo(popup, chart.rect().center()))
