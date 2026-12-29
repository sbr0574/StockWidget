"""图表十字线、坐标标签及按住查价。"""

from dataclasses import replace
from unittest.mock import patch

from PySide6.QtCore import QEvent, QPointF, QRectF, Qt
from PySide6.QtGui import QFontMetrics, QMouseEvent, QPainter, QTextDocument
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication

from tests.ui.test_history import HistoryTestCase


class HistoryCrosshairTests(HistoryTestCase):
    def test_crosshair_axis_badges_render_rounded_and_sync_native_callback(self):
        from stockwidget.ui.controls.history_chart import render_crosshair_badge_image

        # QWidget.grab 只能取到 Qt 层。先检查普通绘制，再单独检查原生材质的标签回调。
        _, window = self.make_window(chart_enabled=True, chart_bg_blur=False)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        chart = popup.chart
        chart.resize(420, 240)
        chart.grab()  # Compute plot geometry.
        center = chart._plot.center()
        QTest.mouseMove(popup.windowHandle(), chart.mapTo(popup, center.toPoint()))
        self.app.processEvents()
        img = chart.grab().toImage()
        self.assertGreaterEqual(len(chart._last_crosshair_badges), 3)
        keys = [entry[0] for entry in chart._last_crosshair_badges]
        self.assertIn("cursor_left", keys)
        self.assertIn("time_bottom", keys)
        # Verify flat mode draws rounded corners (corner pixel of time badge differs from interior fill).
        time_entry = next(entry for entry in chart._last_crosshair_badges if entry[0] == "time_bottom")
        t_rect = time_entry[1]
        ratio = img.devicePixelRatio()
        corner = img.pixelColor(round(t_rect.left() * ratio), round(t_rect.top() * ratio))
        interior = img.pixelColor(round((t_rect.left() + 6) * ratio), round((t_rect.top() + 3) * ratio))
        self.assertNotEqual(corner, interior)

        # Native badge callback receives rounded badge descriptors and clears on leave.
        captured = []
        chart.set_native_crosshair_badges(True, captured.append)
        chart.grab()
        self.assertTrue(captured)
        self.assertGreaterEqual(len(captured[-1]), 3)
        badge_key, badge_rect, badge_text, badge_border, badge_font, badge_fg = captured[-1][0]
        pill_img = render_crosshair_badge_image(
            badge_rect, badge_text, badge_font, badge_fg, 2.0, border=badge_border, surface_mode="glass", dark=True
        )
        self.assertFalse(pill_img.isNull())
        self.assertEqual(pill_img.pixelColor(0, 0).alpha(), 0)
        QApplication.sendEvent(chart, QEvent(QEvent.Type.Leave))
        self.app.processEvents()
        self.assertEqual(captured[-1], ())
        chart.set_native_crosshair_badges(False, captured.append)

    def test_crosshair_replaces_intersecting_axis_text_until_pointer_leaves(self):
        _, window = self.make_window(chart_enabled=True, chart_bg_blur=False)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        chart = window.history.dialog.chart
        chart.set_native_crosshair_badges(True, lambda badges: None)
        draw_text = QPainter.drawText

        def ticks():
            rendered = []

            def record(painter, *args):
                if args and isinstance(args[0], QRectF):
                    rendered.append((QRectF(args[0]), args[-1]))
                return draw_text(painter, *args)

            with patch.object(QPainter, "drawText", record):
                chart.grab()
            return rendered

        chart.set_pointer(None)
        original = ticks()
        chart.set_pointer(chart._plot.topLeft() + QPointF(1, 3))
        remaining = ticks()
        reserved = [item[1] for item in chart._last_crosshair_badges]
        self.assertEqual(len(reserved), 3)
        self.assertGreaterEqual(len(original) - len(remaining), 3)
        self.assertTrue(remaining)
        self.assertFalse(any(rect.intersects(badge) for rect, _ in remaining for badge in reserved))
        QApplication.sendEvent(chart, QEvent(QEvent.Leave))
        self.assertEqual(ticks(), original)

    def test_hover_readout_and_crosshair_leave_restore_latest_without_tooltip(self):
        _, window = self.make_window(chart_enabled=True)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        popup = history.dialog
        popup.resize(560, 380)
        self.app.processEvents()
        chart = popup.chart
        latest = chart.bars[-1]
        selected = next(i for i, bar in enumerate(chart.bars) if bar.time.endswith("09:40:00"))
        bars = list(chart.bars)
        bars[selected] = replace(bars[selected], close=10.25, volume=300, amount=3000)
        chart.set_data(bars, "intraday", history.instrument, reference_price=9, now=history.cache.clock())
        self.app.processEvents()
        geometry = (popup.geometry(), chart.geometry(), popup.ui.chart_readout.geometry())
        baseline = chart.grab().toImage()
        point = QPointF(chart._plot.left() + chart._plot.width() * (chart._positions[selected] + .5) / len(chart._time_axis),
                        chart._plot.top() + chart._plot.height() * .31)
        event = QMouseEvent(QEvent.MouseMove, point, QPointF(chart.mapToGlobal(point.toPoint())), Qt.NoButton, Qt.NoButton, Qt.NoModifier)
        with patch("PySide6.QtWidgets.QToolTip.showText") as tooltip:
            self.app.sendEvent(chart, event)
            self.app.processEvents()
            tooltip.assert_not_called()
        self.assertEqual(chart._hover, selected)
        self.assertEqual((popup.geometry(), chart.geometry(), popup.ui.chart_readout.geometry()), geometry)
        document = QTextDocument()
        document.setHtml(popup.ui.chart_readout.text())
        self.assertEqual(document.toPlainText(), "价格 10.25 (+13.89%)  均 10.00  量 3")
        hovered = chart.grab().toImage()
        scale = hovered.devicePixelRatio()
        x, y = round(point.x() * scale), round(point.y() * scale)
        self.assertTrue(any(hovered.pixelColor(px, y) != baseline.pixelColor(px, y)
                            for px in range(round(chart._plot.left() * scale), round(chart._plot.right() * scale))))
        self.assertTrue(any(hovered.pixelColor(x, py) != baseline.pixelColor(x, py)
                            for py in range(round(chart._plot.top() * scale), round(chart._plot.bottom() * scale))))
        self.app.sendEvent(chart, QEvent(QEvent.Leave))
        document.setHtml(popup.ui.chart_readout.text())
        self.assertIn(f"价格 {chart._price(latest.close)}", document.toPlainText())
        self.assertIsNone(chart._cursor_pos)
        popup.set_view("daily")
        self.wait_ready(window)
        readout = popup.ui.chart_readout.text().splitlines()
        self.assertEqual(len(readout), 1)
        self.assertIn("量 ", readout[0])
        self.assertNotIn("均", "".join(readout))
        self.assertNotIn("MA5", readout[0])
        self.assertEqual(popup.ui.chart_readout.height(),
                         max(popup.status.height(), QFontMetrics(chart.axis_font(popup.font())).height() + 2))
        expected_latest_ma = chart.ma_values()
        for period in (5, 10, 20, 30, 60):
            self.assertEqual(getattr(popup.ui, f"cb_ma{period}").subtext(), expected_latest_ma[period])
        chart.grab()
        point = chart._plot.center()
        event = QMouseEvent(QEvent.MouseMove, point, QPointF(chart.mapToGlobal(point.toPoint())), Qt.NoButton, Qt.NoButton, Qt.NoModifier)
        self.app.sendEvent(chart, event)
        expected_hover_ma = chart.ma_values(chart._hover)
        for period in (5, 10, 20, 30, 60):
            self.assertEqual(getattr(popup.ui, f"cb_ma{period}").subtext(), expected_hover_ma[period])
        image = chart.grab().toImage()
        scale = image.devicePixelRatio()
        # Daily candles have only a left price scale, so no cropped percentage
        # badge may spill into the narrow right margin.
        self.assertEqual(image.pixelColor(round((chart.width() - 4) * scale), round(point.y() * scale)), chart.palette().base().color())

    def test_minute_crosshair_switches_between_pointer_and_actual_price_without_moving_popup(self):
        _, window = self.make_window(chart_enabled=True, chart_sync_opacity=False, chart_bg_blur=False,
                                     chart_bg_alpha_pct=35, bg={"r": 12, "g": 23, "b": 34, "a": 90},
                                     fg="#ffffff")
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        popup.resize(520, 340)
        self.app.processEvents()
        chart = popup.chart
        selected = next(i for i, bar in enumerate(chart.bars) if bar.time.endswith("09:40:00"))
        bars = list(chart.bars)
        bars[selected] = replace(bars[selected], close=11.0, volume=300, amount=3300)
        for view in ("intraday", "five_day"):
            with self.subTest(view=view):
                chart.set_data(bars, view, window.history.instrument, reference_price=10,
                               now=window.history.cache.clock())
                self.app.processEvents()
                chart.grab()
                low, high = chart.price_range()
                target = next(i for i, bar in enumerate(chart.bars) if abs(bar.close - 11.0) < 1e-6)
                step = chart._plot.width() / len(chart._time_axis)
                x = chart._plot.left() + step * (chart._positions[target] + .5)
                tracked_y = chart._plot.bottom() - (11.0 - low) / (high - low) * chart._plot.height()
                cursor_y = tracked_y + 4
                point = QPointF(x, cursor_y)
                event = QMouseEvent(QEvent.MouseMove, point, QPointF(chart.mapToGlobal(point.toPoint())),
                                    Qt.NoButton, Qt.NoButton, Qt.NoModifier)
                self.app.sendEvent(chart, event)
                self.app.processEvents()

                drawn_lines = []
                orig_draw_line = QPainter.drawLine

                def record_line(painter, *args):
                    if len(args) == 2 and isinstance(args[0], QPointF) and isinstance(args[1], QPointF):
                        if painter.pen().style() == Qt.DashLine:
                            drawn_lines.append((args[0], args[1]))
                    return orig_draw_line(painter, *args)

                def capture(expected_y, expected_key, tracked_slot=None):
                    drawn_lines.clear()
                    with patch.object(QPainter, "drawLine", record_line):
                        image = chart.grab().toImage()
                    badges = {key: (rect, text) for key, rect, text, *_ in chart._last_crosshair_badges}
                    slot = chart._hover_slot if tracked_slot is None else tracked_slot
                    expected_x = (chart._cursor_pos.x() if expected_key == "cursor"
                                  else chart._plot.left() + step * (slot + .5))
                    vertical = [p1.x() for p1, p2 in drawn_lines if abs(p1.x() - p2.x()) < .1]
                    self.assertEqual(len(vertical), 2)  # 价格图与成交量图共用同一时刻。
                    for line_x in vertical:
                        self.assertAlmostEqual(line_x, expected_x, delta=.1)
                    time_rect, stamp = badges["time_bottom"]
                    start = 11 if view == "intraday" else 5
                    self.assertEqual(stamp, chart._time_axis[slot][start:16])
                    self.assertAlmostEqual(time_rect.center().x(), expected_x, delta=.6)
                    horizontal = [p1.y() for p1, p2 in drawn_lines if abs(p1.y() - p2.y()) < .1]
                    self.assertEqual(len(horizontal), 1)
                    self.assertAlmostEqual(horizontal[0], expected_y, delta=.6)
                    self.assertEqual(set(badges), {expected_key + "_left", expected_key + "_right", "time_bottom"})
                    rect, text = badges[expected_key + "_left"]
                    self.assertAlmostEqual(rect.center().y(), expected_y, delta=.6)
                    scale = image.devicePixelRatio()
                    self.assertEqual(image.pixelColor(round((rect.left() + 4) * scale),
                                                      round(rect.center().y() * scale)).alpha(), 255)
                    return text

                before = popup.geometry()
                self.assertNotEqual(capture(cursor_y, "cursor"), "11.00")
                QTest.mousePress(chart, Qt.LeftButton, pos=point.toPoint())
                self.assertEqual(capture(tracked_y, "tracked"), "11.00")
                volume = QPointF(x, chart._volume_plot.center().y()).toPoint()
                QTest.mouseMove(chart, volume)
                self.assertEqual(capture(tracked_y, "tracked"), "11.00")
                missing = chart._plot.center().toPoint()
                QTest.mouseMove(chart, missing)
                self.assertIsNone(chart._hover)
                latest = chart.bars[-1].close
                latest_y = chart._plot.bottom() - (latest - low) / (high - low) * chart._plot.height()
                self.assertEqual(capture(latest_y, "tracked", chart._positions[-1]), chart._price(latest))
                self.assertIn(f"最新 {chart._price(latest)}", popup.ui.chart_readout.text())
                QTest.mouseRelease(chart, Qt.LeftButton, pos=missing)
                capture(missing.y(), "cursor")
                self.assertNotIn("最新", popup.ui.chart_readout.text())
                QTest.mousePress(chart, Qt.LeftButton, pos=missing)
                self.assertEqual(capture(latest_y, "tracked", chart._positions[-1]), chart._price(latest))
                QTest.mouseMove(chart, point.toPoint())
                self.assertEqual(capture(tracked_y, "tracked"), "11.00")
                QTest.mouseRelease(chart, Qt.LeftButton, pos=point.toPoint())
                capture(point.toPoint().y(), "cursor")
                self.assertEqual(popup.geometry(), before)
                QTest.mousePress(chart, Qt.LeftButton, pos=point.toPoint())
                QTest.keyClick(chart, Qt.Key_Escape)
                QTest.mouseRelease(chart, Qt.LeftButton, pos=point.toPoint())
                self.assertTrue(popup.isVisible())
                self.assertFalse(chart._tracking_price)
                self.assertIsNone(popup._gesture)

    def test_five_day_gap_on_an_earlier_day_tracks_the_latest_date_and_time(self):
        _, window = self.make_window(chart_enabled=True, chart_bg_blur=False)
        history = window.history
        history.open_row("float", 0)
        self.wait_ready(window)
        chart = history.dialog.chart
        bars = [replace(chart.bars[-1], time=stamp, close=price) for stamp, price in (
            ("2026-09-29 09:35:00", 9.75), ("2026-09-29 14:55:00", 9.85), ("2026-09-30 09:59:00", 10.25),
        )]
        chart.set_data(bars, "five_day", history.instrument, reference_price=10, now=history.cache.clock())
        chart.grab()
        gap = chart._time_axis.index("2026-09-29 11:00:00")
        step = chart._plot.width() / len(chart._time_axis)
        point = QPointF(chart._plot.left() + step * (gap + .5), chart._volume_plot.center().y()).toPoint()
        QTest.mousePress(chart, Qt.LeftButton, pos=point)
        try:
            chart.grab()
            badges = {key: (rect, text) for key, rect, text, *_ in chart._last_crosshair_badges}
            self.assertEqual(badges["tracked_left"][1], "10.25")
            rect, stamp = badges["time_bottom"]
            self.assertEqual(stamp, "09-30 10:00")
            self.assertAlmostEqual(rect.center().x(), chart._plot.left() + step * (chart._positions[-1] + .5))
        finally:
            QTest.mouseRelease(chart, Qt.LeftButton, pos=point)
        chart.grab()
        released = {key: text for key, _, text, *_ in chart._last_crosshair_badges}
        self.assertEqual(released["time_bottom"], "09-29 11:00")

    def test_daily_crosshair_snaps_vertical_line_to_nearest_candle_center(self):
        _, window = self.make_window(chart_enabled=True)
        window.history.open_row("float", 0)
        self.wait_ready(window)
        popup = window.history.dialog
        popup.set_view("daily")
        self.wait_ready(window)
        popup.resize(520, 340)
        self.app.processEvents()
        chart = popup.chart
        chart.grab()
        step = chart._plot.width() / len(chart._time_axis)
        target = 10
        center_x = chart._daily_centers[target]
        offset_x = center_x - step * .35
        point = QPointF(offset_x, chart._plot.center().y())
        event = QMouseEvent(QEvent.MouseMove, point, QPointF(chart.mapToGlobal(point.toPoint())),
                            Qt.NoButton, Qt.NoButton, Qt.NoModifier)
        self.app.sendEvent(chart, event)
        self.app.processEvents()

        dashed_lines = []
        orig_draw_line = QPainter.drawLine

        def record_line(painter, *args):
            if len(args) == 2 and isinstance(args[0], QPointF) and isinstance(args[1], QPointF):
                if painter.pen().style() == Qt.DashLine:
                    dashed_lines.append((args[0], args[1]))
            return orig_draw_line(painter, *args)

        with patch.object(QPainter, "drawLine", record_line):
            chart.grab()

        vertical_xs = [p1.x() for p1, p2 in dashed_lines if abs(p1.x() - p2.x()) < .1]
        horizontal_ys = [p1.y() for p1, p2 in dashed_lines if abs(p1.y() - p2.y()) < .1]
        self.assertGreaterEqual(len(vertical_xs), 1)
        for x in vertical_xs:
            self.assertAlmostEqual(x, center_x, delta=.1)
            self.assertGreater(abs(x - offset_x), 1.0)
        self.assertEqual(len(horizontal_ys), 1)
        self.assertAlmostEqual(horizontal_ys[0], point.y(), delta=.1)

    def test_held_gap_follows_live_quotes_until_the_point_gets_data(self):
        for view, arrival in (("intraday", "10:01:01"), ("five_day", "10:05:01")):
            with self.subTest(view=view):
                _, window = self.make_window(chart_enabled=True, chart_bg_blur=False)
                history = window.history
                history.open_row("float", 0)
                self.wait_ready(window)
                popup = history.dialog
                popup.set_view(view)
                self.wait_ready(window)
                chart = popup.chart
                chart.grab()
                requests = history.cache.get.call_count
                # 行情到达 10:00。按住后面第二个空白时刻，持续接收第一格和第二格的报价。
                slot = chart._positions[-1] + 2
                step = chart._plot.width() / len(chart._time_axis)
                point = QPointF(chart._plot.left() + step * (slot + .5), chart._plot.center().y()).toPoint()
                QTest.mousePress(chart, Qt.LeftButton, pos=point)
                try:
                    self.assertIn("最新 10.00", popup.ui.chart_readout.text())
                    for clock, price in (("10:00:01", 11.73), ("10:00:04", 11.82), (arrival, 11.91)):
                        data = dict(window.quotes._latest_quotes)
                        data["sh600000"] = {**data["sh600000"], "time": clock, "current_price": price}
                        window.quotes.accept_result((True, data, None))
                        self.app.processEvents()
                        chart.grab()
                        badges = {key: text for key, _, text, *_ in chart._last_crosshair_badges}
                        self.assertEqual(badges["tracked_left"], f"{price:.2f}")
                        self.assertEqual(chart._hover_slot, slot)
                        self.assertIn(chart.bars[-1].time[11:16], badges["time_bottom"])
                        self.assertNotIn("cursor_left", badges)
                        self.assertEqual("最新" in popup.ui.chart_readout.text(), clock != arrival)
                    self.assertEqual(history.cache.get.call_count, requests)
                finally:
                    QTest.mouseRelease(chart, Qt.LeftButton, pos=point)
                    popup.close()
                    window.hide()
