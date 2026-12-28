"""固定指标目录、可排序显示池及共用行情列投影。"""

from unittest.mock import Mock, patch

from PySide6.QtCore import QPoint, QRect, Qt
from PySide6.QtGui import QColor, QPalette
from PySide6.QtTest import QTest

from stockwidget.core.quote_presentation import (
    METRIC_SPECS,
    visible_metrics_from_config,
    METRIC_IDS,
    metric_headers,
)
from stockwidget.ui.controls.metrics import MetricListWidget, MetricPoolWidget
from stockwidget.ui.controls.quote_view import COLOR_ROLE_TEXT
from stockwidget.ui.controls.style import apply_settings_theme, theme_palette
from stockwidget.ui.floating.presenter import QuotePresenter
from stockwidget.ui.floating.widget import FloatLabel

from tests.support import QtTestCase, SettingsTestCase


class MetricPoolWidgetTests(QtTestCase):

    def setUp(self):
        self.pool = MetricPoolWidget()

    def tearDown(self):
        self.pool.close()
        self.pool.deleteLater()
        self.qt_app.processEvents()

    def test_move_between_pools_and_reorder_visible_metrics(self):
        self.pool.set_visible_metrics(["price", "kline", "amount"])
        changes = []
        self.pool.visible_metrics_changed.connect(changes.append)

        self.pool.move_metric("displayed", "displayed", "amount", 0)
        self.pool.move_metric("displayed", "available", "price", 0)
        self.pool.move_metric("available", "displayed", "b1s1", 1)

        self.assertEqual(
            self.pool.visible_metrics,
            ["amount", "b1s1", "kline"],
        )
        self.assertEqual(changes[-1], ["amount", "b1s1", "kline"])
        self.assertEqual(self.pool.available_pool.count(), len(METRIC_IDS))
        for row in range(self.pool.available_pool.count()):
            item = self.pool.available_pool.item(row)
            self.assertEqual(bool(item.flags() & Qt.ItemIsDragEnabled),
                             item.data(Qt.UserRole) not in self.pool.visible_metrics)

    def test_catalog_text_is_readable_in_the_selected_palette(self):
        self.pool.resize(480, 220)
        self.pool.show()
        for dark in (False, True):
            palette = theme_palette(dark, self.pool.palette())
            apply_settings_theme(self.pool, dark, palette)
            self.pool.set_theme(dark)
            self.qt_app.processEvents()
            view = self.pool.available_pool
            rect = view.visualItemRect(view.item(0))
            image = view.viewport().grab().toImage()
            ratio = image.devicePixelRatio()
            color = palette.color(QPalette.Text)
            pixels = (image.pixelColor(round(x * ratio), round(y * ratio))
                      for x in range(rect.left(), rect.right()) for y in range(rect.top(), rect.bottom()))
            self.assertTrue(any(abs(pixel.red() - color.red()) + abs(pixel.green() - color.green())
                                + abs(pixel.blue() - color.blue()) < 12 for pixel in pixels))

    def test_catalog_keeps_all_entries_in_place_and_disables_already_displayed_entries(self):
        self.pool.resize(480, 300)
        self.pool.set_visible_metrics(["price"])
        self.pool.show()
        self.qt_app.processEvents()
        catalog = self.pool.available_pool
        identifiers = [catalog.item(i).data(Qt.UserRole) for i in range(catalog.count())]
        price = next(catalog.item(i) for i in range(catalog.count()) if catalog.item(i).data(Qt.UserRole) == "price")
        name = next(catalog.item(i) for i in range(catalog.count()) if catalog.item(i).data(Qt.UserRole) == "name")
        position, height = catalog.visualItemRect(name), catalog.height()
        QTest.mouseClick(catalog.viewport(), Qt.LeftButton, pos=position.center())
        QTest.mouseDClick(catalog.viewport(), Qt.LeftButton, pos=position.center())
        self.assertEqual(self.pool.visible_metrics, ["price", "name"])
        self.assertFalse(name.flags() & Qt.ItemIsEnabled)
        self.assertFalse(price.flags() & Qt.ItemIsDragEnabled)
        catalog.setCurrentItem(price)
        with patch("stockwidget.ui.controls.metrics.QDrag") as drag:
            catalog.startDrag(Qt.MoveAction)
        drag.assert_not_called()
        self.pool.move_metric("available", "displayed", "price", 0)
        self.assertEqual(self.pool.visible_metrics, ["price", "name"])
        self.pool.move_metric("displayed", "available", "name", 0)
        self.assertTrue(name.flags() & Qt.ItemIsEnabled)
        self.assertEqual([catalog.item(i).data(Qt.UserRole) for i in range(catalog.count())], identifiers)
        self.assertEqual(catalog.visualItemRect(name), position)
        self.assertEqual(catalog.height(), height)
        displayed_height = self.pool.displayed_pool.height()
        self.pool.set_visible_metrics(list(METRIC_IDS))
        self.qt_app.processEvents()
        self.assertEqual((catalog.height(), self.pool.displayed_pool.height()), (56, displayed_height))
        self.assertTrue(all(self.pool.displayed_pool.viewport().rect().contains(
            self.pool.displayed_pool.visualItemRect(self.pool.displayed_pool.item(i)))
            for i in range(self.pool.displayed_pool.count())))

    def test_disabled_catalog_text_remains_readable_on_a_dark_palette(self):
        palette = QPalette(self.pool.palette())
        palette.setColor(QPalette.Window, QColor("#222222"))
        palette.setColor(QPalette.Base, QColor("#222222"))
        palette.setColor(QPalette.Text, QColor("#eeeeee"))
        palette.setColor(QPalette.Mid, QColor("#222222"))
        self.pool.setPalette(palette)
        self.pool.resize(480, 260)
        self.pool.set_visible_metrics(["kline"])
        self.pool.set_theme(True)
        self.pool.show()
        self.qt_app.processEvents()
        catalog = self.pool.available_pool
        item = next(catalog.item(i) for i in range(catalog.count())
                    if catalog.item(i).data(Qt.UserRole) == "kline")
        image = catalog.viewport().grab(catalog.visualItemRect(item)).toImage()
        self.assertGreater(max(image.pixelColor(x, y).lightness()
                               for x in range(image.width()) for y in range(image.height())), 120)

    def test_available_pool_does_not_have_its_own_persisted_order(self):
        self.pool.set_visible_metrics(["price"])
        changes = []
        self.pool.visible_metrics_changed.connect(changes.append)

        self.pool.move_metric("available", "available", "kline", 0)

        self.assertEqual(self.pool.visible_metrics, ["price"])
        self.assertEqual(changes, [])

    def test_drop_insert_index_handles_blank_gap_in_wrapped_rows(self):
        pool = MetricListWidget("displayed", "空")
        pool.set_metric_ids(["price", "kline", "amount", "b1s1"])
        # 模拟两行布局：第一行两个块，第二行两个块
        rects = {
            0: QRect(0, 0, 50, 22),
            1: QRect(52, 0, 50, 22),
            2: QRect(0, 24, 60, 22),
            3: QRect(62, 24, 70, 22),
        }
        pool.visualRect = lambda index: rects[index.row()]

        # 第一行右侧空白处：应插在第一行之后（索引 2），而不是队尾
        self.assertEqual(pool._drop_insert_index(QPoint(120, 10)), 2)
        # 第一个块左侧
        self.assertEqual(pool._drop_insert_index(QPoint(-10, 5)), 0)
        # 最后一个块右侧
        self.assertEqual(pool._drop_insert_index(QPoint(200, 30)), 4)
        # 第二行两个块之间
        self.assertEqual(pool._drop_insert_index(QPoint(61, 30)), 3)

        pool.close()
        pool.deleteLater()

    def test_two_row_mode_drags_across_rows_reorders_and_restores_single_row(self):
        self.pool.resize(480, 260)
        self.pool.show()
        self.qt_app.processEvents()
        self.assertTrue(self.pool.rows_divider.isHidden())
        self.assertTrue(self.pool.displayed_bottom_pool.isHidden())
        self.assertEqual(self.pool.displayed_pool.height(), 56)

        row_changes = []
        self.pool.metric_rows_changed.connect(lambda top, bottom: row_changes.append((top, bottom)))
        self.pool.set_two_row_mode(True)
        self.pool.set_metric_rows(["name"], ["price", "change_pct"])
        self.qt_app.processEvents()
        self.assertFalse(self.pool.rows_divider.isHidden())
        self.assertFalse(self.pool.displayed_bottom_pool.isHidden())
        self.assertEqual(self.pool.displayed_pool.pool_name, "displayed_top")
        self.assertEqual(self.pool.displayed_bottom_pool.pool_name, "displayed_bottom")

        # 跨行拖动：将下行“现价”拖到上行末尾
        self.pool.move_metric("displayed_bottom", "displayed_top", "price", 1)
        self.assertEqual(self.pool.metric_rows, (["name", "price"], ["change_pct"]))
        self.assertEqual(row_changes[-1], (["name", "price"], ["change_pct"]))

        # 从可用目录拖到下行首部
        self.pool.move_metric("available", "displayed_bottom", "volume", 0)
        self.assertEqual(self.pool.metric_rows, (["name", "price"], ["volume", "change_pct"]))

        # 上行内部重排
        self.pool.move_metric("displayed_top", "displayed_top", "price", 0)
        self.assertEqual(self.pool.metric_rows, (["price", "name"], ["volume", "change_pct"]))

        # 拖回目录移除，且目录重新启用该指标
        self.pool.move_metric("displayed_top", "available", "name", 0)
        self.assertEqual(self.pool.metric_rows, (["price"], ["volume", "change_pct"]))
        name_item = next(
            self.pool.available_pool.item(i)
            for i in range(self.pool.available_pool.count())
            if self.pool.available_pool.item(i).data(Qt.UserRole) == "name"
        )
        self.assertTrue(name_item.flags() & Qt.ItemIsDragEnabled)

        # 切回单行模式隐藏横线、数字徽标与第二行
        self.pool.set_two_row_mode(False)
        self.qt_app.processEvents()
        self.assertTrue(self.pool.rows_divider.isHidden())
        self.assertTrue(self.pool.row1_badge.isHidden())
        self.assertTrue(self.pool.row2_badge.isHidden())
        self.assertTrue(self.pool.bottom_row.isHidden())
        self.assertTrue(self.pool.displayed_bottom_pool.isHidden())
        self.assertEqual(self.pool.displayed_pool.height(), 56)

    def test_vertical_orientation_side_by_side_dual_column_badges_sync_and_overflow_warning(self):
        from PySide6.QtWidgets import QFrame, QListWidget
        from stockwidget.ui.controls.metrics import _OVERFLOW_ROLE

        self.pool.resize(620, 320)
        self.pool.set_bar_visible(True)
        self.pool.set_bar_title("任务栏")
        self.pool.set_vertical_orientation(True)
        self.pool.set_float_dual_column(True)
        self.pool.set_bar_dual_column(True)
        self.pool.set_visible_metrics(["name", "price", "change_pct"])
        self.pool.set_bar_visible_metrics(["name", "price", "change_pct"])
        self.pool.show()
        self.qt_app.processEvents()

        # 纵向排列时：左边可用指标、右边显示指标并排，且所有列表使用 TopToBottom、固定 3 字符宽度且整体占用高度与横向一致
        self.pool.set_vertical_orientation(False)
        self.qt_app.processEvents()
        horiz_single_h = self.pool.heightForWidth(620)
        self.pool.set_two_row_mode(True)
        self.qt_app.processEvents()
        horiz_dual_h = self.pool.heightForWidth(620)
        self.pool.set_two_row_mode(False)

        self.pool.set_vertical_orientation(True)
        self.qt_app.processEvents()
        vert_single_h = self.pool.heightForWidth(620)
        self.assertEqual(vert_single_h, horiz_single_h)
        expected_chip_w = self.pool.available_pool.fontMetrics().horizontalAdvance("成交量") + 14
        self.assertEqual(self.pool.available_pool.item(0).sizeHint().width(), expected_chip_w)
        self.assertEqual(self.pool.displayed_pool.item(0).sizeHint().width(), expected_chip_w)
        self.assertLess(
            self.pool.available_section.geometry().right(),
            self.pool.displayed_section.geometry().left(),
        )
        self.assertEqual(self.pool.available_pool.flow(), QListWidget.Flow.TopToBottom)
        self.assertEqual(self.pool.displayed_pool.flow(), QListWidget.Flow.TopToBottom)
        self.assertEqual(self.pool.bar_displayed_pool.flow(), QListWidget.Flow.TopToBottom)

        # 纵向列表插入索引按 Y 坐标顺序计算
        r0 = self.pool.displayed_pool.visualItemRect(self.pool.displayed_pool.item(0))
        r1 = self.pool.displayed_pool.visualItemRect(self.pool.displayed_pool.item(1))
        r2 = self.pool.displayed_pool.visualItemRect(self.pool.displayed_pool.item(2))
        self.assertLess(r0.bottom(), r1.top())
        self.assertEqual(self.pool.displayed_pool._drop_insert_index(QPoint(r0.center().x(), r0.top() - 2)), 0)
        self.assertEqual(self.pool.displayed_pool._drop_insert_index(QPoint(r0.center().x(), r0.bottom() + 2)), 1)
        self.assertEqual(self.pool.displayed_pool._drop_insert_index(QPoint(r2.center().x(), r2.bottom() + 4)), 3)

        # 纵向双列时显示 1、2 徽标并采用竖向分隔线左右排布两列，整体高度与横向双行一致
        self.pool.set_two_row_mode(True)
        self.pool.set_metric_rows(["name", "price"], ["change_pct", "volume"])
        self.qt_app.processEvents()
        self.assertEqual(self.pool.heightForWidth(620), horiz_dual_h)
        self.assertTrue(self.pool.row1_badge.isVisible())
        self.assertTrue(self.pool.row2_badge.isVisible())
        self.assertEqual((self.pool.row1_badge.text(), self.pool.row2_badge.text()), ("1", "2"))
        self.assertEqual(self.pool.rows_divider.frameShape(), QFrame.Shape.VLine)
        self.assertLess(
            self.pool.top_row.geometry().right(),
            self.pool.bottom_row.geometry().left(),
        )

        # 任务栏超上限：标题旁显示红色圆圈感叹号，第 3 项变灰但保留在池内
        self.pool.set_bar_limit_state(2)
        self.qt_app.processEvents()
        self.assertTrue(self.pool.bar_limit_badge.isVisible())
        self.assertIn("上限", self.pool.bar_limit_badge.toolTip())
        self.assertFalse(bool(self.pool.bar_displayed_pool.item(0).data(_OVERFLOW_ROLE)))
        self.assertFalse(bool(self.pool.bar_displayed_pool.item(1).data(_OVERFLOW_ROLE)))
        self.assertTrue(bool(self.pool.bar_displayed_pool.item(2).data(_OVERFLOW_ROLE)))
        # 变灰项与正常项实际渲染像素不同
        normal_img = self.pool.bar_displayed_pool.viewport().grab(
            self.pool.bar_displayed_pool.visualItemRect(self.pool.bar_displayed_pool.item(1))
        ).toImage()
        overflow_img = self.pool.bar_displayed_pool.viewport().grab(
            self.pool.bar_displayed_pool.visualItemRect(self.pool.bar_displayed_pool.item(2))
        ).toImage()
        self.assertNotEqual(normal_img, overflow_img)
        # 刚好满（2个）仍显示红圈感叹号且无灰项；少于上限（1个）隐藏感叹号
        self.pool.set_bar_visible_metrics(["name", "price"])
        self.qt_app.processEvents()
        self.assertTrue(self.pool.bar_limit_badge.isVisible())
        self.assertFalse(bool(self.pool.bar_displayed_pool.item(1).data(_OVERFLOW_ROLE)))
        self.pool.set_bar_visible_metrics(["name"])
        self.qt_app.processEvents()
        self.assertFalse(self.pool.bar_limit_badge.isVisible())

        # 开启“同步浮窗”：右侧池保持显示但整体变灰禁用，并实时同步浮窗双列指标与红圈感叹号
        self.pool.set_bar_synced(True)
        self.qt_app.processEvents()
        self.assertFalse(self.pool.right_panel.isHidden())
        self.assertFalse(self.pool.bar_displayed_container.isEnabled())
        self.assertFalse(self.pool.bar_two_line_switch.isEnabled())
        self.assertTrue(self.pool.bar_two_line_switch.isChecked())
        self.assertEqual(self.pool.bar_metric_rows, (["name", "price"], ["change_pct", "volume"]))
        self.assertTrue(self.pool.bar_limit_badge.isVisible())
        # 同步时忽略针对任务栏池的拖放与双击
        self.pool.move_metric("bar_displayed_top", "available", "name", 0)
        self.assertEqual(self.pool.bar_metric_rows, (["name", "price"], ["change_pct", "volume"]))
        # 浮窗变动实时镜像到任务栏池，且超出上限项标记为溢出变灰
        self.pool.move_metric("available", "displayed_top", "amount", 2)
        self.assertEqual(self.pool.bar_metric_rows, (["name", "price", "amount"], ["change_pct", "volume"]))
        self.assertTrue(bool(self.pool.bar_displayed_pool.item(2).data(_OVERFLOW_ROLE)))
        # 关闭同步后恢复先前的单列状态及名称指标，溢出提示同步消失。
        self.pool.set_bar_synced(False)
        self.qt_app.processEvents()
        self.assertTrue(self.pool.bar_displayed_container.isEnabled())
        self.assertTrue(self.pool.bar_two_line_switch.isEnabled())
        self.assertFalse(self.pool.bar_two_line_switch.isChecked())
        self.assertEqual(self.pool.bar_visible_metrics, ["name"])
        self.assertFalse(self.pool.bar_limit_badge.isVisible())

    def test_two_row_badges_unified_description_and_uniform_margins(self):
        self.pool.resize(520, 260)
        self.pool.show()
        self.qt_app.processEvents()
        self.assertIsNone(self.pool.findChild(object, "bar_displayed_description"))
        unified_desc = self.pool.displayed_description.text()
        for split, two_row, dual_col in (
            (False, False, False),
            (False, True, False),
            (False, True, True),
            (True, False, False),
            (True, True, False),
        ):
            with self.subTest(split=split, two_row=two_row, dual_col=dual_col):
                self.pool.set_split_mode(split)
                self.pool.set_float_dual_column(dual_col)
                self.pool.set_two_row_mode(two_row)
                self.pool.set_metric_rows(["name", "price"], ["change_pct", "volume"])
                self.qt_app.processEvents()
                self.assertEqual(self.pool.displayed_description.text(), unified_desc)
                self.assertEqual(self.pool.ui.float_two_line_label.text(), "双列" if dual_col else "双行")
                self.assertEqual(self.pool.row1_badge.isVisible(), two_row)
                self.assertEqual(self.pool.row2_badge.isVisible(), two_row)
                if two_row:
                    self.assertEqual(self.pool.row1_badge.text(), "1")
                    self.assertEqual(self.pool.row2_badge.text(), "2")
                    self.assertFalse(self.pool.row1_badge.acceptDrops())
                    self.assertFalse(self.pool.row2_badge.acceptDrops())
                    img = self.pool.row1_badge.grab().toImage()
                    self.assertEqual(img.pixelColor(img.width() // 2, 2).name(), "#ffffff")
                    # 验证容器/行边距统一为 4px，指标块之间间距也为 4px
                    r0 = self.pool.displayed_pool.visualItemRect(self.pool.displayed_pool.item(0))
                    r1 = self.pool.displayed_pool.visualItemRect(self.pool.displayed_pool.item(1))
                    self.assertEqual(r1.left() - r0.right() - 1, 4)
                    badge_right = self.pool.row1_badge.mapTo(self.pool.displayed_container, QPoint(self.pool.row1_badge.width() - 1, 0)).x()
                    chip0_left = self.pool.displayed_pool.viewport().mapTo(self.pool.displayed_container, r0.topLeft()).x()
                    chip0_top = self.pool.displayed_pool.viewport().mapTo(self.pool.displayed_container, r0.topLeft()).y()
                    self.assertEqual(chip0_left - badge_right - 1, 4)
                    self.assertEqual(chip0_top, 4)
                    self.assertEqual(self.pool.row1_badge.mapTo(self.pool.displayed_container, QPoint(0, 0)).x(), 4)


class FloatLabelMetricLayoutTests(QtTestCase):

    def setUp(self):
        self._refresh_patcher = patch.object(QuotePresenter, "refresh")
        self.refresh = self._refresh_patcher.start()
        self.windows = []

    def tearDown(self):
        for window in self.windows:
            window.close()
            window.deleteLater()
        self.qt_app.processEvents()
        self._refresh_patcher.stop()

    def _window(self, config):
        window = FloatLabel(config, {})
        self.windows.append(window)
        self.refresh.reset_mock()
        return window

    @staticmethod
    def _row_and_roles():
        headers = metric_headers([spec.metric_id for spec in METRIC_SPECS])
        row = {header: header for header in headers}
        roles = {header: COLOR_ROLE_TEXT for header in headers}
        return row, roles

    def test_name_metric_migrates_first_and_projects_in_order(self):
        window = self._window(
            {
                "name_visible": True,
                "visible_metrics": ["kline", "price", "b1s1"],
            }
        )
        row, roles = self._row_and_roles()

        window.quotes.project_rows([row], [roles])

        self.assertEqual(
            window.model._headers,
            ["名称", "迷你图", "现价", "盘口"],
        )
        self.assertEqual(
            window.visible_metrics,
            ["name", "kline", "price", "b1s1"],
        )

    def test_startup_is_compact_and_keeps_saved_position_near_right_edge(self):
        screen = self.qt_app.primaryScreen().availableGeometry()
        saved = QPoint(screen.right() - 25, screen.top() + 100)
        window = self._window({
            "watchlist": {"sh600519": {"checked": True}},
            "pos": {"x": saved.x(), "y": saved.y()},
            "visible_metrics": ["price"],
            "name_visible": False,
        })
        window.show()
        self.qt_app.processEvents()
        self.assertLess(window.width(), 150)
        self.assertEqual(window.pos(), saved)
        self.assertTrue(window.table.isHidden())
        row, roles = self._row_and_roles()
        with patch("stockwidget.ui.floating.presenter.format_quote", return_value=(row, roles, {})):
            window.quotes.accept_result((True, {"sh600519": {}}, None))
        self.qt_app.processEvents()
        self.assertEqual(window.pos(), saved)
        self.assertFalse(window.table.isHidden())
        self.assertTrue(window.message_label.isHidden())
        self.assertEqual(window.model._headers, ["现价"])

    def test_name_metric_can_be_reordered_like_other_metrics(self):
        window = self._window(
            {
                "name_visible": True,
                "visible_metrics": ["kline", "price", "name"],
            }
        )
        row, roles = self._row_and_roles()

        window.quotes.project_rows([row], [roles])

        self.assertEqual(
            window.model._headers,
            ["迷你图", "现价", "名称"],
        )
        self.assertEqual(
            window.model._headers,
            metric_headers(window.visible_metrics),
        )

    def test_setting_order_serializes_legacy_flags_and_saves_once(self):
        window = self._window({})
        save = Mock()
        window.set_on_change(save)
        changes = []
        window.display_flags_changed.connect(lambda: changes.append(True))

        window.set_visible_metrics(["amount", "price"])

        self.assertEqual(window.visible_metrics, ["amount", "price"])
        config = window.current_config()
        self.assertEqual(config["visible_metrics"], ["amount", "price"])
        self.assertTrue(config["amount_visible"])
        self.assertTrue(config["price_visible"])
        self.assertFalse(config["name_visible"])
        self.assertEqual(visible_metrics_from_config(config), window.visible_metrics)
        save.assert_called_once_with()
        self.refresh.assert_called_once_with()
        self.assertEqual(changes, [True])

    def test_reenabling_metric_appends_it_and_bid_ask_toggle_together(self):
        window = self._window({"visible_metrics": ["price"]})

        window.set_metric_visible("amount", True)
        window.set_metric_visible("b1s1", True)
        window.set_metric_visible("b1s1", False)

        self.assertEqual(window.visible_metrics, ["name", "price", "amount"])
        self.assertNotIn("b1s1", window.visible_metrics)

    def test_kline_delegate_moves_to_new_column(self):
        window = self._window(
            {"name_visible": False, "visible_metrics": ["kline", "price"]}
        )
        row, roles = self._row_and_roles()
        window.quotes.project_rows([row], [roles])
        self.assertEqual(window.k_column_visible_index, 0)
        self.assertIs(window.table.itemDelegate(), window._default_item_delegate)
        self.assertEqual(window.model._headers[0], "迷你图")

        window.set_visible_metrics(["price", "kline"])
        window.quotes.project_rows([row], [roles])

        self.assertEqual(window.k_column_visible_index, 1)
        self.assertIs(window.table.itemDelegate(), window._default_item_delegate)
        self.assertEqual(window.model._headers, ["现价", "迷你图"])

    def test_empty_layout_prompts_until_name_is_enabled(self):
        window = self._window(
            {"name_visible": False, "visible_metrics": []}
        )

        window.quotes.project_rows([], [])
        self.assertFalse(window.message_label.isHidden())
        self.assertIn("至少一个显示指标", window.message_label.text())

        window.set_metric_visible("name", True)
        window.quotes.project_rows([], [])

        self.assertEqual(window.model._headers, ["名称"])
        self.assertTrue(window.message_label.isHidden())

    def test_sort_forces_name_temporarily_and_restores_watchlist_order(self):
        window = self._window(
            {"name_visible": False, "visible_metrics": ["price", "change_pct"]}
        )
        row1, roles1 = self._row_and_roles()
        row2, roles2 = self._row_and_roles()
        row1["名称"], row1["现价"], row1["涨幅"] = "A", "10.00", "+1.00%"
        row2["名称"], row2["现价"], row2["涨幅"] = "B", "20.00", "+2.00%"
        window.quotes._last_full_rows = [row1, row2]
        window.quotes._last_color_roles = [roles1, roles2]
        window.quotes._last_sort_values = [
            {"现价": 10.0, "涨幅": 1.0},
            {"现价": 20.0, "涨幅": 2.0},
        ]

        window.quotes.set_sort("现价", Qt.SortOrder.DescendingOrder)

        self.assertEqual(window.model._headers, ["名称", "现价", "涨幅"])
        self.assertEqual(window.model._rows[0][0], "B")
        self.assertNotIn("name", window.visible_metrics)

        window.quotes.clear_sort()

        self.assertEqual(window.model._headers, ["现价", "涨幅"])
        self.assertEqual(window.model._rows[0][0], "10.00")

    def test_missing_sort_values_stay_at_bottom_in_both_directions(self):
        window = self._window(
            {"name_visible": True, "visible_metrics": ["name", "profit"]}
        )
        base_row, base_roles = self._row_and_roles()
        rows = []
        roles = []
        for name, profit in (("A", "+3.00%"), ("B", "-"), ("C", "-1.00%")):
            row = dict(base_row)
            row["名称"] = name
            row["浮盈"] = profit
            rows.append(row)
            roles.append(dict(base_roles))
        window.quotes._last_full_rows = rows
        window.quotes._last_color_roles = roles
        window.quotes._last_sort_values = [
            {"浮盈": 3.0}, {"浮盈": None}, {"浮盈": -1.0},
        ]

        window.quotes.set_sort("浮盈", Qt.SortOrder.AscendingOrder)
        self.assertEqual([r[0] for r in window.model._rows], ["C", "A", "B"])

        window.quotes.set_sort("浮盈", Qt.SortOrder.DescendingOrder)
        self.assertEqual([r[0] for r in window.model._rows], ["A", "C", "B"])

    def test_header_click_only_sorts_supported_metrics(self):
        window = self._window(
            {"name_visible": True, "visible_metrics": ["name", "price", "kline"]}
        )
        row, roles = self._row_and_roles()
        window.quotes._last_full_rows = [row]
        window.quotes._last_color_roles = [roles]
        window.quotes._last_sort_values = [{"现价": 1.0}]
        window.quotes.project_rows([row], [roles], [{"现价": 1.0}])

        window.quotes.header_clicked(window.model._headers.index("迷你图"))
        self.assertIsNone(window.quotes.sort_header)

        window.quotes.header_clicked(window.model._headers.index("现价"))
        self.assertEqual(window.quotes.sort_header, "现价")
        self.assertEqual(window.quotes.sort_order, Qt.SortOrder.DescendingOrder)
        window.quotes.header_clicked(window.model._headers.index("现价"))
        self.assertEqual(window.quotes.sort_order, Qt.SortOrder.AscendingOrder)


class MetricSettingsTests(SettingsTestCase):
    def test_buttons_and_metric_pools_follow_palette_changes(self):
        dialog, window = self._make_dialog(color_mode="light")
        original = self.qt_app.palette()
        self.addCleanup(self.qt_app.setPalette, original)
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.general)
        dialog.show()
        for mode, accent in (("light", "#a23b61"), ("dark", "#3768bc"), ("light", "#a23b61")):
            with self.subTest(mode=mode, accent=accent):
                palette = QPalette(original)
                palette.setColor(QPalette.Accent, QColor(accent))
                self.qt_app.setPalette(palette)
                window.set_view_options(color_mode=mode)
                self.qt_app.processEvents()
                button = dialog.ui.btn_icon_lightClassic.grab().toImage()
                # 检查选中按钮实际绘制的边框，不依赖样式表中的透明度或格式。
                border = [button.pixelColor(x, button.height() // 2).name()
                          for x in range(round(3 * button.devicePixelRatio()))]
                self.assertIn(accent, border)
                for items in dialog.metric_pool.metric_lists():
                    self.assertEqual(items._drop_color, QColor(accent))

    def test_taskbar_metric_pool_reuses_selection_order_and_preserves_independent_metrics(self):
        self.enable_windows_taskbar()
        from stockwidget.core.quote_presentation import METRIC_SPECS
        dialog, window = self._make_dialog()
        pool = dialog.metric_pool
        self.assertFalse(dialog.bar_mode_settings.enabled.isChecked())
        self.assertFalse(pool.bar_sync_switch.isChecked())
        self.assertEqual(pool.bar_sync_label.text(), "同步浮窗")
        self.assertTrue(pool.split_mode)
        self.assertFalse(pool.right_panel.isHidden())
        self.assertTrue(pool.bar_displayed_container.isEnabled())
        self.assertEqual(pool.displayed_label.text(), "浮窗")
        self.assertEqual(pool.bar_displayed_label.text(), "任务栏")
        pool.bar_sync_switch.setChecked(True)
        self.assertFalse(pool.split_mode)
        self.assertTrue(pool.bar_synced)
        self.assertFalse(pool.right_panel.isHidden())
        self.assertFalse(pool.bar_displayed_container.isEnabled())
        self.assertFalse(pool.bar_two_line_switch.isEnabled())
        dialog.bar_mode_settings.enabled.setChecked(True)
        self.assertTrue(window.view_options.taskbar_enabled)
        window.set_visible_metrics(["volume", "name", "price"])
        self.assertEqual(pool.visible_metrics, ["volume", "name", "price"])
        self.assertEqual(pool.bar_visible_metrics, ["volume", "name", "price"])
        pool.bar_sync_switch.setChecked(False)
        self.assertTrue(pool.split_mode)
        self.assertFalse(pool.right_panel.isHidden())
        self.assertTrue(pool.bar_displayed_container.isEnabled())
        self.assertEqual(pool.bar_displayed_label.text(), "任务栏")
        for spec in METRIC_SPECS:
            if spec.metric_id not in pool.bar_visible_metrics:
                pool.move_metric("available", "bar_displayed", spec.metric_id, len(pool.bar_visible_metrics))
        self.assertEqual(len(window.view_options.taskbar_metrics), len(METRIC_SPECS))
        pool.move_metric("bar_displayed", "bar_displayed", "kline", 0)
        independent = pool.bar_visible_metrics
        self.assertEqual(independent[0], "kline")
        self.assertEqual(window.view_options.taskbar_metrics, independent)
        self.assertEqual(window.visible_metrics, ["volume", "name", "price"])
        pool.bar_sync_switch.setChecked(True)
        self.assertFalse(pool.split_mode)
        self.assertFalse(pool.right_panel.isHidden())
        window.set_visible_metrics(["price", "change"])
        self.assertEqual(pool.visible_metrics, ["price", "change"])
        self.assertEqual(pool.bar_visible_metrics, ["price", "change"])
        self.assertEqual(window.view_options.taskbar_metrics, independent)
        # 关闭同步浮窗后恢复此前的独立顺序，并可再次独立编辑
        pool.bar_sync_switch.setChecked(False)
        self.assertEqual(pool.bar_visible_metrics, independent)
        self.assertEqual(window.view_options.taskbar_metrics, independent)
        pool.move_metric("bar_displayed", "available", "volume", 0)
        self.assertEqual(window.view_options.taskbar_metrics, [metric for metric in independent if metric != "volume"])
        self.assertEqual(window.visible_metrics, ["price", "change"])
        dialog.bar_mode_settings.enabled.setChecked(False)
        self.assertEqual(window.display_mode, "float")
        # 系统栏指标池始终可见，关闭任务栏行情后仍可编辑独立指标。
        self.assertTrue(pool.split_mode)
        self.assertTrue(pool.isEnabled())

    def test_synced_system_bars_preserve_independent_rows_and_order_across_restart(self):
        for surface in ("taskbar", "menubar"):
            with self.subTest(surface=surface):
                _, window = self._make_dialog(visible_metrics=["name", "change"], **{
                    f"{surface}_lines": 2,
                    f"{surface}_metrics": ["price", "volume", "name"],
                    f"{surface}_top_metrics": ["price", "volume"],
                    f"{surface}_bottom_metrics": ["name"],
                })
                before = window.current_config()
                window.set_view_options(**{f"{surface}_sync_metrics": True})
                window.set_visible_metrics(["name", "amount"])
                self.assertEqual(window.get_surface_metrics(surface), ["name", "amount"])
                window.set_view_options(float_lines=2, float_top_metrics=["change"], float_bottom_metrics=["amount"])
                window.set_surface_metric_visible(surface, "price", True)
                self.assertEqual(window.quotes.effective_metric_rows(surface), (["change"], ["amount", "price"]))
                config = window.current_config()
                for suffix in ("metrics", "top_metrics", "bottom_metrics", "lines"):
                    key = f"{surface}_{suffix}"
                    self.assertEqual(config[key], before[key])
                _, restarted = self._make_dialog(**config)
                self.assertEqual(restarted.quotes.effective_metric_rows(surface), (["change"], ["amount", "price"]))
                restarted.set_view_options(**{f"{surface}_sync_metrics": False})
                self.assertEqual(restarted.quotes.effective_metric_rows(surface), (["price", "volume"], ["name"]))

    def test_split_metric_pool_catalog_duplicate_reorder_cross_side_and_double_click(self):
        self.enable_windows_taskbar()
        dialog, window = self._make_dialog(
            taskbar_sync_metrics=False,
            visible_metrics=["name", "price"],
            taskbar_metrics=["name", "change_pct"],
        )
        pool = dialog.metric_pool
        self.assertTrue(pool.split_mode)
        # 可用指标目录在拆分模式下永不置灰。
        for i in range(pool.available_pool.count()):
            item = pool.available_pool.item(i)
            self.assertTrue(bool(item.flags() & Qt.ItemIsEnabled))
            self.assertTrue(bool(item.flags() & Qt.ItemIsDragEnabled))

        # 从目录拖入已存在的指标直接重排到目标位置，无提示且不重复。
        pool.move_metric("available", "displayed", "name", 2)
        self.assertEqual(pool.visible_metrics, ["price", "name"])
        pool.move_metric("available", "bar_displayed", "name", 2)
        self.assertEqual(pool.bar_visible_metrics, ["change_pct", "name"])

        # 跨侧拖动被忽略。
        pool.move_metric("displayed", "bar_displayed", "price", 0)
        pool.move_metric("bar_displayed", "displayed", "change_pct", 0)
        self.assertEqual(pool.visible_metrics, ["price", "name"])
        self.assertEqual(pool.bar_visible_metrics, ["change_pct", "name"])

        # 双击可用指标按当前 display_mode 添加或移至末尾。
        window.display_mode = "float"
        pool._toggle_metric("available", "volume")
        self.assertEqual(pool.visible_metrics, ["price", "name", "volume"])
        self.assertEqual(pool.bar_visible_metrics, ["change_pct", "name"])

        window.display_mode = "taskbar"
        pool._toggle_metric("available", "amount")
        self.assertEqual(pool.bar_visible_metrics, ["change_pct", "name", "amount"])
        self.assertEqual(pool.visible_metrics, ["price", "name", "volume"])

        window.display_mode = "both"
        pool._toggle_metric("available", "commi")
        self.assertEqual(pool.visible_metrics[-1], "commi")
        self.assertNotIn("commi", pool.bar_visible_metrics)
        pool._toggle_metric("available", "commi")
        self.assertEqual(pool.bar_visible_metrics[-1], "commi")
        # 两侧都已存在时，再双击将浮窗副本移至末尾。
        pool._toggle_metric("available", "price")
        self.assertEqual(pool.visible_metrics[-1], "price")

        # 两侧独立双行切换，并动态约束 taskbar_rows 上限为 2。
        pool.two_line_switch.click()
        self.assertEqual(window.view_options.float_lines, 2)
        self.assertEqual(window.view_options.taskbar_lines, 1)
        self.assertEqual(dialog.ui.taskbar_rows.maximum(), 4)
        pool.bar_two_line_switch.click()
        self.assertEqual(window.view_options.taskbar_lines, 2)
        self.assertEqual(dialog.ui.taskbar_rows.maximum(), 2)
        # 双行模式下双击已存在项移至末行末尾。
        window.display_mode = "float"
        pool.set_metric_rows(["name"], ["price", "volume"])
        pool._toggle_metric("available", "name")
        self.assertEqual(pool.metric_rows, ([], ["price", "volume", "name"]))
        pool.bar_two_line_switch.click()
        self.assertEqual(window.view_options.taskbar_lines, 1)
        self.assertEqual(dialog.ui.taskbar_rows.maximum(), 4)

    def test_metric_pool_controls_order_and_name_visibility(self):
        dialog, window = self._make_dialog()
        save = Mock()
        window.set_on_change(save)

        self.assertEqual(
            dialog.metric_pool.visible_metrics,
            ["name", "price", "change_pct"],
        )
        self.assertIn("name", window.visible_metrics)
        displayed_ids = [
            dialog.metric_pool.displayed_pool.item(row).data(
                Qt.ItemDataRole.UserRole
            )
            for row in range(dialog.metric_pool.displayed_pool.count())
        ]
        self.assertEqual(displayed_ids, ["name", "price", "change_pct"])

        with patch.object(window.quotes, "refresh") as refresh:
            dialog.metric_pool.move_metric(
                "available", "displayed", "kline", 0
            )

        self.assertEqual(
            window.visible_metrics,
            ["kline", "name", "price", "change_pct"],
        )
        self.assertEqual(
            dialog.metric_pool.visible_metrics,
            window.visible_metrics,
        )
        save.assert_called_once_with()
        refresh.assert_called_once_with()

        # 名称与其他指标一样可从显示池移出，从而关闭名称列
        with patch.object(window.quotes, "refresh") as refresh:
            dialog.metric_pool.move_metric(
                "displayed", "available", "name", 0
            )
        self.assertNotIn("name", window.visible_metrics)
        self.assertEqual(
            window.visible_metrics,
            ["kline", "price", "change_pct"],
        )



    def test_outside_press_clears_watchlist_and_metric_selections(self):
        watchlist = {
            "sh600519": {
                "checked": True,
                "name": "贵州茅台",
                "type": "沪",
                "market": "sh",
                "code": "600519",
            },
            "sh000001": {
                "checked": True,
                "name": "上证指数",
                "type": "指",
                "market": "sh",
                "code": "000001",
            },
        }
        dialog, _window = self._make_dialog(watchlist)
        displayed = dialog.metric_pool.displayed_pool

        dialog.watchlist_editor.list_codes.setCurrentCell(1, 1)
        displayed.setCurrentItem(displayed.item(1))
        self.qt_app.processEvents()
        self.assertEqual(dialog.watchlist_editor.list_codes.currentRow(), 1)
        self.assertTrue(dialog.watchlist_editor.btn_del.isEnabled())
        self.assertIsNotNone(displayed.currentItem())

        # 点击设置页其他区域（空白处）→ 自选列表与指标池选中全部清除
        dialog._handle_outside_press(dialog.ui.gb_background)
        self.qt_app.processEvents()

        self.assertEqual(dialog.watchlist_editor.list_codes.currentRow(), -1)
        self.assertFalse(dialog.watchlist_editor.btn_del.isEnabled())
        self.assertFalse(dialog.watchlist_editor.btn_top.isEnabled())
        self.assertIsNone(displayed.currentItem())

    def test_press_inside_pool_clears_watchlist_and_other_pool(self):
        watchlist = {
            "sh600519": {
                "checked": True,
                "name": "贵州茅台",
                "type": "沪",
                "market": "sh",
                "code": "600519",
            },
        }
        dialog, _window = self._make_dialog(watchlist)
        displayed = dialog.metric_pool.displayed_pool
        available = dialog.metric_pool.available_pool

        dialog.watchlist_editor.list_codes.setCurrentCell(0, 1)
        displayed.setCurrentItem(displayed.item(1))
        self.qt_app.processEvents()

        dialog._handle_outside_press(available.viewport())
        self.qt_app.processEvents()

        self.assertEqual(dialog.watchlist_editor.list_codes.currentRow(), -1)
        self.assertIsNone(displayed.currentItem())
        self.assertFalse(dialog.watchlist_editor.btn_del.isEnabled())

    def test_press_on_delete_or_top_button_keeps_selection(self):
        watchlist = {
            "sh600519": {
                "checked": True,
                "name": "贵州茅台",
                "type": "沪",
                "market": "sh",
                "code": "600519",
            },
            "sh000001": {
                "checked": True,
                "name": "上证指数",
                "type": "指",
                "market": "sh",
                "code": "000001",
            },
        }
        dialog, _window = self._make_dialog(watchlist)
        dialog.watchlist_editor.list_codes.setCurrentCell(1, 1)
        self.qt_app.processEvents()

        dialog._handle_outside_press(dialog.watchlist_editor.btn_del)
        dialog._handle_outside_press(dialog.watchlist_editor.btn_top)
        self.qt_app.processEvents()

        self.assertEqual(dialog.watchlist_editor.list_codes.currentRow(), 1)
        self.assertTrue(dialog.watchlist_editor.btn_del.isEnabled())

    def test_plain_metric_chip_does_not_keep_selection(self):
        dialog, _window = self._make_dialog()
        displayed = dialog.metric_pool.displayed_pool
        available = dialog.metric_pool.available_pool

        # 单击没有独立面板的指标块：不保留选中状态
        displayed.itemClicked.emit(displayed.item(1))
        self.qt_app.processEvents()
        self.assertIsNone(displayed.currentItem())

        # 双击/拖动切换显示后，普通指标同样不保留选中
        dialog.metric_pool.move_metric("available", "displayed", "kline", 0)
        self.qt_app.processEvents()
        self.assertIsNone(displayed.currentItem())
        self.assertIsNone(available.currentItem())

    def test_double_click_moves_name_metric_to_the_other_pool(self):
        dialog, window = self._make_dialog()
        displayed = dialog.metric_pool.displayed_pool
        name_item = next(
            displayed.item(row)
            for row in range(displayed.count())
            if displayed.item(row).data(Qt.ItemDataRole.UserRole) == "name"
        )

        # 单击结束后清除选中；所有指标均采用相同的双击交互。
        dialog.ui.settings_pages.setCurrentWidget(dialog.ui.data)
        dialog.show()
        self.qt_app.processEvents()
        pos = displayed.visualItemRect(name_item).center() - QPoint(8, 0)
        QTest.mouseClick(displayed.viewport(), Qt.LeftButton, pos=pos)
        self.assertIsNone(displayed.currentItem())

        # 双击文字快速移动到另一池。
        with patch.object(window.quotes, "refresh"):
            QTest.mouseDClick(displayed.viewport(), Qt.LeftButton, pos=pos)
        self.qt_app.processEvents()

        self.assertNotIn("name", window.visible_metrics)
        self.assertEqual(displayed.currentItem(), None)
