"""主浮窗多方向排布、矩阵行列优先排序、双行对齐、转置表头与设置控件往返。"""

from unittest.mock import patch

from PySide6.QtCore import Qt
from PySide6.QtGui import QPainter
from PySide6.QtTest import QTest

from stockwidget.ui.floating.presenter import QuotePresenter
from tests.support import SettingsTestCase


class FloatLayoutTests(SettingsTestCase):
    def _populate(self, window, count=5):
        codes = {
            f"sh60000{i}": {"code": f"60000{i}", "market": "sh", "type": "沪", "name": f"股{i}"}
            for i in range(count)
        }
        window.codes_list = codes
        window.watchlist = {key: {**value, "checked": True} for key, value in codes.items()}
        window.quotes._last_keys = list(codes)
        window.quotes._last_full_rows = [
            {"名称": f"股{i}", "现价": f"{(i + 1) * 10:.2f}", "涨幅": f"+{i + 1}.00%"}
            for i in range(count)
        ]
        window.quotes._last_color_roles = [
            {"名称": "text", "现价": "up", "涨幅": "up"} for _ in range(count)
        ]
        window.quotes._last_sort_values = [
            {"现价": (i + 1) * 10.0, "涨幅": float(i + 1)} for i in range(count)
        ]
        window._clear_message()
        window.quotes.reproject()

    def test_orthogonal_table_modes_headers_sorting_and_compact_pager(self):
        dialog, window = self._make_dialog(
            visible_metrics=["name", "price", "change_pct"],
            header_visible=True,
            grid_visible=True,
        )
        self._populate(window, 5)
        window.show()
        self.qt_app.processEvents()

        # 纵向 + 按列 -> 标准表格 + 横向表头
        self.assertTrue(window.view_options.float_is_table_mode)
        self.assertFalse(window.table.isHidden())
        self.assertTrue(window.card_view.isHidden())
        self.assertFalse(window.table.horizontalHeader().isHidden())
        self.assertTrue(window.table.verticalHeader().isHidden())
        self.assertTrue(dialog.ui.cb_head.isEnabled())

        # 横向 + 按行 -> 转置表格 + 纵向表头 + 紧凑横向分页器
        window.set_view_options(
            float_layout_mode="horizontal",
            float_metric_direction="row",
            float_limit_enabled=True,
            float_max_items=3,
            float_page_mode="manual",
        )
        self.qt_app.processEvents()
        self.assertTrue(window.view_options.float_is_table_mode)
        self.assertTrue(window.model.transposed)
        self.assertTrue(window.table.horizontalHeader().isHidden())
        self.assertFalse(window.table.verticalHeader().isHidden())
        self.assertEqual(window.model.rowCount(), 3)
        self.assertEqual(window.model.columnCount(), 3)
        self.assertEqual(window.model.index(0, 0).data(Qt.TextAlignmentRole), Qt.AlignCenter)
        self.assertEqual(window.model.index(1, 0).data(Qt.TextAlignmentRole), Qt.AlignCenter)
        self.assertEqual(window.pager.orientation, Qt.Horizontal)
        self.assertTrue(dialog.ui.cb_head.isEnabled())

        # 单击转置纵向表头排序
        window.quotes.header_clicked(1)  # 现价
        self.assertEqual(window.quotes.sort_header, "现价")
        self.assertEqual(window.model.index(0, 0).data(), "股4")

    def test_same_direction_matrix_and_dual_row_modes_use_card_view_and_disable_header(self):
        dialog, window = self._make_dialog(
            visible_metrics=["name", "price", "change_pct"],
            header_visible=True,
            grid_visible=True,
        )
        self._populate(window, 5)
        window.show()

        for layout_mode, metric_dir in (("horizontal", "column"), ("vertical", "row")):
            with self.subTest(layout_mode=layout_mode, metric_dir=metric_dir):
                window.set_view_options(float_layout_mode=layout_mode, float_metric_direction=metric_dir)
                self.qt_app.processEvents()
                self.assertFalse(window.view_options.float_allows_header)
                self.assertFalse(dialog.ui.cb_head.isEnabled())
                self.assertTrue(window.table.isHidden())
                self.assertFalse(window.card_view.isHidden())
                self.assertFalse(window.card_view.grab().isNull())

        # 矩阵行优先 / 列优先及排序后点击命中
        for order, expected_second_slot in (("row_major", (0, 1)), ("col_major", (1, 0))):
            with self.subTest(order=order):
                window.set_view_options(
                    float_layout_mode="matrix",
                    float_metric_direction="column",
                    float_matrix_rows=2,
                    float_matrix_cols=3,
                    float_matrix_order=order,
                )
                window.quotes.set_sort("现价", Qt.DescendingOrder)
                self.qt_app.processEvents()
                self.assertFalse(window.card_view.isHidden())
                # 确认每个卡片槽位均生成可命中的区域，且顺序符合 row_major / col_major
                hits = {idx: rect for rect, idx in window.card_view._hit_regions}
                self.assertEqual(len(hits), 5)
                rect0, rect1 = hits[0], hits[1]
                if expected_second_slot == (0, 1):
                    self.assertGreater(rect1.left(), rect0.left())
                    self.assertEqual(rect1.top(), rect0.top())
                else:
                    self.assertEqual(rect1.left(), rect0.left())
                    self.assertGreater(rect1.top(), rect0.top())
                self.assertEqual(window.card_view.stock_index_at(rect1.center()), 1)
                self.assertEqual(window.quotes.instrument_at("float", 1)["code"], "600003")

        # 双行模式禁用表头并显示说明文字；指标排列方向“横向”=双行、“纵向”=双列；双行对齐始终可编辑
        self.assertEqual(dialog.ui.cb_head_description.text(), "指标双行显示或矩阵布局时不支持表头显示")
        self.assertEqual(dialog.ui.float_metric_dir_row_title.text(), "指标排列方向")
        self.assertEqual(dialog.ui.rb_metric_col.text(), "横向")
        self.assertEqual(dialog.ui.rb_metric_row.text(), "纵向")
        self.assertTrue(dialog.ui.float_dual_align_row.isEnabled())

        window.set_view_options(float_lines=2, float_layout_mode="vertical", float_metric_direction="column")
        self.qt_app.processEvents()
        self.assertFalse(dialog.ui.cb_head.isEnabled())
        self.assertTrue(dialog.ui.float_metric_dir_row.isEnabled())
        self.assertTrue(dialog.ui.rb_metric_col.isChecked())
        self.assertEqual(dialog.ui.float_dual_align_row_title.text(), "双行对齐")
        self.assertEqual(dialog.ui.rb_dual_align_left.text(), "左对齐")
        self.assertEqual(dialog.ui.rb_dual_align_right.text(), "右对齐")
        self.assertTrue(dialog.ui.float_dual_align_row.isEnabled())
        self.assertFalse(window.card_view.isHidden())
        for align in ("left", "center", "right"):
            window.set_view_options(float_dual_row_align=align)
            self.qt_app.processEvents()
            self.assertFalse(window.card_view.grab().isNull())

        # 切到「纵向」进入双列显示，对齐切换为顶部/居中/底部，且单行切回后也保持指标排列方向一致
        dialog.ui.rb_metric_row.click()
        self.qt_app.processEvents()
        self.assertEqual(window.view_options.float_metric_direction, "row")
        self.assertTrue(window.view_options.float_is_dual_column)
        self.assertEqual(dialog.ui.float_dual_align_row_title.text(), "双列对齐")
        self.assertEqual(dialog.ui.rb_dual_align_left.text(), "顶部对齐")
        self.assertEqual(dialog.ui.rb_dual_align_center.text(), "居中")
        self.assertEqual(dialog.ui.rb_dual_align_right.text(), "底部对齐")
        self.assertEqual(dialog.metric_pool.ui.float_two_line_label.text(), "双列")
        for align in ("left", "center", "right"):
            window.set_view_options(float_dual_row_align=align)
            self.qt_app.processEvents()
            self.assertFalse(window.card_view.grab().isNull())
        self.assertEqual(window.card_view._dual_direction, "column")
        # 切回单行后双行对齐依然保持可编辑
        window.set_view_options(float_lines=1)
        self.qt_app.processEvents()
        self.assertTrue(dialog.ui.float_dual_align_row.isEnabled())

        # 统一列间距会同时增加表格与卡片宽度
        base_card_w = window.card_view.sizeHint().width()
        window.set_view_options(menubar_item_spacing=16)
        self.qt_app.processEvents()
        self.assertGreater(window.card_view.sizeHint().width(), base_card_w)
        window.set_view_options(float_lines=1, float_layout_mode="vertical", float_metric_direction="column", menubar_item_spacing=4)
        self.qt_app.processEvents()
        base_table_w = window.table.width()
        window.set_view_options(menubar_item_spacing=16)
        self.qt_app.processEvents()
        self.assertGreater(window.table.width(), base_table_w)

    def test_empty_watchlist_hides_table_and_card_view_without_blank_slots(self):
        _, window = self._make_dialog(
            visible_metrics=["name", "price"],
            float_limit_enabled=True,
            float_max_items=5,
            float_layout_mode="vertical",
        )
        window.quotes.accept_result((True, {}, None))
        self.assertEqual(window.model.rowCount(), 0)
        self.assertTrue(window.card_view.isHidden())
        window.set_view_options(float_layout_mode="matrix", float_matrix_rows=4, float_matrix_cols=3)
        window.quotes.accept_result((True, {}, None))
        self.assertTrue(window.card_view.isHidden())

    def test_layout_spinboxes_round_trip_and_macos_dock_reopen_hook_respects_preference(self):
        with patch("sys.platform", "darwin"):
            dialog, window = self._make_dialog(show_dock_icon=False)
            ui = dialog.ui
            ui.cb_float_limit_enabled.setChecked(True)
            ui.sb_float_max_items.setValue(7)
            self.assertEqual(window.view_options.float_max_items, 7)
            ui.rb_layout_matrix.setChecked(True)
            ui.sb_float_matrix_rows.setValue(5)
            ui.sb_float_matrix_cols.setValue(4)
            self.assertEqual((window.view_options.float_matrix_rows, window.view_options.float_matrix_cols), (5, 4))

            with patch("stockwidget.app.sync_macos_dock_icon") as sync_dock:
                dialog.ui.cb_show_dock_icon.click()
                self.assertTrue(window.view_options.show_dock_icon)
                # 通过 FloatLabel 的配置同步路径验证 show_dock_icon 写入配置
                self.assertTrue(window.current_config()["show_dock_icon"])
                self.assertFalse(sync_dock.called)

    def test_vertical_metric_direction_centers_all_metrics_in_card_view(self):
        _, window = self._make_dialog(visible_metrics=["name", "price", "change_pct"])
        self._populate(window, 2)
        for lines in (1, 2):
            with self.subTest(lines=lines):
                window.set_view_options(float_layout_mode="vertical", float_metric_direction="row", float_lines=lines)
                self.qt_app.processEvents()
                aligns = []

                class Recorder(QPainter):
                    def drawText(self, *args):
                        if len(args) == 3 and isinstance(args[1], int):
                            aligns.append(args[1])
                        return super().drawText(*args)

                with patch("stockwidget.ui.controls.quote_cards.QPainter", Recorder):
                    window.card_view.grab()
                self.assertTrue(aligns)
                self.assertTrue(all(bool(flag & Qt.AlignHCenter) for flag in aligns))
