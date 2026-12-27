"""迷你图类型兼容旧配置并沿用显示配置保存流程。"""

import unittest

from stockwidget.core.view_options import (
    CHART_SHORTCUT_DEFAULTS,
    DATA_DISPLAY_OPTION_KEYS,
    GENERAL_OPTION_KEYS,
    MAX_FLOAT_MATRIX_DIM,
    MAX_TASKBAR_MATRIX_COLS,
    MAX_TASKBAR_ROWS,
    MAX_TASKBAR_TWO_LINE_ROWS,
    MIN_MATRIX_DIM,
    TASKBAR_LAYOUT_KEYS,
    ViewOptions,
    matrix_slot,
)


class MiniChartOptionsTests(unittest.TestCase):
    def test_accent_preference_defaults_to_system_and_validates_custom_color(self):
        defaults = ViewOptions.from_config({})
        self.assertTrue(defaults.accent_follow_system)
        for invalid in ("red", "#xxyyzz", "#11223344", None):
            self.assertEqual(ViewOptions.from_config({"accent_color": invalid}).accent_color, defaults.accent_color)
        custom = ViewOptions.from_config({"accent_follow_system": False, "accent_color": "#ABCDEF"})
        self.assertFalse(custom.accent_follow_system)
        self.assertEqual(custom.accent_color, "#abcdef")
        self.assertEqual(ViewOptions.from_config(custom.to_config()), custom)

    def test_average_period_roundtrip_and_invalid_values_use_intraday_mean(self):
        for period in (0, 5, 10, 20, 30, 60):
            with self.subTest(period=period):
                options = ViewOptions.from_config({"average_period": period})
                self.assertEqual(options.average_period, period)
                self.assertEqual(ViewOptions.from_config(options.to_config()), options)
        for period in (None, "invalid", 7, [], -5):
            self.assertEqual(ViewOptions.from_config({"average_period": period}).average_period, 0)

    def test_mini_chart_types_round_trip_and_legacy_defaults_to_daily_candle(self):
        for kind in ("kline", "trend", "amplitude"):
            with self.subTest(kind=kind):
                options = ViewOptions.from_config({"mini_chart_type": kind, "chart_enabled": False})
                self.assertEqual(options.mini_chart_type, kind)
                self.assertEqual(ViewOptions.from_config(options.to_config()), options)
        for config in ({}, {"mini_chart_type": "unknown"}, {"mini_chart_type": None},
                       {"mini_chart_type": ["trend"]}):
            with self.subTest(config=config):
                self.assertEqual(ViewOptions.from_config(config).mini_chart_type, "kline")

    def test_chart_shortcuts_round_trip_and_handle_legacy_or_corrupt_config(self):
        defaults = ViewOptions.from_config({})
        self.assertEqual(defaults.chart_shortcuts, CHART_SHORTCUT_DEFAULTS)
        self.assertEqual(defaults.chart_shortcuts_enabled, {k: True for k in CHART_SHORTCUT_DEFAULTS})
        custom = ViewOptions.from_config({
            "chart_shortcuts": {"volume": " Ctrl+V ", "close": "", "unknown": "Z", "pin": 123},
            "chart_shortcuts_enabled": {"close": 0, "unknown": False},
        })
        self.assertEqual(custom.chart_shortcuts["volume"], "Ctrl+V")
        self.assertEqual(custom.chart_shortcuts["close"], "")
        self.assertEqual(custom.chart_shortcuts["pin"], CHART_SHORTCUT_DEFAULTS["pin"])
        self.assertNotIn("unknown", custom.chart_shortcuts)
        self.assertFalse(custom.chart_shortcuts_enabled["close"])
        self.assertTrue(custom.chart_shortcuts_enabled["volume"])
        self.assertNotIn("unknown", custom.chart_shortcuts_enabled)
        self.assertEqual(ViewOptions.from_config(custom.to_config()), custom)
        corrupt = ViewOptions.from_config({"chart_shortcuts": "bad", "chart_shortcuts_enabled": ["bad"]})
        self.assertEqual(corrupt.chart_shortcuts, CHART_SHORTCUT_DEFAULTS)
        self.assertEqual(corrupt.chart_shortcuts_enabled, {k: True for k in CHART_SHORTCUT_DEFAULTS})

    def test_chart_popup_pos_and_last_instrument_round_trip_and_validate(self):
        defaults = ViewOptions.from_config({})
        self.assertIsNone(defaults.chart_popup_pos)
        self.assertIsNone(defaults.chart_last_instrument)
        custom = ViewOptions.from_config({
            "chart_popup_pos": [-1200.4, 340.6],
            "chart_last_instrument": {"market": " SH ", "code": " 600519 "},
        })
        self.assertEqual(custom.chart_popup_pos, [-1200, 341])
        self.assertEqual(custom.chart_last_instrument, {"market": "sh", "code": "600519"})
        self.assertEqual(ViewOptions.from_config(custom.to_config()), custom)
        futures = ViewOptions.from_config({"chart_last_instrument": {"market": "", "code": "AU0"}})
        self.assertEqual(futures.chart_last_instrument, {"market": "", "code": "au0"})
        for bad_pos in ([10], [10, "20"], [True, 10], [float("nan"), 0], [999999, 0], "10,20"):
            with self.subTest(bad_pos=bad_pos):
                self.assertIsNone(ViewOptions.from_config({"chart_popup_pos": bad_pos}).chart_popup_pos)
        for bad_inst in (None, "sh600519", {}, {"market": "sh", "code": ""}):
            with self.subTest(bad_inst=bad_inst):
                self.assertIsNone(ViewOptions.from_config({"chart_last_instrument": bad_inst}).chart_last_instrument)

    def test_float_layout_matrix_dual_row_and_taskbar_migrations(self):
        defaults = ViewOptions.from_config({})
        self.assertEqual(defaults.float_layout_mode, "vertical")
        self.assertFalse(defaults.float_limit_enabled)
        self.assertEqual(defaults.float_max_items, 3)
        self.assertEqual(defaults.float_matrix_rows, 3)
        self.assertEqual(defaults.float_matrix_cols, 2)
        self.assertEqual(defaults.float_matrix_order, "row_major")
        self.assertEqual(defaults.float_metric_direction, "column")
        self.assertEqual(defaults.float_dual_row_align, "left")
        self.assertEqual(defaults.float_lines, 1)
        self.assertTrue(defaults.float_is_table_mode)
        self.assertTrue(defaults.float_allows_header)
        self.assertTrue(defaults.taskbar_drag_enable)
        self.assertFalse(defaults.taskbar_enabled)
        self.assertFalse(defaults.taskbar_sync_metrics)
        self.assertFalse(defaults.menubar_sync_metrics)
        self.assertFalse(defaults.show_dock_icon)
        self.assertEqual(defaults.float_grid_dimensions(5), (5, 1))
        self.assertTrue(ViewOptions.from_config({"taskbar_sync_metrics": True}).taskbar_sync_metrics)
        self.assertTrue(ViewOptions.from_config({"menubar_sync_metrics": True}).menubar_sync_metrics)
        dual_col = ViewOptions.from_config({"float_lines": 2, "float_metric_direction": "row"})
        self.assertTrue(dual_col.float_is_dual_column)
        dual_row = ViewOptions.from_config({"float_lines": 2, "float_metric_direction": "column"})
        self.assertFalse(dual_row.float_is_dual_column)

        # 横向+按行允许表头；矩阵、双行、同向均禁止表头
        transposed = ViewOptions.from_config({"float_layout_mode": "horizontal", "float_metric_direction": "row"})
        self.assertTrue(transposed.float_is_table_mode)
        self.assertTrue(transposed.float_allows_header)
        for bad_table in (
            {"float_layout_mode": "vertical", "float_metric_direction": "row"},
            {"float_layout_mode": "horizontal", "float_metric_direction": "column"},
            {"float_layout_mode": "matrix", "float_metric_direction": "column"},
            {"float_layout_mode": "vertical", "float_lines": 2},
        ):
            opts = ViewOptions.from_config(bad_table)
            self.assertFalse(opts.float_is_table_mode)
            self.assertFalse(opts.float_allows_header)

        # v2.2 旧分栏与任务栏开关迁移
        migrated = ViewOptions.from_config({
            "float_split_enabled": True,
            "float_max_rows": 4,
            "float_paging_enabled": True,
            "display_mode": "float",
            "taskbar_enabled": True,
        })
        self.assertEqual(migrated.float_layout_mode, "matrix")
        self.assertEqual(migrated.float_matrix_cols, 2)
        self.assertEqual(migrated.float_matrix_rows, 4)
        self.assertEqual(migrated.float_matrix_order, "col_major")
        self.assertEqual(migrated.float_max_items, 4)
        self.assertTrue(migrated.float_limit_enabled)
        self.assertFalse(migrated.taskbar_enabled)
        self.assertTrue(migrated.taskbar_drag_enable)

        # 矩阵索引映射
        self.assertEqual([matrix_slot(i, 2, 3, "row_major") for i in range(6)],
                         [(0, 0), (0, 1), (0, 2), (1, 0), (1, 1), (1, 2)])
        self.assertEqual([matrix_slot(i, 2, 3, "col_major") for i in range(6)],
                         [(0, 0), (1, 0), (0, 1), (1, 1), (0, 2), (1, 2)])

        # 同步双行时三端共享上下行，且任务栏最多显示 2 行个股
        synced = ViewOptions.from_config({
            "float_lines": 2,
            "float_top_metrics": ["name"],
            "float_bottom_metrics": ["price", "change_pct"],
            "taskbar_rows": 4,
            "taskbar_sync_metrics": True,
            "menubar_sync_metrics": True,
        })
        self.assertEqual(synced.effective_taskbar_lines, 2)
        self.assertEqual(synced.effective_menubar_lines, 2)
        self.assertEqual(synced.effective_taskbar_rows, MAX_TASKBAR_TWO_LINE_ROWS)
        self.assertEqual(synced.taskbar_metric_rows(["name"]), (["name"], ["price", "change_pct"]))
        self.assertEqual(synced.menubar_metric_rows(["name"]), (["name"], ["price", "change_pct"]))

        # 关闭同步后各自独立
        indep = ViewOptions.from_config({
            "float_lines": 2,
            "float_top_metrics": ["name"],
            "float_bottom_metrics": ["price"],
            "taskbar_rows": 4,
            "taskbar_sync_metrics": False,
            "taskbar_lines": 1,
            "taskbar_metrics": ["name", "change_pct"],
            "menubar_sync_metrics": False,
            "menubar_lines": 2,
            "menubar_top_metrics": ["name"],
            "menubar_bottom_metrics": ["change_pct", "volume"],
        })
        self.assertEqual(indep.effective_taskbar_lines, 1)
        self.assertEqual(indep.effective_taskbar_rows, 4)
        self.assertEqual(indep.taskbar_metric_rows(["name"]), (["name", "change_pct"], []))
        self.assertEqual(indep.effective_menubar_lines, 2)
        self.assertEqual(indep.menubar_metric_rows(["name"]), (["name"], ["change_pct", "volume"]))

    def test_taskbar_layout_modes_and_four_line_text_budget(self):
        self.assertIn("taskbar_drag_enable", GENERAL_OPTION_KEYS)
        self.assertNotIn("taskbar_drag_enable", DATA_DISPLAY_OPTION_KEYS)
        for key in TASKBAR_LAYOUT_KEYS:
            self.assertIn(key, DATA_DISPLAY_OPTION_KEYS)

        defaults = ViewOptions.from_config({})
        self.assertEqual(defaults.taskbar_layout_mode, "vertical")
        self.assertEqual(defaults.taskbar_metric_direction, "column")
        self.assertEqual(defaults.taskbar_rows, 3)
        self.assertEqual(defaults.taskbar_max_items, 3)
        self.assertEqual(defaults.taskbar_matrix_rows, 2)
        self.assertEqual(defaults.taskbar_matrix_cols, 2)
        self.assertEqual(defaults.taskbar_matrix_order, "row_major")
        self.assertEqual(defaults.taskbar_grid_dimensions, (3, 1))
        self.assertEqual(defaults.taskbar_page_capacity, 3)
        self.assertIsNone(defaults.taskbar_vertical_metric_limit)

        # 配置校验与往返（浮窗与任务栏共用指标排列方向；矩阵最小 2×2，浮窗最多 10×10，任务栏最多 4×10 / 2×10）
        custom = ViewOptions.from_config({
            "taskbar_layout_mode": "matrix",
            "float_metric_direction": "row",
            "taskbar_rows": 4,
            "taskbar_max_items": 12,
            "float_matrix_rows": 8,
            "float_matrix_cols": 9,
            "taskbar_matrix_rows": 4,
            "taskbar_matrix_cols": 6,
            "taskbar_matrix_order": "col_major",
        })
        self.assertEqual(custom.taskbar_metric_direction, "row")
        self.assertEqual(ViewOptions.from_config(custom.to_config()), custom)
        # 仅提供旧 taskbar_metric_direction 时兼容迁移至共用方向
        migrated_dir = ViewOptions.from_config({"taskbar_metric_direction": "row"})
        self.assertEqual((migrated_dir.float_metric_direction, migrated_dir.taskbar_metric_direction), ("row", "row"))
        # 两者冲突时以 float_metric_direction 为准保持一致
        unified_dir = ViewOptions.from_config({"float_metric_direction": "column", "taskbar_metric_direction": "row"})
        self.assertEqual((unified_dir.float_metric_direction, unified_dir.taskbar_metric_direction), ("column", "column"))

        clamped = ViewOptions.from_config({
            "taskbar_layout_mode": "invalid",
            "float_metric_direction": "invalid",
            "taskbar_matrix_order": "invalid",
            "taskbar_max_items": 99,
            "float_matrix_rows": 99,
            "float_matrix_cols": 1,
            "taskbar_matrix_rows": 99,
            "taskbar_matrix_cols": 99,
        })
        self.assertEqual(clamped.taskbar_layout_mode, "vertical")
        self.assertEqual(clamped.float_metric_direction, "column")
        self.assertEqual(clamped.taskbar_metric_direction, "column")
        self.assertEqual(clamped.taskbar_matrix_order, "row_major")
        self.assertEqual(clamped.taskbar_max_items, 20)
        self.assertEqual(clamped.float_matrix_rows, MAX_FLOAT_MATRIX_DIM)
        self.assertEqual(clamped.float_matrix_cols, MIN_MATRIX_DIM)
        self.assertEqual(clamped.taskbar_matrix_rows, MAX_TASKBAR_ROWS)
        self.assertEqual(clamped.taskbar_matrix_cols, MAX_TASKBAR_MATRIX_COLS)
        clamped_low = ViewOptions.from_config({"taskbar_matrix_rows": 1, "taskbar_matrix_cols": 1})
        self.assertEqual((clamped_low.taskbar_matrix_rows, clamped_low.taskbar_matrix_cols), (MIN_MATRIX_DIM, MIN_MATRIX_DIM))

        # 横向排列：单列最多 4 个指标，双列最多 8 个指标（各列最多 4 个），个股数支持 1..20 不折半
        six = ["name", "price", "change_pct", "change", "volume", "amount"]
        horiz_single = ViewOptions.from_config({
            "taskbar_layout_mode": "horizontal",
            "float_metric_direction": "row",
            "taskbar_max_items": 8,
            "taskbar_lines": 1,
            "taskbar_metrics": six,
        })
        self.assertEqual(horiz_single.taskbar_grid_dimensions, (1, 8))
        self.assertEqual(horiz_single.taskbar_page_capacity, 8)
        self.assertEqual(horiz_single.taskbar_vertical_metric_limit, 4)
        self.assertEqual(horiz_single.taskbar_render_metric_rows(six, []), (six[:4], []))
        self.assertEqual(horiz_single.taskbar_visual_text_lines(six, []), 4)
        self.assertEqual(horiz_single.taskbar_visual_text_lines(["name", "price"], []), 2)
        self.assertEqual(horiz_single.taskbar_metric_limit_state(["name"]), (4, True, True))

        horiz_dual = ViewOptions.from_config({
            "taskbar_layout_mode": "horizontal",
            "float_metric_direction": "row",
            "taskbar_max_items": 5,
            "taskbar_lines": 2,
            "taskbar_top_metrics": six[:4],
            "taskbar_bottom_metrics": six[4:],
        })
        self.assertTrue(horiz_dual.taskbar_is_dual_column)
        self.assertEqual(horiz_dual.taskbar_vertical_metric_limit, 4)
        top_cut, bot_cut = horiz_dual.taskbar_render_metric_rows(six, six)
        self.assertEqual((len(top_cut), len(bot_cut)), (4, 4))
        self.assertEqual(horiz_dual.taskbar_visual_text_lines(six, six), 4)
        self.assertEqual(horiz_dual.taskbar_metric_limit_state(["name"]), (4, True, False))

        # 纵向排列 + 纵向指标：最多 2 行，1 行最多 4/8 个指标，2 行最多 2/4 个指标
        vert_one = ViewOptions.from_config({
            "taskbar_layout_mode": "vertical",
            "float_metric_direction": "row",
            "taskbar_rows": 1,
            "taskbar_lines": 1,
            "taskbar_metrics": six[:3],
        })
        self.assertEqual(vert_one.taskbar_max_stock_rows, MAX_TASKBAR_TWO_LINE_ROWS)
        self.assertEqual(vert_one.taskbar_grid_dimensions, (1, 1))
        self.assertEqual(vert_one.taskbar_vertical_metric_limit, 4)
        self.assertEqual(vert_one.taskbar_metric_limit_state(["name"]), (4, False, False))

        vert_two = ViewOptions.from_config({
            "taskbar_layout_mode": "vertical",
            "float_metric_direction": "row",
            "taskbar_rows": 4,
            "taskbar_lines": 1,
            "taskbar_metrics": six[:3],
        })
        self.assertEqual(vert_two.effective_taskbar_rows, MAX_TASKBAR_TWO_LINE_ROWS)
        self.assertEqual(vert_two.taskbar_vertical_metric_limit, 2)
        self.assertEqual(vert_two.taskbar_metric_limit_state(["name"]), (2, True, True))

        # 矩阵参考纵向限制：双行横向指标或纵向指标最多 2 行 × 10 列
        mat_dual_row = ViewOptions.from_config({
            "taskbar_layout_mode": "matrix",
            "float_metric_direction": "column",
            "taskbar_lines": 2,
            "taskbar_matrix_rows": 4,
            "taskbar_matrix_cols": 10,
        })
        self.assertEqual(mat_dual_row.taskbar_max_stock_rows, MAX_TASKBAR_TWO_LINE_ROWS)
        self.assertEqual(mat_dual_row.taskbar_grid_dimensions, (2, 10))
        self.assertEqual(mat_dual_row.taskbar_page_capacity, 20)
        self.assertEqual(mat_dual_row.taskbar_visual_text_lines(["name"], ["price", "change_pct"]), 4)
        self.assertEqual(mat_dual_row.taskbar_metric_limit_state(["name"]), (None, False, False))

        mat_vert_metrics = ViewOptions.from_config({
            "taskbar_layout_mode": "matrix",
            "float_metric_direction": "row",
            "taskbar_lines": 2,
            "taskbar_matrix_rows": 4,
            "taskbar_matrix_cols": 3,
        })
        self.assertEqual(mat_vert_metrics.taskbar_max_stock_rows, MAX_TASKBAR_TWO_LINE_ROWS)
        self.assertEqual(mat_vert_metrics.taskbar_grid_dimensions, (2, 3))
        self.assertEqual(mat_vert_metrics.taskbar_vertical_metric_limit, 2)
        self.assertEqual(mat_vert_metrics.taskbar_render_metric_rows(six, six), (six[:2], six[:2]))
        self.assertEqual(mat_vert_metrics.taskbar_visual_text_lines(six, six), 4)

        # 所有排列 × 方向 × 行/列组合的视觉文字行数均不超过 4
        for mode in ("vertical", "horizontal", "matrix"):
            for direction in ("column", "row"):
                for lines in (1, 2):
                    for rows in (1, 2, 3, 4):
                        opts = ViewOptions.from_config({
                            "taskbar_layout_mode": mode,
                            "float_metric_direction": direction,
                            "taskbar_lines": lines,
                            "taskbar_rows": rows,
                            "taskbar_matrix_rows": rows,
                            "taskbar_matrix_cols": 3,
                            "taskbar_max_items": 4,
                        })
                        self.assertLessEqual(opts.taskbar_visual_text_lines(six, six), MAX_TASKBAR_ROWS)
