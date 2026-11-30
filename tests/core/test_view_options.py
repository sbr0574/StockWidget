"""迷你图类型兼容旧配置并沿用显示配置保存流程。"""

import unittest

from stockwidget.core.view_options import CHART_SHORTCUT_DEFAULTS, ViewOptions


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
