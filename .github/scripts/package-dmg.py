#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 macOS 拖拽安装式 DMG 镜像（StockWidget.app -> Applications）。"""

from __future__ import annotations

import argparse
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile


ROOT = Path(__file__).resolve().parents[2]
WINDOW_WIDTH = 600
WINDOW_HEIGHT = 380
APP_ICON_POS = (165, 175)
APPS_ICON_POS = (435, 175)


def _draw_background(path: Path, scale: int) -> None:
    from PySide6.QtCore import QPointF, QRectF, Qt
    from PySide6.QtGui import QColor, QImage, QLinearGradient, QPainter, QPainterPath, QPen, QRadialGradient

    image = QImage(WINDOW_WIDTH * scale, WINDOW_HEIGHT * scale, QImage.Format.Format_ARGB32)
    image.setDevicePixelRatio(float(scale))
    dots_per_meter = round((72 * scale) / 0.0254)
    image.setDotsPerMeterX(dots_per_meter)
    image.setDotsPerMeterY(dots_per_meter)
    image.fill(Qt.GlobalColor.white)

    painter = QPainter(image)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

    # 浅色现代渐变底板，适配 macOS 浅色与深色系统下的 Finder 图标视图。
    bg = QLinearGradient(0, 0, 0, WINDOW_HEIGHT)
    bg.setColorAt(0.0, QColor("#f8fafc"))
    bg.setColorAt(1.0, QColor("#eaeff6"))
    painter.fillRect(QRectF(0, 0, WINDOW_WIDTH, WINDOW_HEIGHT), bg)

    glow = QRadialGradient(QPointF(WINDOW_WIDTH * 0.5, 120.0), 320.0)
    glow.setColorAt(0.0, QColor(255, 255, 255, 170))
    glow.setColorAt(1.0, QColor(255, 255, 255, 0))
    painter.fillRect(QRectF(0, 0, WINDOW_WIDTH, WINDOW_HEIGHT), glow)

    # 右侧 Applications 图标区域的柔和虚线拖放引导框。
    target_rect = QRectF(APPS_ICON_POS[0] - 66.0, APPS_ICON_POS[1] - 66.0, 132.0, 132.0)
    painter.setBrush(QColor(255, 255, 255, 115))
    dash_pen = QPen(QColor(148, 163, 184, 150), 1.5, Qt.PenStyle.DashLine)
    dash_pen.setDashPattern([5.0, 4.0])
    dash_pen.setCapStyle(Qt.PenCapStyle.RoundCap)
    painter.setPen(dash_pen)
    painter.drawRoundedRect(target_rect, 26.0, 26.0)

    # 中央胶囊圆徽 + 矢量方向箭头，清晰指引从左向右拖入安装。
    cx, cy = WINDOW_WIDTH * 0.5, float(APP_ICON_POS[1])
    badge = QRectF(cx - 26.0, cy - 26.0, 52.0, 52.0)
    painter.setBrush(QColor(255, 255, 255, 225))
    painter.setPen(QPen(QColor(203, 213, 225, 210), 1.0))
    painter.drawEllipse(badge)

    arrow_pen = QPen(QColor("#2563eb"), 3.0, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap, Qt.PenJoinStyle.RoundJoin)
    painter.setPen(arrow_pen)
    painter.setBrush(Qt.BrushStyle.NoBrush)
    shaft = QPainterPath(QPointF(cx - 11.0, cy))
    shaft.lineTo(QPointF(cx + 10.0, cy))
    painter.drawPath(shaft)
    head = QPainterPath(QPointF(cx + 3.0, cy - 7.5))
    head.lineTo(QPointF(cx + 11.0, cy))
    head.lineTo(QPointF(cx + 3.0, cy + 7.5))
    painter.drawPath(head)

    painter.end()
    if not image.save(str(path), "PNG"):
        raise RuntimeError(f"Failed to save DMG background image: {path}")


def render_dmg_background(output_dir: Path) -> Path:
    """离屏渲染 @1x/@2x 拖拽背景图，在 macOS 上合并为 Retina 多分辨率 TIFF。"""
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    bg_1x = output_dir / "bg_1x.png"
    bg_2x = output_dir / "bg_2x.png"
    _draw_background(bg_1x, 1)
    _draw_background(bg_2x, 2)

    tiffutil = shutil.which("tiffutil")
    if sys.platform == "darwin" and tiffutil:
        combined = output_dir / "background.tiff"
        subprocess.run(
            [tiffutil, "-cathidpicheck", str(bg_1x), str(bg_2x), "-out", str(combined)],
            check=True,
        )
        return combined
    return bg_1x


def make_dmg_settings(
    app_bundle: Path,
    background_path: Path,
    icon_path: Path | None = None,
) -> dict:
    """生成 dmgbuild 2.x 的无 Finder 自动化布局配置字典。"""
    app_bundle = Path(app_bundle)
    settings = {
        "format": "UDZO",
        "size": None,
        "files": [str(app_bundle)],
        "symlinks": {"Applications": "/Applications"},
        "background": str(background_path),
        "window_rect": ((180, 180), (WINDOW_WIDTH, WINDOW_HEIGHT)),
        "icon_size": 104,
        "text_size": 13,
        "arrange_by": None,
        "icon_locations": {
            app_bundle.name: APP_ICON_POS,
            "Applications": APPS_ICON_POS,
        },
        "show_status_bar": False,
        "show_tab_view": False,
        "show_toolbar": False,
        "show_pathbar": False,
        "show_sidebar": False,
    }
    if icon_path is not None and Path(icon_path).is_file():
        settings["icon"] = str(icon_path)
    return settings


def build_dmg_installer(
    app_bundle: Path,
    output_dmg: Path,
    *,
    volume_name: str = "StockWidget",
    icon_path: Path | None = None,
) -> Path:
    """使用 dmgbuild 将 .app 打包为可双击挂载、拖拽安装的只读压缩 DMG。"""
    import dmgbuild

    app_bundle = Path(app_bundle).resolve()
    output_dmg = Path(output_dmg).resolve()
    if not app_bundle.is_dir():
        raise FileNotFoundError(f"App bundle not found: {app_bundle}")

    output_dmg.parent.mkdir(parents=True, exist_ok=True)
    if output_dmg.exists():
        output_dmg.unlink()

    with tempfile.TemporaryDirectory(prefix="stockwidget-dmg-") as tmp:
        background = render_dmg_background(Path(tmp))
        settings = make_dmg_settings(app_bundle, background, icon_path=icon_path)
        dmgbuild.build_dmg(str(output_dmg), volume_name, settings=settings)

    if not output_dmg.is_file():
        raise RuntimeError(f"DMG output was not created: {output_dmg}")
    return output_dmg


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build macOS drag-to-Applications DMG installer.")
    parser.add_argument("--app", required=True, help="Path to StockWidget.app bundle")
    parser.add_argument("--output", required=True, help="Destination .dmg file path")
    parser.add_argument("--volname", default="StockWidget", help="Mounted volume display name")
    default_icon = ROOT / "resources" / "icons" / "Light_Default.icns"
    parser.add_argument(
        "--icon",
        default=str(default_icon) if default_icon.is_file() else None,
        help="Optional .icns volume icon path",
    )
    args = parser.parse_args(argv)
    icon_path = Path(args.icon) if args.icon else None
    result = build_dmg_installer(
        Path(args.app),
        Path(args.output),
        volume_name=args.volname,
        icon_path=icon_path,
    )
    print(f"Created macOS DMG installer: {result}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
