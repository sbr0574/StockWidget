"""系统调色板、设置页样式与颜色预览图标，供自绘控件共用。"""

from PySide6.QtCore import QByteArray, QEvent, QObject, QPointF, QRect, QRectF, QSize, Qt
from PySide6.QtGui import (
    QColor, QFont, QFontMetrics, QGuiApplication, QIcon,
    QPainter, QPainterPath, QPalette, QPen, QPixmap,
)
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QAbstractSpinBox, QApplication, QCheckBox, QComboBox, QFontComboBox, QFrame,
    QGridLayout, QGroupBox, QKeySequenceEdit, QLineEdit,
    QProxyStyle, QPushButton, QRadioButton, QSlider, QStyle, QStyledItemDelegate, QStyleOptionSlider, QWidget,
)

from stockwidget.platform.capabilities import is_cocoa, macos_liquid_glass_supported
from stockwidget.platform.window import apply_background_blur
from stockwidget.ui.controls.settings_widgets import FilledCheckBox, PillToggleButton, ToggleSwitch


def accent_color() -> QColor:
    palette = QApplication.palette()
    return palette.color(QPalette.ColorGroup.Active, QPalette.ColorRole.Accent)


def is_dark_theme() -> bool:
    scheme = QGuiApplication.styleHints().colorScheme()
    if scheme != Qt.ColorScheme.Unknown:
        return scheme == Qt.ColorScheme.Dark
    app = QApplication.instance()
    theme = getattr(app, "theme", None)
    palette = theme.system_palette if theme and theme.mode != "system" else app.palette()
    return palette.color(QPalette.ColorRole.Window).lightness() < 128


def theme_palette(dark: bool, base: QPalette) -> QPalette:
    palette = QPalette(base)
    colors = ("#222222", "#eeeeee", "#292929", "#303030") if dark else ("#f4f4f4", "#202020", "#ffffff", "#eeeeee")
    for role, color in ((QPalette.Window, colors[0]), (QPalette.WindowText, colors[1]),
                        (QPalette.Base, colors[2]), (QPalette.Text, colors[1]),
                        (QPalette.Button, colors[3]), (QPalette.ButtonText, colors[1]),
                        (QPalette.ToolTipBase, colors[2]), (QPalette.ToolTipText, colors[1])):
        palette.setColor(role, QColor(color))
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        palette.setColor(QPalette.Disabled, role, QColor("#888888"))
    palette.setColor(QPalette.Mid, QColor("#3c4049" if dark else "#dfe3ea"))
    palette.setColor(QPalette.PlaceholderText, QColor("#aaaaaa" if dark else "#707070"))
    return palette


class ApplicationTheme(QObject):
    """Keep an explicit application theme separate from the system taskbar theme."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.system_palette = QPalette(app.palette())
        self.mode = "system"
        self.custom_accent = None
        self._applying = False
        app.paletteChanged.connect(self._system_palette_changed)
        QGuiApplication.styleHints().colorSchemeChanged.connect(self._system_scheme_changed)

    def set_mode(self, mode, *, accent=None):
        if (mode, accent) != (self.mode, self.custom_accent):
            self.mode, self.custom_accent = mode, accent
            self._apply()

    def _system_palette_changed(self, palette):
        if not self._applying:
            self.system_palette = QPalette(palette)
            if self.mode != "system" or self.custom_accent is not None:
                self._apply()

    def _system_scheme_changed(self, *_args):
        self._applying = True
        try:
            self.app.setPalette(QPalette())
            self.system_palette = QPalette(self.app.palette())
        finally:
            self._applying = False
        self._apply()

    def _apply(self, *_args):
        if self._applying:
            return
        self._applying = True
        try:
            palette = (QPalette(self.system_palette) if self.mode == "system"
                       else theme_palette(self.mode == "dark", self.system_palette))
            if self.custom_accent is not None:
                accent = QColor(self.custom_accent)
                palette.setColor(QPalette.Accent, accent)
                palette.setColor(QPalette.Highlight, accent)
                palette.setColor(QPalette.HighlightedText, contrast_text(accent))
            self.app.setPalette(palette)
        finally:
            self._applying = False


def contrast_text(color: QColor) -> QColor:
    rgb = (v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4 for v in color.getRgbF()[:3])
    luminance = sum(v * weight for v, weight in zip(rgb, (0.2126, 0.7152, 0.0722)))
    return QColor(Qt.black if luminance > 0.179 else Qt.white)


def accent_rgba(alpha: float) -> str:
    color = accent_color()
    return f"rgba({color.red()}, {color.green()}, {color.blue()}, {alpha:.2f})"


COLOR_SWATCH_SIZE = 12
LINUX_FONT_RULES = """
QWidget { font-size: 12px; }
"""

_SETTINGS_ICON_PATHS = (
    'M8 5h11M8 12h11M8 19h11M4 5h.1M4 12h.1M4 19h.1',
    'M4 19V5m0 14h16M8 15l4-5 4 2 4-6',
    'M3 4h18v16H3zM3 8h18M7 16l9-5m-5 0h5v5',
    'M4 6h16M4 12h16M4 18h16M8 3v6m8 0v6m-7 0v6',
    'M4 5h16v14H4zM7 9h.1m4 0h.1m4 0h.1M7 12h.1m4 0h.1m4 0h.1M8 16h8',
    'M12 3a9 9 0 1 0 0 18 9 9 0 1 0 0-18M12 11v6m0-10h.1',
)


def settings_navigation_icon(index: int, device_pixel_ratio: float = 1.0, palette=None) -> QIcon:
    """Render the sidebar's line icons with the settings text color."""
    path = _SETTINGS_ICON_PATHS[index]
    icon = _line_icon(path, 20, device_pixel_ratio, palette)
    selected = QPalette(palette or QApplication.palette())
    selected.setColor(QPalette.WindowText, contrast_text(accent_color()))
    pixmap = _line_icon(path, 20, device_pixel_ratio, selected).pixmap(QSize(20, 20), device_pixel_ratio)
    icon.addPixmap(pixmap, QIcon.Selected)
    return icon


def navigation_arrow_icon(direction: int, device_pixel_ratio: float = 1.0, palette=None) -> QIcon:
    path = 'M15 6l-6 6 6 6' if direction < 0 else 'M9 6l6 6-6 6'
    return _line_icon(path, 14, device_pixel_ratio, palette)


def candle_reset_icon(device_pixel_ratio: float = 1.0, palette=None) -> QIcon:
    return _line_icon('M4 10a8.3 8.3 0 1 1 1.2 6.8M4 4.5V10h5.5', 16, device_pixel_ratio, palette)


def details_icon(device_pixel_ratio: float = 1.0, palette=None) -> QIcon:
    return _line_icon('M4 5h16v14H4zM4 10h16M12 10v9', 14, device_pixel_ratio, palette)


def pin_icon(device_pixel_ratio: float = 1.0, palette=None) -> QIcon:
    return _line_icon('M8 3h8M9 3v6l-3 3v2h12v-2l-3-3V3M12 14v7', 14, device_pixel_ratio, palette)


def market_overview_icon(device_pixel_ratio: float = 1.0, palette=None) -> QIcon:
    return _line_icon('M4 4h6v6H4zM14 4h6v6h-6zM4 14h6v6H4zM14 14h6v6h-6z', 14, device_pixel_ratio, palette)


def volume_icon(device_pixel_ratio: float = 1.0, palette=None) -> QIcon:
    return _line_icon('M4 20h16M5.5 13h3v7h-3zM10.5 6h3v14h-3zM15.5 10h3v10h-3z', 14, device_pixel_ratio, palette)


def order_book_icon(device_pixel_ratio: float = 1.0, palette=None) -> QIcon:
    return _line_icon('M4 6h16M4 10h11M4 14h14M4 18h8', 14, device_pixel_ratio, palette)


def _line_icon(path, size, device_pixel_ratio, palette):
    base = (palette or QApplication.palette()).color(QPalette.ColorRole.WindowText)
    ratio = max(1.0, float(device_pixel_ratio))
    pixel_size = round(size * ratio)

    def render(opacity: float) -> QPixmap:
        svg = (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">'
               f'<path d="{path}" fill="none" stroke="{base.name()}" '
               f'stroke-opacity="{opacity:.3f}" '
               'stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>')
        pixmap = QPixmap(pixel_size, pixel_size)
        pixmap.setDevicePixelRatio(ratio)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        QSvgRenderer(QByteArray(svg.encode())).render(painter, QRectF(0, 0, size, size))
        painter.end()
        return pixmap

    normal = render(base.alphaF())
    disabled = render(base.alphaF() * 0.35)
    icon = QIcon()
    icon.addPixmap(normal, QIcon.Mode.Normal, QIcon.State.Off)
    icon.addPixmap(normal, QIcon.Mode.Normal, QIcon.State.On)
    icon.addPixmap(disabled, QIcon.Mode.Disabled, QIcon.State.Off)
    icon.addPixmap(disabled, QIcon.Mode.Disabled, QIcon.State.On)
    return icon


def history_warning_icon(device_pixel_ratio: float) -> QIcon:
    size = max(16, round(16 * device_pixel_ratio))
    pixmap = QPixmap(size, size)
    pixmap.setDevicePixelRatio(size / 16)
    pixmap.fill(Qt.transparent)
    with QPainter(pixmap) as painter:
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(QColor("#c58a08"), .7))
        painter.setBrush(QColor("#ffce36"))
        painter.drawEllipse(QRectF(1, 1, 14, 14))
        ink = QColor("#382800")
        painter.setPen(QPen(ink, 1.8, Qt.SolidLine, Qt.RoundCap))
        painter.drawLine(QPointF(8, 4.3), QPointF(8, 8.6))
        painter.setPen(Qt.NoPen)
        painter.setBrush(ink)
        painter.drawEllipse(QPointF(8, 11.5), 1.05, 1.05)
    return QIcon(pixmap)


def color_swatch_icon(color: QColor, device_pixel_ratio: float = 1.0) -> QIcon:
    """按屏幕像素比绘制无描边圆形色标，避免高 DPI 缩放发糊。"""
    ratio = max(1.0, float(device_pixel_ratio))
    pixel_size = max(COLOR_SWATCH_SIZE, round(COLOR_SWATCH_SIZE * ratio))
    ratio = pixel_size / COLOR_SWATCH_SIZE
    pixmap = QPixmap(pixel_size, pixel_size)
    pixmap.setDevicePixelRatio(ratio)
    pixmap.fill(Qt.GlobalColor.transparent)

    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(color)
    painter.drawEllipse(1, 1, COLOR_SWATCH_SIZE - 2, COLOR_SWATCH_SIZE - 2)
    painter.end()

    icon = QIcon()
    icon.addPixmap(pixmap, QIcon.Mode.Normal, QIcon.State.Off)
    icon.addPixmap(pixmap, QIcon.Mode.Disabled, QIcon.State.Off)
    return icon


def set_color_button(button, color: QColor, title: str):
    name = color.name(QColor.NameFormat.HexRgb).upper()
    button.setText("  " + name)
    button.setToolTip(f"{title}: {name}")
    button.setAccessibleName(f"{title}: {name}")
    button.setIcon(color_swatch_icon(QColor(name), button.devicePixelRatioF()))


def build_settings_stylesheet(dark: bool, *, linux_fonts: bool = False, palette: QPalette | None = None) -> str:
    """按系统深浅色生成设置窗口样式表。"""
    font_rules = LINUX_FONT_RULES if linux_fonts else ""
    foreground = (palette or QApplication.palette()).color(QPalette.WindowText).name()
    page_bg = "#232325" if dark else "#ffffff"
    sidebar_bg = "#2d2d30" if dark else "#efeff1"
    nav_hover = "rgba(255, 255, 255, 0.08)" if dark else "rgba(0, 0, 0, 0.05)"
    nav_selected = accent_color().name()
    selected_text = contrast_text(accent_color()).name()
    scrollbar = "rgba(255, 255, 255, 0.30)" if dark else "rgba(0, 0, 0, 0.25)"
    description = "rgba(255, 255, 255, 0.55)" if dark else "rgba(0, 0, 0, 0.52)"
    slider_track = "rgba(255, 255, 255, 0.20)" if dark else "rgba(0, 0, 0, 0.18)"
    slider_disabled = "rgba(255, 255, 255, 0.28)" if dark else "rgba(0, 0, 0, 0.24)"
    field_bg = "rgba(255, 255, 255, 0.09)" if dark else "rgba(0, 0, 0, 0.055)"
    field_border = "rgba(255, 255, 255, 0.05)" if dark else "transparent"
    field_focus = accent_color().name()
    surface_border = "rgba(255, 255, 255, 0.12)" if dark else "rgba(0, 0, 0, 0.12)"
    # QSS 绘制圆角边框时会分段叠加半透明描边并在衔接处留下深色接缝，圆角容器改用不透明预混边框色。
    surface_border_solid = "#454548" if dark else "#e0e0e0"
    list_bg = "rgba(255, 255, 255, 0.05)" if dark else "rgba(255, 255, 255, 0.88)"
    if dark:
        empty_hint = "rgba(255, 255, 255, 0.28)"
        selected_bg = accent_rgba(0.20)
        selected_hover_bg = accent_rgba(0.26)
        selected_pressed_bg = accent_rgba(0.34)
        color_bg = "rgba(255, 255, 255, 0.10)"
        color_hover_bg = accent_rgba(0.12)
        color_pressed_bg = accent_rgba(0.22)
        color_disabled_bg = "rgba(255, 255, 255, 0.05)"
        color_disabled_text = "rgba(255, 255, 255, 0.35)"
    else:
        empty_hint = "rgba(0, 0, 0, 0.28)"
        selected_bg = accent_rgba(0.12)
        selected_hover_bg = accent_rgba(0.18)
        selected_pressed_bg = accent_rgba(0.24)
        color_bg = "rgba(0, 0, 0, 0.07)"
        color_hover_bg = accent_rgba(0.08)
        color_pressed_bg = accent_rgba(0.16)
        color_disabled_bg = "rgba(0, 0, 0, 0.04)"
        color_disabled_text = "rgba(0, 0, 0, 0.35)"

    buttons = f"""
QPushButton {{
    background-color: {color_bg};
    border: 1px solid transparent;
    border-radius: 6px;
    padding: 3px;
}}
QPushButton:hover {{
    background-color: {color_hover_bg};
}}
QPushButton:pressed {{
    background-color: {color_pressed_bg};
}}
QPushButton:checked {{
    background-color: {selected_bg};
    border: 2px solid {accent_color().name()};
}}
QPushButton:checked:hover {{
    background-color: {selected_hover_bg};
}}
QPushButton:checked:pressed {{
    background-color: {selected_pressed_bg};
}}
QPushButton:disabled {{
    background-color: {color_disabled_bg};
    border: 1px solid transparent;
    color: {color_disabled_text};
}}
QPushButton[maToggle="true"],
QPushButton[maToggle="true"]:checked {{
    background-color: {color_bg};
    border: 1px solid transparent;
}}
QPushButton[maToggle="true"]:hover,
QPushButton[maToggle="true"]:checked:hover {{
    background-color: {color_hover_bg};
}}
QPushButton[maToggle="true"]:pressed,
QPushButton[maToggle="true"]:checked:pressed {{
    background-color: {color_pressed_bg};
}}
QPushButton[windowCaptionButton="true"],
QPushButton[windowCaptionButton="true"]:hover,
QPushButton[windowCaptionButton="true"]:pressed {{
    background: transparent;
    border: none;
    border-radius: 0px;
    padding: 0px;
}}
"""

    # Icon choices keep their original transparent tiles and selection outline.
    icon_selectors = tuple(f"QPushButton#{name}" for name in (
        "btn_icon_default", "btn_icon_lightG", "btn_icon_dark", "btn_icon_darkG",
        "btn_icon_lightClassic", "btn_icon_darkClassic", "btn_icon_custom"))
    icon_buttons = ",\n".join(icon_selectors)
    icon_states = "\n".join(
        f"{', '.join(selector + state for selector in icon_selectors)} {{ {rules} }}"
        for state, rules in (
            (":hover", f"background-color: {color_hover_bg};"),
            (":pressed", f"background-color: {color_pressed_bg};"),
            (":checked", f"background-color: {selected_bg}; border: 2px solid {accent_color().name()};"),
            (":checked:hover", f"background-color: {selected_hover_bg};"),
            (":checked:pressed", f"background-color: {selected_pressed_bg};"),
        )
    )
    icon_buttons = f"""
{icon_buttons} {{
    background-color: transparent;
    border: 1px solid transparent;
    border-radius: 8px;
    padding: 3px;
}}
QPushButton#btn_icon_custom {{
    font-size: 22px;
    font-weight: 300;
}}
QPushButton[miniChartOption="true"] {{
    font-size: 11px;
    border-radius: 8px;
}}
{icon_states}
"""

    return f"""
{font_rules}
QWidget#settings_right_pane, QWidget#settings_window_caption_bar,
QStackedWidget#settings_pages, QWidget#watchlist_content, QWidget#data_content, QWidget#general_content,
QWidget#shortcuts_content, QWidget#floating_content, QWidget#about_content {{
    background-color: {page_bg};
}}
QFrame#settings_sidebar {{
    background-color: {sidebar_bg};
    border: none;
    border-right: 1px solid {surface_border};
}}
QLabel#settings_sidebar_title {{
    background: transparent;
    font-size: 20px;
    font-weight: 700;
    padding-left: 8px;
}}
QListWidget#settings_navigation {{
    background: transparent;
    border: none;
    outline: none;
    font-size: 14px;
    font-weight: 500;
}}
QListWidget#settings_navigation::item {{
    padding: 6px 5px;
    border-radius: 9px;
    color: {foreground};
}}
QListWidget#settings_navigation::item:hover {{
    background-color: {nav_hover};
}}
QListWidget#settings_navigation::item:selected {{
    background-color: {nav_selected};
    color: {selected_text};
}}
QWidget#update_channel_options,
QWidget#color_mode_options,
QWidget#float_bg_style_options,
QWidget#chart_bg_style_options,
QWidget#float_layout_options,
QWidget#float_matrix_order_options,
QWidget#float_metric_dir_options,
QWidget#taskbar_layout_options,
QWidget#taskbar_matrix_order_options,
QWidget#float_dual_align_options,
QWidget#float_page_mode_options,
QWidget#menubar_page_mode_options,
QWidget#taskbar_page_mode_options {{
    background: {field_bg};
    border-radius: 7px;
    padding: 2px;
}}
QFrame#settings_popup, QAbstractItemView#settings_choices {{
    border: none;
    background: transparent;
    outline: none;
}}
QAbstractItemView#settings_choices::item {{
    padding: 5px 8px;
    border-radius: 6px;
    color: {foreground};
}}
QAbstractItemView#settings_choices::item:selected {{
    background-color: {nav_selected};
    color: {selected_text};
}}
QLabel#watchlist_title, QLabel#data_title, QLabel#general_title,
QLabel#shortcuts_title, QLabel#floating_title, QLabel#about_title {{
    font-size: 20px;
    font-weight: 700;
    margin-left: 14px;
    padding-left: 0px;
}}
QLabel[settingTitle="true"], QCheckBox[settingTitle="true"] {{
    font-size: 13px;
    font-weight: normal;
}}
QLabel[subGroupTitle="true"] {{
    color: {description};
    font-size: 12px;
    font-weight: 600;
    padding-left: 0px;
}}
QLabel[settingDescription="true"] {{
    color: {description};
    font-size: 12px;
    font-weight: normal;
}}
QLabel#cache_size_label {{
    font-size: 11px;
}}
QLabel[quoteCaption="true"] {{
    color: {description};
}}
QDialog#SettingDialog QPushButton[destructive="true"] {{
    color: {"#ff8186" if dark else "#cc3038"};
}}
QPushButton[destructive="true"] {{
    background-color: rgba(220, 60, 60, 0.10);
}}
QPushButton[destructive="true"]:hover {{
    background-color: rgba(220, 60, 60, 0.24);
}}
QSlider::groove:horizontal {{
    height: 4px;
    border-radius: 2px;
    background: {slider_track};
}}
QSlider::sub-page:horizontal {{
    background: {accent_color().name()};
    border-radius: 2px;
}}
QSlider::handle:horizontal {{
    width: 14px;
    margin: -5px 0;
    border-radius: 7px;
    background: {accent_color().name()};
}}
QSlider::handle:horizontal:disabled, QSlider::sub-page:horizontal:disabled {{
    background: {slider_disabled};
}}
QScrollArea {{
    border: none;
    background: transparent;
}}
QScrollBar:vertical {{
    width: 8px;
    background: transparent;
    margin: 2px;
}}
QScrollBar::handle:vertical {{
    background: {scrollbar};
    border-radius: 2px;
    min-height: 24px;
}}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
    height: 0px;
}}
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {{
    background: transparent;
}}
QProgressBar#update_progress {{
    background-color: {slider_track};
    border-radius: 3px;
}}
QProgressBar#update_progress::chunk {{
    background-color: {accent_color().name()};
    border-radius: 3px;
}}
QPushButton#btn_update_action:enabled,
QPushButton#btn_add:enabled {{
    background-color: {nav_selected};
    color: {selected_text};
}}
QPushButton#btn_update_action:pressed,
QPushButton#btn_add:pressed {{
    background-color: {accent_color().darker(112).name()};
}}
QTableWidget#list_codes {{
    background: {"#303033" if dark else "#f9f9fa"};
    border: 1px solid {surface_border_solid};
    border-radius: 12px;
    padding: 4px;
    outline: none;
}}
QTableWidget#list_codes QHeaderView, QTableWidget#list_codes QHeaderView::section {{
    background: transparent;
    border: none;
}}
QTableWidget#list_codes QHeaderView::section {{
    color: {description};
    border-bottom: 1px solid {surface_border};
    padding: 6px 6px;
    font-weight: 600;
}}
QTableWidget#table_code_lists {{
    background: transparent;
    border: none;
    color: {foreground};
    outline: none;
}}
QTableWidget#table_code_lists QHeaderView, QTableWidget#table_code_lists QHeaderView::section {{
    background: transparent;
    border: none;
}}
QTableWidget#table_code_lists QHeaderView::section {{
    color: {description};
    border-bottom: 1px solid {surface_border};
    padding: 4px 6px;
    font-weight: 600;
}}
QTableWidget#table_code_lists::item {{
    padding: 2px 6px;
    border-bottom: 1px solid {surface_border};
}}
QFrame#watchlist_summary_bar {{
    background: {"#303033" if dark else "#f9f9fa"};
    border: 1px solid {surface_border_solid};
    border-radius: 10px;
}}
QLabel#watchlist_summary_label {{
    background: transparent;
    color: {foreground};
    font-size: 12px;
}}
QListWidget#list_hide_times {{
    background-color: {list_bg};
    border: 1px solid {surface_border_solid};
    border-radius: 7px;
    outline: none;
}}
QDialog#SettingDialog QLineEdit {{
    background-color: {field_bg};
    color: {foreground};
    border: 1px solid {field_border};
    border-radius: 6px;
    padding: 2px 8px;
    min-height: 22px;
}}
QDialog#SettingDialog QLineEdit:focus {{
    border: 1px solid {field_focus};
}}
QDialog#SettingDialog QTableWidget#list_codes QLineEdit {{
    background-color: {"#3a3a3e" if dark else "#ffffff"};
    padding: 2px 6px;
}}
QDialog#SettingDialog QSpinBox QLineEdit,
QDialog#SettingDialog QTimeEdit QLineEdit {{
    background: transparent;
    border: none;
    padding: 0px;
    min-height: 0px;
}}
QLabel#empty_watchlist_hint {{
    color: {empty_hint};
    background: transparent;
    font-size: 18px;
    font-weight: 500;
}}
{buttons}
{icon_buttons}
"""


POPUP_RADIUS = 12


def apply_popup_material(widget: QWidget, dark: bool, radius: int = POPUP_RADIUS) -> bool:
    """弹出层始终使用菜单材质，独立于行情浮窗的透明度和玻璃偏好。"""
    return is_cocoa() and apply_background_blur(
        widget, True, corner_radius=radius, dark=dark, tint=None, material="menu")


def paint_popup_panel(widget: QWidget, dark: bool, *, native: bool) -> None:
    """macOS 26+ 原生液态玻璃自带边缘反射高光；旧系统毛玻璃绘圆角细边，非原生时补不透明底色。"""
    if native and macos_liquid_glass_supported():
        with QPainter(widget) as painter:
            painter.setRenderHint(QPainter.Antialiasing)
            painter.setPen(Qt.NoPen)
            # 1/255 alpha 视觉完全不可见，但确保 WindowServer 命中测试拦截点击而非穿透到底层窗口。
            painter.setBrush(QColor(0, 0, 0, 1))
            painter.drawRoundedRect(
                QRectF(widget.rect()).adjusted(1.0, 1.0, -1.0, -1.0),
                POPUP_RADIUS - 1.0,
                POPUP_RADIUS - 1.0,
            )
        return
    border = QColor(255, 255, 255, 66) if dark else QColor(0, 0, 0, 54)
    width = 1 / widget.devicePixelRatioF()
    inset = width / 2
    radius = POPUP_RADIUS - inset
    with QPainter(widget) as painter:
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(border, width))
        if not native:
            painter.setBrush(QColor(32, 34, 40, 248) if dark else QColor(248, 249, 251, 248))
        painter.drawRoundedRect(QRectF(widget.rect()).adjusted(inset, inset, -inset, -inset), radius, radius)


def draw_checkbox_indicator(
    painter: QPainter,
    rect: QRect | QRectF,
    state: Qt.CheckState,
    *,
    enabled: bool = True,
    hovered: bool = False,
    dark: bool = False,
) -> None:
    """绘制高 DPI 抗锯齿矢量勾选框，避免跨平台原生样式在单元格或新系统下错位。"""
    accent = accent_color()
    if state == Qt.CheckState.Checked:
        fill = QColor(accent)
        border = QColor(accent)
    elif state == Qt.CheckState.PartiallyChecked:
        fill = QColor(accent)
        fill.setAlpha(148)
        border = QColor(accent)
    else:
        fill = QColor(255, 255, 255, 34 if hovered else 22) if dark else QColor(0, 0, 0, 22 if hovered else 12)
        border = QColor(255, 255, 255, 155 if hovered else 118) if dark else QColor(0, 0, 0, 140 if hovered else 102)
    if not enabled:
        fill.setAlpha(round(fill.alpha() * 0.45))
        border.setAlpha(round(border.alpha() * 0.45))

    indicator_rect = QRectF(rect).adjusted(0.5, 0.5, -0.5, -0.5)
    painter.save()
    painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
    painter.setPen(QPen(border, 1.0))
    painter.setBrush(fill)
    painter.drawRoundedRect(indicator_rect, 3.5, 3.5)

    if state != Qt.CheckState.Unchecked:
        mark_color = contrast_text(accent)
        if not enabled:
            mark_color.setAlpha(130)
        mark_pen = QPen(mark_color, max(1.6, indicator_rect.height() * 0.13))
        mark_pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        mark_pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        painter.setPen(mark_pen)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        left, top = indicator_rect.left(), indicator_rect.top()
        width, height = indicator_rect.width(), indicator_rect.height()
        if state == Qt.CheckState.Checked:
            path = QPainterPath(QPointF(left + width * 0.22, top + height * 0.52))
            path.lineTo(left + width * 0.43, top + height * 0.72)
            path.lineTo(left + width * 0.80, top + height * 0.30)
            painter.drawPath(path)
        else:
            painter.drawLine(
                QPointF(left + width * 0.25, top + height * 0.50),
                QPointF(left + width * 0.75, top + height * 0.50),
            )
    painter.restore()


class _SettingsStyle(QProxyStyle):
    """统一设置页的绘制与点击区域，键盘、编辑和数值范围仍由 Qt 控件管理。"""

    def __init__(self, parent):
        super().__init__("Fusion")
        self.setParent(parent)

    def styleHint(self, hint, option=None, widget=None, returnData=None):
        if hint == QStyle.SH_ComboBox_Popup:
            return 0
        return super().styleHint(hint, option, widget, returnData)

    def sizeFromContents(self, kind, option, size, widget=None):
        if kind == QStyle.CT_ComboBox:
            return QSize(size.width() + 42, max(28, size.height()))
        return super().sizeFromContents(kind, option, size, widget)

    def pixelMetric(self, metric, option=None, widget=None):
        if metric in (QStyle.PM_IndicatorWidth, QStyle.PM_IndicatorHeight):
            return 15
        if metric == QStyle.PM_CheckBoxLabelSpacing:
            return 7
        return super().pixelMetric(metric, option, widget)

    def subElementRect(self, element, option, widget=None):
        if element == QStyle.SE_RadioButtonClickRect:
            return option.rect
        return super().subElementRect(element, option, widget)

    def subControlRect(self, control, option, part, widget=None):
        rect = option.rect
        if control == QStyle.CC_GroupBox:
            height = max(18, option.fontMetrics.height())
            if part == QStyle.SC_GroupBoxFrame:
                return rect.adjusted(0, height + 7, 0, 0)
            if part == QStyle.SC_GroupBoxContents:
                return rect.adjusted(4, height + 7, -4, 0)
            if part == QStyle.SC_GroupBoxCheckBox:
                return QRect(14, (height - 15) // 2, 15, 15)
            if part == QStyle.SC_GroupBoxLabel:
                left = 36 if option.subControls & QStyle.SC_GroupBoxCheckBox else 14
                return QRect(left, 0, QFontMetrics(self._title_font(widget)).horizontalAdvance(option.text) + 4, height)
        if control == QStyle.CC_ComboBox:
            if part == QStyle.SC_ComboBoxEditField:
                return rect.adjusted(10, 0, -25, 0)
            if part == QStyle.SC_ComboBoxArrow:
                return rect.adjusted(rect.width() - 24, 0, 0, 0)
        if control == QStyle.CC_SpinBox:
            if part == QStyle.SC_SpinBoxEditField:
                return rect.adjusted(7, 2, -25, -2)
            if part in (QStyle.SC_SpinBoxUp, QStyle.SC_SpinBoxDown):
                half = rect.height() // 2
                return (rect.adjusted(rect.width() - 24, 0, 0, half - rect.height())
                        if part == QStyle.SC_SpinBoxUp else rect.adjusted(rect.width() - 24, half, 0, 0))
        return super().subControlRect(control, option, part, widget)

    def drawPrimitive(self, element, option, painter, widget=None):
        if element == QStyle.PE_IndicatorCheckBox:
            draw_checkbox_indicator(
                painter, option.rect, Qt.Checked if option.state & QStyle.State_On else Qt.Unchecked,
                enabled=bool(option.state & QStyle.State_Enabled),
                hovered=bool(option.state & QStyle.State_MouseOver),
                dark=option.palette.window().color().lightness() < 128,
            )
            return
        super().drawPrimitive(element, option, painter, widget)

    def drawControl(self, element, option, painter, widget=None):
        if element != QStyle.CE_RadioButton:
            return super().drawControl(element, option, painter, widget)
        # 颜色模式与背景样式沿用互斥单选和方向键导航，选中项使用分段按钮样式。
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        enabled = bool(option.state & QStyle.State_Enabled)
        if not enabled:
            painter.setOpacity(0.42)
        selected = bool(option.state & QStyle.State_On)
        color = option.palette.windowText().color()
        if selected or (enabled and (option.state & QStyle.State_MouseOver)):
            painter.setPen(Qt.NoPen)
            painter.setBrush(accent_color() if selected else option.palette.base())
            painter.drawRoundedRect(option.rect, 6, 6)
        if selected:
            color = contrast_text(accent_color())
        painter.setPen(color)
        painter.drawText(option.rect, Qt.AlignCenter, option.text)
        if enabled and option.state & QStyle.State_HasFocus and option.state & QStyle.State_KeyboardFocusChange:
            painter.drawLine(10, option.rect.bottom() - 3, option.rect.right() - 10, option.rect.bottom() - 3)
        painter.restore()

    def drawComplexControl(self, control, option, painter, widget=None):
        if control not in (QStyle.CC_GroupBox, QStyle.CC_ComboBox, QStyle.CC_SpinBox):
            return super().drawComplexControl(control, option, painter, widget)
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        dark = option.palette.window().color().lightness() < 128
        if control == QStyle.CC_GroupBox:
            self._draw_group(option, painter, widget, dark)
        else:
            self._draw_field(control, option, painter, widget, dark)
        painter.restore()

    @staticmethod
    def _title_font(group):
        font = group.font()
        font.setPixelSize(14)
        font.setWeight(QFont.DemiBold)
        return font

    def _draw_group(self, option, painter, group, dark):
        frame = self.subControlRect(QStyle.CC_GroupBox, option, QStyle.SC_GroupBoxFrame, group)
        line = QColor(255, 255, 255, 29) if dark else QColor(0, 0, 0, 22)
        painter.setPen(QPen(line, 1))
        painter.setBrush(QColor("#303033" if dark else "#f9f9fa"))
        painter.drawRoundedRect(QRectF(frame).adjusted(.5, .5, -.5, -.5), 12, 12)
        # 以实际可见的行计算分隔线，隐藏平台专属选项后不留下空行。
        layout = group.layout()
        previous = None
        for i in range(layout.count()):
            item = layout.itemAt(i)
            if item.isEmpty():
                continue
            grid = item.layout()
            rows = ([grid.cellRect(row, 0) for row in range(grid.rowCount())]
                    if isinstance(grid, QGridLayout) else [item.geometry()])
            for bounds in rows:
                if bounds.isEmpty():
                    continue
                if previous is not None and bounds.top() > previous.bottom() + 4:
                    y = (previous.bottom() + bounds.top()) // 2 + .5
                    painter.drawLine(QPointF(14, y), QPointF(frame.right() - 13, y))
                previous = bounds
        label = self.subControlRect(QStyle.CC_GroupBox, option, QStyle.SC_GroupBoxLabel, group)
        if group.isCheckable():
            indicator = self.subControlRect(QStyle.CC_GroupBox, option, QStyle.SC_GroupBoxCheckBox, group)
            draw_checkbox_indicator(painter, indicator, Qt.Checked if group.isChecked() else Qt.Unchecked,
                                    dark=dark, enabled=group.isEnabled())
        painter.setFont(self._title_font(group))
        painter.setPen(QColor("#b5b5bc" if dark else "#707078"))
        painter.drawText(label, Qt.AlignLeft | Qt.AlignVCenter, option.text)
        if group.hasFocus():
            painter.setPen(accent_color())
            painter.drawLine(label.bottomLeft(), label.bottomRight())

    def _draw_field(self, control, option, painter, widget, dark):
        spin = control == QStyle.CC_SpinBox
        focused = option.state & QStyle.State_HasFocus
        if not option.state & QStyle.State_Enabled:
            painter.setOpacity(.5)
        painter.setPen(QPen(accent_color(), 1.5) if focused else Qt.NoPen)
        fill = QColor(255, 255, 255, 24) if dark else QColor(0, 0, 0, 15)
        if option.state & QStyle.State_MouseOver:
            fill.setAlpha(fill.alpha() + 9)
        painter.setBrush(fill)
        painter.drawRoundedRect(QRectF(option.rect).adjusted(1, 1, -1, -1), 7, 7)
        center = QRectF(option.rect).center()
        x = option.rect.right() - 12
        for direction, part in ((-1, QStyle.SC_SpinBoxUp), (1, QStyle.SC_SpinBoxDown)):
            if spin and option.activeSubControls & part and option.state & QStyle.State_Sunken:
                painter.setPen(Qt.NoPen)
                painter.setBrush(fill)
                painter.drawRoundedRect(self.subControlRect(control, option, part, widget), 5, 5)
            y = center.y() + direction * (6 if spin else 3.5)
            color = option.palette.text().color()
            if spin:
                step = QAbstractSpinBox.StepUpEnabled if direction < 0 else QAbstractSpinBox.StepDownEnabled
                if not option.stepEnabled & step:
                    color.setAlpha(80)
            painter.setPen(QPen(color, 1.6, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
            painter.setBrush(Qt.NoBrush)
            path = QPainterPath(QPointF(x - 3, y - direction * 1.5))
            path.lineTo(x, y + direction * 1.5)
            path.lineTo(x + 3, y - direction * 1.5)
            painter.drawPath(path)


class _FontChoiceDelegate(QStyledItemDelegate):
    def sizeHint(self, option, index):
        # 不让特殊字体的行距拉高整个列表。
        return QSize(super().sizeHint(option, index).width(), 30)

    def initStyleOption(self, option, index):
        super().initStyleOption(option, index)
        option.font.setFamily(option.text)


class _ComboPopup(QObject):
    """让 Qt 自带下拉窗口复用菜单材质，保留字体预览、选项模型及键盘交互。"""

    def __init__(self, combo):
        super().__init__(combo)
        view = combo.view()
        popup = view.window()
        popup.setObjectName("settings_popup")
        popup.setWindowFlags(popup.windowFlags() | Qt.FramelessWindowHint | Qt.NoDropShadowWindowHint)
        popup.setAttribute(Qt.WA_TranslucentBackground)
        popup.setFrameShape(QFrame.NoFrame)
        popup.setContentsMargins(6, 6, 6, 6)
        view.setObjectName("settings_choices")
        view.viewport().setAutoFillBackground(False)
        view.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        delegate = _FontChoiceDelegate if isinstance(combo, QFontComboBox) else QStyledItemDelegate
        combo.setItemDelegate(delegate(combo))
        self._native_surface = False
        self._dark = False
        popup.installEventFilter(self)

    def eventFilter(self, popup, event):
        if event.type() == QEvent.Show:
            # Esc 取消时 Qt 仍可能保留上次浏览到的行。
            combo = self.parent()
            current = combo.model().index(combo.currentIndex(), combo.modelColumn(), combo.rootModelIndex())
            combo.view().setCurrentIndex(current)
            combo.view().scrollTo(current)
        if event.type() == QEvent.Show or (event.type() == QEvent.Resize and popup.isVisible()):
            self._dark = self.parent().palette().window().color().lightness() < 128
            self._native_surface = apply_popup_material(popup, self._dark)
        elif event.type() == QEvent.Paint:
            paint_popup_panel(popup, self._dark, native=self._native_surface)
            return True
        return False


class _SliderClickFilter(QObject):
    """允许左键点击设置页滑块轨道任意位置直接定位到目标值，并可顺势拖动。"""

    def __init__(self, slider: QSlider):
        super().__init__(slider)
        self._slider = slider
        self._dragging = False
        slider.installEventFilter(self)

    @staticmethod
    def _value_for_pos(slider: QSlider, pos: QPointF) -> int:
        option = QStyleOptionSlider()
        slider.initStyleOption(option)
        style = slider.style()
        groove = style.subControlRect(QStyle.CC_Slider, option, QStyle.SC_SliderGroove, slider)
        handle = style.subControlRect(QStyle.CC_Slider, option, QStyle.SC_SliderHandle, slider)
        if slider.orientation() == Qt.Horizontal:
            handle_len = max(1, handle.width())
            slider_min = groove.x()
            slider_max = groove.right() - handle_len + 1
            coord = round(pos.x() - handle_len / 2)
        else:
            handle_len = max(1, handle.height())
            slider_min = groove.y()
            slider_max = groove.bottom() - handle_len + 1
            coord = round(pos.y() - handle_len / 2)
        span = slider_max - slider_min
        if span <= 0:
            return slider.minimum()
        return QStyle.sliderValueFromPosition(
            slider.minimum(), slider.maximum(), coord - slider_min, span, option.upsideDown
        )

    @staticmethod
    def _hits_handle(slider: QSlider, pos: QPointF) -> bool:
        option = QStyleOptionSlider()
        slider.initStyleOption(option)
        handle = slider.style().subControlRect(QStyle.CC_Slider, option, QStyle.SC_SliderHandle, slider)
        return handle.adjusted(-1, -2, 1, 2).contains(pos.toPoint())

    def eventFilter(self, obj, event):
        if obj is not self._slider:
            return False
        slider = self._slider
        kind = event.type()
        if kind in (QEvent.MouseButtonPress, QEvent.MouseButtonDblClick):
            if not slider.isEnabled() or event.button() != Qt.LeftButton:
                return False
            if self._hits_handle(slider, event.position()):
                return False
            target = self._value_for_pos(slider, event.position())
            self._dragging = True
            slider.setFocus(Qt.FocusReason.MouseFocusReason)
            slider.setSliderDown(True)
            slider.setSliderPosition(target)
            event.accept()
            return True
        if kind == QEvent.MouseMove and self._dragging:
            if not (event.buttons() & Qt.LeftButton) or not slider.isEnabled():
                self._dragging = False
                slider.setSliderDown(False)
                return False
            slider.setSliderPosition(self._value_for_pos(slider, event.position()))
            event.accept()
            return True
        if kind == QEvent.MouseButtonRelease and self._dragging and event.button() == Qt.LeftButton:
            target = self._value_for_pos(slider, event.position())
            self._dragging = False
            slider.setSliderPosition(target)
            slider.setSliderDown(False)
            event.accept()
            return True
        if kind in (QEvent.Hide, QEvent.EnabledChange, QEvent.UngrabMouse) and self._dragging:
            if kind != QEvent.EnabledChange or not slider.isEnabled():
                self._dragging = False
                slider.setSliderDown(False)
        return False


def install_settings_controls(widget: QWidget) -> None:
    """一次性安装设置页控件样式，切换主题时保留下拉列表和编辑器。"""
    widget._settings_style = _SettingsStyle(widget)
    styled = (QAbstractSpinBox, QComboBox, QGroupBox, QRadioButton, QCheckBox)
    for control in widget.findChildren(QWidget):
        if isinstance(control, styled) and not isinstance(control, (ToggleSwitch, FilledCheckBox, PillToggleButton)):
            control.setStyle(widget._settings_style)
        if isinstance(control, QAbstractSpinBox):
            control.setAlignment(Qt.AlignCenter)
            control.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        if isinstance(control, QComboBox):
            control._popup_surface = _ComboPopup(control)
        if isinstance(control, QSlider):
            control._click_filter = _SliderClickFilter(control)
        if isinstance(control, styled + (QLineEdit, QKeySequenceEdit, QPushButton, QSlider)):
            control.setAttribute(Qt.WA_LayoutUsesWidgetRect)
            control.setAttribute(Qt.WA_MacShowFocusRect, False)


def apply_settings_theme(widget: QWidget, dark: bool, palette: QPalette, *,
                         linux_fonts: bool = False, extra_stylesheet: str = "") -> None:
    """设置窗口局部使用同一套控件样式，不替换应用或桌面平台样式。"""
    widgets = (widget, *widget.findChildren(QWidget))
    for control in widgets:
        control.setPalette(palette)
        if isinstance(control, (FilledCheckBox, PillToggleButton)) or (
                hasattr(control, "set_theme") and control.__class__.__name__ == "HideTimeChipBar"):
            control.set_theme(dark)
    widget.setStyleSheet(build_settings_stylesheet(dark, linux_fonts=linux_fonts, palette=palette)
                        + "\n" + extra_stylesheet)
    transparent = QPalette(palette)
    transparent.setColor(QPalette.Base, Qt.transparent)
    # QSS 重新 polish 会恢复原生控件的系统调色板。步进框内层编辑器不能盖住圆角底色。
    for control in widgets:
        spin = isinstance(control, QAbstractSpinBox) or isinstance(control.parentWidget(), QAbstractSpinBox)
        control.setPalette(transparent if spin else palette)


def apply_history_theme(widget, dark, palette, foreground=None, background=None):
    floating = foreground is not None
    palette = QPalette(palette)
    if floating:
        for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText, QPalette.HighlightedText, QPalette.Mid):
            palette.setColor(role, foreground)
        for role in (QPalette.Window, QPalette.Base):
            palette.setColor(role, background)
    else:
        window, base, button, mid, placeholder = (
            ("#181a1f", "#21242b", "#2a2e37", "#343944", "#9ca3af") if dark
            else ("#f5f7fa", "#ffffff", "#ebeef3", "#dfe3ea", "#6b7280")
        )
        for role, color in ((QPalette.Window, window), (QPalette.Base, base),
                            (QPalette.Button, button), (QPalette.Mid, mid),
                            (QPalette.PlaceholderText, placeholder)):
            palette.setColor(role, QColor(color))
    surface = palette.color(QPalette.Base)
    extra = f"""
QToolButton#status {{ padding: 0; border: none; background: transparent; }}
QToolButton#candle_reset {{
    padding: 0;
    border: 1px solid rgba(128, 128, 128, 0.40);
    border-radius: 6px;
    background-color: rgba({surface.red()}, {surface.green()}, {surface.blue()}, 0.90);
}}
QToolButton#candle_reset:hover {{ border-color: palette(highlight); background-color: {surface.name()}; }}
QToolButton#candle_reset:pressed {{ border-color: palette(window-text); }}
"""
    if floating:
        # Floating foreground and background are independent of the settings theme.
        extra += "QPushButton:disabled { color: palette(button-text); }"
    apply_settings_theme(widget, dark, palette, extra_stylesheet=extra)
