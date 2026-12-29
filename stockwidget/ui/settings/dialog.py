"""设置窗口：装配各页绑定、应用配置及管理面板交互。"""

from contextlib import ExitStack
from functools import partial
from html import escape
import sys
import threading

from PySide6.QtCore import Qt, QEvent, QPoint, QSignalBlocker, QUrl, Signal
from PySide6.QtGui import QColor, QDesktopServices, QGuiApplication, QIcon, QKeySequence, QWheelEvent
from PySide6.QtWidgets import (
    QAbstractButton,
    QAbstractSlider,
    QAbstractSpinBox,
    QApplication,
    QWidget,
    QDialog,
    QComboBox,
    QColorDialog,
    QButtonGroup,
    QFileDialog,
    QGroupBox,
    QHeaderView,
    QKeySequenceEdit,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QScrollBar,
    QScrollArea,
    QSlider,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
)
from shiboken6 import isValid

from stockwidget.constants import APP_VERSION, CODE_LIST_FILES, CODE_LIST_LABELS, DEFAULT_APP_ICON
from stockwidget.core.config_store import CLEAR_BACKUP
from stockwidget.core.updates import platform_arch_label
from stockwidget.core.view_options import CHART_SHORTCUT_DEFAULTS
from stockwidget.core.window_rules import MAX_HIDE_TIMES
from stockwidget.data.update_check import get_update_info, github_available, project_links
from stockwidget.diagnostics import log_error
from stockwidget.platform.capabilities import (
    bar_mode_supported,
    hotkeys_supported,
    click_through_supported,
    background_blur_supported,
    background_blur_unsupported_tooltip,
    hide_tray_icon_supported,
    macos_liquid_glass_supported,
    menubar_supported,
    opacity_supported,
    force_top_supported,
    boundary_check_supported,
    edge_hide_supported,
    start_on_boot_supported,
    taskbar_supported,
    unsupported_tooltip,
)
from stockwidget.platform.hotkeys import HotkeyResult
from stockwidget.platform.titlebar import (
    apply_integrated_titlebar,
    handle_windows_titlebar_event,
    integrated_titlebar_mode,
)
from stockwidget.platform.window import sync_macos_dock_icon
from stockwidget.ui.controls.settings_widgets import NavigationItemDelegate, WindowCaptionBar
from stockwidget.ui.controls.style import (
    LINUX_FONT_RULES,
    accent_color,
    apply_settings_theme,
    install_settings_controls,
    is_dark_theme,
    set_color_button,
    settings_navigation_icon,
    theme_palette,
)
from stockwidget.ui.floating.widget import HOTKEY_DEFAULTS, FloatLabel
from stockwidget.ui.generated.ui_settings import Ui_SettingDialog
from stockwidget.ui.settings.groups import (
    BarAppearanceSettings,
    BarModeSettings,
    DataDirectorySettings,
    FloatLayoutSettings,
    PagingSettings,
    UpdateSettings,
    active_layout_surfaces,
)
from stockwidget.ui.updates import UpdateController
from stockwidget.ui.watchlist.editor import WatchlistEditor


def _hotkey_error_message(result) -> str:
    """把 HotkeyResult 转成用户可读的中文提示。"""
    if result.reason == "conflict":
        return "快捷键已占用，请更换"
    if result.reason == "reserved":
        return "系统保留快捷键，请更换"
    if result.reason == "invalid":
        if sys.platform in ("win32", "linux"):
            return "请用组合键或 F1–F12"
        return "请使用修饰键 + 主键"
    if result.reason == "unsupported":
        return "当前平台不支持"
    return "注册失败，请重试"


def _chart_shortcut_error_message(result) -> str:
    """把图表浮窗窗口内快捷键校验结果转成中文提示。"""
    if result.reason == "conflict":
        return "快捷键已占用，请更换"
    if result.reason == "invalid":
        return "请设置有效快捷键"
    return "设置无效，请重试"


_ICON_FILE_FILTER = (
    "图标文件 (*.png *.ico *.icns *.svg *.jpg *.jpeg *.bmp *.gif *.webp);;"
    "所有文件 (*)"
)


class SettingsDialog(QDialog):
    github_check_finished = Signal(bool)
    update_check_finished = Signal(object)
    _PAGE_INDICES = {
        "watchlist": 0,
        "data": 1,
        "floating": 2,
        "appearance": 2,
        "general": 3,
        "shortcuts": 4,
        "about": 5,
    }

    @classmethod
    def resolve_page_index(cls, page, default: int = 0) -> int:
        if isinstance(page, int) and 0 <= page <= 5:
            return page
        if isinstance(page, str):
            return cls._PAGE_INDICES.get(page.strip().lower(), default)
        return default

    def __init__(self, win: FloatLabel, app=None, *, initial_page: int | str | None = None):
        flags = Qt.Window | Qt.WindowMinMaxButtonsHint | Qt.WindowCloseButtonHint
        titlebar_mode = integrated_titlebar_mode()
        if titlebar_mode == "macos":
            flags |= Qt.WindowType.ExpandedClientAreaHint | Qt.WindowType.NoTitleBarBackgroundHint
        super().__init__(None, flags)
        self.win = win
        self.app = app
        self._use_gitee_links = False
        self._hidden_sources = None
        self._manual_version_status = None
        self._manual_version_error = ""
        self._applied_dark = False
        self._titlebar_mode = titlebar_mode
        self._caption_bar = None
        self.ui = Ui_SettingDialog()
        self.ui.setupUi(self)
        self._navigation_delegate = NavigationItemDelegate(self.ui.settings_navigation)
        self.ui.settings_navigation.setItemDelegate(self._navigation_delegate)
        if hasattr(Qt.WidgetAttribute, "WA_ContentsMarginsRespectsSafeArea"):
            self.setAttribute(Qt.WidgetAttribute.WA_ContentsMarginsRespectsSafeArea, False)
        for title in (
            self.ui.watchlist_title,
            self.ui.data_title,
            self.ui.general_title,
            self.ui.shortcuts_title,
            self.ui.floating_title,
            self.ui.about_title,
        ):
            title.setIndent(0)
        self._setup_integrated_titlebar()
        self._init_view_settings()
        if sys.platform == "linux":
            # 在指标池按文字宽度计算尺寸前应用字号，最终主题仍保留这些规则。
            self.setStyleSheet(LINUX_FONT_RULES)
        self._init_hotkey_status()
        self.metric_pool = self.ui.float_metric_pool
        self.metric_pool.set_display_mode_provider(lambda: self.win.display_mode)
        self.metric_pool.set_bar_title("菜单栏显示指标" if menubar_supported() else "任务栏显示指标")
        self.setModal(False)
        self.watchlist_editor = WatchlistEditor(
            self.ui.list_codes, self.ui.btn_add, self.ui.btn_del, self.ui.btn_top,
            self.win.watchlist, self.win.codes_list, self,
            summary_label=self.ui.watchlist_summary_label,
        )
        self.watchlist_editor.watchlist_changed.connect(self.win.set_watchlist)
        self.win.quotes.quotes_updated.connect(self._sync_watchlist_quotes)
        self.win.configuration_changed.connect(self._sync_watchlist_colors)
        self._connect_controls()
        self._setup_icon_choices()
        self._init_code_lists_table()
        self._load_settings()
        self.ui.settings_navigation.currentRowChanged.connect(self._on_settings_page_changed)
        self.ui.settings_pages.currentChanged.connect(self._on_settings_page_changed)
        start_page = (
            self.resolve_page_index(initial_page)
            if initial_page is not None
            else self.resolve_page_index(getattr(self.app, "_last_settings_page", 0))
        )
        self.show_page(start_page)
        install_settings_controls(self)
        self._apply_theme_stylesheet()
        win = self.win
        self.destroyed.connect(
            lambda *_args, target=win: target.set_watchlist_page_visible(False) if isValid(target) else None
        )
        QGuiApplication.styleHints().colorSchemeChanged.connect(self._apply_theme_stylesheet)
        QApplication.instance().paletteChanged.connect(self._apply_theme_stylesheet)
        self.github_check_finished.connect(self._on_github_check_finished)
        self.update_check_finished.connect(self._on_update_check_finished)
        # Normal desktop sessions already check releases and know which mirror worked.
        if self.app is not None and self._updates is None:
            self._start_github_check()
        # 全局监听鼠标按下：点击设置页空白/其他区域时清除自选列表与指标池的选中
        QApplication.instance().installEventFilter(self)

    def _init_hotkey_status(self):
        self._hotkey_rows = []
        self._hotkey_status = {}
        for key in HOTKEY_DEFAULTS:
            name = "hide" if key == "hotkey" else key.removeprefix("hotkey_")
            checkbox = getattr(self.ui, "cb_hotkey_" + name)
            editor = getattr(self.ui, "keyseq_" + name)
            status = getattr(self.ui, key + "_status")
            if key == "hotkey_taskbar":
                if not bar_mode_supported():
                    for control in (checkbox, editor, status):
                        control.hide()
                    continue
                checkbox.setText("切换菜单栏行情模式" if menubar_supported() else "切换任务栏行情模式")
            self._hotkey_rows.append((key, checkbox, editor))
            editor.setMaximumSequenceLength(1)
            self._hotkey_status[key] = status
        self._chart_shortcut_rows = []
        self._chart_shortcut_status = {}
        for action in CHART_SHORTCUT_DEFAULTS:
            checkbox = getattr(self.ui, "cb_chart_shortcut_" + action)
            editor = getattr(self.ui, "keyseq_chart_shortcut_" + action)
            status = getattr(self.ui, f"chart_shortcut_{action}_status")
            self._chart_shortcut_rows.append((action, checkbox, editor))
            editor.setMaximumSequenceLength(1)
            self._chart_shortcut_status[action] = status

    def _sync_shortcut_column_widths(self):
        rows = (*self._hotkey_rows, *self._chart_shortcut_rows)
        width = max(160, *(checkbox.sizeHint().width() for _key, checkbox, _editor in rows))
        self.ui.gb_hotkeysLayout.setColumnMinimumWidth(0, width)
        self.ui.gb_chart_shortcutsLayout.setColumnMinimumWidth(0, width)

    def _refresh_hotkey_status(self):
        for key, checkbox, editor in self._hotkey_rows:
            status = self._hotkey_status[key]
            status.setVisible(checkbox.isChecked() and checkbox.isEnabled())
            result = self.win.hotkey_results.get(key, HotkeyResult(False, "failed"))
            message = "已生效" if result else _hotkey_error_message(result)
            status.set_result(result, message)

    def _refresh_chart_shortcut_status(self):
        results = self.win.chart_shortcut_results
        for action, checkbox, _editor in self._chart_shortcut_rows:
            status = self._chart_shortcut_status[action]
            status.setVisible(checkbox.isChecked() and checkbox.isEnabled())
            result = results.get(action, HotkeyResult(False, "invalid"))
            message = "已生效" if result else _chart_shortcut_error_message(result)
            status.set_result(result, message)

    def _sync_chart_shortcuts(self):
        options = self.win.view_options
        for action, checkbox, editor in self._chart_shortcut_rows:
            enabled = bool(options.chart_shortcuts_enabled.get(action, True))
            sequence = QKeySequence(options.chart_shortcuts.get(action, ""))
            with QSignalBlocker(checkbox), QSignalBlocker(editor):
                checkbox.setChecked(enabled)
                if editor.keySequence() != sequence:
                    editor.setKeySequence(sequence)
                editor.setEnabled(enabled)
        self._refresh_chart_shortcut_status()

    def _start_github_check(self):
        """后台选择关于页链接平台，不阻塞设置窗口构造。"""

        def _worker():
            use_gitee = not github_available(timeout=2)
            try:
                self.github_check_finished.emit(use_gitee)
            except RuntimeError:
                if isValid(self):
                    log_error("GitHub 可用性检查结果发送失败")

        threading.Thread(target=_worker, daemon=True).start()

    def _on_github_check_finished(self, use_gitee: bool):
        if self._use_gitee_links == use_gitee:
            return
        self._use_gitee_links = use_gitee
        self._setup_about()

    def _setup_integrated_titlebar(self):
        """macOS 与 Windows 去掉独立顶栏，保留原生窗口控制与无分隔感分栏外观。"""
        if self._titlebar_mode == "macos":
            # 左侧栏上边距避开原生红黄绿交通灯；右侧标题区直接顶到窗口顶部区域。
            self.ui.settingsSidebarLayout.setContentsMargins(8, 42, 8, 16)
        elif self._titlebar_mode == "windows":
            right_pane = QWidget(self)
            right_pane.setObjectName("settings_right_pane")
            right_layout = QVBoxLayout(right_pane)
            right_layout.setContentsMargins(0, 0, 0, 0)
            right_layout.setSpacing(0)
            self._caption_bar = WindowCaptionBar(self, right_pane)
            right_layout.addWidget(self._caption_bar)
            self.ui.settingsShellLayout.removeWidget(self.ui.settings_pages)
            right_layout.addWidget(self.ui.settings_pages, 1)
            self.ui.settingsShellLayout.addWidget(right_pane, 1)
            for content in (
                self.ui.watchlist_content,
                self.ui.data_content,
                self.ui.general_content,
                self.ui.shortcuts_content,
                self.ui.floating_content,
                self.ui.about_content,
            ):
                layout = content.layout()
                if layout is not None:
                    margins = layout.contentsMargins()
                    layout.setContentsMargins(margins.left(), 4, margins.right(), margins.bottom())

    def _is_titlebar_drag_pos(self, pos: QPoint, target: QWidget | None = None) -> bool:
        if not self.rect().contains(pos):
            return False
        if self._caption_bar is not None and self._caption_bar.isVisible():
            bar_pos = self._caption_bar.mapFrom(self, pos)
            if self._caption_bar.rect().contains(bar_pos):
                return not self._caption_bar.contains_button_at(bar_pos)
        if self._titlebar_mode == "macos" and pos.x() < 78 and pos.y() < 34:
            return False
        child = target if isinstance(target, QWidget) else self.childAt(pos)
        on_sidebar_title = child is self.ui.settings_sidebar_title
        drag_height = 44 if self._titlebar_mode == "macos" else 36
        if pos.y() > drag_height and not on_sidebar_title:
            return False
        interactive = (
            QAbstractButton,
            QAbstractSlider,
            QAbstractSpinBox,
            QComboBox,
            QLineEdit,
            QKeySequenceEdit,
            QScrollBar,
            QHeaderView,
            QTableWidget,
        )
        w = child
        while w is not None and w is not self:
            if isinstance(w, interactive):
                return False
            if isinstance(w, QListWidget):
                item_pos = w.viewport().mapFrom(self, pos)
                if w.itemAt(item_pos) is not None:
                    return False
            if isinstance(w, QGroupBox) and w.isCheckable():
                return False
            if isinstance(w, QLabel) and (
                w.openExternalLinks()
                or bool(w.textInteractionFlags() & Qt.TextInteractionFlag.LinksAccessibleByMouse)
            ):
                return False
            w = w.parentWidget()
        return True

    def _apply_theme_stylesheet(self, *_args):
        mode = self.win.view_options.color_mode
        self._applied_color_mode = mode
        dark = mode == "dark" or (mode == "system" and is_dark_theme())
        self._applied_dark = dark
        palette = QApplication.palette() if mode == "system" else theme_palette(dark, QApplication.palette())
        apply_settings_theme(self, dark, palette, linux_fonts=sys.platform == "linux")
        if self._caption_bar is not None:
            self._caption_bar.set_theme(dark)
        if self.isVisible() and self._titlebar_mode:
            apply_integrated_titlebar(self, dark)
        for component in (
            self.metric_pool,
            self.watchlist_editor,
        ):
            component.set_theme(dark)
        self._sync_mini_chart()
        self._refresh_color_buttons()
        self._sync_accent_controls()
        navigation = self.ui.settings_navigation
        for index in range(navigation.count()):
            navigation.item(index).setIcon(settings_navigation_icon(index, self.devicePixelRatioF(), self.palette()))
        self._sync_shortcut_column_widths()
        self._sync_view_settings()

    def show_page(self, page):
        index = self.resolve_page_index(page)
        if 0 <= index < self.ui.settings_navigation.count():
            self.ui.settings_navigation.setCurrentRow(index)
            self.ui.settings_pages.setCurrentIndex(index)
            self._remember_current_page(index)

    def _remember_current_page(self, index: int | None = None):
        if self.app is None:
            return
        if index is None:
            index = self.ui.settings_pages.currentIndex()
        if 0 <= index < self.ui.settings_navigation.count():
            self.app._last_settings_page = index

    def _on_settings_page_changed(self, index):
        self._remember_current_page(index)
        self.watchlist_editor.add_code_panel.hide()
        self._clear_watchlist_selection()
        self._clear_metric_selections()
        self._sync_watchlist_page_visibility()
        if self.ui.settings_pages.currentWidget() is self.ui.general:
            self.data_directory_settings.sync()

    def _watchlist_visible(self):
        return (isValid(self) and isValid(self.win) and self.isVisible()
                and self.ui.settings_pages.currentWidget() is self.ui.watchlist
                and self.watchlist_editor.is_active())

    def _sync_watchlist_quotes(self):
        if not self._watchlist_visible():
            return
        self.watchlist_editor.set_quotes(
            self.win.quotes.watchlist_quotes(),
            up_color=self.win.up_color,
            down_color=self.win.down_color,
        )

    def _sync_watchlist_colors(self):
        if not self._watchlist_visible():
            return
        self.watchlist_editor.set_colors(
            up_color=self.win.up_color,
            down_color=self.win.down_color,
        )

    def _sync_watchlist_page_visibility(self, visible: bool | None = None):
        if not isValid(self) or not isValid(self.win):
            return
        if visible is None:
            visible = self.isVisible() and self.ui.settings_pages.currentWidget() is self.ui.watchlist
        was_visible = self.win.watchlist_page_visible
        self.win.set_watchlist_page_visible(visible)
        if visible and not was_visible:
            self._sync_watchlist_quotes()

    def _refresh_color_buttons(self):
        """用无描边圆形图标展示当前配色。"""
        for button, attr, title in self._color_buttons:
            color = QColor(getattr(self.win, attr))
            set_color_button(button, color, title)

    def _sync_accent_controls(self):
        options = self.win.view_options
        self._set_checked_blocked(self.ui.cb_accent_follow_system, options.accent_follow_system)
        self.ui.btn_accent_color.setEnabled(not options.accent_follow_system)
        color = accent_color() if options.accent_follow_system else QColor(options.accent_color)
        set_color_button(self.ui.btn_accent_color, color, "强调颜色")

    def _connect_controls(self):
        """连接设置控件与浮窗状态，静态控件统一从 self.ui 访问。"""
        self._color_buttons = (
            (self.ui.btn_bg_color, "bg", "背景颜色"),
            (self.ui.btn_fg_color, "fg", "文字颜色"),
            (self.ui.btn_up_color, "up_color", "上涨颜色"),
            (self.ui.btn_down_color, "down_color", "下跌颜色"),
            (self.ui.btn_neutral_color, "neutral_color", "中性颜色"),
        )

        self.ui.sb_interval.valueChanged.connect(self.win.set_refresh_interval)

        self._metric_dir_buttons = {
            "column": self.ui.rb_metric_col,
            "row": self.ui.rb_metric_row,
        }
        self._metric_dir_group = QButtonGroup(self)
        for value, button in self._metric_dir_buttons.items():
            self._metric_dir_group.addButton(button)
            button.toggled.connect(
                lambda checked, value=value: checked and self.win.set_view_options(float_metric_direction=value)
            )
        self.metric_pool.bar_sync_changed.connect(self._on_bar_sync_metrics_toggled)
        self.metric_pool.visible_metrics_changed.connect(self._on_float_metrics_changed)
        self.metric_pool.metric_rows_changed.connect(self._on_float_metric_rows_changed)
        self.metric_pool.two_row_mode_changed.connect(
            lambda checked: self.win.set_view_options(float_lines=2 if checked else 1)
        )
        self.metric_pool.bar_visible_metrics_changed.connect(self._on_bar_metrics_changed)
        self.metric_pool.bar_metric_rows_changed.connect(self._on_bar_metric_rows_changed)
        self.metric_pool.bar_two_row_mode_changed.connect(self._on_bar_two_row_toggled)
        self.ui.cmb_name_length.currentIndexChanged.connect(
            lambda _: self.win.set_name_length(self.ui.cmb_name_length.currentData()))
        self.ui.cb_code_visible.toggled.connect(self.win.set_code_visible)
        self.ui.cb_type_visible.toggled.connect(self.win.set_type_visible)
        self.ui.cmb_unit_mode.currentIndexChanged.connect(
            lambda _: self.win.set_unit_mode(self.ui.cmb_unit_mode.currentData()))
        for index, value in enumerate((0, -1, 1, 2, 3, 4)):
            self.ui.cmb_name_length.setItemData(index, value)
        for index, value in enumerate(("auto", "cn", "en")):
            self.ui.cmb_unit_mode.setItemData(index, value)
        self._color_mode_buttons = {
            "system": self.ui.rb_color_system,
            "light": self.ui.rb_color_light,
            "dark": self.ui.rb_color_dark,
        }
        self._color_mode_group = QButtonGroup(self)
        for mode, button in self._color_mode_buttons.items():
            self._color_mode_group.addButton(button)
            button.toggled.connect(lambda checked, mode=mode: checked and
                                   self.win.set_view_options(color_mode=mode))
        self.ui.cb_hide_tray_icon.toggled.connect(
            lambda hidden: self.win.set_view_options(hide_tray_icon=hidden))
        self.ui.cb_show_dock_icon.toggled.connect(
            lambda shown: self.win.set_view_options(show_dock_icon=bool(shown)))
        self._dual_align_buttons = {
            "left": self.ui.rb_dual_align_left,
            "center": self.ui.rb_dual_align_center,
            "right": self.ui.rb_dual_align_right,
        }
        self._dual_align_group = QButtonGroup(self)
        for value, button in self._dual_align_buttons.items():
            self._dual_align_group.addButton(button)
            button.toggled.connect(
                lambda checked, value=value: checked and self.win.set_view_options(float_dual_row_align=value)
            )
        self.ui.cb_chart_enabled.toggled.connect(
            lambda enabled: self.win.set_view_options(chart_enabled=enabled))
        self._mini_chart_buttons = {kind: getattr(self.ui, f"btn_mini_{kind}")
                                    for kind in ("kline", "trend", "amplitude")}
        self._mini_chart_group = QButtonGroup(self)
        for kind, button in self._mini_chart_buttons.items():
            button.set_kind(kind)
            self._mini_chart_group.addButton(button)
            button.toggled.connect(lambda checked, kind=kind: checked and
                                   self.win.set_view_options(mini_chart_type=kind))
        self.win.configuration_changed.connect(self._sync_mini_chart)
        for index, value in enumerate((0, 5, 10, 20, 30, 60)):
            self.ui.cmb_average_period.setItemData(index, value)
        self.ui.cmb_average_period.currentIndexChanged.connect(
            lambda _: self.win.set_view_options(average_period=self.ui.cmb_average_period.currentData()))
        self.win.view_options_changed.connect(self._sync_common_options)

        controller = getattr(self.app, "updates", None)
        self._updates = controller if isinstance(controller, UpdateController) else None
        self._update_settings = UpdateSettings(self.ui, self.win, self._updates)
        if self._updates:
            self._updates.manual_result.connect(self._show_manual_result)
            self._updates.changed.connect(self._setup_about)
        self.ui.btn_manual_download.clicked.connect(self._open_manual_download)
        self.ui.btn_check_update.clicked.connect(self._check_update_manually)
        self.ui.btn_toggle_code_lists.toggled.connect(self._on_code_lists_toggled)
        self.ui.btn_clear_watchlist.clicked.connect(partial(
            self._confirm_clear, "清空自选列表", "将移除全部自选标的及其持仓数量和成本价。", self.watchlist_editor.clear_watchlist))
        self.ui.btn_clear_holdings.clicked.connect(partial(
            self._confirm_clear, "清空持仓信息", "将清空全部持仓数量和成本价，保留自选标的、顺序和勾选状态。", self.watchlist_editor.clear_holdings))
        self.ui.btn_reset_data.clicked.connect(self._reset_data_display)
        self.ui.btn_reset_appearance.clicked.connect(self._reset_appearance)
        self.ui.btn_reset_general.clicked.connect(self._reset_general)
        self.ui.btn_reset_shortcuts.clicked.connect(self._reset_shortcuts)
        self.ui.btn_reset_settings.clicked.connect(partial(
            self._confirm_clear, "清空所有设置", "将移除自选列表和全部持仓信息，重置所有设置及浮窗位置。", self._reset_settings))
        if hasattr(self.win, "update_availability_changed"):
            self.win.update_availability_changed.connect(self._sync_about_navigation)

        self.ui.cb_unicolor.toggled.connect(self.win.set_unicolor)
        self.ui.cb_accent_follow_system.toggled.connect(
            lambda enabled: self.win.set_view_options(accent_follow_system=enabled))
        self.ui.btn_accent_color.clicked.connect(self._pick_accent_color)
        color_setters = {
            "bg": self.win.set_bg_rgb_keep_alpha,
            "fg": self.win.set_fg_color,
            "up_color": self.win.set_up_color,
            "down_color": self.win.set_down_color,
            "neutral_color": self.win.set_neutral_color,
        }
        for button, attr, title in self._color_buttons:
            button.clicked.connect(partial(self._pick_surface_color, attr, title, color_setters[attr]))
        self._float_bg_style_buttons = {
            "transparent": self.ui.rb_float_bg_transparent,
            "blur": self.ui.rb_float_bg_blur,
            "glass": self.ui.rb_float_bg_glass,
        }
        self._float_bg_style_group = QButtonGroup(self)
        for style_key, button in self._float_bg_style_buttons.items():
            self._float_bg_style_group.addButton(button)
            button.toggled.connect(
                lambda checked, style_key=style_key: checked and self._apply_bg_style("float", style_key)
            )
        self.ui.slider_bg_alpha.valueChanged.connect(self.apply_bg_alpha)
        self.ui.slider_all_alpha.valueChanged.connect(self.apply_win_opacity)
        self.ui.cb_chart_sync_opacity.toggled.connect(
            lambda enabled: self.win.set_view_options(chart_sync_opacity=enabled))
        self._chart_bg_style_buttons = {
            "transparent": self.ui.rb_chart_bg_transparent,
            "blur": self.ui.rb_chart_bg_blur,
            "glass": self.ui.rb_chart_bg_glass,
        }
        self._chart_bg_style_group = QButtonGroup(self)
        for style_key, button in self._chart_bg_style_buttons.items():
            self._chart_bg_style_group.addButton(button)
            button.toggled.connect(
                lambda checked, style_key=style_key: checked and self._apply_bg_style("chart", style_key)
            )
        self.ui.slider_chart_bg_alpha.valueChanged.connect(
            lambda value: self.win.set_view_options(chart_bg_alpha_pct=value))
        self.ui.slider_chart_all_alpha.valueChanged.connect(
            lambda value: self.win.set_view_options(chart_opacity_pct=value))
        for slider, label in ((self.ui.slider_bg_alpha, self.ui.label_bg_alpha),
                              (self.ui.slider_all_alpha, self.ui.label_all_alpha),
                              (self.ui.slider_chart_bg_alpha, self.ui.label_chart_bg_alpha),
                              (self.ui.slider_chart_all_alpha, self.ui.label_chart_all_alpha)):
            slider.sliderMoved.connect(lambda value, label=label: label.setText(f"{value}%"))
        self.win.configuration_changed.connect(self._sync_opacity_settings)

        self.ui.cmb_font.currentTextChanged.connect(self.win.set_font_family)
        self.ui.slider_font_size.valueChanged.connect(self.apply_font_size)
        self.ui.slider_font_size.sliderMoved.connect(lambda value: self.ui.label_current_font_size.setText(f"{value} pt"))
        self.ui.slider_line_interval.valueChanged.connect(self._on_line_changed)
        self.ui.slider_line_interval.sliderMoved.connect(
            lambda value: self.ui.label_current_line_interval.setText(f"{value} px"))
        for key, checkbox, editor in self._hotkey_rows:
            editor.editingFinished.connect(partial(self._on_hotkey_changed, key, editor))
            checkbox.toggled.connect(partial(self._on_hotkey_enabled_toggled, key, editor))
        for action, checkbox, editor in self._chart_shortcut_rows:
            editor.editingFinished.connect(partial(self._on_chart_shortcut_changed, action, editor))
            checkbox.toggled.connect(partial(self._on_chart_shortcut_enabled_toggled, action, editor))
        self.ui.cb_auto_start.toggled.connect(self._on_start_on_boot_toggled)
        self.ui.cb_float_on_top.toggled.connect(self.win.set_float_on_top)
        self.ui.cb_force_top_row.setToolTip(self.ui.cb_force_top.toolTip())
        self.ui.cb_force_top.toggled.connect(self.win.set_force_top)
        self.win.topmost_changed.connect(self._sync_topmost_from_win)
        self.ui.cb_click_through.toggled.connect(self.win.set_click_through)
        self.win.click_through_changed.connect(self._sync_click_through_from_win)
        # 浮窗右键菜单等外部途径修改显示指标时，同步设置窗口复选框
        self.win.display_flags_changed.connect(self._sync_display_flags_from_win)
        self.win.presentation_changed.connect(self._sync_metric_options)
        self.ui.cb_head.toggled.connect(self.win.set_header_visible)
        self.ui.cb_grid.toggled.connect(self.win.set_grid_visible)
        self.ui.cb_hide_enabled.toggled.connect(
            lambda enabled: self.win.set_hide_options(hide_enabled=enabled,
                                                      scheduled_hide_enabled=enabled))
        self.ui.cb_auto_hide.toggled.connect(
            lambda enabled: self.win.set_hide_options(auto_hide_enabled=enabled))
        self.ui.btn_add_hide_time.clicked.connect(self._add_hide_time)
        self.ui.hide_times_bar.remove_requested.connect(self._delete_hide_time)
        self.ui.hide_time_edit.timeChanged.connect(self._update_hide_time_buttons)
        self.win.hide_options_changed.connect(self._sync_hide_settings)
        self.ui.cb_boundary_check.toggled.connect(
            lambda enabled: self.win.set_position_options(boundary_check_enabled=enabled))
        self.ui.cb_edge_hide.toggled.connect(
            lambda enabled: self.win.set_position_options(edge_hide_enabled=enabled))
        self.win.position_options_changed.connect(self._sync_position_settings)

    def _init_view_settings(self):
        self.bar_mode_settings = self.ui.gb_layout
        self.paging_settings = self.ui.gb_layout
        self.float_layout_settings = self.ui.gb_layout
        self._view_bindings = []
        bar_mode_binding = BarModeSettings(self.ui.gb_layout, drag_group=self.ui.gb_fcn)
        bar_mode_binding.bind(self.win)
        self._view_bindings.append(bar_mode_binding)
        for group, kind in (
            (self.float_layout_settings, FloatLayoutSettings),
            (self.paging_settings, PagingSettings),
        ):
            binding = kind(group)
            binding.bind(self.win)
            self._view_bindings.append(binding)
        self.bar_appearance_settings = BarAppearanceSettings(self.ui, self.win)
        self._view_bindings.append(self.bar_appearance_settings)
        self.data_directory_settings = DataDirectorySettings(self.ui.data_directory_settings)
        self.data_directory_settings.bind(self.win, self.app)

    def _on_bar_sync_metrics_toggled(self, checked: bool):
        if menubar_supported():
            self.win.set_view_options(menubar_sync_metrics=bool(checked))
        elif taskbar_supported():
            self.win.set_view_options(taskbar_sync_metrics=bool(checked))

    def _on_float_metrics_changed(self, metrics):
        if self.win.view_options.float_lines == 1:
            self.win.set_visible_metrics(metrics)

    def _on_float_metric_rows_changed(self, top_metrics, bottom_metrics):
        if self.win.view_options.float_lines == 2:
            self.win.set_view_options(
                float_top_metrics=top_metrics,
                float_bottom_metrics=bottom_metrics,
            )

    def _on_bar_metrics_changed(self, metrics):
        options = self.win.view_options
        if menubar_supported() and not options.menubar_sync_metrics and options.menubar_lines < 2:
            self.win.set_view_options(menubar_metrics=metrics)
        elif taskbar_supported() and not options.taskbar_sync_metrics and options.taskbar_lines < 2:
            self.win.set_view_options(taskbar_metrics=metrics)

    def _on_bar_metric_rows_changed(self, top_metrics, bottom_metrics):
        options = self.win.view_options
        if menubar_supported() and not options.menubar_sync_metrics and options.menubar_lines == 2:
            self.win.set_view_options(
                menubar_top_metrics=top_metrics,
                menubar_bottom_metrics=bottom_metrics,
            )
        elif taskbar_supported() and not options.taskbar_sync_metrics and options.taskbar_lines == 2:
            self.win.set_view_options(
                taskbar_top_metrics=top_metrics,
                taskbar_bottom_metrics=bottom_metrics,
            )

    def _on_bar_two_row_toggled(self, checked: bool):
        options = self.win.view_options
        lines = 2 if checked else 1
        if menubar_supported() and not options.menubar_sync_metrics:
            self.win.set_view_options(menubar_lines=lines)
        elif taskbar_supported() and not options.taskbar_sync_metrics:
            self.win.set_view_options(taskbar_lines=lines)

    def _sync_metric_pool(self):
        options = self.win.view_options
        is_mac = menubar_supported()
        is_win = taskbar_supported()
        has_bar = is_mac or is_win
        sync = (options.menubar_sync_metrics if is_mac
                else options.taskbar_sync_metrics if is_win
                else False)
        is_vertical_metrics = options.float_metric_direction == "row"
        self._select_button(self._metric_dir_buttons, options.float_metric_direction)
        self.ui.float_metric_dir_row.setToolTip(
            "双行/双列模式下：横向 = 上下双行，纵向 = 左右双列"
            if (options.float_lines == 2 or (is_win and options.effective_taskbar_lines == 2)) else ""
        )

        self.metric_pool.set_bar_visible(has_bar)
        self.metric_pool.set_vertical_orientation(is_vertical_metrics)
        self.metric_pool.set_float_dual_column(is_vertical_metrics)
        self.metric_pool.set_bar_dual_column(is_win and is_vertical_metrics)
        self.metric_pool.set_bar_synced(sync if has_bar else False)

        float_two_row = options.float_lines == 2
        self.metric_pool.set_two_row_mode(float_two_row)
        if float_two_row:
            self.metric_pool.set_metric_rows(options.float_top_metrics, options.float_bottom_metrics)
        else:
            self.metric_pool.set_visible_metrics(self.win.visible_metrics)

        if has_bar:
            if is_mac:
                bar_two_row = options.menubar_lines == 2
                self.metric_pool.set_bar_two_row_mode(bar_two_row)
                if bar_two_row:
                    self.metric_pool.set_bar_metric_rows(options.menubar_top_metrics, options.menubar_bottom_metrics)
                else:
                    self.metric_pool.set_bar_visible_metrics(options.menubar_metrics)
            else:
                bar_two_row = options.taskbar_lines == 2
                self.metric_pool.set_bar_two_row_mode(bar_two_row)
                if bar_two_row:
                    self.metric_pool.set_bar_metric_rows(options.taskbar_top_metrics, options.taskbar_bottom_metrics)
                else:
                    self.metric_pool.set_bar_visible_metrics(options.taskbar_metrics)

        self.metric_pool.set_bar_limit_state(options.taskbar_vertical_metric_limit if is_win else None)
        self._sync_dual_align_controls()

    def _sync_dual_align_controls(self):
        options = self.win.view_options
        show_float, show_taskbar, show_menubar = active_layout_surfaces(options)
        is_col = options.float_metric_direction == "row"
        has_col = is_col and (show_float or show_taskbar)
        has_row = (not is_col) or show_menubar
        self._select_button(self._dual_align_buttons, options.float_dual_row_align)
        self.ui.float_dual_align_row.setEnabled(True)
        self.ui.float_dual_align_row.setToolTip("")
        if has_col and has_row:
            self.ui.float_dual_align_row_title.setText("双行/双列对齐")
            labels = ("左/顶部对齐", "居中", "右/底部对齐")
        elif has_col:
            self.ui.float_dual_align_row_title.setText("双列对齐")
            labels = ("顶部对齐", "居中", "底部对齐")
        else:
            self.ui.float_dual_align_row_title.setText("双行对齐")
            labels = ("左对齐", "居中", "右对齐")
        for key, label in zip(("left", "center", "right"), labels):
            self._dual_align_buttons[key].setText(label)

    def _sync_header_enabled(self):
        allowed = self.win.view_options.float_allows_header
        self.ui.cb_head.setEnabled(allowed)
        self.ui.cb_head.setToolTip("" if allowed else "仅单行且个股与指标方向正交时可显示表头")

    def _sync_view_settings(self):
        for binding in self._view_bindings:
            binding.sync()

    def _load_settings(self):
        with ExitStack() as stack:
            for widget in self.findChildren(QWidget):
                stack.enter_context(QSignalBlocker(widget))
            self.ui.sb_interval.setValue(self.win.refresh_seconds)
            self._sync_metric_pool()
            self._sync_metric_options()
            self._sync_common_options()

            self._set_checked_blocked(self.ui.cb_unicolor, self.win.unicolor)
            self._refresh_color_buttons()
            self._sync_opacity_settings()

            self.ui.cmb_font.setCurrentFont(self.win.font)
            self.ui.slider_font_size.setValue(self.win.font.pointSize())
            self.ui.label_current_font_size.setText(f"{self.win.font.pointSize()} pt")
            self.ui.slider_line_interval.setValue(self.win.line_extra_px)
            self.ui.label_current_line_interval.setText(f"{self.ui.slider_line_interval.value()} px")

            for key, checkbox, editor in self._hotkey_rows:
                enabled = getattr(self.win, key + "_enabled")
                checkbox.setChecked(enabled)
                editor.setKeySequence(QKeySequence(getattr(self.win, key)))
                editor.setEnabled(enabled)
            self.ui.cb_auto_start.setChecked(bool(self.win.start_on_boot))
            self._sync_topmost_from_win()
            self.ui.cb_click_through.setChecked(self.win.click_through)
            self.ui.cb_head.setChecked(self.win.header_visible)
            self.ui.cb_grid.setChecked(self.win.grid_visible)
            self._sync_header_enabled()
            self._sync_hide_settings()
            self._sync_position_settings()

            self._apply_platform_limits()
            self._sync_view_settings()
            self._refresh_hotkey_status()
            self._sync_chart_shortcuts()
            self._setup_about()
            self.refresh_data_state()

    def _sync_position_settings(self):
        self._set_checked_blocked(self.ui.cb_boundary_check, self.win.boundary_check_enabled)
        self._set_checked_blocked(self.ui.cb_edge_hide, self.win.edge_hide_enabled)
        self.ui.cb_boundary_check_row.setVisible(boundary_check_supported())
        supported = edge_hide_supported()
        needs_boundary = boundary_check_supported()
        self.ui.cb_edge_hide.setEnabled(supported and (not needs_boundary or self.win.boundary_check_enabled))
        description = "贴住屏幕边缘收起为窄条，移入时展开。"
        if needs_boundary:
            description += "需开启“保持在屏幕内”。"
        self.ui.cb_edge_hide.setAccessibleDescription(description)
        self.ui.cb_edge_hide.setToolTip(
            unsupported_tooltip("贴边收起") if not supported else
            "请先开启“保持在屏幕内”" if needs_boundary and not self.win.boundary_check_enabled else ""
        )

    def _sync_hide_settings(self):
        with QSignalBlocker(self.ui.cb_hide_enabled), QSignalBlocker(self.ui.cb_auto_hide):
            self.ui.cb_hide_enabled.setChecked(self.win.hide_enabled)
            self.ui.cb_auto_hide.setChecked(self.win.auto_hide_enabled)
        enabled = bool(self.win.hide_enabled)
        self.ui.cb_auto_hide_row.setEnabled(enabled)
        self.ui.scheduled_hide_row.setEnabled(enabled)
        self.ui.hide_times_bar.setEnabled(enabled)
        times_text = "，".join(self.win.scheduled_hide_times) if self.win.scheduled_hide_enabled else ""
        if not enabled:
            status = "程序未启用自动隐藏"
        elif times_text and self.win.auto_hide_enabled:
            status = f"程序将在{times_text}及无数据更新时自动隐藏"
        elif times_text:
            status = f"程序将在{times_text}自动隐藏"
        elif self.win.auto_hide_enabled:
            status = "程序将在无数据更新时自动隐藏"
        else:
            status = "程序未启用自动隐藏"
        self.ui.label_hide_status.setText(status)
        self.ui.hide_times_bar.set_times(self.win.scheduled_hide_times)
        self._update_hide_time_buttons()

    def _update_hide_time_buttons(self, *_args):
        value = self.ui.hide_time_edit.time().toString("HH:mm")
        enabled = self.win.hide_enabled
        full = len(self.win.scheduled_hide_times) >= MAX_HIDE_TIMES
        duplicate = value in self.win.scheduled_hide_times
        self.ui.btn_add_hide_time.setEnabled(enabled and not full and not duplicate)

    def _add_hide_time(self):
        value = self.ui.hide_time_edit.time().toString("HH:mm")
        if (not self.win.hide_enabled or value in self.win.scheduled_hide_times
                or len(self.win.scheduled_hide_times) >= MAX_HIDE_TIMES):
            return
        self.win.set_hide_options(scheduled_hide_enabled=True,
                                  scheduled_hide_times=[*self.win.scheduled_hide_times, value])

    def _delete_hide_time(self, time):
        if self.win.hide_enabled:
            self.win.set_hide_options(scheduled_hide_times=[value for value in self.win.scheduled_hide_times
                                                              if value != time])

    def _reset_data_display(self):
        self.win.reset_data_display()
        self._load_settings()

    def _reset_shortcuts(self):
        self.win.reset_shortcuts()
        self._init_code_lists_table()
        self._load_settings()

    def _reset_appearance(self):
        self.win.reset_appearance()
        self._clear_custom_icon()
        self._init_code_lists_table()
        self._load_settings()

    def _reset_general(self):
        self.win.reset_general()
        self._on_start_on_boot_toggled(self.win.start_on_boot)
        self._load_settings()

    def _confirm_clear(self, title, scope, clear, _checked=False):
        message = (f"{scope}\n\n清空前会在配置目录保存当前配置为 {CLEAR_BACKUP}，"
                   f"替换上一次清空备份。\n\n确定要{title}吗？")
        if QMessageBox.question(self, title, message, QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        if self.app is not None:
            try:
                self.app.backup_before_clear()
            except (OSError, ValueError, TypeError):
                log_error("批量清空前备份失败")
                QMessageBox.warning(self, "无法备份", "未清空任何数据。请检查配置目录的写入权限和可用空间。")
                return
        clear()

    def _reset_settings(self):
        self.win.reset_settings()
        self.watchlist_editor.sync_from_watchlist(self.win.watchlist)
        self._clear_custom_icon()
        self._on_start_on_boot_toggled(self.win.start_on_boot)
        self._init_code_lists_table()
        self._load_settings()
        self._apply_theme_stylesheet()

    def _apply_platform_limits(self):
        """隐藏其他平台的专属设置；受会话限制的通用功能保留说明。"""
        is_mac = menubar_supported()
        has_bar = bar_mode_supported()
        self.metric_pool.set_bar_visible(has_bar)
        if has_bar:
            self.metric_pool.set_bar_title("菜单栏" if is_mac else "任务栏")
        self.ui.cb_show_dock_icon_row.setVisible(is_mac)
        self.ui.cb_hide_tray_icon_row.setVisible(hide_tray_icon_supported())
        hide_title = "隐藏菜单栏图标" if is_mac else "隐藏托盘图标"
        self.ui.cb_hide_tray_icon_title.setText(hide_title)
        self.ui.cb_hide_tray_icon.setText(hide_title)
        self.ui.cb_hide_tray_icon.setAccessibleName(hide_title)
        if not hotkeys_supported():
            for _key, checkbox, editor in self._hotkey_rows:
                for control in (checkbox, editor):
                    control.setEnabled(False)
                    control.setToolTip(unsupported_tooltip("全局快捷键"))
        if not click_through_supported():
            self.ui.cb_click_through.setEnabled(False)
            self.ui.cb_click_through.setToolTip(unsupported_tooltip("鼠标穿透"))
            # 鼠标穿透不可用时，其快捷键一并关闭
            for w in (self.ui.cb_hotkey_click_through, self.ui.keyseq_click_through):
                w.setEnabled(False)
                w.setToolTip(unsupported_tooltip("鼠标穿透"))
        self._sync_opacity_settings()
        self._sync_topmost_from_win()
        if not start_on_boot_supported():
            self.ui.cb_auto_start.setEnabled(False)
            self.ui.cb_auto_start.setToolTip(unsupported_tooltip("开机自启"))

    def _sync_topmost_from_win(self):
        self._set_checked_blocked(self.ui.cb_float_on_top, self.win.float_on_top)
        self._set_checked_blocked(self.ui.cb_force_top, self.win.force_top)
        supported = force_top_supported()
        self.ui.cb_force_top_row.setVisible(supported)
        self.ui.cb_force_top.setEnabled(self.win.float_on_top and supported)

    def _setup_icon_choices(self):
        self.icon_buttons = {
            "Light_Classic": self.ui.btn_icon_lightClassic,
            "Dark_Classic": self.ui.btn_icon_darkClassic,
            "Light_Focus": self.ui.btn_icon_lightG,
            "Dark_Focus": self.ui.btn_icon_darkG,
            "Light_Glass": self.ui.btn_icon_default,
            "Dark_Glass": self.ui.btn_icon_dark,
            "custom": self.ui.btn_icon_custom,
        }
        custom_path = getattr(self.app, "_custom_icon_path", "") if self.app else ""
        custom_icon = QIcon(custom_path) if custom_path else QIcon()
        self.ui.btn_icon_custom.set_custom_icon(custom_icon)
        self._update_custom_icon_tooltip(custom_path if not custom_icon.isNull() else "")
        self.ui.btn_icon_custom.deleteRequested.connect(self._clear_custom_icon)

        self._icon_button_group = QButtonGroup(self)
        self._icon_button_group.setExclusive(True)
        for key, btn in self.icon_buttons.items():
            self._icon_button_group.addButton(btn)
            btn.setCheckable(True)
            btn.toggled.connect(partial(self._on_icon_button_toggled, key))

        cur_choice = self.app._icon_choice if self.app is not None else None
        if cur_choice == "custom" and not self.ui.btn_icon_custom.has_custom_icon():
            cur_choice = DEFAULT_APP_ICON
        if cur_choice not in self.icon_buttons:
            cur_choice = DEFAULT_APP_ICON
        self._set_checked_icon(cur_choice)
        self._active_icon_choice = cur_choice

    def _set_checked_icon(self, choice: str):
        self._select_button(self.icon_buttons, choice)

    @staticmethod
    def _select_button(buttons, choice):
        with ExitStack() as stack:
            for button in buttons.values():
                stack.enter_context(QSignalBlocker(button))
            buttons[choice].setChecked(True)

    def _update_custom_icon_tooltip(self, path: str):
        if path:
            self.ui.btn_icon_custom.setToolTip(
                f"自定义图标：{path}\n悬停右上角可删除"
            )
        else:
            self.ui.btn_icon_custom.setToolTip("选择自定义图标")

    def _choose_custom_icon(self):
        previous = self._active_icon_choice
        initial_path = getattr(self.app, "_custom_icon_path", "") if self.app else ""
        path, _selected_filter = QFileDialog.getOpenFileName(
            self, "选择自定义图标", initial_path, _ICON_FILE_FILTER
        )
        if not path:
            self._set_checked_icon(previous)
            return

        if self.app is None or not self.app.set_custom_icon(path):
            QMessageBox.warning(self, "图标无效", "无法读取所选图标文件，请选择其他文件。")
            self._set_checked_icon(previous)
            return

        custom_path = self.app._custom_icon_path
        self.ui.btn_icon_custom.set_custom_icon(QIcon(custom_path))
        self._update_custom_icon_tooltip(custom_path)
        self._active_icon_choice = "custom"
        self._set_checked_icon("custom")
        self.app.save_now()

    def _clear_custom_icon(self):
        self.ui.btn_icon_custom.clear_custom_icon()
        self._update_custom_icon_tooltip("")
        self._active_icon_choice = DEFAULT_APP_ICON
        self._set_checked_icon(DEFAULT_APP_ICON)
        if self.app is not None:
            self.app.clear_custom_icon()
            self.app.save_now()


    def _init_code_lists_table(self):
        dot = self.ui.data_status_dot
        policy = dot.sizePolicy()
        policy.setRetainSizeWhenHidden(True)
        dot.setSizePolicy(policy)
        table = self.ui.table_code_lists
        table.verticalHeader().setVisible(False)
        table.setRowCount(len(CODE_LIST_FILES) + 1)
        table.setColumnCount(3)
        header = table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setHighlightSections(False)
        header.setDefaultAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)
        for col, align in ((0, Qt.AlignmentFlag.AlignLeft), (1, Qt.AlignmentFlag.AlignRight), (2, Qt.AlignmentFlag.AlignRight)):
            item = table.horizontalHeaderItem(col)
            if item is not None:
                item.setTextAlignment(align | Qt.AlignmentFlag.AlignVCenter)
        row_height = max(24, table.fontMetrics().height() + 8)
        table.verticalHeader().setDefaultSectionSize(row_height)
        for row in range(table.rowCount()):
            table.setRowHeight(row, row_height)
        header_height = max(26, header.sizeHint().height())
        table.setFixedHeight(header_height + row_height * table.rowCount() + 2)
        expanded = self.ui.btn_toggle_code_lists.isChecked()
        table.setVisible(expanded)
        self.ui.btn_toggle_code_lists.setText("收起详情" if expanded else "展开详情")

    def _on_code_lists_toggled(self, checked: bool):
        expanded = bool(checked)
        self.ui.table_code_lists.setVisible(expanded)
        self.ui.btn_toggle_code_lists.setText("收起详情" if expanded else "展开详情")

    def _refresh_code_lists_table(self):
        table = self.ui.table_code_lists
        raw_stats = None
        if self.app is not None and hasattr(self.app, "code_data_stats"):
            candidate = self.app.code_data_stats()
            if isinstance(candidate, (list, tuple)):
                raw_stats = list(candidate)
        if raw_stats is None:
            raw_stats = [
                {"filename": name, "label": CODE_LIST_LABELS.get(name, name), "count": 0, "last_update": ""}
                for name in CODE_LIST_FILES
            ]
        rows = list(raw_stats)
        table.setRowCount(len(rows) + 1)
        row_height = max(24, table.fontMetrics().height() + 8)
        total_count = 0
        latest_date = ""
        for row, entry in enumerate(rows):
            label = str(entry.get("label") or entry.get("filename") or "")
            if entry.get("error"):
                label += "（下载失败）"
            count = int(entry.get("count") or 0)
            date_text = str(entry.get("last_update") or "").strip()
            total_count += count
            if date_text > latest_date:
                latest_date = date_text
            for col, text, align in (
                (0, label, Qt.AlignmentFlag.AlignLeft),
                (1, f"{count:,}", Qt.AlignmentFlag.AlignRight),
                (2, date_text or "—", Qt.AlignmentFlag.AlignRight),
            ):
                item = QTableWidgetItem(text)
                item.setTextAlignment(align | Qt.AlignmentFlag.AlignVCenter)
                table.setItem(row, col, item)
            table.setRowHeight(row, row_height)
        total_row = len(rows)
        for col, text, align in (
            (0, "合计", Qt.AlignmentFlag.AlignLeft),
            (1, f"{total_count:,}", Qt.AlignmentFlag.AlignRight),
            (2, latest_date or "—", Qt.AlignmentFlag.AlignRight),
        ):
            item = QTableWidgetItem(text)
            item.setTextAlignment(align | Qt.AlignmentFlag.AlignVCenter)
            font = item.font()
            font.setBold(True)
            item.setFont(font)
            table.setItem(total_row, col, item)
        table.setRowHeight(total_row, row_height)
        header_height = max(26, table.horizontalHeader().sizeHint().height())
        table.setFixedHeight(header_height + row_height * table.rowCount() + 2)

    def refresh_data_state(self):
        """只展示本机与已发布代码列表的同步结果。"""
        if self.app is not None and hasattr(self.app, "code_data_state"):
            state, date = self.app.code_data_state()
        else:
            state, date = "cached", ""
        date = str(date or "").strip()
        error = self.app.code_data_error() if self.app is not None else ""
        error = error if isinstance(error, str) else ""
        if state == "current":
            text, color, hint = "已同步最新市场代码", "green", ""
        elif state == "partial":
            text, color = "部分下载失败", "yellow"
            hint = f"{error}\n已保留原有数据，30 分钟后自动重试。"
        elif state == "storage_error":
            text, color, hint = "代码缓存保存失败", None, f"{error}\n30 分钟后自动重试。"
        elif error:
            text, color = "无法检查市场代码", "red"
            hint = f"{error}\n继续使用本地数据，30 分钟后自动重试。"
        else:
            text, color, hint = "正在检查市场代码…", None, ""
        if date and state in ("partial", "current"):
            text += f"  ·  {date}"
        self.ui.label_data_state.setText(text)
        self.ui.label_data_state.setToolTip(hint)
        self.ui.data_status_dot.setVisible(color is not None)
        if color:
            self.ui.data_status_dot.set_status(color, hint or "已是最新")
        self._refresh_code_lists_table()

    def refresh_code_search(self):
        self.watchlist_editor.refresh_code_search(self.win.codes_list)

    def _spinbox_for_widget(self, widget):
        w = widget
        while w is not None and w is not self:
            if isinstance(w, QAbstractSpinBox):
                return w
            w = w.parentWidget()
        return None

    def eventFilter(self, obj, ev):
        if not self.isVisible():
            return False
        if ev.type() == QEvent.Wheel and isinstance(obj, QWidget) and self._widget_in_dialog(obj):
            spin = self._spinbox_for_widget(obj)
            if spin is not None:
                focused = QApplication.focusWidget()
                if focused is not None and (focused is spin or spin.isAncestorOf(focused)):
                    return False
            if isinstance(obj, (QSlider, QComboBox)) or spin is not None:
                parent = obj.parentWidget()
                while parent and not isinstance(parent, QScrollArea):
                    parent = parent.parentWidget()
                if parent:
                    viewport = parent.viewport()
                    forwarded = QWheelEvent(viewport.mapFromGlobal(ev.globalPosition()), ev.globalPosition(),
                                            ev.pixelDelta(), ev.angleDelta(), ev.buttons(), ev.modifiers(),
                                            ev.phase(), ev.inverted(), ev.source())
                    QApplication.sendEvent(viewport, forwarded)
                return True
        if ev.type() == QEvent.MouseButtonPress:
            self._handle_outside_press(obj)
            if (
                self._titlebar_mode == "macos"
                and ev.button() == Qt.MouseButton.LeftButton
                and isinstance(obj, QWidget)
                and self._widget_in_dialog(obj)
            ):
                pos = obj.mapTo(self, ev.position().toPoint())
                if self._is_titlebar_drag_pos(pos, obj):
                    handle = self.windowHandle()
                    if handle is not None and handle.startSystemMove():
                        return True
        if (
            ev.type() == QEvent.MouseButtonDblClick
            and self._titlebar_mode == "macos"
            and ev.button() == Qt.MouseButton.LeftButton
            and isinstance(obj, QWidget)
            and self._widget_in_dialog(obj)
        ):
            pos = obj.mapTo(self, ev.position().toPoint())
            if self._is_titlebar_drag_pos(pos, obj):
                if self.isMaximized():
                    self.showNormal()
                else:
                    self.showMaximized()
                return True
        return super().eventFilter(obj, ev)

    def _widget_in_dialog(self, widget) -> bool:
        """widget 是否属于设置对话框本体（悬浮面板等独立顶层窗口不算）。"""
        w = widget
        while w is not None:
            if w is self:
                return True
            if w.window() is w:
                return False
            w = w.parentWidget()
        return False

    def _inside_watchlist(self, widget) -> bool:
        w = widget
        while w is not None and w is not self:
            if w is self.ui.list_codes:
                return True
            w = w.parentWidget()
        return False

    def _pool_for_widget(self, widget):
        w = widget
        while w is not None and w is not self:
            for pool in self._metric_lists():
                if w is pool:
                    return pool
            w = w.parentWidget()
        return None

    def _metric_lists(self):
        return self.metric_pool.metric_lists()

    def _clear_metric_selections(self, keep=None):
        for pool in self._metric_lists():
            if pool is not keep:
                pool.clearSelection()
                pool.setCurrentItem(None)
                pool.clearFocus()

    def _clear_watchlist_selection(self):
        if self.ui.list_codes.currentRow() >= 0 or self.ui.list_codes.selectedItems():
            self.ui.list_codes.setCurrentCell(-1, -1)

    def _handle_outside_press(self, obj):
        """设置页内按下鼠标时联动清除另一处选中：
        - 按下自选列表：清除指标池选中；
        - 按下指标池：清除自选列表选中与另一池选中；
        - 按下其余空白区域：全部清除并把焦点移回对话框。
        删除/置顶按钮与滚动条除外，避免影响其自身操作。
        """
        if not isinstance(obj, QWidget) or not self._widget_in_dialog(obj):
            return
        if isinstance(obj, QScrollBar):
            return
        if obj in (self.ui.btn_del, self.ui.btn_top):
            return
        focused_spin = self._spinbox_for_widget(QApplication.focusWidget())
        if focused_spin is not None and obj is not focused_spin and not focused_spin.isAncestorOf(obj):
            focused_spin.clearFocus()

        pool = self._pool_for_widget(obj)
        if pool is not None:
            self._clear_watchlist_selection()
            self._clear_metric_selections(keep=pool)
        elif self._inside_watchlist(obj):
            self._clear_metric_selections()
        else:
            self._clear_watchlist_selection()
            self._clear_metric_selections()
            if obj is self:
                self.setFocus()


    def _sync_metric_options(self):
        controls = (self.ui.cmb_name_length, self.ui.cb_code_visible,
                    self.ui.cb_type_visible, self.ui.cmb_unit_mode)
        with ExitStack() as stack:
            for control in controls:
                stack.enter_context(QSignalBlocker(control))
            self.ui.cmb_name_length.setCurrentIndex(max(0, self.ui.cmb_name_length.findData(self.win.name_length)))
            self.ui.cb_code_visible.setChecked(self.win.code_visible)
            self.ui.cb_type_visible.setChecked(self.win.type_visible)
            self.ui.cmb_unit_mode.setCurrentIndex(self.ui.cmb_unit_mode.findData(self.win.unit_mode))

    def _sync_common_options(self):
        with QSignalBlocker(self.ui.cb_chart_enabled):
            self.ui.cb_chart_enabled.setChecked(self.win.view_options.chart_enabled)
        with QSignalBlocker(self.ui.cmb_average_period):
            self.ui.cmb_average_period.setCurrentIndex(
                self.ui.cmb_average_period.findData(self.win.view_options.average_period))
        self._select_button(self._color_mode_buttons, self.win.view_options.color_mode)
        with QSignalBlocker(self.ui.cb_hide_tray_icon):
            self.ui.cb_hide_tray_icon.setChecked(self.win.view_options.hide_tray_icon)
        with QSignalBlocker(self.ui.cb_show_dock_icon):
            self.ui.cb_show_dock_icon.setChecked(self.win.view_options.show_dock_icon)
        self._sync_accent_controls()
        self._sync_opacity_settings()
        self._sync_chart_shortcuts()
        self._sync_metric_pool()
        self._sync_header_enabled()
        if self.win.view_options.color_mode != getattr(self, "_applied_color_mode", None):
            self._apply_theme_stylesheet()

    def _sync_mini_chart(self):
        self._select_button(self._mini_chart_buttons, self.win.view_options.mini_chart_type)
        for button in self._mini_chart_buttons.values():
            button.sync(self.win)

    def _on_icon_button_toggled(self, key: str, checked: bool):
        if not checked:
            return
        if key == "custom":
            if not self.ui.btn_icon_custom.has_custom_icon():
                self._choose_custom_icon()
                return
            if self.app is not None:
                self.app.set_app_icon("custom")
                if self.app._icon_choice != "custom":
                    self._clear_custom_icon()
                    return
                self.app.save_now()
            self._active_icon_choice = "custom"
            return
        self._active_icon_choice = key
        if self.app is not None:
            self.app.set_app_icon(key)
            self.app.save_now()

    def _on_hotkey_changed(self, key, editor):
        self.win.update_hotkey(editor.keySequence().toString(), key=key)
        self._refresh_hotkey_status()

    def _on_hotkey_enabled_toggled(self, key, editor, checked):
        editor.setEnabled(checked)
        self.win.set_hotkey_enabled(checked, key=key)
        self._refresh_hotkey_status()

    def _on_chart_shortcut_changed(self, action, editor):
        self.win.update_chart_shortcut(action, editor.keySequence().toString(QKeySequence.PortableText))
        self._refresh_chart_shortcut_status()

    def _on_chart_shortcut_enabled_toggled(self, action, editor, checked):
        editor.setEnabled(checked)
        self.win.set_chart_shortcut_enabled(action, checked)
        self._refresh_chart_shortcut_status()

    def _on_start_on_boot_toggled(self, checked: bool):
        self.win.start_on_boot = bool(checked)
        if self.app is not None:
            self.app.set_start_on_boot(bool(checked))
            self.app.save_now()

    def _pick_surface_color(self, attr, title, setter):
        color = self._pick_color(getattr(self.win, attr), title)
        if color.isValid():
            setter(color)
            self._refresh_color_buttons()

    def _pick_accent_color(self):
        color = self._pick_color(self.win.view_options.accent_color, "强调颜色")
        if color.isValid():
            self.win.set_view_options(accent_color=color.name(QColor.HexRgb))

    def _pick_color(self, color, title):
        base = QColor(color)
        base.setAlpha(255)
        return QColorDialog.getColor(base, self, f"选择{title}")

    def _apply_bg_style(self, surface: str, style_key: str):
        blur_key = f"{surface}_bg_blur"
        mode_key = f"{surface}_blur_mode"
        if style_key == "transparent":
            self.win.set_view_options(**{blur_key: False})
        elif macos_liquid_glass_supported():
            self.win.set_view_options(**{blur_key: True, mode_key: style_key})
        else:
            # 非 macOS 26+ 平台开启模糊时保留已保存的 macOS 材质偏好。
            self.win.set_view_options(**{blur_key: True})

    def _sync_opacity_settings(self):
        options = self.win.view_options
        sync = options.chart_sync_opacity
        blur_ok = background_blur_supported()
        glass_ok = macos_liquid_glass_supported()
        opacity_ok = opacity_supported()
        float_blur = self.win.float_blur_active
        chart_blur = self.win.chart_blur_active
        blur_tip = "" if blur_ok else background_blur_unsupported_tooltip()

        float_style = (
            "transparent" if not float_blur
            else "glass" if glass_ok and options.float_blur_mode == "glass"
            else "blur"
        )
        self._select_button(self._float_bg_style_buttons, float_style)
        self.ui.rb_float_bg_glass.setVisible(glass_ok)
        self.ui.rb_float_bg_transparent.setEnabled(True)
        self.ui.rb_float_bg_blur.setEnabled(blur_ok)
        self.ui.rb_float_bg_blur.setToolTip(blur_tip)
        self.ui.rb_float_bg_glass.setEnabled(blur_ok and glass_ok)
        self.ui.rb_float_bg_glass.setToolTip(blur_tip)
        self.ui.float_bg_style_description.setText(
            "选择模糊或液态玻璃时，浮窗整体不透明度不可调整，鼠标穿透功能将被关闭。"
            if glass_ok else
            "选择模糊时，浮窗整体不透明度不可调整，鼠标穿透功能将被关闭。"
        )

        self._set_checked_blocked(self.ui.cb_chart_sync_opacity, sync)
        chart_style = (
            "transparent" if not chart_blur
            else "glass" if glass_ok and options.chart_blur_mode == "glass"
            else "blur"
        )
        self._select_button(self._chart_bg_style_buttons, chart_style)
        self.ui.rb_chart_bg_glass.setVisible(glass_ok)
        self.ui.rb_chart_bg_transparent.setEnabled(not sync)
        self.ui.rb_chart_bg_blur.setEnabled(blur_ok and not sync)
        self.ui.rb_chart_bg_blur.setToolTip(blur_tip)
        self.ui.rb_chart_bg_glass.setEnabled(blur_ok and glass_ok and not sync)
        self.ui.rb_chart_bg_glass.setToolTip(blur_tip)
        self.ui.chart_bg_style_description.setText(
            "选择模糊或液态玻璃时，图表浮窗整体不透明度不可调整。"
            if glass_ok else
            "选择模糊时，图表浮窗整体不透明度不可调整。"
        )

        float_all_enabled = opacity_ok and not float_blur
        for control in (self.ui.slider_all_alpha, self.ui.label_all, self.ui.label_all_alpha):
            control.setEnabled(float_all_enabled)
        self.ui.slider_all_alpha.setToolTip(
            unsupported_tooltip("整体不透明度") if not opacity_ok else
            ("使用主浮窗背景模糊或液态玻璃时，整体不透明度固定为 100%" if glass_ok
             else "开启主浮窗背景模糊时，整体不透明度固定为 100%") if float_blur else ""
        )

        self.ui.slider_chart_bg_alpha.setEnabled(not sync)
        chart_all_available = opacity_ok and not chart_blur
        self.ui.slider_chart_all_alpha.setEnabled(not sync and chart_all_available)
        for control in (self.ui.label_chart_all, self.ui.label_chart_all_alpha):
            control.setEnabled(chart_all_available)
        self.ui.slider_chart_all_alpha.setToolTip(
            unsupported_tooltip("整体不透明度") if not opacity_ok else
            ("使用图表浮窗背景模糊或液态玻璃时，整体不透明度固定为 100%" if glass_ok
             else "开启图表浮窗背景模糊时，整体不透明度固定为 100%") if chart_blur else ""
        )

        for slider, label, value in (
            (self.ui.slider_bg_alpha, self.ui.label_bg_alpha, self.win.bg_alpha_pct),
            (self.ui.slider_all_alpha, self.ui.label_all_alpha, self.win.opacity_pct),
            (self.ui.slider_chart_bg_alpha, self.ui.label_chart_bg_alpha, options.chart_bg_alpha_pct),
            (self.ui.slider_chart_all_alpha, self.ui.label_chart_all_alpha, options.chart_opacity_pct),
        ):
            if not slider.isSliderDown():
                with QSignalBlocker(slider):
                    slider.setValue(value)
                label.setText(f"{slider.value()}%")

    def apply_bg_alpha(self, v: int):
        self.ui.label_bg_alpha.setText(f"{v}%")
        self.win.set_bg_alpha_percent(v)

    def apply_win_opacity(self, v: int):
        self.ui.label_all_alpha.setText(f"{v}%")
        self.win.set_window_opacity_percent(v)

    def apply_font_size(self, v: int):
        self.ui.label_current_font_size.setText(f"{v} pt")
        self.win.set_font_size(v)

    def _on_line_changed(self, v: int):
        self.ui.label_current_line_interval.setText(f"{v} px")
        self.win.set_line_extra(v)

    def _sync_click_through_from_win(self, checked: bool):
        """浮窗鼠标穿透状态变化（如快捷键触发）时同步设置窗口复选框"""
        self._set_checked_blocked(self.ui.cb_click_through, checked)

    @staticmethod
    def _set_checked_blocked(widget, checked: bool):
        """设置可勾选控件的状态，并屏蔽其 toggled 信号，避免反向触发浮窗改动。"""
        with QSignalBlocker(widget):
            widget.setChecked(bool(checked))

    def _sync_display_flags_from_win(self):
        """浮窗右键菜单等外部途径修改显示状态时，同步指标池。"""
        self._sync_metric_pool()
        self._sync_metric_options()
        self._sync_header_enabled()
        self._set_checked_blocked(self.ui.cb_head, self.win.header_visible)
        self._set_checked_blocked(self.ui.cb_grid, self.win.grid_visible)
        self._set_checked_blocked(self.ui.cb_unicolor, self.win.unicolor)
        self._refresh_color_buttons()

    def _has_update_available(self) -> bool:
        return bool(
            getattr(self.win, "has_update", False)
            or (self.app is not None and getattr(self.app, "_has_update", False))
        )

    def _version_status_dot_level(self) -> str:
        has_update = self._has_update_available()
        if self._updates is not None:
            level = self._updates.status_dot_level()
            if has_update and level == "green":
                return "yellow"
            return level
        if has_update:
            return "yellow"
        if self._manual_version_status:
            return self._manual_version_status
        return "yellow"

    def _sync_about_navigation(self, *_args):
        about_item = self.ui.settings_navigation.item(5)
        if about_item is None:
            return
        about_item.setText("关于")
        dot_status = self._version_status_dot_level()
        badge = None if dot_status == "green" else dot_status
        if about_item.data(NavigationItemDelegate.STATUS_DOT_ROLE) != badge:
            about_item.setData(NavigationItemDelegate.STATUS_DOT_ROLE, badge)
            self.ui.settings_navigation.viewport().update()

    def _release_url(self) -> str:
        links = project_links(use_gitee=self._use_gitee_links)
        release = self._updates.release if self._updates else None
        if release is not None:
            source = project_links(release.source == "Gitee")
            return source["releases"] + "/tag/" + release.tag
        return links["releases"]

    def _open_manual_download(self):
        url = project_links(use_gitee=self._use_gitee_links)["releases"]
        QDesktopServices.openUrl(QUrl(url))

    def _exec_update_dialog(
        self,
        *,
        has_update: bool,
        current_version: str,
        latest_version: str | None,
        error: str,
        state: str,
        supported: bool,
        download_url: str,
    ) -> str:
        del state, supported, download_url
        cur_v = str(current_version).lstrip("vV")
        latest_v = str(latest_version).lstrip("vV") if latest_version else ""
        env_label = platform_arch_label()
        close_text = "关闭" if sys.platform == "win32" else "好"

        box = QMessageBox(None)
        box.setWindowModality(Qt.WindowModality.ApplicationModal)
        box.setWindowTitle("检查更新")
        box.setIcon(QMessageBox.Icon.NoIcon)

        if has_update and latest_v:
            box.setText("Stock Widget 有更新可用")
            box.setInformativeText(f"最新版本 v{latest_v}，当前版本 v{cur_v} ({env_label})")
            update_btn = box.addButton("立即更新", QMessageBox.ButtonRole.AcceptRole)
            close_btn = box.addButton(close_text, QMessageBox.ButtonRole.RejectRole)
            box.setDefaultButton(update_btn)
            box.setEscapeButton(close_btn)
            box.exec()
            return "update" if box.clickedButton() is update_btn else "close"

        if latest_v:
            box.setText("Stock Widget 已是最新版本")
            box.setInformativeText(f"当前版本 v{cur_v} ({env_label})")
        else:
            box.setText("检查更新失败")
            box.setInformativeText(error or "未获取到版本信息，请稍后重试。")
        close_btn = box.addButton(close_text, QMessageBox.ButtonRole.AcceptRole)
        box.setDefaultButton(close_btn)
        box.setEscapeButton(close_btn)
        box.exec()
        return "close"

    def _setup_about(self):
        if self._updates and self._updates.release:
            self._use_gitee_links = self._updates.release.source == "Gitee"
        label = self.ui.label_about_info
        label.setWordWrap(True)
        app_version = self.app.app_version if self.app is not None else APP_VERSION
        has_update = self._has_update_available()
        latest_version = getattr(self.app, "_latest_version", None) if self.app is not None else None
        if not has_update:
            latest_version = None
        if latest_version is None and has_update and self._updates and self._updates.release:
            latest_version = self._updates.release.version
        self._sync_about_navigation()
        links = project_links(use_gitee=self._use_gitee_links)
        github_links = project_links()
        gitee_links = project_links(use_gitee=True)

        def link(url, text):
            return (
                f'<a href="{escape(url, quote=True)}" '
                f'style="text-decoration:none; color:#4a90d9;">{escape(text)}</a>'
            )

        self.ui.label_version_state.setText(f"当前版本　<b>v{escape(str(app_version))}</b>")
        state = self._updates.state if self._updates is not None else None
        if latest_version:
            url = self._release_url()
            self.ui.label_latest_version.setText(
                f'发现新版本 v{escape(str(latest_version))}&nbsp; · &nbsp;{link(url, "查看更新说明")}'
            )
            self.ui.label_latest_version.setVisible(True)
        elif state == "current" or (self._updates is None and self._manual_version_status == "green"):
            self.ui.label_latest_version.setText("当前已是最新版本")
            self.ui.label_latest_version.setVisible(True)
        elif state == "checking":
            self.ui.label_latest_version.setText("正在检查更新…")
            self.ui.label_latest_version.setVisible(True)
        elif (state == "error" and not has_update) or (self._updates is None and self._manual_version_status == "red"):
            err = (self._updates.error if self._updates is not None else self._manual_version_error).strip()
            self.ui.label_latest_version.setText(
                escape(err).replace("\n", "<br>") if err else "检查更新失败"
            )
            self.ui.label_latest_version.setVisible(True)
        else:
            self.ui.label_latest_version.setText("")
            self.ui.label_latest_version.setVisible(False)
        dot_status = self._version_status_dot_level()
        dot_tip = {"green": "已是最新", "red": "检查失败", "yellow": "待更新"}[dot_status]
        self.ui.version_status_dot.set_status(dot_status, dot_tip)
        lines = [
            f'<b>StockWidget</b>　极简桌面盯盘&nbsp; · &nbsp;© 2026 sbr0574&nbsp; · &nbsp;{link(links["license"], "Apache-2.0 License")}',
            (
                f'{link(github_links["project"], "GitHub 仓库")}&nbsp; · &nbsp;'
                f'{link(gitee_links["project"], "Gitee 镜像")}&nbsp; · &nbsp;'
                f'{link(links["readme"], "使用帮助")}&nbsp; · &nbsp;'
                f'{link(links["issues"], "问题反馈")}'
            ),
        ]
        html = "<br>".join(lines)
        label.setTextFormat(Qt.RichText)
        label.setText(html)
        label.setOpenExternalLinks(True)
        label.setTextInteractionFlags(Qt.TextBrowserInteraction)
        label.unsetCursor()

    def refresh_about(self):
        self._setup_about()

    def _show_manual_result(self, result):
        if self.isVisible():
            self._on_update_check_finished(result)

    def _check_update_manually(self):
        """后台检查更新，完成后弹窗提示结果。"""
        if self._updates:
            self._updates.check(manual=True)
            return
        channel = self.win.update_channel
        self.ui.btn_check_update.setEnabled(False)
        self.ui.btn_check_update.setText("检查中…")

        def _worker():
            errors = []
            try:
                has_update, latest_version = get_update_info(
                    self.app.app_version if self.app is not None else APP_VERSION,
                    errors=errors, channel=channel,
                )
            except Exception:
                log_error("更新检查发生异常")
                has_update, latest_version = False, None
                errors.append("更新检查发生异常")
            result = (has_update, latest_version, "\n".join(errors))
            try:
                self.update_check_finished.emit(result)
            except RuntimeError:
                if isValid(self):
                    log_error("更新检查结果发送失败")

        threading.Thread(target=_worker, daemon=True).start()

    def _on_update_check_finished(self, result):
        self.ui.btn_check_update.setEnabled(True)
        self.ui.btn_check_update.setText("检查更新")
        has_update, latest_version = result[:2]
        error = result[2] if len(result) > 2 else ""
        if has_update and latest_version:
            self._manual_version_status = "yellow"
            self._manual_version_error = ""
        elif latest_version:
            self._manual_version_status = "green"
            self._manual_version_error = ""
        else:
            self._manual_version_status = "red"
            self._manual_version_error = str(error or "")
        if self.app is not None:
            self.app._has_update = bool(has_update)
            self.app._latest_version = latest_version if has_update else None
        win = getattr(self, "win", None)
        if win is not None and hasattr(win, "set_has_update"):
            win.set_has_update(bool(has_update))
        self._setup_about()

        current_version = str(self.app.app_version if self.app is not None else APP_VERSION)
        supported = bool(self._updates is not None and self._updates.supported)
        state = self._updates.state if self._updates is not None else "idle"
        download_url = self._release_url() if (has_update and self._updates and self._updates.release) else project_links(self._use_gitee_links)["releases"]
        action = self._exec_update_dialog(
            has_update=bool(has_update and latest_version),
            current_version=current_version,
            latest_version=str(latest_version) if latest_version else None,
            error=error,
            state=state,
            supported=supported,
            download_url=download_url,
        )
        if action == "update":
            if supported:
                self._updates.request_install_when_ready()
            else:
                QDesktopServices.openUrl(QUrl(download_url))

    def nativeEvent(self, eventType, message):
        if self._titlebar_mode == "windows":
            handled = handle_windows_titlebar_event(
                self, eventType, message, is_drag_pos=self._is_titlebar_drag_pos
            )
            if handled is not None:
                return handled
        return super().nativeEvent(eventType, message)

    def changeEvent(self, event):
        super().changeEvent(event)
        if event.type() == QEvent.WindowStateChange and self._caption_bar is not None:
            self._caption_bar.sync_window_state()

    def showEvent(self, event):
        super().showEvent(event)
        if self._titlebar_mode:
            apply_integrated_titlebar(self, self._applied_dark)
        if self._caption_bar is not None:
            self._caption_bar.sync_window_state()
        sync_macos_dock_icon()
        if self._hidden_sources is not None:
            watchlist, codes = self._hidden_sources
            self._hidden_sources = None
            if watchlist is not self.win.watchlist:
                self.watchlist_editor.sync_from_watchlist(self.win.watchlist)
            if codes is not self.win.codes_list:
                self.refresh_code_search()
            self.refresh_data_state()
            self.refresh_about()
        self.data_directory_settings.sync()
        self._sync_watchlist_page_visibility(self.ui.settings_pages.currentWidget() is self.ui.watchlist)

    def hideEvent(self, event):
        super().hideEvent(event)
        sync_macos_dock_icon()
        self._hidden_sources = self.win.watchlist, self.win.codes_list
        self._sync_watchlist_page_visibility(False)

    def closeEvent(self, event):
        self._remember_current_page()
        self._sync_watchlist_page_visibility(False)
        self.watchlist_editor.close()
        super().closeEvent(event)
