# -*- coding: utf-8 -*-
"""应用装配层：创建各层对象、连接信号、处理托盘与后台任务。

本模块只负责“组装”各层，不含界面细节（见 ui/）与数据/网络细节（见 data/）。
"""

import os
import sys
import threading

from PySide6.QtCore import Qt, QPoint, QTimer, Signal
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication, QMessageBox

import resources.resources_rc  # noqa: F401  加载 Qt 内嵌资源（图标、内置代码列表）

from stockwidget.constants import APP_NAME, APP_VERSION, CONFIG_FILE, DEFAULT_APP_ICON
from stockwidget.core.config_store import (
    CLEAR_BACKUP, CONFIG_BACKUP, INSTALL_LOCATION, ConfigurationReadError, cache_root, config_paths, history_cache_dir,
    load_startup_configuration, prepare_data_directory, save_file,
)
from stockwidget.core.window_rules import best_screen
from stockwidget.data.bar_cache import BarCache
from stockwidget.data.code_lists import CODES_RETRY_SECONDS, CodeListManager
from stockwidget.ui.updates import UpdateController
from stockwidget.diagnostics import capture_startup_errors, log_error
from stockwidget.platform.autostart import set_start_on_boot
from stockwidget.platform.capabilities import hide_tray_icon_supported, menubar_supported
from stockwidget.platform.window import install_macos_dock_reopen_handler, sync_macos_dock_icon
from stockwidget.ui.settings.dialog import SettingsDialog
from stockwidget.ui.controls.style import ApplicationTheme
from stockwidget.ui.menus import TrayIcon
from stockwidget.ui.floating.menubar import MenuBarController
from stockwidget.ui.floating.widget import FloatLabel
from stockwidget.ui.floating.taskbar import TaskbarController


# 保留各系列原始资源文件名。配置键用亮暗版本与系列名区分。
_ICON_FILES = {
    "Light_Classic": "StockWidget", "Dark_Classic": "DarkSW",
    "Light_Focus": "Light_Focus", "Dark_Focus": "Dark_Focus",
    "Light_Glass": "Light_Default", "Dark_Glass": "Dark_Default",
}
_TRAY_TEMPLATE_FILES = {
    "Classic": "ClassicTemplate",
    "Focus": "FocusTemplate",
    "Glass": "DefaultTemplate",
}
_LEGACY_ICONS = {
    "default": "Light_Classic", "dark": "Dark_Classic",
    "lightG": "Light_Glass", "darkG": "Dark_Glass",
}


def _normalize_icon_choice(value) -> str:
    if not isinstance(value, str):
        return DEFAULT_APP_ICON
    choice = _LEGACY_ICONS.get(value, value)
    return choice if choice == "custom" or choice in _ICON_FILES else DEFAULT_APP_ICON


def _tray_icon(choice: str, app_icon: QIcon) -> QIcon:
    if sys.platform != "darwin" or choice == "custom":
        return app_icon
    family = choice.split("_", 1)[1] if "_" in choice else "Classic"
    template = _TRAY_TEMPLATE_FILES.get(family, "ClassicTemplate")
    mask = QIcon(f":/{template}.png")
    mask.addFile(f":/{template}@2x.png")
    mask.setIsMask(True)
    return mask


def _load_custom_icon(path) -> tuple[str, QIcon]:
    """返回规范化的有效本地图标路径及图标；无效时返回空值。"""
    if not isinstance(path, str) or not path.strip():
        return "", QIcon()
    normalized = os.path.abspath(os.path.expanduser(path.strip()))
    if not os.path.isfile(normalized):
        return "", QIcon()
    icon = QIcon(normalized)
    if icon.isNull():
        return "", QIcon()
    return normalized, icon


def _read_startup_config():
    while True:
        try:
            return load_startup_configuration()
        except ConfigurationReadError as error:
            log_error("启动配置读取失败")
            hint = ("请检查安装目录的读取权限及配置、缓存位置记录，然后重试。"
                    if os.path.basename(str(error)) == INSTALL_LOCATION else
                    f"请检查权限或文件内容。如需恢复，可先另存原件，再用同目录下的 {CONFIG_BACKUP}（如有）替换原件，然后重试。")
            answer = QMessageBox.critical(
                None, "配置读取失败",
                f"无法读取配置，已保留原文件。\n{error}\n\n{hint}",
                QMessageBox.Retry | QMessageBox.Close, QMessageBox.Retry)
            if answer != QMessageBox.Retry:
                raise SystemExit(1)


class App(QApplication):
    codes_loaded = Signal(object)
    codes_refresh_finished = Signal(object)
    save_state_changed = Signal()

    def __init__(self, argv):
        if sys.platform == "win32":
            # Keep small strokes grid-fitted with grayscale antialiasing in the Windows Qt backend.
            os.environ.setdefault("QT_QPA_PLATFORM", "windows:fontengine=freetype")
        super().__init__(argv)
        self.app_version = APP_VERSION
        self.pending_data_directory = None
        self.save_error = ""
        self._save_error_reported = False
        try:
            with capture_startup_errors(config_paths):
                sync_macos_dock_icon()
                cfg = _read_startup_config()
                # 以迁移或回退完成后的配置为准，必须早于浮窗及代码表触发的自动保存。
                self._open_initial_watchlist = not cfg and not os.path.lexists(os.path.join(config_paths(), CONFIG_FILE))
        except OSError:
            log_error("程序数据目录初始化失败")
            QMessageBox.critical(None, "程序数据目录错误", "无法完成程序数据迁移或旧目录清理，请检查目录权限与可用性。迁移失败时不会删除旧目录。")
            raise SystemExit(1)
        self.custom_cache_root = cache_root() if cache_root() != config_paths() else None
        self.code_manager = CodeListManager()

        self.setQuitOnLastWindowClosed(False)
        self.theme = ApplicationTheme(self)

        # 加载图标
        self._icon_choice = _normalize_icon_choice(cfg.get("app_icon"))
        self._custom_icon_path, custom_icon = _load_custom_icon(
            cfg.get("custom_icon_path")
        )
        if self._icon_choice == "custom" and custom_icon.isNull():
            self._icon_choice = DEFAULT_APP_ICON
        app_icon = self.find_icon(self._icon_choice)
        self.setWindowIcon(app_icon)

        # 初始化浮窗
        self.win = FloatLabel(cfg, {})
        self._last_dock_icon_pref = None
        self._start_on_boot = bool(cfg.get("start_on_boot", False))
        self.set_start_on_boot(self._start_on_boot)  # 应用配置中的开机自启
        self.win.set_on_change(self.save_now)
        self.win.set_open_settings_callback(self.open_settings)
        self.win.set_quit_callback(self.quit_app)
        install_macos_dock_reopen_handler(self._on_dock_icon_clicked)

        # 初始化托盘（菜单与点击行为封装在 ui/menus.py，按平台区分）
        self.tray = TrayIcon(
            _tray_icon(self._icon_choice, app_icon),
            APP_NAME,
            on_toggle=self.toggle_win,
            on_open_settings=self.open_settings,
            on_quit=self.quit_app,
            source=self.win,
        )
        self.win.view_options_changed.connect(self._sync_application_options)
        self._sync_application_options()

        # 启动浮窗
        self.settings_dlg = None
        self._last_settings_page = 0
        if menubar_supported():
            self.taskbar = None
            self.menubar = MenuBarController(self.win, self.open_settings, self, tray=self.tray)
            self.aboutToQuit.connect(self.menubar.close)
            self.menubar.apply_mode()
        else:
            self.menubar = None
            self.taskbar = TaskbarController(self.win, self.open_settings, self)
            self.aboutToQuit.connect(self.taskbar.close)
            self.taskbar.apply_mode()
        if self.win.isVisible():
            self.win.raise_()
            self.win.activateWindow()
            self.win.setFocus(Qt.ActiveWindowFocusReason)

        # 应用更新检查和市场代码刷新分别在后台执行，避免网络请求阻塞界面。
        self._has_update = False
        self._latest_version = None
        self._codes_local_ready = False
        self._codes_refresh_running = False
        self._codes_retry_timer = QTimer(self)
        self._codes_retry_timer.setSingleShot(True)
        self._codes_retry_timer.timeout.connect(self._start_codes_refresh)
        self.updates = UpdateController(self.win, self._restart_for_update, self)
        self.win.set_install_update_callback(self.updates.install)
        self.updates.changed.connect(self._on_update_changed)
        self.aboutToQuit.connect(self.updates.stop)
        self.codes_loaded.connect(self._on_codes_loaded)
        self.codes_refresh_finished.connect(self._on_codes_refresh_finished)
        self.updates.startup(argv=argv[1:])
        self._start_codes_initialization()

    def find_icon(self, choice: str) -> QIcon:
        if choice == "custom":
            _path, icon = _load_custom_icon(self._custom_icon_path)
            if not icon.isNull():
                return icon
        file_type = ".icns" if sys.platform == "darwin" else ".ico"
        filename = _ICON_FILES.get(choice, _ICON_FILES[DEFAULT_APP_ICON])
        return QIcon(":/" + filename + file_type)

    def toggle_win(self):
        self.win.toggle_win()

    def _on_dock_icon_clicked(self) -> bool:
        win = getattr(self, "win", None)
        if win is None or not win.view_options.show_dock_icon:
            return False
        self.toggle_win()
        return True

    def _sync_application_options(self):
        options = self.win.view_options
        self.theme.set_mode(options.color_mode, accent=None if options.accent_follow_system else options.accent_color)
        if getattr(self, "menubar", None) is None:
            self.tray.setVisible(not (hide_tray_icon_supported() and options.hide_tray_icon))
        dock_pref = bool(getattr(options, "show_dock_icon", False))
        if dock_pref != getattr(self, "_last_dock_icon_pref", None):
            self._last_dock_icon_pref = dock_pref
            sync_macos_dock_icon(dock_pref)

    def open_settings(self, *, page=None):
        target_page = (
            SettingsDialog.resolve_page_index(page)
            if page is not None
            else getattr(self, "_last_settings_page", 0)
        )
        first_open = self.settings_dlg is None
        if first_open:
            try:
                self.settings_dlg = SettingsDialog(self.win, app=self, initial_page=target_page)
            except Exception as exc:
                log_error("设置窗口初始化失败")
                QMessageBox.critical(None, "设置窗口错误", f"无法打开设置窗口：\n{exc}")
                return
        elif page is not None or not self.settings_dlg.isVisible():
            self.settings_dlg.show_page(target_page)
        screens = QApplication.screens()
        target = None
        if self.win.display_mode == "taskbar" and getattr(self, "taskbar", None) is not None:
            target = self.taskbar.screen()
        elif self.win.display_mode == "menubar" and getattr(self, "menubar", None) is not None:
            target = self.menubar.screen()
        if target is None:
            bounds = best_screen(*self.win.position_controller.full_geometry().getRect(),
                                 [s.geometry().getRect() for s in screens])
            target = next((s for s in screens if s.geometry().getRect() == bounds), QApplication.primaryScreen())
        self.settings_dlg.winId()
        self.settings_dlg.windowHandle().setScreen(target)
        screen = target.availableGeometry()
        if first_open:
            self.settings_dlg.adjustSize()
        cx = screen.left() + (screen.width() - self.settings_dlg.width()) // 2
        cy = screen.top() + (screen.height() - self.settings_dlg.height()) // 2
        self.settings_dlg.move(QPoint(cx, cy))
        if self.settings_dlg.isMinimized():
            self.settings_dlg.showNormal()
        self.settings_dlg.show()
        self.settings_dlg.raise_()
        self.settings_dlg.activateWindow()

    def _on_update_changed(self):
        self.win.set_update_ready(self.updates.state == "ready")
        self.win.set_installing_update(self.updates.installing_on_startup)
        available = self.updates.available
        version = self.updates.release.version if available else None
        if (available, version) != (self._has_update, self._latest_version):
            self._on_network_finished({"has_update": available, "latest_version": version})
        elif self.settings_dlg is not None and self.settings_dlg.isVisible():
            try:
                self.settings_dlg.refresh_about()
            except Exception:
                log_error("关于页刷新失败")

    def _restart_for_update(self, work):
        self.win.history.flush_popup_state()
        if not self.save_now():
            return False
        (work / "install").touch(exist_ok=False)
        self.tray.hide()
        self.quit()
        return True

    def _start_codes_initialization(self):
        """浮窗显示后再从 qrc/缓存构建代码索引。"""

        def _worker():
            try:
                codes = self.code_manager.load_local()
            except Exception:
                log_error("本地代码列表加载失败")
                codes = {}
            self.codes_loaded.emit(codes)

        threading.Thread(target=_worker, daemon=True).start()

    def _schedule_codes_refresh(self, delay_seconds: int):
        self._codes_retry_timer.start(max(1, int(delay_seconds)) * 1000)

    def _on_codes_loaded(self, codes: dict):
        self._codes_local_ready = True
        self.win.set_codes_list(codes)
        first_run = getattr(self, "_open_initial_watchlist", False)
        self._open_initial_watchlist = False
        self.save_now()
        if self.settings_dlg is not None and self.settings_dlg.isVisible():
            self.settings_dlg.refresh_data_state()
            self.settings_dlg.refresh_code_search()
        elif first_run and self.settings_dlg is None:
            self.open_settings(page="watchlist")
        self._start_codes_refresh()

    def _start_codes_refresh(self):
        """进入缓存状态，并在后台检查状态清单及同步代码文件。"""
        if self._codes_refresh_running or not self._codes_local_ready:
            return

        self._codes_refresh_running = True
        self.code_manager.begin_remote_check()
        if self.settings_dlg is not None and self.settings_dlg.isVisible():
            try:
                self.settings_dlg.refresh_data_state()
            except Exception:
                log_error("证券数据状态刷新失败")

        def _worker():
            try:
                result = self.code_manager.sync_remote()
            except Exception:
                log_error("代码列表更新失败")
                state, state_date = self.code_manager.state()
                result = {
                    "state": state,
                    "date": state_date,
                    "retry_seconds": CODES_RETRY_SECONDS,
                    "updated": (),
                }
            self.codes_refresh_finished.emit(result)

        threading.Thread(target=_worker, daemon=True).start()

    def _on_network_finished(self, result: dict):
        self._has_update = bool(result.get("has_update"))
        self._latest_version = result.get("latest_version") if self._has_update else None
        self.win.set_has_update(self._has_update)
        if self.settings_dlg is not None and self.settings_dlg.isVisible():
            try:
                self.settings_dlg.refresh_about()
            except Exception:
                log_error("关于页刷新失败")

    def _on_codes_refresh_finished(self, result: dict):
        self._codes_refresh_running = False
        changed = bool(result.get("updated", True))
        if changed:
            self.win.set_codes_list(self.code_manager.codes())
        if self.settings_dlg is not None and self.settings_dlg.isVisible():
            try:
                self.settings_dlg.refresh_data_state()
                if changed:
                    self.settings_dlg.refresh_code_search()
            except Exception:
                log_error("证券数据刷新失败")
        retry_seconds = result.get("retry_seconds")
        if retry_seconds:
            self._schedule_codes_refresh(retry_seconds)

    def code_data_state(self) -> tuple:
        """市场代码数据状态与更新日期。"""
        return self.code_manager.state()

    def code_data_error(self) -> str:
        return self.code_manager.last_error()

    def code_data_stats(self) -> list[dict]:
        """各分类代码列表的证券数量与更新时间。"""
        return self.code_manager.category_stats()

    def quit_app(self):
        try:
            win = getattr(self, "win", None)
            if win is not None and hasattr(win, "history"):
                win.history.flush_popup_state()
            self.save_now()
        finally:
            self.tray.hide()
            self.quit()

    def current_config(self):
        cfg = self.win.current_config()
        cfg['app_icon'] = self._icon_choice
        if self._custom_icon_path:
            cfg['custom_icon_path'] = self._custom_icon_path
        cfg['start_on_boot'] = self._start_on_boot
        return cfg

    def save_now(self) -> bool:
        try:
            save_file(self.current_config(), CONFIG_FILE, directory=self.pending_data_directory)
        except OSError:
            log_error("配置保存失败")
            message = "无法保存设置，请检查数据目录的写入权限或可用空间。当前更改尚未保存。"
            if self.save_error != message:
                self.save_error = message
                self.save_state_changed.emit()
            if not self._save_error_reported and hasattr(self, "tray"):
                self._save_error_reported = True
                self.tray.showMessage(APP_NAME, message)
            return False
        if self.save_error:
            self.save_error = ""
            self.save_state_changed.emit()
        self._save_error_reported = False
        return True

    def backup_before_clear(self):
        """独立保留最近一次批量清空前的配置，启动备份不会覆盖它。"""
        save_file(self.current_config(), CLEAR_BACKUP, directory=self.pending_data_directory)

    def change_data_directory(self, directory: str, *, cache_directory: str | None = None, run_copy=None):
        """缓存选择留空表示沿用当前选择，传空字符串则恢复跟随配置目录。"""
        cache = getattr(self, "custom_cache_root", None) if cache_directory is None else cache_directory
        directory = os.path.realpath(os.path.expanduser(directory))
        cache = os.path.realpath(os.path.expanduser(cache)) if cache else None
        cfg = prepare_data_directory(directory, self.current_config, cache_directory=cache, run_copy=run_copy)
        self.custom_cache_root = cache if cache and os.path.normcase(cache) != os.path.normcase(directory) else None
        self.pending_data_directory = directory if os.path.normcase(os.path.realpath(directory)) != os.path.normcase(
            os.path.realpath(config_paths())) else None
        self._custom_icon_path = cfg.get("custom_icon_path", "")
        self.save_error = ""
        self._save_error_reported = False
        self.save_state_changed.emit()

    def clear_history_cache(self) -> bool:
        cleared = self.win.history.clear_cache()
        selected = getattr(self, "custom_cache_root", None) or self.pending_data_directory or config_paths()
        pending = os.path.join(selected, "cache")
        if os.path.realpath(pending) != os.path.realpath(history_cache_dir()):
            cleared = BarCache(pending).clear() and cleared
        return cleared

    def set_app_icon(self, choice):
        """窗口使用彩色图标，macOS 独立和组合菜单栏共用同一模板。"""
        choice = _normalize_icon_choice(choice)
        if choice == "custom":
            self._custom_icon_path, icon = _load_custom_icon(self._custom_icon_path)
            if icon.isNull():
                choice = DEFAULT_APP_ICON
        if choice != "custom":
            icon = self.find_icon(choice)
        self._icon_choice = choice
        self.setWindowIcon(icon)
        self.tray.setIcon(_tray_icon(choice, icon))
        if getattr(self, "menubar", None) is not None:
            self.menubar.refresh()

    def set_custom_icon(self, path: str) -> bool:
        """校验并立即应用一个本地图标文件。"""
        normalized, icon = _load_custom_icon(path)
        if icon.isNull():
            return False
        self._custom_icon_path = normalized
        self._icon_choice = "custom"
        self.setWindowIcon(icon)
        self.tray.setIcon(icon)
        if getattr(self, "menubar", None) is not None:
            self.menubar.refresh()
        return True

    def clear_custom_icon(self):
        """清除自定义图标地址并恢复默认内置图标。"""
        self._custom_icon_path = ""
        self.set_app_icon(DEFAULT_APP_ICON)

    def set_start_on_boot(self, enabled: bool):
        """启用或禁用开机自启（Windows/Linux/macOS），由平台支持层统一实现。"""
        self._start_on_boot = enabled
        self.win.start_on_boot = bool(enabled)
        set_start_on_boot(enabled, APP_NAME)
