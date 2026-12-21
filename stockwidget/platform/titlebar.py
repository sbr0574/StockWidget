"""设置窗口一体化标题栏：macOS FullSizeContentView 与 Windows DWM 无顶栏框架。"""

from ctypes import wintypes
from functools import lru_cache
import ctypes
import logging
import sys
import weakref

from PySide6.QtCore import QPoint
from PySide6.QtWidgets import QApplication

from stockwidget.platform.capabilities import is_cocoa, is_windows_11
from stockwidget.platform.window import _macos_appearance, _macos_blur_bridge, get_user32


_NS_WINDOW_STYLE_MASK_FULL_SIZE_CONTENT_VIEW = 1 << 15
_NS_WINDOW_TITLE_HIDDEN = 1

_GWL_STYLE = -16
_WS_CAPTION = 0x00C00000
_WS_THICKFRAME = 0x00040000
_WS_MINIMIZEBOX = 0x00020000
_WS_MAXIMIZEBOX = 0x00010000
_WS_SYSMENU = 0x00080000

_SWP_NOSIZE = 0x0001
_SWP_NOMOVE = 0x0002
_SWP_NOZORDER = 0x0004
_SWP_NOACTIVATE = 0x0010
_SWP_FRAMECHANGED = 0x0020

WM_NCCALCSIZE = 0x0083
WM_NCHITTEST = 0x0084

HTCLIENT = 1
HTCAPTION = 2
HTLEFT = 10
HTRIGHT = 11
HTTOP = 12
HTTOPLEFT = 13
HTTOPRIGHT = 14
HTBOTTOM = 15
HTBOTTOMLEFT = 16
HTBOTTOMRIGHT = 17

_SM_CXSIZEFRAME = 32
_SM_CYSIZEFRAME = 33
_SM_CXPADDEDBORDER = 92

_DWMWA_USE_IMMERSIVE_DARK_MODE = 20
_DWMWA_USE_IMMERSIVE_DARK_MODE_LEGACY = 19
_DWMWA_WINDOW_CORNER_PREFERENCE = 33
_DWMWCP_ROUND = 2


class _MARGINS(ctypes.Structure):
    _fields_ = [
        ("cxLeftWidth", ctypes.c_int),
        ("cxRightWidth", ctypes.c_int),
        ("cyTopHeight", ctypes.c_int),
        ("cyBottomHeight", ctypes.c_int),
    ]


class _NCCALCSIZE_PARAMS(ctypes.Structure):
    _fields_ = [
        ("rgrc", wintypes.RECT * 3),
        ("lppos", ctypes.c_void_p),
    ]


_INSTALLED_WIN32_HWND: weakref.WeakKeyDictionary = weakref.WeakKeyDictionary()


def integrated_titlebar_mode() -> str | None:
    """返回当前桌面平台支持的一体化标题栏模式：'macos'、'windows' 或 None。"""
    if is_cocoa():
        return "macos"
    if sys.platform == "win32":
        app = QApplication.instance()
        if app is not None and app.platformName().lower() == "windows":
            return "windows"
    return None


@lru_cache(maxsize=1)
def _get_windows_titlebar_apis():
    user32 = get_user32()
    user32.IsZoomed.argtypes = [wintypes.HWND]
    user32.IsZoomed.restype = wintypes.BOOL
    user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    user32.GetWindowRect.restype = wintypes.BOOL
    user32.GetSystemMetrics.argtypes = [ctypes.c_int]
    user32.GetSystemMetrics.restype = ctypes.c_int
    get_dpi = getattr(user32, "GetDpiForWindow", None)
    if get_dpi is not None:
        get_dpi.argtypes = [wintypes.HWND]
        get_dpi.restype = wintypes.UINT
    get_metrics_dpi = getattr(user32, "GetSystemMetricsForDpi", None)
    if get_metrics_dpi is not None:
        get_metrics_dpi.argtypes = [ctypes.c_int, wintypes.UINT]
        get_metrics_dpi.restype = ctypes.c_int
    dwmapi = ctypes.WinDLL("dwmapi", use_last_error=True)
    dwmapi.DwmExtendFrameIntoClientArea.argtypes = [wintypes.HWND, ctypes.POINTER(_MARGINS)]
    dwmapi.DwmExtendFrameIntoClientArea.restype = ctypes.c_long
    dwmapi.DwmSetWindowAttribute.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
    dwmapi.DwmSetWindowAttribute.restype = ctypes.c_long
    return user32, dwmapi


def _apply_macos_titlebar(widget, dark: bool) -> bool:
    bridge = _macos_blur_bridge()
    if bridge is None:
        return False
    try:
        ns_view = int(widget.winId())
        sel = bridge["sel"]
        ns_window = bridge["ptr"](ns_view, sel(b"window"))
        if not ns_window:
            return False
        mask = bridge["ulong"](ns_window, sel(b"styleMask"))
        if not (mask & _NS_WINDOW_STYLE_MASK_FULL_SIZE_CONTENT_VIEW):
            bridge["void_ulong"](
                ns_window, sel(b"setStyleMask:"), mask | _NS_WINDOW_STYLE_MASK_FULL_SIZE_CONTENT_VIEW
            )
        bridge["void_bool"](ns_window, sel(b"setTitlebarAppearsTransparent:"), True)
        bridge["void_long"](ns_window, sel(b"setTitleVisibility:"), _NS_WINDOW_TITLE_HIDDEN)
        appearance = _macos_appearance(bridge, dark)
        if appearance:
            bridge["void_ptr"](ns_window, sel(b"setAppearance:"), appearance)
        return True
    except Exception:
        logging.getLogger(__name__).debug("macOS 一体化标题栏设置失败", exc_info=True)
        return False


def _apply_windows_titlebar(widget, dark: bool) -> bool:
    try:
        hwnd = int(widget.winId())
        user32, dwmapi = _get_windows_titlebar_apis()
        required = _WS_CAPTION | _WS_THICKFRAME | _WS_MINIMIZEBOX | _WS_MAXIMIZEBOX | _WS_SYSMENU
        style = user32.GetWindowLongW(hwnd, _GWL_STYLE)
        first_install = _INSTALLED_WIN32_HWND.get(widget) != hwnd
        if (style & required) != required:
            user32.SetWindowLongW(hwnd, _GWL_STYLE, style | required)
            first_install = True
        margins = _MARGINS(0, 0, 1, 0)
        dwmapi.DwmExtendFrameIntoClientArea(hwnd, ctypes.byref(margins))
        dark_value = ctypes.c_int(1 if dark else 0)
        if dwmapi.DwmSetWindowAttribute(
            hwnd, _DWMWA_USE_IMMERSIVE_DARK_MODE, ctypes.byref(dark_value), ctypes.sizeof(dark_value)
        ) != 0:
            dwmapi.DwmSetWindowAttribute(
                hwnd, _DWMWA_USE_IMMERSIVE_DARK_MODE_LEGACY, ctypes.byref(dark_value), ctypes.sizeof(dark_value)
            )
        if is_windows_11():
            corner = ctypes.c_int(_DWMWCP_ROUND)
            dwmapi.DwmSetWindowAttribute(
                hwnd, _DWMWA_WINDOW_CORNER_PREFERENCE, ctypes.byref(corner), ctypes.sizeof(corner)
            )
        if first_install:
            _INSTALLED_WIN32_HWND[widget] = hwnd
            user32.SetWindowPos(
                hwnd, 0, 0, 0, 0, 0,
                _SWP_NOMOVE | _SWP_NOSIZE | _SWP_NOZORDER | _SWP_NOACTIVATE | _SWP_FRAMECHANGED,
            )
        return True
    except Exception:
        logging.getLogger(__name__).debug("Windows 一体化标题栏设置失败", exc_info=True)
        return False


def apply_integrated_titlebar(widget, dark: bool) -> str | None:
    """将设置窗口切换为无独立顶栏样式，并同步原生外观。"""
    mode = integrated_titlebar_mode()
    if mode == "macos":
        return "macos" if _apply_macos_titlebar(widget, dark) else None
    if mode == "windows":
        return "windows" if _apply_windows_titlebar(widget, dark) else None
    return None


def _windows_maximized_frame_insets(user32, hwnd) -> tuple[int, int]:
    get_dpi = getattr(user32, "GetDpiForWindow", None)
    get_metrics_dpi = getattr(user32, "GetSystemMetricsForDpi", None)
    if get_dpi is not None and get_metrics_dpi is not None:
        dpi = int(get_dpi(hwnd) or 96)
        padded = int(get_metrics_dpi(_SM_CXPADDEDBORDER, dpi))
        return (
            int(get_metrics_dpi(_SM_CXSIZEFRAME, dpi)) + padded,
            int(get_metrics_dpi(_SM_CYSIZEFRAME, dpi)) + padded,
        )
    padded = int(user32.GetSystemMetrics(_SM_CXPADDEDBORDER))
    return (
        int(user32.GetSystemMetrics(_SM_CXSIZEFRAME)) + padded,
        int(user32.GetSystemMetrics(_SM_CYSIZEFRAME)) + padded,
    )


def handle_windows_titlebar_event(widget, event_type, message, *, is_drag_pos):
    """处理 Windows WM_NCCALCSIZE / WM_NCHITTEST，保留原生缩放、阴影、圆角与 Aero Snap。"""
    if event_type not in (b"windows_generic_MSG", "windows_generic_MSG"):
        return None
    try:
        msg = wintypes.MSG.from_address(int(message))
    except (TypeError, ValueError):
        return None

    if msg.message == WM_NCCALCSIZE:
        if msg.wParam:
            try:
                user32, _dwmapi = _get_windows_titlebar_apis()
                if user32.IsZoomed(msg.hWnd):
                    params = _NCCALCSIZE_PARAMS.from_address(int(msg.lParam))
                    inset_x, inset_y = _windows_maximized_frame_insets(user32, msg.hWnd)
                    params.rgrc[0].left += inset_x
                    params.rgrc[0].top += inset_y
                    params.rgrc[0].right -= inset_x
                    params.rgrc[0].bottom -= inset_y
            except Exception:
                logging.getLogger(__name__).debug("Windows 最大化客户区修正失败", exc_info=True)
        return True, 0

    if msg.message == WM_NCHITTEST:
        try:
            user32, _dwmapi = _get_windows_titlebar_apis()
            rect = wintypes.RECT()
            if not user32.GetWindowRect(msg.hWnd, ctypes.byref(rect)):
                return None
            gx = ctypes.c_short(int(msg.lParam) & 0xFFFF).value
            gy = ctypes.c_short((int(msg.lParam) >> 16) & 0xFFFF).value
            dpr = max(1.0, float(widget.devicePixelRatioF()))
            maximized = bool(user32.IsZoomed(msg.hWnd))
            if not maximized:
                border = max(5, round(6 * dpr))
                left = gx < rect.left + border
                right = gx >= rect.right - border
                top = gy < rect.top + border
                bottom = gy >= rect.bottom - border
                if top and left:
                    return True, HTTOPLEFT
                if top and right:
                    return True, HTTOPRIGHT
                if bottom and left:
                    return True, HTBOTTOMLEFT
                if bottom and right:
                    return True, HTBOTTOMRIGHT
                if top:
                    return True, HTTOP
                if bottom:
                    return True, HTBOTTOM
                if left:
                    return True, HTLEFT
                if right:
                    return True, HTRIGHT
            local = QPoint(int((gx - rect.left) / dpr), int((gy - rect.top) / dpr))
            if is_drag_pos(local):
                return True, HTCAPTION
        except Exception:
            logging.getLogger(__name__).debug("Windows 命中测试处理失败", exc_info=True)
    return None
