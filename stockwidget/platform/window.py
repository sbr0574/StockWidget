"""浮窗原生能力：无激活置顶、鼠标穿透、背景模糊与光标。"""

from ctypes import wintypes
from functools import lru_cache
import ctypes
import ctypes.util
import logging
import sys
import weakref

from PySide6.QtCore import QEvent, QObject, QTimer, Qt

from stockwidget.platform.capabilities import (
    is_cocoa,
    is_kde_x11,
    is_windows_11,
    is_x11,
    macos_liquid_glass_supported,
)


_MACOS_DOCK_REOPEN_CALLBACK = None
_MACOS_DOCK_REOPEN_INSTALLED = set()
_MACOS_DOCK_REOPEN_TRAMPOLINES = []


def sync_macos_dock_icon(always_show: bool | None = None):
    """Normal visible windows or always_show preference keep a Dock entry."""
    if not is_cocoa():
        return
    from PySide6.QtWidgets import QApplication
    if always_show is None:
        app = QApplication.instance()
        win = getattr(app, "win", None) if app is not None else None
        options = getattr(win, "view_options", None) if win is not None else None
        always_show = bool(getattr(options, "show_dock_icon", False))
    if always_show:
        _set_macos_activation_policy(0)
        return
    visible = any(window.isVisible() and window.windowType() == Qt.Window
                  for window in QApplication.topLevelWidgets())
    _set_macos_activation_policy(0 if visible else 1)


def install_macos_dock_reopen_handler(callback):
    """在 macOS 上响应程序坞图标点击（保留原委托实现）。"""
    global _MACOS_DOCK_REOPEN_CALLBACK
    _MACOS_DOCK_REOPEN_CALLBACK = callback
    if not is_cocoa():
        return False
    try:
        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        objc.objc_getClass.argtypes = [ctypes.c_char_p]
        objc.objc_getClass.restype = ctypes.c_void_p
        objc.object_getClass.argtypes = [ctypes.c_void_p]
        objc.object_getClass.restype = ctypes.c_void_p
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        objc.class_getInstanceMethod.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        objc.class_getInstanceMethod.restype = ctypes.c_void_p
        objc.method_getImplementation.argtypes = [ctypes.c_void_p]
        objc.method_getImplementation.restype = ctypes.c_void_p
        objc.method_getTypeEncoding.argtypes = [ctypes.c_void_p]
        objc.method_getTypeEncoding.restype = ctypes.c_char_p
        objc.class_addMethod.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_char_p]
        objc.class_addMethod.restype = ctypes.c_bool
        objc.class_replaceMethod.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_char_p]
        objc.class_replaceMethod.restype = ctypes.c_void_p

        send_ptr = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc))
        ns_app = send_ptr(objc.objc_getClass(b"NSApplication"), objc.sel_registerName(b"sharedApplication"))
        delegate = send_ptr(ns_app, objc.sel_registerName(b"delegate")) if ns_app else None
        if not delegate:
            return False
        delegate_cls = objc.object_getClass(delegate)
        if not delegate_cls or delegate_cls in _MACOS_DOCK_REOPEN_INSTALLED:
            return bool(delegate_cls)
        selector = objc.sel_registerName(b"applicationShouldHandleReopen:hasVisibleWindows:")
        signature = ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_bool)
        method = objc.class_getInstanceMethod(delegate_cls, selector)
        original = signature(objc.method_getImplementation(method)) if method else None
        encoding = objc.method_getTypeEncoding(method) if method else b"B@:@B"

        @signature
        def _reopen(self_obj, cmd, app_obj, has_visible):
            try:
                cb = _MACOS_DOCK_REOPEN_CALLBACK
                if callable(cb) and cb():
                    return False
            except Exception:
                logging.getLogger(__name__).debug("程序坞点击回调失败", exc_info=True)
            if original is not None:
                return bool(original(self_obj, cmd, app_obj, has_visible))
            return True

        _MACOS_DOCK_REOPEN_TRAMPOLINES.append(_reopen)
        func_ptr = ctypes.cast(_reopen, ctypes.c_void_p)
        if method:
            objc.class_replaceMethod(delegate_cls, selector, func_ptr, encoding)
        else:
            objc.class_addMethod(delegate_cls, selector, func_ptr, encoding)
        _MACOS_DOCK_REOPEN_INSTALLED.add(delegate_cls)
        return True
    except Exception:
        logging.getLogger(__name__).debug("安装程序坞点击监听失败", exc_info=True)
        return False


def _set_macos_activation_policy(policy):
    try:
        import ctypes.util
        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        objc.objc_getClass.argtypes = [ctypes.c_char_p]
        objc.objc_getClass.restype = ctypes.c_void_p
        objc.object_getClass.argtypes = [ctypes.c_void_p]
        objc.object_getClass.restype = ctypes.c_void_p
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        pointer = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc))
        ns_app = pointer(objc.objc_getClass(b"NSApplication"), objc.sel_registerName(b"sharedApplication"))
        setter = ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long)(("objc_msgSend", objc))
        setter(ns_app, objc.sel_registerName(b"setActivationPolicy:"), policy)
    except Exception:
        logging.getLogger(__name__).debug("程序坞图标更新失败", exc_info=True)


@lru_cache(maxsize=1)
def get_user32():
    # 延迟加载，其他平台导入此模块时不访问 Windows DLL。
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.GetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int]
    user32.GetWindowLongW.restype = wintypes.LONG
    user32.SetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int, wintypes.LONG]
    user32.SetWindowLongW.restype = wintypes.LONG
    user32.SetWindowPos.argtypes = [
        wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
        ctypes.c_int, ctypes.c_int, wintypes.UINT,
    ]
    user32.SetWindowPos.restype = wintypes.BOOL
    user32.LoadCursorW.argtypes = [wintypes.HINSTANCE, ctypes.c_void_p]
    user32.LoadCursorW.restype = wintypes.HANDLE
    user32.SetCursor.argtypes = [wintypes.HANDLE]
    user32.SetCursor.restype = wintypes.HANDLE
    return user32


def set_windows_arrow_cursor():
    """Popup 捕获期间，直接恢复不会收到 WM_SETCURSOR 的窗口光标。"""
    user32 = get_user32()
    user32.SetCursor(user32.LoadCursorW(None, ctypes.c_void_p(32512)))


def ensure_topmost(widget) -> bool:
    """抬升 Windows 浮窗，保持当前位置、尺寸和前台输入焦点。"""
    if sys.platform != "win32":
        return False
    HWND_TOPMOST = -1
    SWP_NOSIZE = 0x0001
    SWP_NOMOVE = 0x0002
    SWP_NOACTIVATE = 0x0010
    try:
        if not get_user32().SetWindowPos(
            int(widget.winId()), HWND_TOPMOST, 0, 0, 0, 0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        ):
            raise ctypes.WinError(ctypes.get_last_error())
    except OSError:
        logging.getLogger(__name__).debug("原生置顶失败", exc_info=True)
        return False
    return True


# Cocoa 的非 key、非 utility 窗口需直接同步 NSCursor。
_MACOS_CURSOR_NAMES = {
    Qt.ArrowCursor: (b"arrowCursor",),
    Qt.SizeHorCursor: (b"_windowResizeEastWestCursor", b"resizeLeftRightCursor"),
    Qt.SizeVerCursor: (b"_windowResizeNorthSouthCursor", b"resizeUpDownCursor"),
    Qt.SizeFDiagCursor: (b"_windowResizeNorthWestSouthEastCursor",),
    Qt.SizeBDiagCursor: (b"_windowResizeNorthEastSouthWestCursor",),
}
# AppKit 的 NSCursorFrameResizePosition 值，供 macOS 15 起的公开接口使用。
_MACOS_FRAME_RESIZE_POSITIONS = {
    Qt.SizeVerCursor: 1,  # Top
    Qt.SizeHorCursor: 2,  # Left
    Qt.SizeFDiagCursor: 3,  # TopLeft
    Qt.SizeBDiagCursor: 9,  # TopRight
}


@lru_cache(maxsize=1)
def _macos_cursor_bridge():
    """缓存系统光标与调用入口，保留 AppKit 引用。"""
    try:
        import ctypes.util
        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        appkit = ctypes.CDLL(ctypes.util.find_library("AppKit"))
        objc.objc_getClass.argtypes = [ctypes.c_char_p]
        objc.objc_getClass.restype = ctypes.c_void_p
        objc.object_getClass.argtypes = [ctypes.c_void_p]
        objc.object_getClass.restype = ctypes.c_void_p
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        send_pointer = ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc))
        send_bool = ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc))
        send_void = ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p)(
            ("objc_msgSend", objc))
        send_frame_cursor = ctypes.CFUNCTYPE(
            ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long, ctypes.c_long,
        )(("objc_msgSend", objc))
        ns_cursor = objc.objc_getClass(b"NSCursor")
        if not ns_cursor:
            return None
        responds = objc.sel_registerName(b"respondsToSelector:")
        frame_selector = objc.sel_registerName(b"frameResizeCursorFromPosition:inDirections:")
        has_frame_cursor = send_bool(ns_cursor, responds, frame_selector)
        set_cursor = objc.sel_registerName(b"set")
        cursors = {}
        for shape, names in _MACOS_CURSOR_NAMES.items():
            for name in names:
                selector = objc.sel_registerName(name)
                if not send_bool(ns_cursor, responds, selector):
                    continue
                cursor = send_pointer(ns_cursor, selector)
                if cursor:
                    cursors[shape] = cursor
                break
            if shape not in cursors and has_frame_cursor and shape in _MACOS_FRAME_RESIZE_POSITIONS:
                cursor = send_frame_cursor(ns_cursor, frame_selector,
                                           _MACOS_FRAME_RESIZE_POSITIONS[shape], 3)
                if cursor:
                    cursors[shape] = cursor
        return cursors, lambda cursor: send_void(cursor, set_cursor), appkit
    except Exception:
        logging.getLogger(__name__).debug("macOS 原生光标初始化失败", exc_info=True)
        return None


def set_macos_cursor(shape) -> bool:
    """设置 Cocoa 浮窗的系统光标。"""
    if not is_cocoa():
        return False
    bridge = _macos_cursor_bridge()
    cursor = bridge[0].get(shape) if bridge else None
    if not cursor:
        return False
    try:
        bridge[1](cursor)
    except Exception:
        logging.getLogger(__name__).debug("macOS 原生光标设置失败", exc_info=True)
        return False
    return True


def apply_click_through(widget, enable: bool) -> None:
    """Windows 使用扩展样式；Cocoa / X11 由 Qt 管理原生输入透明状态。"""
    system = sys.platform
    if system == "win32":
        _click_through_windows(widget, enable)
    elif is_cocoa() or (system == "linux" and is_x11()):
        widget.winId()
        handle = widget.windowHandle()
        # xcb 重建原生窗口后可能保留旧输入透明缓存；先清除才能重新设置输入区域。
        if enable and is_x11():
            handle.setFlag(Qt.WindowTransparentForInput, False)
        handle.setFlag(Qt.WindowTransparentForInput, enable)


def _click_through_windows(widget, enable: bool) -> None:
    """Windows：通过 WS_EX_TRANSPARENT 扩展样式实现鼠标穿透。"""
    try:
        GWL_EXSTYLE = -20
        WS_EX_LAYERED = 0x00080000
        WS_EX_TRANSPARENT = 0x00000020
        SWP_NOSIZE = 0x0001
        SWP_NOMOVE = 0x0002
        SWP_NOZORDER = 0x0004
        SWP_NOACTIVATE = 0x0010
        SWP_FRAMECHANGED = 0x0020

        hwnd = int(widget.winId())
        user32 = get_user32()
        exstyle = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
        if enable:
            exstyle |= WS_EX_LAYERED | WS_EX_TRANSPARENT
        else:
            exstyle &= ~WS_EX_TRANSPARENT
        user32.SetWindowLongW(hwnd, GWL_EXSTYLE, exstyle)
        user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0,
                            SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER
                            | SWP_NOACTIVATE | SWP_FRAMECHANGED)
    except Exception:
        pass


class _ACCENT_POLICY(ctypes.Structure):
    _fields_ = [
        ("AccentState", ctypes.c_int),
        ("AccentFlags", ctypes.c_int),
        ("GradientColor", ctypes.c_uint32),
        ("AnimationId", ctypes.c_int),
    ]


class _WINDOWCOMPOSITIONATTRIBDATA(ctypes.Structure):
    _fields_ = [
        ("Attribute", ctypes.c_int),
        ("Data", ctypes.c_void_p),
        ("SizeOfData", ctypes.c_size_t),
    ]


@lru_cache(maxsize=1)
def _get_windows_blur_apis():
    user32 = get_user32()
    set_wca = user32.SetWindowCompositionAttribute
    set_wca.argtypes = [wintypes.HWND, ctypes.POINTER(_WINDOWCOMPOSITIONATTRIBDATA)]
    set_wca.restype = wintypes.BOOL
    dwmapi = ctypes.WinDLL("dwmapi", use_last_error=True)
    dwm_set_attr = dwmapi.DwmSetWindowAttribute
    dwm_set_attr.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
    dwm_set_attr.restype = ctypes.c_long
    return set_wca, dwm_set_attr


def _apply_blur_windows(widget, enable: bool, corner_radius: int) -> bool:
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance()
    if app is None or app.platformName() != "windows":
        return False
    WCA_ACCENT_POLICY = 19
    ACCENT_DISABLED = 0
    ACCENT_ENABLE_BLURBEHIND = 3
    DWMWA_WINDOW_CORNER_PREFERENCE = 33
    DWMWCP_DONOTROUND = 1
    DWMWCP_ROUND = 2
    DWMWCP_ROUNDSMALL = 3
    try:
        hwnd = int(widget.winId())
        set_wca, dwm_set_attr = _get_windows_blur_apis()
        if is_windows_11():
            pref = (DWMWCP_ROUNDSMALL if corner_radius <= 6 else DWMWCP_ROUND) if enable else DWMWCP_DONOTROUND
            value = ctypes.c_int(pref)
            dwm_set_attr(hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, ctypes.byref(value), ctypes.sizeof(value))
        policy = _ACCENT_POLICY(ACCENT_ENABLE_BLURBEHIND if enable else ACCENT_DISABLED, 0, 0, 0)
        data = _WINDOWCOMPOSITIONATTRIBDATA(
            WCA_ACCENT_POLICY,
            ctypes.cast(ctypes.pointer(policy), ctypes.c_void_p),
            ctypes.sizeof(policy),
        )
        return bool(set_wca(hwnd, ctypes.byref(data)))
    except Exception:
        logging.getLogger(__name__).debug("Windows 背景模糊设置失败", exc_info=True)
        return False


class _NSPoint(ctypes.Structure):
    _fields_ = [("x", ctypes.c_double), ("y", ctypes.c_double)]


class _NSSize(ctypes.Structure):
    _fields_ = [("width", ctypes.c_double), ("height", ctypes.c_double)]


class _NSRect(ctypes.Structure):
    _fields_ = [("origin", _NSPoint), ("size", _NSSize)]


# 只保存自己持有的效果视图。Qt 重建弹出窗口后，原 NSWindow 地址可能已被复用。
_MACOS_BLUR_VIEWS: weakref.WeakKeyDictionary = weakref.WeakKeyDictionary()
_MACOS_GLASS_BACKDROPS: weakref.WeakKeyDictionary = weakref.WeakKeyDictionary()
_ACTIVE_GLASS_ASSOC_KEY = ctypes.create_string_buffer(1)
_INSTALLED_ACTIVE_GLASS_HOOKS: dict = {}
# 为液态玻璃弹出面板预留外圈透明画布，避免窗口矩形裁掉边缘反射高光与柔和圆角阴影。
_GLASS_MENU_SHADOW_PADDING = 36.0


@lru_cache(maxsize=1)
def _macos_blur_bridge():
    try:
        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        appkit = ctypes.CDLL(ctypes.util.find_library("AppKit"))
        objc.objc_getClass.argtypes = [ctypes.c_char_p]
        objc.objc_getClass.restype = ctypes.c_void_p
        objc.object_getClass.argtypes = [ctypes.c_void_p]
        objc.object_getClass.restype = ctypes.c_void_p
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        objc.objc_setAssociatedObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong]
        objc.objc_setAssociatedObject.restype = None
        objc.objc_getAssociatedObject.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        objc.objc_getAssociatedObject.restype = ctypes.c_void_p
        objc.class_getInstanceMethod.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        objc.class_getInstanceMethod.restype = ctypes.c_void_p
        objc.method_getImplementation.argtypes = [ctypes.c_void_p]
        objc.method_getImplementation.restype = ctypes.c_void_p
        objc.method_getTypeEncoding.argtypes = [ctypes.c_void_p]
        objc.method_getTypeEncoding.restype = ctypes.c_char_p
        objc.class_replaceMethod.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_char_p]
        objc.class_replaceMethod.restype = ctypes.c_void_p
        objc.objc_allocateClassPair.argtypes = [ctypes.c_void_p, ctypes.c_char_p, ctypes.c_size_t]
        objc.objc_allocateClassPair.restype = ctypes.c_void_p
        objc.objc_registerClassPair.argtypes = [ctypes.c_void_p]
        objc.objc_registerClassPair.restype = None
        backdrop_cls = objc.objc_getClass(b"StockWidgetGlassBackdropWindow")
        if not backdrop_cls:
            ns_window_cls = objc.objc_getClass(b"NSWindow")
            if ns_window_cls:
                backdrop_cls = objc.objc_allocateClassPair(ns_window_cls, b"StockWidgetGlassBackdropWindow", 0)
                if backdrop_cls:
                    objc.objc_registerClassPair(backdrop_cls)
        return {
            "objc": objc,
            "appkit": appkit,
            "cls": objc.objc_getClass,
            "sel": objc.sel_registerName,
            "backdrop_cls": backdrop_cls or objc.objc_getClass(b"NSWindow"),
            "ptr": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "ptr_str": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_char_p)(
                ("objc_msgSend", objc)),
            "ptr_ptr": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
                ("objc_msgSend", objc)),
            "bool": ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)(
                ("objc_msgSend", objc)),
            "bool_sel": ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
                ("objc_msgSend", objc)),
            "color_rgba": ctypes.CFUNCTYPE(
                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p,
                ctypes.c_double, ctypes.c_double, ctypes.c_double, ctypes.c_double,
            )(("objc_msgSend", objc)),
            "void": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "long": ctypes.CFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "ulong": ctypes.CFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "void_long": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long)(("objc_msgSend", objc)),
            "void_ulong": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong)(("objc_msgSend", objc)),
            "void_bool": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_bool)(("objc_msgSend", objc)),
            "void_double": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_double)(("objc_msgSend", objc)),
            "void_ptr": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "init_rect": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, _NSRect)(("objc_msgSend", objc)),
            "init_window": ctypes.CFUNCTYPE(
                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, _NSRect,
                ctypes.c_ulong, ctypes.c_ulong, ctypes.c_bool,
            )(("objc_msgSend", objc)),
            "rect": ctypes.CFUNCTYPE(_NSRect, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "void_rect": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, _NSRect)(("objc_msgSend", objc)),
            "set_frame_display": ctypes.CFUNCTYPE(
                None, ctypes.c_void_p, ctypes.c_void_p, _NSRect, ctypes.c_bool,
            )(("objc_msgSend", objc)),
            "add_subview": ctypes.CFUNCTYPE(
                None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long, ctypes.c_void_p,
            )(("objc_msgSend", objc)),
            "add_child_window": ctypes.CFUNCTYPE(
                None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long,
            )(("objc_msgSend", objc)),
            "order_window": ctypes.CFUNCTYPE(
                None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long, ctypes.c_long,
            )(("objc_msgSend", objc)),
        }
    except Exception:
        logging.getLogger(__name__).debug("macOS 背景模糊桥接初始化失败", exc_info=True)
        return None


def _macos_appearance(bridge, dark: bool):
    """获取与当前深浅主题匹配的 NSAppearance 实例，避免模糊层沿用错误系统外观。"""
    sel = bridge["sel"]
    name = b"NSAppearanceNameDarkAqua" if dark else b"NSAppearanceNameAqua"
    ns_string = bridge["ptr_str"](bridge["cls"](b"NSString"), sel(b"stringWithUTF8String:"), name)
    if not ns_string:
        return None
    return bridge["ptr_ptr"](bridge["cls"](b"NSAppearance"), sel(b"appearanceNamed:"), ns_string)


def _set_macos_active_glass_window(bridge, ns_window, active: bool) -> None:
    """保持液态玻璃浮窗与弹出菜单在失焦时仍呈活跃通透态，避免 AppKit/WindowServer 自动退化为灰雾模糊。"""
    if not ns_window:
        return
    objc = bridge["objc"]
    sel = bridge["sel"]
    responds = sel(b"respondsToSelector:")
    key_ptr = ctypes.c_void_p(ctypes.addressof(_ACTIVE_GLASS_ASSOC_KEY))
    if active:
        # 只拦截实际 Qt 浮窗类的两次外观释放。其他实例调用原实现，
        # 不改写全局外观查询、焦点状态或系统失焦通知。
        target_cls = objc.object_getClass(ns_window)
        for name in (b"resignKeyAppearance", b"resignMainAppearance"):
            key = (target_cls, name)
            if key in _INSTALLED_ACTIVE_GLASS_HOOKS:
                continue
            selector = sel(name)
            method = objc.class_getInstanceMethod(target_cls, selector)
            if not method:
                continue
            signature = ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p)
            original = signature(objc.method_getImplementation(method))

            @signature
            def resign(window, command, original=original):
                if not objc.objc_getAssociatedObject(window, key_ptr):
                    original(window, command)

            _INSTALLED_ACTIVE_GLASS_HOOKS[key] = resign
            objc.class_replaceMethod(target_cls, selector, ctypes.cast(resign, ctypes.c_void_p),
                                     objc.method_getTypeEncoding(method))
        # OBJC_ASSOCIATION_ASSIGN = 0；对象释放时由 ObjC 运行时自动清除，避免指针复用误判。
        objc.objc_setAssociatedObject(ns_window, key_ptr, key_ptr, 0)
        acquire_key = sel(b"acquireKeyAppearance")
        if bridge["bool_sel"](ns_window, responds, acquire_key):
            bridge["void"](ns_window, acquire_key)
        force_main = sel(b"_setForceMainAppearance:")
        if bridge["bool_sel"](ns_window, responds, force_main):
            bridge["void_bool"](ns_window, force_main, True)
        acquire_main = sel(b"acquireMainAppearance")
        if bridge["bool_sel"](ns_window, responds, acquire_main):
            bridge["void"](ns_window, acquire_main)
    else:
        objc.objc_setAssociatedObject(ns_window, key_ptr, None, 0)
        force_main = sel(b"_setForceMainAppearance:")
        if bridge["bool_sel"](ns_window, responds, force_main):
            bridge["void_bool"](ns_window, force_main, False)
        resign_key = sel(b"resignKeyAppearance")
        if (
            not bridge["bool"](ns_window, sel(b"isKeyWindow"))
            and bridge["bool_sel"](ns_window, responds, resign_key)
        ):
            bridge["void"](ns_window, resign_key)
        resign_main = sel(b"resignMainAppearance")
        if (
            not bridge["bool"](ns_window, sel(b"isMainWindow"))
            and bridge["bool_sel"](ns_window, responds, resign_main)
        ):
            bridge["void"](ns_window, resign_main)


class _MacosGlassBackdropFilter(QObject):
    """保持液态玻璃伴随子窗口与 Qt 弹出窗口的几何、显隐同步。"""

    def __init__(self, widget, bridge, glass_win, effect, padding: float):
        super().__init__(widget)
        self._widget = widget
        self._bridge = bridge
        self._glass_win = glass_win
        self._effect = effect
        self._padding = float(padding)
        self._watched_qwindow = None
        self._synced_state = None
        self.ensure_window_filter()

    def ensure_window_filter(self) -> None:
        qwindow = self._widget.windowHandle()
        if qwindow is self._watched_qwindow:
            return
        if self._watched_qwindow is not None:
            try:
                self._watched_qwindow.removeEventFilter(self)
            except RuntimeError:
                pass
        self._watched_qwindow = qwindow
        if qwindow is not None:
            qwindow.installEventFilter(self)

    def detach(self) -> None:
        self._synced_state = None
        _detach_macos_glass_backdrop(self._bridge, self._glass_win)

    def sync(self, *, force: bool = False) -> bool:
        widget = self._widget
        if widget is None or not widget.isVisible():
            self.detach()
            return False
        self.ensure_window_filter()
        win_id = int(widget.internalWinId() or 0)
        if not win_id:
            return False
        bridge = self._bridge
        sel = bridge["sel"]
        ns_window = bridge["ptr"](ctypes.c_void_p(win_id), sel(b"window"))
        if not ns_window or not bridge["bool"](ns_window, sel(b"isVisible")):
            self.detach()
            return False
        wframe = bridge["rect"](ns_window, sel(b"frame"))
        if wframe.size.width <= 0.0 or wframe.size.height <= 0.0:
            return False
        state = (
            ns_window,
            round(wframe.origin.x, 1),
            round(wframe.origin.y, 1),
            round(wframe.size.width, 1),
            round(wframe.size.height, 1),
        )
        if (
            not force
            and state == self._synced_state
            and bridge["ptr"](self._glass_win, sel(b"parentWindow")) == ns_window
            and bridge["bool"](self._glass_win, sel(b"isVisible"))
        ):
            return True
        if _sync_macos_glass_backdrop(bridge, ns_window, self._glass_win, self._effect, self._padding):
            self._synced_state = state
            return True
        return False

    def schedule_sync(self) -> None:
        QTimer.singleShot(0, self, self.sync)

    def eventFilter(self, watched, event):
        etype = event.type()
        if watched is self._widget:
            if etype in (QEvent.Type.Hide, QEvent.Type.Close):
                self.detach()
            elif etype in (QEvent.Type.Move, QEvent.Type.Resize, QEvent.Type.Paint, QEvent.Type.Show):
                if not self.sync() and etype == QEvent.Type.Show:
                    self.schedule_sync()
        elif watched is self._watched_qwindow:
            if etype == QEvent.Type.Hide:
                self.detach()
            elif etype in (QEvent.Type.Expose, QEvent.Type.Move, QEvent.Type.Resize, QEvent.Type.Show):
                self.sync()
        return False


def _detach_macos_glass_backdrop(bridge, glass_win) -> None:
    if not glass_win:
        return
    sel = bridge["sel"]
    parent = bridge["ptr"](glass_win, sel(b"parentWindow"))
    if parent:
        bridge["void_ptr"](parent, sel(b"removeChildWindow:"), glass_win)
    bridge["void_ptr"](glass_win, sel(b"orderOut:"), None)


def _sync_macos_glass_backdrop(bridge, ns_window, glass_win, effect, padding: float) -> bool:
    NSWindowBelow = -1
    sel = bridge["sel"]
    if not ns_window or not glass_win or not bridge["bool"](ns_window, sel(b"isVisible")):
        _detach_macos_glass_backdrop(bridge, glass_win)
        return False
    wframe = bridge["rect"](ns_window, sel(b"frame"))
    if wframe.size.width <= 0.0 or wframe.size.height <= 0.0:
        return False
    cframe = _NSRect(
        _NSPoint(wframe.origin.x - padding, wframe.origin.y - padding),
        _NSSize(wframe.size.width + 2.0 * padding, wframe.size.height + 2.0 * padding),
    )
    bridge["set_frame_display"](glass_win, sel(b"setFrame:display:"), cframe, False)
    bridge["void_long"](glass_win, sel(b"setLevel:"), bridge["long"](ns_window, sel(b"level")))
    bridge["void_ulong"](
        glass_win,
        sel(b"setCollectionBehavior:"),
        bridge["ulong"](ns_window, sel(b"collectionBehavior")),
    )
    _set_macos_active_glass_window(bridge, glass_win, True)
    current_parent = bridge["ptr"](glass_win, sel(b"parentWindow"))
    if current_parent != ns_window:
        if current_parent:
            bridge["void_ptr"](current_parent, sel(b"removeChildWindow:"), glass_win)
        bridge["add_child_window"](ns_window, sel(b"addChildWindow:ordered:"), glass_win, NSWindowBelow)
    wnum = bridge["long"](ns_window, sel(b"windowNumber"))
    if wnum > 0:
        bridge["order_window"](glass_win, sel(b"orderWindow:relativeTo:"), NSWindowBelow, wnum)
    actual_wframe = bridge["rect"](ns_window, sel(b"frame"))
    actual_gframe = bridge["rect"](glass_win, sel(b"frame"))
    bridge["void_rect"](
        effect,
        sel(b"setFrame:"),
        _NSRect(
            _NSPoint(
                actual_wframe.origin.x - actual_gframe.origin.x,
                actual_wframe.origin.y - actual_gframe.origin.y,
            ),
            actual_wframe.size,
        ),
    )
    responds = sel(b"respondsToSelector:")
    changed_key = sel(b"_windowChangedKeyState")
    if bridge["bool_sel"](effect, responds, changed_key):
        bridge["void"](effect, changed_key)
    if bridge["bool_sel"](effect, responds, sel(b"layoutSubtreeIfNeeded")):
        bridge["void"](effect, sel(b"layoutSubtreeIfNeeded"))
    bridge["void"](glass_win, sel(b"displayIfNeeded"))
    return True


def _release_macos_blur_view(bridge, widget) -> None:
    entry = _MACOS_BLUR_VIEWS.pop(widget, None)
    backdrop = _MACOS_GLASS_BACKDROPS.pop(widget, None)
    if not entry and not backdrop:
        return
    if hasattr(widget, "_blur_release"):
        QObject.disconnect(widget._blur_release)
        delattr(widget, "_blur_release")
    if backdrop is not None:
        glass_win, event_filter, teardown = backdrop
        if event_filter is not None:
            if event_filter._watched_qwindow is not None:
                try:
                    event_filter._watched_qwindow.removeEventFilter(event_filter)
                except RuntimeError:
                    pass
                event_filter._watched_qwindow = None
            widget.removeEventFilter(event_filter)
            event_filter.deleteLater()
        teardown()
        return
    effect, kind = entry
    sel = bridge["sel"]
    if kind in ("glass", "glass_menu"):
        _set_macos_active_glass_window(bridge, bridge["ptr"](effect, sel(b"window")), False)
    bridge["void"](effect, sel(b"removeFromSuperview"))
    bridge["void"](effect, sel(b"release"))


def _apply_blur_macos(
    widget,
    enable: bool,
    corner_radius: int,
    dark: bool,
    tint: tuple[int, int, int, int] | None = None,
    material: str = "glass",
) -> bool:
    bridge = _macos_blur_bridge()
    if bridge is None:
        return False
    NSVisualEffectBlendingModeBehindWindow = 0
    NSVisualEffectStateActive = 1
    NSVisualEffectMaterialMenu = 5
    NSVisualEffectMaterialPopover = 6
    NSVisualEffectMaterialHUDWindow = 13
    NSGlassEffectViewStyleRegular = 0
    NSGlassEffectViewStyleClear = 1
    NSViewWidthAndHeightSizable = 18
    NSWindowBelow = -1
    NSBackingStoreBuffered = 2
    try:
        ns_view = ctypes.c_void_p(int(widget.winId()))
        if not ns_view.value:
            return False
        sel = bridge["sel"]
        ns_window = bridge["ptr"](ns_view, sel(b"window"))
        superview = bridge["ptr"](ns_view, sel(b"superview"))
        is_menu = material == "menu"
        if ns_window:
            # 矩形窗口阴影会露出菜单底角，也会给无模糊的浮窗勾边。
            bridge["void_bool"](ns_window, sel(b"setHasShadow:"), enable and not is_menu)
        if not enable:
            _release_macos_blur_view(bridge, widget)
            return True
        if not ns_window or not superview:
            return False
        want_glass = (
            material in ("glass", "menu")
            and macos_liquid_glass_supported()
            and bool(bridge["cls"](b"NSGlassEffectView"))
        )
        want_kind = ("glass_menu" if is_menu else "glass") if want_glass else ("vibrancy_menu" if is_menu else "vibrancy")
        use_backdrop_window = want_kind == "glass_menu"
        existing, existing_kind = _MACOS_BLUR_VIEWS.get(widget, (None, None))
        backdrop_entry = _MACOS_GLASS_BACKDROPS.get(widget)
        if existing and (
            existing_kind != want_kind
            or (not use_backdrop_window and bridge["ptr"](existing, sel(b"superview")) != superview)
            or (use_backdrop_window and backdrop_entry is None)
        ):
            _release_macos_blur_view(bridge, widget)
            existing = None
            backdrop_entry = None

        if use_backdrop_window:
            pad = _GLASS_MENU_SHADOW_PADDING
            if not existing:
                wframe = bridge["rect"](ns_window, sel(b"frame"))
                if wframe.size.width <= 0.0 or wframe.size.height <= 0.0:
                    wframe = _NSRect(
                        _NSPoint(0.0, 0.0),
                        _NSSize(float(max(1, widget.width())), float(max(1, widget.height()))),
                    )
                cframe = _NSRect(
                    _NSPoint(wframe.origin.x - pad, wframe.origin.y - pad),
                    _NSSize(wframe.size.width + 2.0 * pad, wframe.size.height + 2.0 * pad),
                )
                glass_win = bridge["ptr"](bridge["backdrop_cls"], sel(b"alloc"))
                glass_win = bridge["init_window"](
                    glass_win,
                    sel(b"initWithContentRect:styleMask:backing:defer:"),
                    cframe,
                    0,
                    NSBackingStoreBuffered,
                    False,
                )
                if not glass_win:
                    return False
                bridge["void_bool"](glass_win, sel(b"setOpaque:"), False)
                clear = bridge["ptr"](bridge["cls"](b"NSColor"), sel(b"clearColor"))
                if clear:
                    bridge["void_ptr"](glass_win, sel(b"setBackgroundColor:"), clear)
                bridge["void_bool"](glass_win, sel(b"setHasShadow:"), False)
                bridge["void_bool"](glass_win, sel(b"setIgnoresMouseEvents:"), True)
                bridge["void_bool"](glass_win, sel(b"setReleasedWhenClosed:"), False)

                effect = bridge["ptr"](bridge["cls"](b"NSGlassEffectView"), sel(b"alloc"))
                effect = bridge["init_rect"](
                    effect, sel(b"initWithFrame:"), _NSRect(_NSPoint(pad, pad), wframe.size)
                )
                if not effect:
                    bridge["void"](glass_win, sel(b"close"))
                    bridge["void"](glass_win, sel(b"release"))
                    return False
                content_view = bridge["ptr"](glass_win, sel(b"contentView"))
                if not content_view:
                    bridge["void"](effect, sel(b"release"))
                    bridge["void"](glass_win, sel(b"close"))
                    bridge["void"](glass_win, sel(b"release"))
                    return False
                bridge["void_ptr"](content_view, sel(b"addSubview:"), effect)

                released = [False]

                def _teardown(*_args, gw=glass_win, ef=effect, flag=released):
                    if flag[0]:
                        return
                    flag[0] = True
                    _detach_macos_glass_backdrop(bridge, gw)
                    _set_macos_active_glass_window(bridge, gw, False)
                    bridge["void"](ef, sel(b"removeFromSuperview"))
                    bridge["void"](gw, sel(b"close"))
                    bridge["void"](ef, sel(b"release"))
                    bridge["void"](gw, sel(b"release"))

                event_filter = _MacosGlassBackdropFilter(widget, bridge, glass_win, effect, pad)
                widget.installEventFilter(event_filter)
                widget._blur_release = widget.destroyed.connect(_teardown)
                _MACOS_GLASS_BACKDROPS[widget] = (glass_win, event_filter, _teardown)
                _MACOS_BLUR_VIEWS[widget] = (effect, want_kind)
                existing = effect
            else:
                glass_win, event_filter, _teardown = backdrop_entry
                event_filter.ensure_window_filter()
            _set_macos_active_glass_window(bridge, glass_win, True)
            if not event_filter.sync(force=True):
                event_filter.schedule_sync()
            active_target_window = glass_win
        else:
            rect = bridge["rect"](superview, sel(b"bounds"))
            if rect.size.width <= 0.0 or rect.size.height <= 0.0:
                rect = _NSRect(_NSPoint(0.0, 0.0), _NSSize(float(max(1, widget.width())), float(max(1, widget.height()))))
            else:
                rect.origin = _NSPoint(0.0, 0.0)
            if not existing:
                effect_cls = bridge["cls"](b"NSGlassEffectView" if want_glass else b"NSVisualEffectView")
                if not effect_cls:
                    return False
                effect = bridge["ptr"](effect_cls, sel(b"alloc"))
                effect = bridge["init_rect"](effect, sel(b"initWithFrame:"), rect)
                if not effect:
                    return False
                bridge["void_long"](effect, sel(b"setAutoresizingMask:"), NSViewWidthAndHeightSizable)
                if not want_glass:
                    bridge["void_long"](effect, sel(b"setBlendingMode:"), NSVisualEffectBlendingModeBehindWindow)
                    bridge["void_long"](effect, sel(b"setState:"), NSVisualEffectStateActive)
                    bridge["void_bool"](effect, sel(b"setWantsLayer:"), True)
                # 置于 superview 的 QNSView 下方，既能触发硬件玻璃/模糊管线，也不拦截 Qt 拖动与缩放事件。
                bridge["add_subview"](superview, sel(b"addSubview:positioned:relativeTo:"), effect, NSWindowBelow, ns_view)
                # alloc 持有的引用还需在直接销毁窗口（尤其是临时菜单）时释放。
                widget._blur_release = widget.destroyed.connect(lambda: bridge["void"](effect, sel(b"release")))
                existing = effect
                _MACOS_BLUR_VIEWS[widget] = (effect, want_kind)
            else:
                bridge["void_rect"](existing, sel(b"setFrame:"), rect)
            if want_glass:
                _set_macos_active_glass_window(bridge, ns_window, True)
            active_target_window = ns_window

        if bridge["bool_sel"](existing, sel(b"respondsToSelector:"), sel(b"layoutSubtreeIfNeeded")):
            bridge["void"](existing, sel(b"layoutSubtreeIfNeeded"))

        appearance = _macos_appearance(bridge, dark)
        if appearance:
            bridge["void_ptr"](existing, sel(b"setAppearance:"), appearance)

        if want_glass:
            responds = sel(b"respondsToSelector:")
            set_style = sel(b"setStyle:")
            if bridge["bool_sel"](existing, responds, set_style):
                bridge["void_long"](
                    existing,
                    set_style,
                    NSGlassEffectViewStyleRegular if is_menu else NSGlassEffectViewStyleClear,
                )
            set_radius = sel(b"setCornerRadius:")
            if bridge["bool_sel"](existing, responds, set_radius):
                bridge["void_double"](existing, set_radius, float(max(0, corner_radius)))
            set_tint = sel(b"setTintColor:")
            if bridge["bool_sel"](existing, responds, set_tint):
                if tint is not None:
                    r, g, b, a = tint
                    tint_alpha = min(0.68, max(0.0, (a / 255.0) * 0.45))
                    color = bridge["color_rgba"](
                        bridge["cls"](b"NSColor"),
                        sel(b"colorWithSRGBRed:green:blue:alpha:"),
                        max(0.0, min(1.0, r / 255.0)),
                        max(0.0, min(1.0, g / 255.0)),
                        max(0.0, min(1.0, b / 255.0)),
                        tint_alpha,
                    )
                    bridge["void_ptr"](existing, set_tint, color)
                else:
                    bridge["void_ptr"](existing, set_tint, None)
            changed_key = sel(b"_windowChangedKeyState")
            if bridge["bool_sel"](existing, responds, changed_key):
                bridge["void"](existing, changed_key)
            if bridge["bool_sel"](existing, responds, sel(b"layoutSubtreeIfNeeded")):
                bridge["void"](existing, sel(b"layoutSubtreeIfNeeded"))
            if use_backdrop_window:
                bridge["void"](active_target_window, sel(b"displayIfNeeded"))
        else:
            effect_material = (
                NSVisualEffectMaterialMenu
                if is_menu
                else (NSVisualEffectMaterialHUDWindow if dark else NSVisualEffectMaterialPopover)
            )
            bridge["void_long"](existing, sel(b"setMaterial:"), effect_material)
            layer = bridge["ptr"](existing, sel(b"layer"))
            if layer:
                bridge["void_double"](layer, sel(b"setCornerRadius:"), float(max(0, corner_radius)))
                bridge["void_bool"](layer, sel(b"setMasksToBounds:"), True)

        bridge["void_bool"](ns_window, sel(b"setOpaque:"), False)
        clear = bridge["ptr"](bridge["cls"](b"NSColor"), sel(b"clearColor"))
        if clear:
            bridge["void_ptr"](ns_window, sel(b"setBackgroundColor:"), clear)
        bridge["void"](ns_window, sel(b"invalidateShadow"))
        return True
    except Exception:
        logging.getLogger(__name__).debug("macOS 背景模糊设置失败", exc_info=True)
        return False


def _apply_blur_kde_x11(widget, enable: bool) -> bool:
    try:
        lib_name = ctypes.util.find_library("X11") or "libX11.so.6"
        x11 = ctypes.CDLL(lib_name)
        x11.XOpenDisplay.argtypes = [ctypes.c_char_p]
        x11.XOpenDisplay.restype = ctypes.c_void_p
        x11.XCloseDisplay.argtypes = [ctypes.c_void_p]
        x11.XCloseDisplay.restype = ctypes.c_int
        x11.XInternAtom.argtypes = [ctypes.c_void_p, ctypes.c_char_p, ctypes.c_int]
        x11.XInternAtom.restype = ctypes.c_ulong
        x11.XChangeProperty.argtypes = [
            ctypes.c_void_p, ctypes.c_ulong, ctypes.c_ulong, ctypes.c_ulong,
            ctypes.c_int, ctypes.c_int, ctypes.c_void_p, ctypes.c_int,
        ]
        x11.XChangeProperty.restype = ctypes.c_int
        x11.XDeleteProperty.argtypes = [ctypes.c_void_p, ctypes.c_ulong, ctypes.c_ulong]
        x11.XDeleteProperty.restype = ctypes.c_int
        x11.XFlush.argtypes = [ctypes.c_void_p]
        x11.XFlush.restype = ctypes.c_int
        dpy = x11.XOpenDisplay(None)
        if not dpy:
            return False
        try:
            atom = x11.XInternAtom(dpy, b"_KDE_NET_WM_BLUR_BEHIND_REGION", 0)
            if not atom:
                return False
            win_id = int(widget.winId())
            if enable:
                dummy = ctypes.c_ulong(0)
                # 0-length CARDINAL property instructs KWin to blur the full window shape.
                x11.XChangeProperty(dpy, win_id, atom, 6, 32, 0, ctypes.byref(dummy), 0)
            else:
                x11.XDeleteProperty(dpy, win_id, atom)
            x11.XFlush(dpy)
            return True
        finally:
            x11.XCloseDisplay(dpy)
    except Exception:
        logging.getLogger(__name__).debug("Linux KDE X11 背景模糊设置失败", exc_info=True)
        return False


def set_macos_window_resizable(widget, resizable: bool) -> bool:
    """开启或清除 macOS 原生窗口的 NSWindowStyleMaskResizable，禁止用户拖拽边缘缩放内容驱动的主浮窗。"""
    if not is_cocoa():
        return False
    bridge = _macos_blur_bridge()
    if bridge is None:
        return False
    NSWindowStyleMaskResizable = 1 << 3
    try:
        ns_view = ctypes.c_void_p(int(widget.winId()))
        if not ns_view.value:
            return False
        sel = bridge["sel"]
        ns_window = bridge["ptr"](ns_view, sel(b"window"))
        if not ns_window:
            return False
        mask = bridge["ulong"](ns_window, sel(b"styleMask"))
        new_mask = (mask | NSWindowStyleMaskResizable) if resizable else (mask & ~NSWindowStyleMaskResizable)
        if new_mask != mask:
            bridge["void_ulong"](ns_window, sel(b"setStyleMask:"), new_mask)
        return True
    except Exception:
        logging.getLogger(__name__).debug("macOS 窗口可缩放标志更新失败", exc_info=True)
        return False


def apply_background_blur(
    widget,
    enable: bool,
    *,
    corner_radius: int = 8,
    dark: bool = True,
    tint: tuple[int, int, int, int] | None = None,
    material: str = "glass",
) -> bool:
    """为无边框浮窗应用或关闭系统原生背景模糊（macOS 26+ 支持切换液态玻璃与普通模糊）。"""
    enable = bool(enable)
    if sys.platform == "win32":
        return _apply_blur_windows(widget, enable, corner_radius)
    if is_cocoa():
        return _apply_blur_macos(widget, enable, corner_radius, dark, tint, material=material)
    if sys.platform == "linux" and is_kde_x11():
        return _apply_blur_kde_x11(widget, enable)
    return False
