"""将程序图标和行情作为同一 NSStatusItem 的子视图，分别接收鼠标事件。"""

import ctypes
import ctypes.util
from functools import lru_cache
import logging
import platform
import sys
import weakref

from stockwidget.platform.capabilities import is_cocoa


_NS_IMAGE_SCALE_NONE = 2
_NS_EVENT_TYPE_LEFT_MOUSE_DOWN = 1
_NS_EVENT_TYPE_RIGHT_MOUSE_DOWN = 3
_NS_EVENT_MODIFIER_CONTROL = 1 << 18
_NS_EVENT_MODIFIER_COMMAND = 1 << 20
_NS_BUTTON_ACTION_MASK = (1 << _NS_EVENT_TYPE_LEFT_MOUSE_DOWN) | (1 << _NS_EVENT_TYPE_RIGHT_MOUSE_DOWN)
_CG_EVENT_SOURCE_COMBINED = 0
_CG_MOUSE_BUTTON_LEFT = 0
_VK_ESCAPE = 53
# kCGBitmapByteOrder32Little (2 << 12) | kCGImageAlphaPremultipliedFirst (2)
# 与小端平台上的 QImage.Format_ARGB32_Premultiplied 内存布局完全一致。
_CG_BITMAP_BGRA_PREMULTIPLIED = 0x2002
_AUTOSAVE_NAME = "StockWidget.MenuBar.Group"

_TARGET_HOSTS: dict[int, weakref.ReferenceType] = {}
_BUTTON_TARGETS: dict[int, weakref.ReferenceType] = {}


class _NSPoint(ctypes.Structure):
    _fields_ = [("x", ctypes.c_double), ("y", ctypes.c_double)]


class _NSSize(ctypes.Structure):
    _fields_ = [("width", ctypes.c_double), ("height", ctypes.c_double)]


class _NSRect(ctypes.Structure):
    _fields_ = [("origin", _NSPoint), ("size", _NSSize)]


@ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
def _mouse_event(view, selector, event):
    try:
        ref = _TARGET_HOSTS.get(view)
        host = ref() if ref else None
        if host is not None:
            host._handle_mouse(view, selector, event)
    except Exception:
        logging.getLogger(__name__).exception("macOS 菜单栏鼠标事件处理失败")


@ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
def _accepts_first_mouse(view, selector, event):
    return True


@ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
def _button_action(target, selector, sender):
    try:
        ref = _BUTTON_TARGETS.get(int(target)) if target else None
        host = ref() if ref else None
        if host is not None:
            host._handle_button_action(sender)
    except Exception:
        logging.getLogger(__name__).exception("macOS 菜单栏按钮事件处理失败")


@lru_cache(maxsize=1)
def _macos_menubar_bridge():
    """初始化并缓存 AppKit / CoreGraphics 桥接函数与 ObjC 目标类。"""
    if sys.platform != "darwin":
        return None
    try:
        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        appkit = ctypes.CDLL(ctypes.util.find_library("AppKit"))
        cg = ctypes.CDLL(ctypes.util.find_library("CoreGraphics"))

        objc.objc_getClass.argtypes = [ctypes.c_char_p]
        objc.objc_getClass.restype = ctypes.c_void_p
        objc.sel_registerName.argtypes = [ctypes.c_char_p]
        objc.sel_registerName.restype = ctypes.c_void_p
        objc.objc_allocateClassPair.argtypes = [ctypes.c_void_p, ctypes.c_char_p, ctypes.c_size_t]
        objc.objc_allocateClassPair.restype = ctypes.c_void_p
        objc.class_addMethod.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_char_p]
        objc.class_addMethod.restype = ctypes.c_bool
        objc.objc_registerClassPair.argtypes = [ctypes.c_void_p]
        objc.objc_registerClassPair.restype = None

        cg.CGColorSpaceCreateDeviceRGB.argtypes = []
        cg.CGColorSpaceCreateDeviceRGB.restype = ctypes.c_void_p
        cg.CGColorSpaceRelease.argtypes = [ctypes.c_void_p]
        cg.CGColorSpaceRelease.restype = None
        cg.CGBitmapContextCreate.argtypes = [
            ctypes.c_void_p, ctypes.c_size_t, ctypes.c_size_t, ctypes.c_size_t, ctypes.c_size_t,
            ctypes.c_void_p, ctypes.c_uint32,
        ]
        cg.CGBitmapContextCreate.restype = ctypes.c_void_p
        cg.CGBitmapContextGetData.argtypes = [ctypes.c_void_p]
        cg.CGBitmapContextGetData.restype = ctypes.c_void_p
        cg.CGBitmapContextCreateImage.argtypes = [ctypes.c_void_p]
        cg.CGBitmapContextCreateImage.restype = ctypes.c_void_p
        cg.CGContextRelease.argtypes = [ctypes.c_void_p]
        cg.CGContextRelease.restype = None
        cg.CGImageRelease.argtypes = [ctypes.c_void_p]
        cg.CGImageRelease.restype = None
        cg.CGEventSourceButtonState.argtypes = [ctypes.c_uint32, ctypes.c_uint32]
        cg.CGEventSourceButtonState.restype = ctypes.c_bool
        cg.CGEventSourceKeyState.argtypes = [ctypes.c_uint32, ctypes.c_uint16]
        cg.CGEventSourceKeyState.restype = ctypes.c_bool

        sel = objc.sel_registerName
        mouse_actions = {
            sel(b"mouseDown:"): "press", sel(b"mouseDragged:"): "move",
            sel(b"mouseUp:"): "release", sel(b"rightMouseDown:"): "right",
        }
        view_cls = objc.objc_getClass(b"StockWidgetMenuBarView")
        if not view_cls:
            view_cls = objc.objc_allocateClassPair(objc.objc_getClass(b"NSImageView"), b"StockWidgetMenuBarView", 0)
            if not view_cls:
                return None
            for action in mouse_actions:
                objc.class_addMethod(view_cls, action, _mouse_event, b"v@:@")
            objc.class_addMethod(view_cls, sel(b"acceptsFirstMouse:"), _accepts_first_mouse, b"B@:@")
            objc.objc_registerClassPair(view_cls)

        button_target_cls = objc.objc_getClass(b"StockWidgetMenuBarButtonTarget")
        if not button_target_cls:
            button_target_cls = objc.objc_allocateClassPair(
                objc.objc_getClass(b"NSObject"), b"StockWidgetMenuBarButtonTarget", 0
            )
            if not button_target_cls:
                return None
            objc.class_addMethod(button_target_cls, sel(b"onButtonAction:"), _button_action, b"v@:@")
            objc.objc_registerClassPair(button_target_cls)

        rect_send = "objc_msgSend_stret" if platform.machine() == "x86_64" else "objc_msgSend"
        return {
            "objc": objc,
            "appkit": appkit,
            "cg": cg,
            "cls": objc.objc_getClass,
            "sel": objc.sel_registerName,
            "view_cls": view_cls,
            "button_target_cls": button_target_cls,
            "mouse_actions": mouse_actions,
            "ptr": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "ptr_dbl": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_double)(
                ("objc_msgSend", objc)
            ),
            "ptr_str": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_char_p)(
                ("objc_msgSend", objc)
            ),
            "ptr_ulong": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong)(
                ("objc_msgSend", objc)
            ),
            "utf8": ctypes.CFUNCTYPE(ctypes.c_char_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "double": ctypes.CFUNCTYPE(ctypes.c_double, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "ulong": ctypes.CFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "long": ctypes.CFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "bool": ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "bool_sel": ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
                ("objc_msgSend", objc)
            ),
            "rect": ctypes.CFUNCTYPE(_NSRect, ctypes.c_void_p, ctypes.c_void_p)((rect_send, objc)),
            "point": ctypes.CFUNCTYPE(_NSPoint, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "window_point": ctypes.CFUNCTYPE(_NSPoint, ctypes.c_void_p, ctypes.c_void_p, _NSPoint, ctypes.c_void_p)(
                ("objc_msgSend", objc)
            ),
            "screen_point": ctypes.CFUNCTYPE(_NSPoint, ctypes.c_void_p, ctypes.c_void_p, _NSPoint)(
                ("objc_msgSend", objc)
            ),
            "void_rect": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, _NSRect)(("objc_msgSend", objc)),
            "void": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "void_ptr": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
                ("objc_msgSend", objc)
            ),
            "void_bool": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_bool)(
                ("objc_msgSend", objc)
            ),
            "void_dbl": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_double)(
                ("objc_msgSend", objc)
            ),
            "void_ulong": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong)(
                ("objc_msgSend", objc)
            ),
            "init_cg_size": ctypes.CFUNCTYPE(
                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, _NSSize
            )(("objc_msgSend", objc)),
        }
    except Exception:
        logging.getLogger(__name__).debug("macOS 菜单栏桥接初始化失败", exc_info=True)
        return None


def cocoa_rect_to_qt(
    origin_x: float, origin_y: float, width: float, height: float, primary_height: float
) -> tuple[int, int, int, int] | None:
    """将 Cocoa 屏幕坐标（主屏左下角为原点）转换为 Qt 全局坐标（主屏左上角为原点）。"""
    if width <= 0 or height <= 0 or primary_height <= 0:
        return None
    return (
        round(origin_x),
        round(primary_height - (origin_y + height)),
        round(width),
        round(height),
    )


def _primary_screen_height(bridge) -> float:
    sel = bridge["sel"]
    screens = bridge["ptr"](bridge["cls"](b"NSScreen"), sel(b"screens"))
    if not screens or bridge["ulong"](screens, sel(b"count")) == 0:
        return 0.0
    primary = bridge["ptr_ulong"](screens, sel(b"objectAtIndex:"), 0)
    if not primary:
        return 0.0
    return float(bridge["rect"](primary, sel(b"frame")).size.height)


def _ns_string(bridge, text: str):
    return bridge["ptr_str"](bridge["cls"](b"NSString"), bridge["sel"](b"stringWithUTF8String:"), text.encode("utf-8"))


class NativeMenuBarHost:
    """一个系统状态项，内部按传入顺序排列各个可交互区域。"""

    def __init__(self, on_click):
        if sys.platform != "darwin":
            raise OSError("菜单栏显示仅支持 macOS")
        self._bridge = _macos_menubar_bridge()
        if self._bridge is None:
            raise OSError("无法初始化 macOS 菜单栏接口")
        self._on_click = on_click
        self._status_bar = self._bridge["ptr"](
            self._bridge["cls"](b"NSStatusBar"),
            self._bridge["sel"](b"systemStatusBar"),
        )
        if not self._status_bar:
            raise OSError("无法获取系统菜单栏")
        self._item = None
        self._button = None
        self._button_target = None
        self._views = {}
        self._last_frames = {}
        self._live_tracking = False
        self._last_poll_pos = None
        self._last_event_key = None

    @property
    def live_tracking(self) -> bool:
        return self._live_tracking

    def is_left_mouse_down(self) -> bool:
        bridge = self._bridge
        if bool(bridge["cg"].CGEventSourceButtonState(_CG_EVENT_SOURCE_COMBINED, _CG_MOUSE_BUTTON_LEFT)):
            return True
        ns_ev = bridge["cls"](b"NSEvent")
        return bool(bridge["ulong"](ns_ev, bridge["sel"](b"pressedMouseButtons")) & 1)

    def is_escape_pressed(self) -> bool:
        return bool(self._bridge["cg"].CGEventSourceKeyState(_CG_EVENT_SOURCE_COMBINED, _VK_ESCAPE))

    def cursor_pos(self) -> tuple[int, int] | None:
        bridge = self._bridge
        height = _primary_screen_height(bridge)
        if height <= 0.0:
            return None
        loc = bridge["point"](bridge["cls"](b"NSEvent"), bridge["sel"](b"mouseLocation"))
        return (round(loc.x), round(height - loc.y))

    def stop_tracking(self) -> None:
        self._live_tracking = False
        self._last_poll_pos = None

    def poll_pointer(self) -> tuple[str, tuple[int, int] | None] | None:
        """在真实按键拖拽期间轮询硬件光标、左键释放与 Esc，解决离栏后丢失事件问题。"""
        if not self._live_tracking:
            return None
        pos = self.cursor_pos()
        if self.is_escape_pressed():
            self.stop_tracking()
            return ("cancel", pos)
        if not self.is_left_mouse_down():
            self.stop_tracking()
            return ("release", pos)
        if pos is not None and pos != self._last_poll_pos:
            self._last_poll_pos = pos
            return ("move", pos)
        return None

    def thickness(self) -> float:
        value = float(self._bridge["double"](self._status_bar, self._bridge["sel"](b"thickness")))
        if 16.0 <= value <= 48.0:
            return value
        return 22.0

    def _ensure_item(self):
        if self._item:
            return
        bridge = self._bridge
        sel = bridge["sel"]
        item = bridge["ptr_dbl"](self._status_bar, sel(b"statusItemWithLength:"), 1.0)
        if not item:
            raise OSError("无法创建菜单栏状态项")
        self._item = bridge["ptr"](item, sel(b"retain"))
        # 使用独立名称，不与 Qt 托盘的 Item-0 共享显隐及位置记录。
        bridge["void_ptr"](item, sel(b"setAutosaveName:"), _ns_string(bridge, _AUTOSAVE_NAME))
        if bridge["bool_sel"](item, sel(b"respondsToSelector:"), sel(b"setNeedsDirectEvents:")):
            bridge["void_bool"](item, sel(b"setNeedsDirectEvents:"), True)
        self._button = bridge["ptr"](item, sel(b"button"))
        if not self._button:
            self.hide()
            raise OSError("无法获取菜单栏按钮")
        target = bridge["ptr"](bridge["ptr"](bridge["button_target_cls"], sel(b"alloc")), sel(b"init"))
        if target:
            self._button_target = target
            _BUTTON_TARGETS[int(target)] = weakref.ref(self)
            bridge["void_ptr"](self._button, sel(b"setTarget:"), target)
            bridge["void_ptr"](self._button, sel(b"setAction:"), sel(b"onButtonAction:"))
            bridge["void_ulong"](self._button, sel(b"sendActionOn:"), _NS_BUTTON_ACTION_MASK)

    def _add_view(self, slot):
        bridge = self._bridge
        sel = bridge["sel"]
        view = bridge["ptr"](bridge["view_cls"], sel(b"new"))
        if not view:
            raise OSError("无法创建菜单栏图像区域")
        bridge["void_ulong"](view, sel(b"setImageScaling:"), _NS_IMAGE_SCALE_NONE)
        bridge["void_ptr"](self._button, sel(b"addSubview:"), view)
        bridge["void"](view, sel(b"release"))  # 由父视图持有
        _TARGET_HOSTS[view] = weakref.ref(self)
        self._views[slot] = view
        return view

    def _remove_view(self, slot):
        view = self._views.pop(slot)
        _TARGET_HOSTS.pop(view, None)
        self._last_frames.pop(slot, None)
        self._bridge["void"](view, self._bridge["sel"](b"removeFromSuperview"))

    def _upload_image(self, button: int, width_px: int, height_px: int, bytes_per_line: int,
                      pixels: bytes, logical_w: float, logical_h: float, *, template: bool):
        bridge = self._bridge
        cg = bridge["cg"]
        sel = bridge["sel"]
        cs = cg.CGColorSpaceCreateDeviceRGB()
        if not cs:
            raise OSError("无法创建菜单栏图像色彩空间")
        ctx = None
        cg_img = None
        ns_img = None
        try:
            ctx = cg.CGBitmapContextCreate(
                None, width_px, height_px, 8, bytes_per_line, cs, _CG_BITMAP_BGRA_PREMULTIPLIED
            )
            if not ctx:
                raise OSError("无法创建菜单栏位图上下文")
            dst = cg.CGBitmapContextGetData(ctx)
            if not dst:
                raise OSError("无法写入菜单栏位图数据")
            ctypes.memmove(dst, pixels, len(pixels))
            cg_img = cg.CGBitmapContextCreateImage(ctx)
            if not cg_img:
                raise OSError("无法生成菜单栏位图")
            ns_img = bridge["ptr"](bridge["cls"](b"NSImage"), sel(b"alloc"))
            ns_img = bridge["init_cg_size"](
                ns_img,
                sel(b"initWithCGImage:size:"),
                cg_img,
                _NSSize(float(logical_w), float(logical_h)),
            )
            if not ns_img:
                raise OSError("无法构造菜单栏 NSImage")
            bridge["void_bool"](ns_img, sel(b"setTemplate:"), template)
            bridge["void_ptr"](button, sel(b"setImage:"), ns_img)
        finally:
            if ns_img:
                bridge["void"](ns_img, sel(b"release"))
            if cg_img:
                cg.CGImageRelease(cg_img)
            if ctx:
                cg.CGContextRelease(ctx)
            cg.CGColorSpaceRelease(cs)

    def present(self, frames):
        """每帧包含槽位、像素尺寸、行跨度、像素、逻辑宽高、提示文字及模板标记。"""
        if not is_cocoa():
            raise OSError("菜单栏显示需要 macOS 桌面会话")
        if not frames:
            raise OSError("没有可显示的菜单栏内容")
        self._ensure_item()
        bridge = self._bridge
        sel = bridge["sel"]
        for slot in self._views.keys() - {frame[0] for frame in frames}:
            self._remove_view(slot)
        width = sum(frame[5] for frame in frames)
        if bridge["double"](self._item, sel(b"length")) != width:
            bridge["void_dbl"](self._item, sel(b"setLength:"), width)
        bridge["void_bool"](self._item, sel(b"setVisible:"), True)
        bounds = bridge["rect"](self._button, sel(b"bounds"))
        x = max(0, (bounds.size.width - width) / 2)
        for frame in frames:
            slot, w, h, stride, pixels, logical_w, logical_h, tooltip, template = frame
            view = self._views.get(slot) or self._add_view(slot)
            rect = _NSRect(_NSPoint(x, 0), _NSSize(logical_w, bounds.size.height or logical_h))
            bridge["void_rect"](view, sel(b"setFrame:"), rect)
            if self._last_frames.get(slot) != frame:
                self._upload_image(view, w, h, stride, pixels, logical_w, logical_h, template=template)
                bridge["void_ptr"](view, sel(b"setToolTip:"), _ns_string(bridge, tooltip) if tooltip else None)
                self._last_frames[slot] = frame
            x += logical_w

    def active_rect(self):
        if not self._button:
            return None
        bridge = self._bridge
        sel = bridge["sel"]
        window = bridge["ptr"](self._button, sel(b"window"))
        if not window:
            return None
        frame = bridge["rect"](window, sel(b"frame"))
        return cocoa_rect_to_qt(frame.origin.x, frame.origin.y, frame.size.width, frame.size.height,
                                _primary_screen_height(bridge))

    def is_dark_menubar(self) -> bool | None:
        """读取菜单栏状态按钮的实际外观（可感知壁纸驱动的深浅菜单栏）。"""
        bridge = self._bridge
        sel = bridge["sel"]
        source = self._button
        if not source:
            source = bridge["ptr"](bridge["cls"](b"NSApplication"), sel(b"sharedApplication"))
        if not source:
            return None
        appearance = bridge["ptr"](source, sel(b"effectiveAppearance"))
        if not appearance:
            return None
        ns_name = bridge["ptr"](appearance, sel(b"name"))
        if not ns_name:
            return None
        raw = bridge["utf8"](ns_name, sel(b"UTF8String"))
        if not raw:
            return None
        name = raw.decode("utf-8", errors="ignore")
        return "Dark" in name

    def activate_app(self) -> None:
        bridge = self._bridge
        sel = bridge["sel"]
        ns_app = bridge["ptr"](bridge["cls"](b"NSApplication"), sel(b"sharedApplication"))
        if ns_app:
            bridge["void_bool"](ns_app, sel(b"activateIgnoringOtherApps:"), True)

    def _view_anchor(self, view, window, height: float):
        bridge = self._bridge
        sel = bridge["sel"]
        frame = bridge["rect"](view, sel(b"frame"))
        local = bridge["window_point"](view, sel(b"convertPoint:toView:"), _NSPoint(), None)
        origin = bridge["screen_point"](window, sel(b"convertPointToScreen:"), local)
        bar = bridge["rect"](window, sel(b"frame"))
        return cocoa_rect_to_qt(origin.x, bar.origin.y, frame.size.width, bar.size.height, height)

    def _slot_at_screen_x(self, screen_x: float, window, height: float):
        best = None
        for slot, view in self._views.items():
            anchor = self._view_anchor(view, window, height)
            if anchor is None:
                continue
            left, _top, width, _h = anchor
            right = left + max(1, width)
            if left <= screen_x < right:
                return slot, anchor
            dist = (left - screen_x) if screen_x < left else (screen_x - right)
            if best is None or dist < best[0]:
                best = (dist, slot, anchor)
        return (best[1], best[2]) if best is not None else (None, None)

    def _event_key(self, event):
        if not event:
            return None
        bridge = self._bridge
        sel = bridge["sel"]
        return (
            int(event),
            float(bridge["double"](event, sel(b"timestamp"))),
            int(bridge["ulong"](event, sel(b"type"))),
        )

    def _dispatch_pointer_event(self, slot, kind: str, anchor, event_pos, *, modifiers: int = 0):
        if kind == "press" and (modifiers & _NS_EVENT_MODIFIER_COMMAND):
            self.stop_tracking()
            return
        if kind == "press":
            self._live_tracking = self.is_left_mouse_down()
            pos = (self.cursor_pos() or event_pos) if self._live_tracking else event_pos
            self._last_poll_pos = pos if self._live_tracking else None
        elif kind == "move":
            pos = (self.cursor_pos() or event_pos) if self._live_tracking else event_pos
            if self._live_tracking:
                self._last_poll_pos = pos
        elif kind == "release":
            was_live = self._live_tracking
            self.stop_tracking()
            pos = (self.cursor_pos() or event_pos) if was_live else event_pos
        else:
            pos = event_pos
        self._on_click(slot, kind, anchor, pos)

    def _handle_mouse(self, view, selector, event):
        bridge = self._bridge
        sel = bridge["sel"]
        slot = next((key for key, value in self._views.items() if value == view), None)
        if slot is None:
            return
        key = self._event_key(event)
        if key is not None:
            self._last_event_key = key
        kind = bridge["mouse_actions"][selector]
        modifiers = int(bridge["ulong"](event, sel(b"modifierFlags")))
        if kind == "press" and (modifiers & _NS_EVENT_MODIFIER_CONTROL):
            kind = "right"
        window = bridge["ptr"](view, sel(b"window"))
        if not window:
            return
        location = bridge["point"](event, sel(b"locationInWindow"))
        pos = bridge["screen_point"](window, sel(b"convertPointToScreen:"), location)
        height = _primary_screen_height(bridge)
        anchor = self._view_anchor(view, window, height)
        event_pos = (round(pos.x), round(height - pos.y))
        self._dispatch_pointer_event(slot, kind, anchor, event_pos, modifiers=modifiers)

    def _handle_button_action(self, sender):
        """兜底处理落在 NSStatusBarWindow 外边距（按钮未覆盖区）的按下事件。"""
        if not self._button or not self._views:
            return
        bridge = self._bridge
        sel = bridge["sel"]
        ns_app = bridge["ptr"](bridge["cls"](b"NSApplication"), sel(b"sharedApplication"))
        event = bridge["ptr"](ns_app, sel(b"currentEvent")) if ns_app else None
        if not event:
            return
        key = self._event_key(event)
        if key is not None and key == self._last_event_key:
            return
        self._last_event_key = key
        ev_type = int(bridge["ulong"](event, sel(b"type")))
        modifiers = int(bridge["ulong"](event, sel(b"modifierFlags")))
        if ev_type == _NS_EVENT_TYPE_RIGHT_MOUSE_DOWN or (
            ev_type == _NS_EVENT_TYPE_LEFT_MOUSE_DOWN and (modifiers & _NS_EVENT_MODIFIER_CONTROL)
        ):
            kind = "right"
        elif ev_type == _NS_EVENT_TYPE_LEFT_MOUSE_DOWN:
            kind = "press"
        else:
            return
        window = bridge["ptr"](self._button, sel(b"window"))
        if not window:
            return
        height = _primary_screen_height(bridge)
        if height <= 0.0:
            return
        live_pos = self.cursor_pos()
        if live_pos is not None:
            screen_x = float(live_pos[0])
            event_pos = live_pos
        else:
            location = bridge["point"](event, sel(b"locationInWindow"))
            pos = bridge["screen_point"](window, sel(b"convertPointToScreen:"), location)
            screen_x = float(pos.x)
            event_pos = (round(pos.x), round(height - pos.y))
        slot, anchor = self._slot_at_screen_x(screen_x, window, height)
        if slot is None:
            return
        self._dispatch_pointer_event(slot, kind, anchor, event_pos, modifiers=modifiers)
        # 触控板轻点落在按钮外边距时，物理按键可能已抬起且不会触发子视图 mouseUp:，立即补发释放以完成单击。
        if kind == "press" and not (modifiers & _NS_EVENT_MODIFIER_COMMAND) and not self._live_tracking:
            self._dispatch_pointer_event(slot, "release", anchor, event_pos, modifiers=modifiers)

    def hide(self):
        self.stop_tracking()
        self._last_event_key = None
        if not self._item:
            return
        bridge = self._bridge
        sel = bridge["sel"]
        if self._button:
            bridge["void_ptr"](self._button, sel(b"setTarget:"), None)
            bridge["void_ptr"](self._button, sel(b"setAction:"), None)
        if self._button_target:
            _BUTTON_TARGETS.pop(int(self._button_target), None)
            bridge["void"](self._button_target, sel(b"release"))
            self._button_target = None
        for slot in list(self._views):
            self._remove_view(slot)
        bridge["void_ptr"](self._status_bar, sel(b"removeStatusItem:"), self._item)
        bridge["void"](self._item, sel(b"release"))
        self._item = self._button = None

    def close(self):
        self.hide()
