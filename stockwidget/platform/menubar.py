"""macOS 菜单栏原生承载层：通过 AppKit NSStatusBar 管理最多 4 个独立可点击的个股项。

所有系统调用均通过 ctypes 访问 objc / AppKit / CoreGraphics，无额外第三方依赖。
每个槽位对应一个独立的 NSStatusItem，按槽位逆序创建以保持从左到右 0..3 的稳定顺序；
刷新时通过可见性与图像差量更新，避免频繁销毁重建导致的菜单栏闪烁。
"""

import ctypes
import ctypes.util
from functools import lru_cache
import logging
import sys
import weakref

from stockwidget.core.view_options import MAX_MENUBAR_ITEMS
from stockwidget.platform.capabilities import is_cocoa


_NS_IMAGE_ONLY = 1
_NS_IMAGE_SCALE_NONE = 2
_NS_EVENT_TYPE_RIGHT_MOUSE_DOWN = 3
_NS_EVENT_TYPE_RIGHT_MOUSE_UP = 4
_NS_EVENT_MASK_LEFT_MOUSE_UP = 1 << 2
_NS_EVENT_MASK_RIGHT_MOUSE_DOWN = 1 << 3
_NS_EVENT_MODIFIER_CONTROL = 1 << 18
# kCGBitmapByteOrder32Little (2 << 12) | kCGImageAlphaPremultipliedFirst (2)
# 与小端平台上的 QImage.Format_ARGB32_Premultiplied 内存布局完全一致。
_CG_BITMAP_BGRA_PREMULTIPLIED = 0x2002
_SLOT_AUTOSAVE_PREFIX = "StockWidget.MenuBar.Slot"

_TARGET_HOSTS: dict[int, weakref.ReferenceType] = {}


class _NSPoint(ctypes.Structure):
    _fields_ = [("x", ctypes.c_double), ("y", ctypes.c_double)]


class _NSSize(ctypes.Structure):
    _fields_ = [("width", ctypes.c_double), ("height", ctypes.c_double)]


class _NSRect(ctypes.Structure):
    _fields_ = [("origin", _NSPoint), ("size", _NSSize)]


def _dispatch_target_action(self_ptr, _cmd_ptr, sender_ptr):
    try:
        ref = _TARGET_HOSTS.get(int(self_ptr)) if self_ptr else None
        host = ref() if ref is not None else None
        if host is not None:
            host._handle_native_click(int(sender_ptr) if sender_ptr else 0)
    except Exception:
        logging.getLogger(__name__).exception("macOS 菜单栏点击事件处理失败")


_ACTION_IMP_TYPE = ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
_ACTION_IMP = _ACTION_IMP_TYPE(_dispatch_target_action)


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

        action_sel = objc.sel_registerName(b"handleStatusClick:")
        target_cls = objc.objc_getClass(b"StockWidgetMenuBarTarget")
        if not target_cls:
            ns_object = objc.objc_getClass(b"NSObject")
            target_cls = objc.objc_allocateClassPair(ns_object, b"StockWidgetMenuBarTarget", 0)
            if not target_cls:
                return None
            objc.class_addMethod(target_cls, action_sel, ctypes.cast(_ACTION_IMP, ctypes.c_void_p), b"v@:@")
            objc.objc_registerClassPair(target_cls)

        return {
            "objc": objc,
            "appkit": appkit,
            "cg": cg,
            "cls": objc.objc_getClass,
            "sel": objc.sel_registerName,
            "target_cls": target_cls,
            "action_sel": action_sel,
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
            "rect": ctypes.CFUNCTYPE(_NSRect, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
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
            "long_ulong": ctypes.CFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong)(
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
    """管理最多 4 个并排 NSStatusItem，每个个股项单独响应左键与右键。"""

    def __init__(self, on_click, *, max_slots: int = MAX_MENUBAR_ITEMS):
        if sys.platform != "darwin":
            raise OSError("菜单栏显示仅支持 macOS")
        self._bridge = _macos_menubar_bridge()
        if self._bridge is None:
            raise OSError("无法初始化 macOS 菜单栏接口")
        self._on_click = on_click
        self.max_slots = max(1, int(max_slots))
        self._status_bar = self._bridge["ptr"](
            self._bridge["cls"](b"NSStatusBar"),
            self._bridge["sel"](b"systemStatusBar"),
        )
        if not self._status_bar:
            raise OSError("无法获取系统菜单栏")
        target = self._bridge["ptr"](self._bridge["target_cls"], self._bridge["sel"](b"alloc"))
        self._target = self._bridge["ptr"](target, self._bridge["sel"](b"init"))
        if not self._target:
            raise OSError("无法创建菜单栏事件接收对象")
        _TARGET_HOSTS[int(self._target)] = weakref.ref(self)
        self._items: list[int] = []
        self._buttons: list[int] = []
        self._button_to_slot: dict[int, int] = {}
        self._last_frames: list[tuple | None] = [None] * self.max_slots
        self._visible_slots: list[bool] = [False] * self.max_slots

    def thickness(self) -> float:
        value = float(self._bridge["double"](self._status_bar, self._bridge["sel"](b"thickness")))
        if 16.0 <= value <= 48.0:
            return value
        return 22.0

    def _ensure_items(self):
        if self._items:
            return
        bridge = self._bridge
        sel = bridge["sel"]
        status_item_sel = sel(b"statusItemWithLength:")
        retain_sel = sel(b"retain")
        button_sel = sel(b"button")
        set_pos_sel = sel(b"setImagePosition:")
        set_scale_sel = sel(b"setImageScaling:")
        set_target_sel = sel(b"setTarget:")
        set_action_sel = sel(b"setAction:")
        send_on_sel = sel(b"sendActionOn:")
        set_autosave_sel = sel(b"setAutosaveName:")
        set_visible_sel = sel(b"setVisible:")

        items = [0] * self.max_slots
        buttons = [0] * self.max_slots
        # NSStatusBar 新建项默认插在左侧，逆序创建可保证槽位 0..N-1 从左到右排列。
        try:
            for slot in range(self.max_slots - 1, -1, -1):
                item = bridge["ptr_dbl"](self._status_bar, status_item_sel, 1.0)
                if not item:
                    raise OSError("无法创建菜单栏状态项")
                bridge["ptr"](item, retain_sel)
                # 必须在 setVisible(False) 之前指定独立 autosaveName，避免 AppKit
                # 将未命名槽位归为 Item-0 并持久化隐藏状态，导致 Qt 托盘图标下次启动不可见。
                bridge["void_ptr"](
                    item,
                    set_autosave_sel,
                    _ns_string(bridge, f"{_SLOT_AUTOSAVE_PREFIX}{slot}"),
                )
                items[slot] = int(item)
                button = bridge["ptr"](item, button_sel)
                if not button:
                    raise OSError("无法获取菜单栏按钮")
                bridge["void_ulong"](button, set_pos_sel, _NS_IMAGE_ONLY)
                bridge["void_ulong"](button, set_scale_sel, _NS_IMAGE_SCALE_NONE)
                bridge["void_ptr"](button, set_target_sel, self._target)
                bridge["void_ptr"](button, set_action_sel, bridge["action_sel"])
                bridge["long_ulong"](
                    button,
                    send_on_sel,
                    _NS_EVENT_MASK_LEFT_MOUSE_UP | _NS_EVENT_MASK_RIGHT_MOUSE_DOWN,
                )
                bridge["void_bool"](item, set_visible_sel, False)
                buttons[slot] = int(button)
        except Exception:
            for button in buttons:
                if button:
                    bridge["void_ptr"](button, set_target_sel, None)
                    bridge["void_ptr"](button, set_action_sel, None)
            for item in items:
                if item:
                    bridge["void_ptr"](self._status_bar, sel(b"removeStatusItem:"), item)
                    bridge["void"](item, sel(b"release"))
            raise
        self._items = items
        self._buttons = buttons
        self._button_to_slot = {button: slot for slot, button in enumerate(buttons)}
        self._last_frames = [None] * self.max_slots
        self._visible_slots = [False] * self.max_slots

    def _upload_image(self, button: int, width_px: int, height_px: int, bytes_per_line: int,
                      pixels: bytes, logical_w: float, logical_h: float):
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
            bridge["void_bool"](ns_img, sel(b"setTemplate:"), False)
            bridge["void_ptr"](button, sel(b"setImage:"), ns_img)
        finally:
            if ns_img:
                bridge["void"](ns_img, sel(b"release"))
            if cg_img:
                cg.CGImageRelease(cg_img)
            if ctx:
                cg.CGContextRelease(ctx)
            cg.CGColorSpaceRelease(cs)

    def present(self, frames: list[tuple[int, int, int, bytes, float, float, str]]):
        """更新菜单栏槽位内容；frames 每项为 (width_px, height_px, bpl, pixels, logical_w, logical_h, tooltip)。"""
        if not is_cocoa():
            raise OSError("菜单栏显示需要 macOS 桌面会话")
        if not frames:
            self.hide()
            return
        self._ensure_items()
        bridge = self._bridge
        sel = bridge["sel"]
        set_length_sel = sel(b"setLength:")
        set_visible_sel = sel(b"setVisible:")
        set_tooltip_sel = sel(b"setToolTip:")
        count = min(len(frames), self.max_slots)
        for slot in range(self.max_slots):
            item = self._items[slot]
            button = self._buttons[slot]
            if slot < count:
                frame = frames[slot]
                if frame != self._last_frames[slot]:
                    w_px, h_px, bpl, pixels, logical_w, logical_h, tooltip = frame
                    self._upload_image(button, w_px, h_px, bpl, pixels, logical_w, logical_h)
                    bridge["void_dbl"](item, set_length_sel, max(1.0, float(logical_w)))
                    tip = _ns_string(bridge, tooltip) if tooltip else None
                    bridge["void_ptr"](button, set_tooltip_sel, tip)
                    self._last_frames[slot] = frame
                if not self._visible_slots[slot]:
                    bridge["void_bool"](item, set_visible_sel, True)
                    self._visible_slots[slot] = True
            else:
                if self._visible_slots[slot]:
                    bridge["void_bool"](item, set_visible_sel, False)
                    self._visible_slots[slot] = False
                self._last_frames[slot] = None

    def _button_qt_rect(self, button: int) -> tuple[int, int, int, int] | None:
        bridge = self._bridge
        sel = bridge["sel"]
        window = bridge["ptr"](button, sel(b"window"))
        if not window:
            return None
        frame = bridge["rect"](window, sel(b"frame"))
        return cocoa_rect_to_qt(
            frame.origin.x,
            frame.origin.y,
            frame.size.width,
            frame.size.height,
            _primary_screen_height(bridge),
        )

    def active_rect(self) -> tuple[int, int, int, int] | None:
        for slot, visible in enumerate(self._visible_slots):
            if visible and slot < len(self._buttons):
                rect = self._button_qt_rect(self._buttons[slot])
                if rect is not None:
                    return rect
        return None

    def is_dark_menubar(self) -> bool | None:
        """读取菜单栏状态按钮的实际外观（可感知壁纸驱动的深浅菜单栏）。"""
        bridge = self._bridge
        sel = bridge["sel"]
        source = None
        for slot, visible in enumerate(self._visible_slots):
            if visible and slot < len(self._buttons):
                source = self._buttons[slot]
                break
        if not source and self._buttons:
            source = self._buttons[0]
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

    def _handle_native_click(self, sender_ptr: int) -> None:
        slot = self._button_to_slot.get(sender_ptr)
        if slot is None or not self._visible_slots[slot]:
            return
        bridge = self._bridge
        sel = bridge["sel"]
        ns_app = bridge["ptr"](bridge["cls"](b"NSApplication"), sel(b"sharedApplication"))
        event = bridge["ptr"](ns_app, sel(b"currentEvent")) if ns_app else None
        is_right = False
        if event:
            event_type = bridge["ulong"](event, sel(b"type"))
            modifiers = bridge["ulong"](event, sel(b"modifierFlags"))
            is_right = (
                event_type in (_NS_EVENT_TYPE_RIGHT_MOUSE_DOWN, _NS_EVENT_TYPE_RIGHT_MOUSE_UP)
                or bool(modifiers & _NS_EVENT_MODIFIER_CONTROL)
            )
        rect = self._button_qt_rect(sender_ptr)
        self._on_click(slot, "right" if is_right else "left", rect)

    def hide(self) -> None:
        if not self._items:
            return
        bridge = self._bridge
        sel = bridge["sel"]
        remove_sel = sel(b"removeStatusItem:")
        release_sel = sel(b"release")
        set_target_sel = sel(b"setTarget:")
        set_action_sel = sel(b"setAction:")
        for button in self._buttons:
            if button:
                bridge["void_ptr"](button, set_target_sel, None)
                bridge["void_ptr"](button, set_action_sel, None)
        for item in self._items:
            if item:
                bridge["void_ptr"](self._status_bar, remove_sel, item)
                bridge["void"](item, release_sel)
        self._items.clear()
        self._buttons.clear()
        self._button_to_slot.clear()
        self._last_frames = [None] * self.max_slots
        self._visible_slots = [False] * self.max_slots

    def close(self) -> None:
        self.hide()
        if self._target:
            _TARGET_HOSTS.pop(int(self._target), None)
            self._bridge["void"](self._target, self._bridge["sel"](b"release"))
            self._target = None
