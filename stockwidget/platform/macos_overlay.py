"""macOS 原生浮动叠层宿主：在窗口上方承载液态玻璃或背景模糊材质卡片与坐标标签。

通过挂载在宿主窗口上方的无边框点击穿透伴随 NSWindow（NSWindowAbove），使图表展开详情面板
和十字线坐标标签能够真实模糊/折射底层图表内容，同时保留 Qt 子控件原有的几何、命中与焦点语义。
"""

import ctypes
import ctypes.util
from functools import lru_cache
import logging
import sys

from PySide6.QtCore import QEvent, QObject, QRectF
from PySide6.QtGui import QImage

from stockwidget.platform.capabilities import is_cocoa, macos_liquid_glass_supported
from stockwidget.platform.window import (
    _NSPoint,
    _NSRect,
    _NSSize,
    _macos_appearance,
    _macos_blur_bridge,
    _set_macos_active_glass_window,
)


_CG_BITMAP_BGRA_PREMULTIPLIED = 0x2002
_OVERLAY_GROUPS = ("crosshair", "details")


@lru_cache(maxsize=1)
def _overlay_graphics_bridge():
    """缓存 CoreGraphics 位图上传与 QuartzCore CATransaction 调用入口。"""
    if sys.platform != "darwin":
        return None
    try:
        cg = ctypes.CDLL(ctypes.util.find_library("CoreGraphics"))
        qc = ctypes.CDLL(ctypes.util.find_library("QuartzCore"))
        cg.CGColorSpaceCreateDeviceRGB.argtypes = []
        cg.CGColorSpaceCreateDeviceRGB.restype = ctypes.c_void_p
        cg.CGColorSpaceRelease.argtypes = [ctypes.c_void_p]
        cg.CGColorSpaceRelease.restype = None
        cg.CGBitmapContextCreate.argtypes = [
            ctypes.c_void_p, ctypes.c_size_t, ctypes.c_size_t,
            ctypes.c_size_t, ctypes.c_size_t, ctypes.c_void_p, ctypes.c_uint32,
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
        return {"cg": cg, "qc": qc}
    except Exception:
        logging.getLogger(__name__).debug("macOS 叠层图形桥接初始化失败", exc_info=True)
        return None


def _qimage_to_cgimage(cg, image: QImage):
    """将 Qt ARGB32 预乘图像拷贝为 CGImageRef；调用方负责 CGImageRelease。"""
    converted = (
        image
        if image.format() == QImage.Format.Format_ARGB32_Premultiplied
        else image.convertToFormat(QImage.Format.Format_ARGB32_Premultiplied)
    )
    width = converted.width()
    height = converted.height()
    if width <= 0 or height <= 0:
        return None
    bpl = converted.bytesPerLine()
    raw = bytes(converted.constBits())
    cs = cg.CGColorSpaceCreateDeviceRGB()
    if not cs:
        return None
    ctx = None
    try:
        ctx = cg.CGBitmapContextCreate(None, width, height, 8, bpl, cs, _CG_BITMAP_BGRA_PREMULTIPLIED)
        if not ctx:
            return None
        dst = cg.CGBitmapContextGetData(ctx)
        if not dst:
            return None
        ctypes.memmove(dst, raw, len(raw))
        return cg.CGBitmapContextCreateImage(ctx)
    finally:
        if ctx:
            cg.CGContextRelease(ctx)
        cg.CGColorSpaceRelease(cs)


class MacosSurfaceOverlay(QObject):
    """在宿主 Qt 窗口上方管理可复用的原生液态玻璃/背景模糊叠层槽位。"""

    def __init__(self, host_widget, *, padding: float = 24.0):
        super().__init__(host_widget)
        self._host = host_widget
        self._padding = float(padding)
        self._bridge = _macos_blur_bridge() if sys.platform == "darwin" else None
        self._gfx = _overlay_graphics_bridge() if sys.platform == "darwin" else None
        self._enabled = False
        self._dark = True
        self._mode = "glass"
        self._kind: str | None = None
        self._overlay_win = None
        self._group_views: dict[str, int] = {}
        self._slots: dict[tuple[str, str], dict] = {}
        self._attached = False
        self._closed = False
        self._origin_offset: tuple[float, float] = (self._padding, self._padding)
        self._host_height: float = 0.0
        host_widget.installEventFilter(self)
        host_widget.destroyed.connect(self.close)

    @property
    def active(self) -> bool:
        return (
            not self._closed
            and self._enabled
            and is_cocoa()
            and self._bridge is not None
            and self._gfx is not None
        )

    @property
    def kind(self) -> str | None:
        return self._kind if self.active else None

    def _host_ns_window(self):
        if self._closed or self._bridge is None:
            return None
        win_id = int(self._host.internalWinId() or 0)
        if not win_id:
            return None
        return self._bridge["ptr"](ctypes.c_void_p(win_id), self._bridge["sel"](b"window"))

    def _want_glass(self) -> bool:
        return (
            self._mode == "glass"
            and macos_liquid_glass_supported()
            and self._bridge is not None
            and bool(self._bridge["cls"](b"NSGlassEffectView"))
        )

    def set_style(self, enabled: bool, *, dark: bool, mode: str) -> bool:
        self._enabled = bool(enabled)
        self._dark = bool(dark)
        self._mode = mode if mode in ("glass", "blur") else "glass"
        if not self.active:
            self._detach_window()
            return False
        want_glass = self._want_glass()
        target_kind = "glass" if want_glass else "blur"
        if self._kind != target_kind:
            self._clear_slot_views()
            self._kind = target_kind
        if self._overlay_win:
            bridge = self._bridge
            sel = bridge["sel"]
            _set_macos_active_glass_window(bridge, self._overlay_win, want_glass)
            appearance = _macos_appearance(bridge, self._dark)
            if appearance:
                for slot in self._slots.values():
                    bridge["void_ptr"](slot["view"], sel(b"setAppearance:"), appearance)
            if want_glass:
                for slot in self._slots.values():
                    if slot["visible"]:
                        bridge["void"](slot["view"], sel(b"_windowChangedKeyState"))
                        bridge["void"](slot["view"], sel(b"layoutSubtreeIfNeeded"))
            if self._attached:
                bridge["void"](self._overlay_win, sel(b"displayIfNeeded"))
        return True

    def _ensure_window(self, host_ns_window):
        if self._overlay_win:
            return self._overlay_win
        bridge = self._bridge
        sel = bridge["sel"]
        NSBackingStoreBuffered = 2
        NSViewWidthAndHeightSizable = 18
        wframe = bridge["rect"](host_ns_window, sel(b"frame"))
        pad = self._padding
        cframe = _NSRect(
            _NSPoint(wframe.origin.x - pad, wframe.origin.y - pad),
            _NSSize(max(1.0, wframe.size.width + 2.0 * pad), max(1.0, wframe.size.height + 2.0 * pad)),
        )
        win = bridge["ptr"](bridge["backdrop_cls"], sel(b"alloc"))
        win = bridge["init_window"](
            win,
            sel(b"initWithContentRect:styleMask:backing:defer:"),
            cframe,
            0,
            NSBackingStoreBuffered,
            False,
        )
        if not win:
            return None
        bridge["void_bool"](win, sel(b"setOpaque:"), False)
        clear = bridge["ptr"](bridge["cls"](b"NSColor"), sel(b"clearColor"))
        if clear:
            bridge["void_ptr"](win, sel(b"setBackgroundColor:"), clear)
        bridge["void_bool"](win, sel(b"setHasShadow:"), False)
        bridge["void_bool"](win, sel(b"setIgnoresMouseEvents:"), True)
        bridge["void_bool"](win, sel(b"setReleasedWhenClosed:"), False)

        content_view = bridge["ptr"](win, sel(b"contentView"))
        if not content_view:
            bridge["void"](win, sel(b"close"))
            bridge["void"](win, sel(b"release"))
            return None
        bounds = bridge["rect"](content_view, sel(b"bounds"))
        ns_view_cls = bridge["cls"](b"NSView")
        for group in _OVERLAY_GROUPS:
            container = bridge["ptr"](ns_view_cls, sel(b"alloc"))
            container = bridge["init_rect"](container, sel(b"initWithFrame:"), bounds)
            bridge["void_long"](container, sel(b"setAutoresizingMask:"), NSViewWidthAndHeightSizable)
            bridge["void_ptr"](content_view, sel(b"addSubview:"), container)
            self._group_views[group] = container

        self._overlay_win = win
        _set_macos_active_glass_window(bridge, win, self._kind == "glass")
        return win

    def _create_slot(self, group: str, key: str, cocoa_frame: _NSRect, radius: float):
        bridge = self._bridge
        sel = bridge["sel"]
        want_glass = self._kind == "glass"
        NSVisualEffectBlendingModeBehindWindow = 0
        NSVisualEffectStateActive = 1
        NSVisualEffectMaterialMenu = 5
        NSGlassEffectViewStyleRegular = 0
        NSViewWidthAndHeightSizable = 18

        effect_cls = bridge["cls"](b"NSGlassEffectView" if want_glass else b"NSVisualEffectView")
        effect = bridge["ptr"](effect_cls, sel(b"alloc"))
        effect = bridge["init_rect"](effect, sel(b"initWithFrame:"), cocoa_frame)
        if not effect:
            return None
        appearance = _macos_appearance(bridge, self._dark)
        if appearance:
            bridge["void_ptr"](effect, sel(b"setAppearance:"), appearance)
        if want_glass:
            bridge["void_long"](effect, sel(b"setStyle:"), NSGlassEffectViewStyleRegular)
            bridge["void_double"](effect, sel(b"setCornerRadius:"), float(max(0.0, radius)))
        else:
            bridge["void_long"](effect, sel(b"setBlendingMode:"), NSVisualEffectBlendingModeBehindWindow)
            bridge["void_long"](effect, sel(b"setState:"), NSVisualEffectStateActive)
            bridge["void_long"](effect, sel(b"setMaterial:"), NSVisualEffectMaterialMenu)
            bridge["void_bool"](effect, sel(b"setWantsLayer:"), True)
            layer = bridge["ptr"](effect, sel(b"layer"))
            if layer:
                bridge["void_double"](layer, sel(b"setCornerRadius:"), float(max(0.0, radius)))
                bridge["void_bool"](layer, sel(b"setMasksToBounds:"), True)

        content = bridge["ptr"](bridge["cls"](b"NSView"), sel(b"alloc"))
        content = bridge["init_rect"](
            content,
            sel(b"initWithFrame:"),
            _NSRect(_NSPoint(0.0, 0.0), cocoa_frame.size),
        )
        bridge["void_long"](content, sel(b"setAutoresizingMask:"), NSViewWidthAndHeightSizable)
        bridge["void_bool"](content, sel(b"setWantsLayer:"), True)
        if want_glass:
            bridge["void_ptr"](effect, sel(b"setContentView:"), content)
        else:
            bridge["void_ptr"](effect, sel(b"addSubview:"), content)

        container = self._group_views.get(group)
        if container:
            bridge["void_ptr"](container, sel(b"addSubview:"), effect)
        slot = {
            "view": effect,
            "content": content,
            "rect": None,
            "radius": float(radius),
            "visible": False,
        }
        self._slots[(group, key)] = slot
        return slot

    def _qt_to_cocoa_rect(self, rect: QRectF, host_height: float) -> _NSRect:
        off_x, off_y = self._origin_offset
        return _NSRect(
            _NSPoint(off_x + float(rect.x()), off_y + host_height - float(rect.y()) - float(rect.height())),
            _NSSize(max(1.0, float(rect.width())), max(1.0, float(rect.height()))),
        )

    def _reposition_visible_slots(self, *, exclude_group: str | None = None) -> None:
        if self._bridge is None or not self._slots:
            return
        sel = self._bridge["sel"]
        host_h = self._host_height or float(self._host.height())
        for (slot_group, _slot_key), slot in self._slots.items():
            if exclude_group is not None and slot_group == exclude_group:
                continue
            if slot["visible"] and slot["rect"] is not None:
                frame = self._qt_to_cocoa_rect(slot["rect"], host_h)
                self._bridge["void_rect"](slot["view"], sel(b"setFrame:"), frame)
                self._bridge["void_rect"](
                    slot["content"],
                    sel(b"setFrame:"),
                    _NSRect(_NSPoint(0.0, 0.0), frame.size),
                )

    def _sync_window(self, host_ns_window) -> None:
        if not self._overlay_win or not host_ns_window:
            return
        NSWindowAbove = 1
        bridge = self._bridge
        sel = bridge["sel"]
        wframe = bridge["rect"](host_ns_window, sel(b"frame"))
        if wframe.size.width <= 0.0 or wframe.size.height <= 0.0:
            return
        pad = self._padding
        cframe = _NSRect(
            _NSPoint(wframe.origin.x - pad, wframe.origin.y - pad),
            _NSSize(wframe.size.width + 2.0 * pad, wframe.size.height + 2.0 * pad),
        )
        bridge["set_frame_display"](self._overlay_win, sel(b"setFrame:display:"), cframe, False)
        bridge["void_long"](self._overlay_win, sel(b"setLevel:"), bridge["long"](host_ns_window, sel(b"level")))
        bridge["void_ulong"](
            self._overlay_win,
            sel(b"setCollectionBehavior:"),
            bridge["ulong"](host_ns_window, sel(b"collectionBehavior")),
        )
        parent = bridge["ptr"](self._overlay_win, sel(b"parentWindow"))
        if parent != host_ns_window:
            if parent:
                bridge["void_ptr"](parent, sel(b"removeChildWindow:"), self._overlay_win)
            bridge["add_child_window"](
                host_ns_window, sel(b"addChildWindow:ordered:"), self._overlay_win, NSWindowAbove
            )
        wnum = bridge["long"](host_ns_window, sel(b"windowNumber"))
        if wnum > 0:
            bridge["order_window"](self._overlay_win, sel(b"orderWindow:relativeTo:"), NSWindowAbove, wnum)
        actual_host = bridge["rect"](host_ns_window, sel(b"frame"))
        actual_overlay = bridge["rect"](self._overlay_win, sel(b"frame"))
        self._origin_offset = (
            actual_host.origin.x - actual_overlay.origin.x,
            actual_host.origin.y - actual_overlay.origin.y,
        )
        self._host_height = float(self._host.height())
        self._attached = True

    def _detach_window(self) -> None:
        if not self._overlay_win or self._bridge is None:
            self._attached = False
            return
        bridge = self._bridge
        sel = bridge["sel"]
        parent = bridge["ptr"](self._overlay_win, sel(b"parentWindow"))
        if parent:
            bridge["void_ptr"](parent, sel(b"removeChildWindow:"), self._overlay_win)
        bridge["void_ptr"](self._overlay_win, sel(b"orderOut:"), None)
        self._attached = False

    def _begin_no_anim(self):
        bridge = self._bridge
        sel = bridge["sel"]
        cat = bridge["cls"](b"CATransaction")
        if cat:
            bridge["void"](cat, sel(b"begin"))
            bridge["void_bool"](cat, sel(b"setDisableActions:"), True)
        return cat

    def _end_no_anim(self, cat):
        if cat:
            self._bridge["void"](cat, self._bridge["sel"](b"commit"))

    def set_group_slots(self, group: str, items: list[tuple[str, QRectF, float, QImage]]) -> bool:
        """同步指定分组的原生叠层项；返回是否由原生叠层接管绘制。"""
        if not self.active:
            return False
        if not self._host.isVisible():
            self.clear_group(group)
            return True
        host_ns_window = self._host_ns_window()
        if not host_ns_window:
            return False
        if not items and not self._overlay_win:
            return True
        if not self._ensure_window(host_ns_window):
            return False

        bridge = self._bridge
        sel = bridge["sel"]
        cg = self._gfx["cg"]
        want_glass = self._kind == "glass"
        host_h = float(self._host.height())
        dpr = float(self._host.devicePixelRatioF() or 1.0)
        appearance = _macos_appearance(bridge, self._dark)

        cat = self._begin_no_anim()
        try:
            valid_items = [
                (key, rect, radius, image)
                for key, rect, radius, image in items
                if rect is not None and image is not None and not image.isNull() and rect.width() > 0 and rect.height() > 0
            ]
            prev_offset = self._origin_offset
            offset_changed = False
            if valid_items:
                self._sync_window(host_ns_window)
                offset_changed = self._origin_offset != prev_offset
            seen: set[str] = set()
            for key, rect, radius, image in valid_items:
                seen.add(key)
                cocoa_frame = self._qt_to_cocoa_rect(rect, host_h)
                slot = self._slots.get((group, key))
                newly_created = slot is None
                if slot is None:
                    slot = self._create_slot(group, key, cocoa_frame, radius)
                    if slot is None:
                        continue
                was_visible = slot["visible"]
                view = slot["view"]
                content = slot["content"]
                bridge["void_rect"](view, sel(b"setFrame:"), cocoa_frame)
                bridge["void_rect"](content, sel(b"setFrame:"), _NSRect(_NSPoint(0.0, 0.0), cocoa_frame.size))
                if appearance:
                    bridge["void_ptr"](view, sel(b"setAppearance:"), appearance)
                if want_glass:
                    bridge["void_double"](view, sel(b"setCornerRadius:"), float(max(0.0, radius)))
                else:
                    layer = bridge["ptr"](view, sel(b"layer"))
                    if layer:
                        bridge["void_double"](layer, sel(b"setCornerRadius:"), float(max(0.0, radius)))
                        bridge["void_bool"](layer, sel(b"setMasksToBounds:"), True)
                clayer = bridge["ptr"](content, sel(b"layer"))
                if clayer:
                    cg_img = _qimage_to_cgimage(cg, image)
                    if cg_img:
                        try:
                            bridge["void_ptr"](clayer, sel(b"setContents:"), cg_img)
                            bridge["void_double"](clayer, sel(b"setContentsScale:"), dpr)
                        finally:
                            cg.CGImageRelease(cg_img)
                bridge["void_bool"](view, sel(b"setHidden:"), False)
                slot["rect"] = QRectF(rect)
                slot["radius"] = float(radius)
                slot["visible"] = True
                if want_glass and (newly_created or not was_visible):
                    bridge["void"](view, sel(b"_windowChangedKeyState"))
                    bridge["void"](view, sel(b"layoutSubtreeIfNeeded"))

            for (slot_group, slot_key), slot in self._slots.items():
                if slot_group == group and slot_key not in seen and slot["visible"]:
                    bridge["void_bool"](slot["view"], sel(b"setHidden:"), True)
                    slot["visible"] = False
                    slot["rect"] = None

            any_visible = any(slot["visible"] for slot in self._slots.values())
            if any_visible:
                if not valid_items:
                    self._sync_window(host_ns_window)
                    offset_changed = self._origin_offset != prev_offset
                if offset_changed:
                    self._reposition_visible_slots(exclude_group=group if valid_items else None)
                if want_glass:
                    _set_macos_active_glass_window(bridge, self._overlay_win, True)
                    for slot in self._slots.values():
                        if slot["visible"]:
                            bridge["void"](slot["view"], sel(b"_windowChangedKeyState"))
                            bridge["void"](slot["view"], sel(b"layoutSubtreeIfNeeded"))
                bridge["void"](self._overlay_win, sel(b"displayIfNeeded"))
            else:
                self._detach_window()
        finally:
            self._end_no_anim(cat)
        return True

    def clear_group(self, group: str) -> None:
        if self._closed or self._bridge is None or not self._slots:
            return
        sel = self._bridge["sel"]
        changed = False
        for (slot_group, _key), slot in self._slots.items():
            if slot_group == group and slot["visible"]:
                self._bridge["void_bool"](slot["view"], sel(b"setHidden:"), True)
                slot["visible"] = False
                slot["rect"] = None
                changed = True
        if changed and not any(slot["visible"] for slot in self._slots.values()):
            self._detach_window()

    def _clear_slot_views(self) -> None:
        if self._bridge is None:
            self._slots.clear()
            return
        sel = self._bridge["sel"]
        for slot in self._slots.values():
            self._bridge["void"](slot["view"], sel(b"removeFromSuperview"))
            self._bridge["void"](slot["content"], sel(b"release"))
            self._bridge["void"](slot["view"], sel(b"release"))
        self._slots.clear()

    def eventFilter(self, watched, event):
        if self._closed or watched is not self._host:
            return False
        etype = event.type()
        if etype in (QEvent.Type.Hide, QEvent.Type.Close):
            self._detach_window()
        elif etype in (QEvent.Type.Move, QEvent.Type.Resize) and watched.isVisible() and self._attached:
            host_ns_window = self._host_ns_window()
            if host_ns_window:
                cat = self._begin_no_anim()
                try:
                    prev_offset = self._origin_offset
                    self._sync_window(host_ns_window)
                    if etype == QEvent.Type.Resize or self._origin_offset != prev_offset:
                        self._reposition_visible_slots()
                        if self._overlay_win:
                            self._bridge["void"](self._overlay_win, self._bridge["sel"](b"displayIfNeeded"))
                finally:
                    self._end_no_anim(cat)
        return False

    def close(self, *_args) -> None:
        if self._closed:
            return
        self._closed = True
        try:
            self._host.removeEventFilter(self)
        except RuntimeError:
            pass
        if self._bridge is None:
            self._slots.clear()
            self._group_views.clear()
            self._overlay_win = None
            return
        sel = self._bridge["sel"]
        self._detach_window()
        self._clear_slot_views()
        for container in self._group_views.values():
            self._bridge["void"](container, sel(b"removeFromSuperview"))
            self._bridge["void"](container, sel(b"release"))
        self._group_views.clear()
        if self._overlay_win:
            _set_macos_active_glass_window(self._bridge, self._overlay_win, False)
            self._bridge["void"](self._overlay_win, sel(b"close"))
            self._bridge["void"](self._overlay_win, sel(b"release"))
            self._overlay_win = None
