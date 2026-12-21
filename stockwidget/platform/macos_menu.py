"""macOS 原生右键菜单与托盘菜单承载层：将 QMenu 树映射为 AppKit NSMenu 弹出。

所有系统调用均通过 ctypes 访问 objc / AppKit，无额外第三方依赖。
由 Qt 侧继续维护 QAction 结构与回调作为单一事实来源，在 macOS Cocoa 会话中
按需构建对应 NSMenu（含多级子菜单、勾选态、禁用态、分隔线、红色退出项与
深浅外观），获得原生的液态玻璃、悬停响应与斜向子菜单宽容区体验。
"""

import ctypes
import ctypes.util
from functools import lru_cache
import logging
import sys
import weakref

from stockwidget.platform.capabilities import is_cocoa

_NS_BACKING_STORE_BUFFERED = 2
_NS_WINDOW_STYLE_NONACTIVATING_PANEL = 1 << 7
_NS_POPUP_MENU_WINDOW_LEVEL = 101
# CanJoinAllSpaces | Transient | IgnoresCycle | FullScreenAuxiliary
_NS_ANCHOR_COLLECTION_BEHAVIOR = (1 << 0) | (1 << 3) | (1 << 6) | (1 << 8)
_NS_CONTROL_STATE_OFF = 0
_NS_CONTROL_STATE_ON = 1
_NS_EVENT_TYPE_LEFT_MOUSE_UP = 2
_NS_EVENT_TYPE_RIGHT_MOUSE_UP = 4
_NS_EVENT_TYPE_OTHER_MOUSE_UP = 26
# AppKit popUpMenuPositioningItem: 会将菜单顶部内边距绘制在锚点上方约 6 pt 处，
# 向下微调锚点使菜单圆角上边缘与调用方期望坐标（光标或菜单栏底边）对齐。
_MENU_TOP_INSET_PT = 6.0

_TARGET_SESSIONS: dict[int, weakref.ReferenceType] = {}


class _NSPoint(ctypes.Structure):
    _fields_ = [("x", ctypes.c_double), ("y", ctypes.c_double)]


class _NSSize(ctypes.Structure):
    _fields_ = [("width", ctypes.c_double), ("height", ctypes.c_double)]


class _NSRect(ctypes.Structure):
    _fields_ = [("origin", _NSPoint), ("size", _NSSize)]


def _dispatch_menu_item_action(self_ptr, _cmd_ptr, sender_ptr):
    try:
        ref = _TARGET_SESSIONS.get(int(self_ptr)) if self_ptr else None
        session = ref() if ref is not None else None
        if session is not None and sender_ptr:
            session._handle_native_item(int(sender_ptr))
    except Exception:
        logging.getLogger(__name__).exception("macOS 原生菜单项回调处理失败")


_MENU_ACTION_IMP_TYPE = ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)
_MENU_ACTION_IMP = _MENU_ACTION_IMP_TYPE(_dispatch_menu_item_action)


def strip_qt_mnemonic(text: str) -> str:
    """移除 Qt 菜单助记符 `&`，同时将转义后的 `&&` 还原为单个 `&`。"""
    out = []
    i = 0
    length = len(text)
    while i < length:
        if text[i] == "&":
            if i + 1 < length and text[i + 1] == "&":
                out.append("&")
                i += 2
                continue
            i += 1
            continue
        out.append(text[i])
        i += 1
    return "".join(out)


def qt_point_to_cocoa(qt_x: float, qt_y: float, primary_height: float) -> tuple[float, float]:
    """将 Qt 全局坐标（主屏左上角为原点）转换为 Cocoa 屏幕坐标（主屏左下角为原点）。"""
    return float(qt_x), float(primary_height - qt_y)


@lru_cache(maxsize=1)
def _macos_menu_bridge():
    """初始化并缓存 AppKit NSMenu 桥接函数与 ObjC 目标类。"""
    if sys.platform != "darwin":
        return None
    try:
        objc = ctypes.CDLL(ctypes.util.find_library("objc"))
        appkit = ctypes.CDLL(ctypes.util.find_library("AppKit"))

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
        objc.objc_autoreleasePoolPush.argtypes = []
        objc.objc_autoreleasePoolPush.restype = ctypes.c_void_p
        objc.objc_autoreleasePoolPop.argtypes = [ctypes.c_void_p]
        objc.objc_autoreleasePoolPop.restype = None

        action_sel = objc.sel_registerName(b"handleMenuItem:")
        target_cls = objc.objc_getClass(b"StockWidgetNativeMenuTarget")
        if not target_cls:
            ns_object = objc.objc_getClass(b"NSObject")
            target_cls = objc.objc_allocateClassPair(ns_object, b"StockWidgetNativeMenuTarget", 0)
            if not target_cls:
                return None
            objc.class_addMethod(target_cls, action_sel, ctypes.cast(_MENU_ACTION_IMP, ctypes.c_void_p), b"v@:@")
            objc.objc_registerClassPair(target_cls)

        fg_attr_key = ctypes.c_void_p.in_dll(appkit, "NSForegroundColorAttributeName").value
        font_attr_key = ctypes.c_void_p.in_dll(appkit, "NSFontAttributeName").value

        return {
            "objc": objc,
            "appkit": appkit,
            "cls": objc.objc_getClass,
            "sel": objc.sel_registerName,
            "pool_push": objc.objc_autoreleasePoolPush,
            "pool_pop": objc.objc_autoreleasePoolPop,
            "target_cls": target_cls,
            "action_sel": action_sel,
            "fg_attr_key": fg_attr_key,
            "font_attr_key": font_attr_key,
            "ptr": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "ptr_str": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_char_p)(
                ("objc_msgSend", objc)
            ),
            "ptr_ptr": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
                ("objc_msgSend", objc)
            ),
            "ptr_dbl": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_double)(
                ("objc_msgSend", objc)
            ),
            "ptr_ulong": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong)(
                ("objc_msgSend", objc)
            ),
            "ptr_long": ctypes.CFUNCTYPE(ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long)(
                ("objc_msgSend", objc)
            ),
            "ulong": ctypes.CFUNCTYPE(ctypes.c_ulong, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "long": ctypes.CFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "double": ctypes.CFUNCTYPE(ctypes.c_double, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "bool": ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "bool_sel": ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
                ("objc_msgSend", objc)
            ),
            "bool_ptr": ctypes.CFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
                ("objc_msgSend", objc)
            ),
            "rect": ctypes.CFUNCTYPE(_NSRect, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "utf8": ctypes.CFUNCTYPE(ctypes.c_char_p, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "void": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p)(("objc_msgSend", objc)),
            "void_ptr": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p)(
                ("objc_msgSend", objc)
            ),
            "void_bool": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_bool)(
                ("objc_msgSend", objc)
            ),
            "void_long": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_long)(
                ("objc_msgSend", objc)
            ),
            "void_ulong": ctypes.CFUNCTYPE(None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_ulong)(
                ("objc_msgSend", objc)
            ),
            "init_item": ctypes.CFUNCTYPE(
                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p,
                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p,
            )(("objc_msgSend", objc)),
            "init_attr": ctypes.CFUNCTYPE(
                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p,
            )(("objc_msgSend", objc)),
            "dict_set": ctypes.CFUNCTYPE(
                None, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p,
            )(("objc_msgSend", objc)),
            "init_window": ctypes.CFUNCTYPE(
                ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p,
                _NSRect, ctypes.c_ulong, ctypes.c_ulong, ctypes.c_bool,
            )(("objc_msgSend", objc)),
            "popup": ctypes.CFUNCTYPE(
                ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p,
                ctypes.c_void_p, _NSPoint, ctypes.c_void_p,
            )(("objc_msgSend", objc)),
            "mouse_event": ctypes.CFUNCTYPE(
                ctypes.c_void_p,
                ctypes.c_void_p,
                ctypes.c_void_p,
                ctypes.c_ulong,
                _NSPoint,
                ctypes.c_ulong,
                ctypes.c_double,
                ctypes.c_long,
                ctypes.c_void_p,
                ctypes.c_long,
                ctypes.c_long,
                ctypes.c_float,
            )(("objc_msgSend", objc)),
        }
    except Exception:
        logging.getLogger(__name__).debug("macOS 原生菜单桥接初始化失败", exc_info=True)
        return None


def macos_native_menu_supported() -> bool:
    """当前会话是否可使用 AppKit 原生 NSMenu。"""
    return sys.platform == "darwin" and is_cocoa() and _macos_menu_bridge() is not None


def _ns_string(bridge, text: str):
    return bridge["ptr_str"](
        bridge["cls"](b"NSString"),
        bridge["sel"](b"stringWithUTF8String:"),
        text.encode("utf-8"),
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


def _appearance_for_mode(bridge, color_mode: str):
    if color_mode == "dark":
        name = b"NSAppearanceNameDarkAqua"
    elif color_mode == "light":
        name = b"NSAppearanceNameAqua"
    else:
        return None
    sel = bridge["sel"]
    ns_name = bridge["ptr_str"](bridge["cls"](b"NSString"), sel(b"stringWithUTF8String:"), name)
    if not ns_name:
        return None
    return bridge["ptr_ptr"](bridge["cls"](b"NSAppearance"), sel(b"appearanceNamed:"), ns_name)


def _collect_qnsviews(bridge, root_view, responds_sel, reset_sel) -> list[int]:
    """递归收集指定 NSView 子树下所有响应 resetMouseButtons 的 QNSView。"""
    if not root_view:
        return []
    sel = bridge["sel"]
    subviews_sel = sel(b"subviews")
    count_sel = sel(b"count")
    at_index_sel = sel(b"objectAtIndex:")
    result: list[int] = []
    seen: set[int] = set()
    stack = [int(root_view)]
    while stack:
        current = stack.pop()
        if not current or current in seen:
            continue
        seen.add(current)
        ptr = ctypes.c_void_p(current)
        if bridge["bool_sel"](ptr, responds_sel, reset_sel):
            result.append(current)
        subs = bridge["ptr"](ptr, subviews_sel)
        if not subs:
            continue
        count = int(bridge["ulong"](subs, count_sel))
        for idx in range(count):
            child = bridge["ptr_ulong"](subs, at_index_sel, idx)
            if child:
                stack.append(int(child))
    return result


def _release_stale_qt_mouse_buttons(bridge, source_window=None) -> None:
    """补发被 AppKit NSMenu 吞掉的 mouseUp 并无条件重置所有 QNSView 按键缓存，防止浮窗或图表卡死。"""
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication
    from shiboken6 import isValid

    sel = bridge["sel"]
    ns_event_cls = bridge["cls"](b"NSEvent")
    qt_buttons = QApplication.mouseButtons()

    candidates = []
    if source_window is not None and isValid(source_window):
        candidates.append(source_window)
    active = QApplication.activeWindow()
    if active is not None and active not in candidates:
        candidates.append(active)
    for top in QApplication.topLevelWidgets():
        if top not in candidates:
            candidates.append(top)

    responds_sel = sel(b"respondsToSelector:")
    reset_sel = sel(b"resetMouseButtons")
    handle_up_sel = sel(b"handleMouseUpEvent:")
    is_hidden_sel = sel(b"isHidden")
    window_sel = sel(b"window")
    window_num_sel = sel(b"windowNumber")
    content_view_sel = sel(b"contentView")

    primary_view = None
    primary_win_num = 0
    all_qnsviews: list[tuple[int, int]] = []
    seen_views: set[int] = set()
    for widget in candidates:
        if not isValid(widget):
            continue
        win_id = int(widget.internalWinId() or 0)
        if not win_id:
            continue
        view_ptr = ctypes.c_void_p(win_id)
        ns_win = bridge["ptr"](view_ptr, window_sel)
        if not ns_win:
            continue
        win_num = int(bridge["long"](ns_win, window_num_sel))
        if primary_view is None:
            primary_view = view_ptr
            primary_win_num = win_num
        root_view = bridge["ptr"](ns_win, content_view_sel) or view_ptr
        for qview in _collect_qnsviews(bridge, root_view, responds_sel, reset_sel):
            if qview not in seen_views:
                seen_views.add(qview)
                all_qnsviews.append((qview, win_num))

    # 原生 NSMenu 模态跟踪期间已接管全部鼠标事件；退出瞬间任何 QNSView 都不应保留旧的 Qt 按下态。
    # 即使用户正按住左键直接拖动浮窗关闭菜单（pressedMouseButtons != 0），也必须无条件清空所有
    # 父/子 QNSView（例如打开过图表后被 Qt 提升为原生子视图的 panel）的 m_buttons，否则后续拖动失效。
    for qview, _win_num in all_qnsviews:
        bridge["void"](ctypes.c_void_p(qview), reset_sel)

    # 再通过合成窗口外 mouseUp 解除 QGuiApplicationPrivate::mouse_buttons 与 mousePressTarget。
    # 菜单弹出前记入 Qt 的所有按键都已被 NSMenu 吞掉 mouseUp，无论此刻物理按键是否按下都应释放。
    if qt_buttons != Qt.MouseButton.NoButton and primary_view is not None:
        stale = [
            (ev_type, view_sel)
            for qt_btn, ev_type, view_sel in (
                (Qt.MouseButton.RightButton, _NS_EVENT_TYPE_RIGHT_MOUSE_UP, b"rightMouseUp:"),
                (Qt.MouseButton.LeftButton, _NS_EVENT_TYPE_LEFT_MOUSE_UP, b"mouseUp:"),
                (Qt.MouseButton.MiddleButton, _NS_EVENT_TYPE_OTHER_MOUSE_UP, b"otherMouseUp:"),
            )
            if (qt_buttons & qt_btn)
        ]
        if stale:
            make_ev_sel = sel(
                b"mouseEventWithType:location:modifierFlags:timestamp:windowNumber:context:eventNumber:clickCount:pressure:"
            )
            process_info = bridge["ptr"](bridge["cls"](b"NSProcessInfo"), sel(b"processInfo"))
            timestamp = float(bridge["double"](process_info, sel(b"systemUptime"))) if process_info else 0.0
            off_point = _NSPoint(-1.0, -1.0)
            visible_qnsviews = [
                item for item in all_qnsviews
                if not bridge["bool"](ctypes.c_void_p(item[0]), is_hidden_sel)
            ] or all_qnsviews
            for ev_type, view_sel_name in stale:
                dispatched = False
                for qview, win_num in visible_qnsviews:
                    qview_ptr = ctypes.c_void_p(qview)
                    if not bridge["bool_sel"](qview_ptr, responds_sel, handle_up_sel):
                        continue
                    ev = bridge["mouse_event"](
                        ns_event_cls,
                        make_ev_sel,
                        ev_type,
                        off_point,
                        0,
                        timestamp,
                        win_num,
                        None,
                        0,
                        1,
                        0.0,
                    )
                    if ev and bridge["bool_ptr"](qview_ptr, handle_up_sel, ev):
                        dispatched = True
                        break
                if dispatched:
                    continue
                handler_sel = sel(view_sel_name)
                if not bridge["bool_sel"](primary_view, responds_sel, handler_sel):
                    continue
                ev = bridge["mouse_event"](
                    ns_event_cls,
                    make_ev_sel,
                    ev_type,
                    off_point,
                    0,
                    timestamp,
                    primary_win_num,
                    None,
                    0,
                    1,
                    0.0,
                )
                if ev:
                    bridge["void_ptr"](primary_view, handler_sel, ev)


class NativeMacMenu:
    """单次原生 NSMenu 会话：负责将 QMenu 转为 NSMenu、在锚点弹出与对称释放。"""

    def __init__(self, qmenu, *, color_mode: str = "system"):
        bridge = _macos_menu_bridge()
        if bridge is None:
            raise OSError("无法初始化 macOS 原生菜单桥接")
        self._bridge = bridge
        self._color_mode = color_mode if color_mode in ("dark", "light") else "system"
        parent = qmenu.parentWidget()
        self._source_window = parent.window() if parent is not None else None
        self._actions_by_tag: dict[int, object] = {}
        self._next_tag = 1
        self.selected_action = None
        self._tracking = False
        self._closed = False
        self._anchor_panel = None

        sel = bridge["sel"]
        target = bridge["ptr"](bridge["target_cls"], sel(b"alloc"))
        self._target = bridge["ptr"](target, sel(b"init"))
        if not self._target:
            raise OSError("无法创建原生菜单事件接收对象")
        _TARGET_SESSIONS[int(self._target)] = weakref.ref(self)

        pool = bridge["pool_push"]()
        try:
            self._ns_menu = self._build_menu(qmenu)
        except Exception:
            self._ns_menu = None
            self.close()
            raise
        finally:
            bridge["pool_pop"](pool)

    @property
    def ns_menu(self):
        return self._ns_menu

    @property
    def color_mode(self) -> str:
        return self._color_mode

    def _apply_destructive_title(self, ns_item, title: str) -> None:
        bridge = self._bridge
        sel = bridge["sel"]
        attrs = bridge["ptr"](bridge["cls"](b"NSMutableDictionary"), sel(b"dictionary"))
        red = bridge["ptr"](bridge["cls"](b"NSColor"), sel(b"systemRedColor"))
        font = bridge["ptr_dbl"](bridge["cls"](b"NSFont"), sel(b"menuFontOfSize:"), 0.0)
        if not attrs or not red or not font:
            return
        bridge["dict_set"](attrs, sel(b"setObject:forKey:"), red, bridge["fg_attr_key"])
        bridge["dict_set"](attrs, sel(b"setObject:forKey:"), font, bridge["font_attr_key"])
        attr_str = bridge["ptr"](bridge["cls"](b"NSAttributedString"), sel(b"alloc"))
        attr_str = bridge["init_attr"](
            attr_str,
            sel(b"initWithString:attributes:"),
            _ns_string(bridge, title),
            attrs,
        )
        if attr_str:
            try:
                bridge["void_ptr"](ns_item, sel(b"setAttributedTitle:"), attr_str)
            finally:
                bridge["void"](attr_str, sel(b"release"))

    def _build_menu(self, qmenu):
        bridge = self._bridge
        sel = bridge["sel"]
        ns_menu_cls = bridge["cls"](b"NSMenu")
        ns_item_cls = bridge["cls"](b"NSMenuItem")
        alloc_sel = sel(b"alloc")
        release_sel = sel(b"release")
        init_item_sel = sel(b"initWithTitle:action:keyEquivalent:")
        add_item_sel = sel(b"addItem:")
        set_target_sel = sel(b"setTarget:")
        set_tag_sel = sel(b"setTag:")
        set_enabled_sel = sel(b"setEnabled:")
        set_state_sel = sel(b"setState:")
        set_submenu_sel = sel(b"setSubmenu:")
        sep_sel = sel(b"separatorItem")
        empty_key = _ns_string(bridge, "")

        title = strip_qt_mnemonic(qmenu.title() or "")
        ns_menu = bridge["ptr_ptr"](
            bridge["ptr"](ns_menu_cls, alloc_sel),
            sel(b"initWithTitle:"),
            _ns_string(bridge, title),
        )
        if not ns_menu:
            raise OSError("无法创建 NSMenu")
        bridge["void_bool"](ns_menu, sel(b"setAutoenablesItems:"), False)

        has_visible_item = False
        pending_separator = False

        try:
            for action in qmenu.actions():
                if not action.isVisible():
                    continue
                if action.isSeparator():
                    if has_visible_item:
                        pending_separator = True
                    continue

                if pending_separator:
                    sep_item = bridge["ptr"](ns_item_cls, sep_sel)
                    if sep_item:
                        bridge["void_ptr"](ns_menu, add_item_sel, sep_item)
                    pending_separator = False

                label = strip_qt_mnemonic(action.text() or "")
                submenu = action.menu()
                if submenu is not None:
                    ns_item = bridge["init_item"](
                        bridge["ptr"](ns_item_cls, alloc_sel),
                        init_item_sel,
                        _ns_string(bridge, label),
                        None,
                        empty_key,
                    )
                    if not ns_item:
                        continue
                    child_ns_menu = self._build_menu(submenu)
                    try:
                        bridge["void_ptr"](ns_item, set_submenu_sel, child_ns_menu)
                        enabled = bool(action.isEnabled() and submenu.isEnabled())
                        bridge["void_bool"](ns_item, set_enabled_sel, enabled)
                        bridge["void_ptr"](ns_menu, add_item_sel, ns_item)
                    finally:
                        bridge["void"](child_ns_menu, release_sel)
                        bridge["void"](ns_item, release_sel)
                    has_visible_item = True
                    continue

                tag = self._next_tag
                self._next_tag += 1
                self._actions_by_tag[tag] = action

                ns_item = bridge["init_item"](
                    bridge["ptr"](ns_item_cls, alloc_sel),
                    init_item_sel,
                    _ns_string(bridge, label),
                    bridge["action_sel"],
                    empty_key,
                )
                if not ns_item:
                    continue
                try:
                    bridge["void_ptr"](ns_item, set_target_sel, self._target)
                    bridge["void_long"](ns_item, set_tag_sel, tag)
                    bridge["void_bool"](ns_item, set_enabled_sel, bool(action.isEnabled()))
                    checked = bool(action.isCheckable() and action.isChecked())
                    bridge["void_long"](
                        ns_item,
                        set_state_sel,
                        _NS_CONTROL_STATE_ON if checked else _NS_CONTROL_STATE_OFF,
                    )
                    if action.property("destructive"):
                        self._apply_destructive_title(ns_item, label)
                    bridge["void_ptr"](ns_menu, add_item_sel, ns_item)
                finally:
                    bridge["void"](ns_item, release_sel)
                has_visible_item = True
        except Exception:
            bridge["void"](ns_menu, release_sel)
            raise

        return ns_menu

    def _handle_native_item(self, sender_ptr: int) -> None:
        tag = int(self._bridge["long"](sender_ptr, self._bridge["sel"](b"tag")))
        action = self._actions_by_tag.get(tag)
        if action is not None:
            self.selected_action = action

    def _create_anchor_panel(self, global_pos):
        bridge = self._bridge
        sel = bridge["sel"]
        primary_h = _primary_screen_height(bridge)
        if primary_h <= 0.0:
            return None
        cocoa_x, cocoa_y = qt_point_to_cocoa(global_pos.x(), global_pos.y(), primary_h)
        anchor_y = cocoa_y - _MENU_TOP_INSET_PT
        # 1x1 透明无激活锚点面板：顶部对齐调整后的锚点，并承载与 color_mode 匹配的 NSAppearance。
        rect = _NSRect(_NSPoint(cocoa_x, anchor_y - 1.0), _NSSize(1.0, 1.0))
        panel = bridge["init_window"](
            bridge["ptr"](bridge["cls"](b"NSPanel"), sel(b"alloc")),
            sel(b"initWithContentRect:styleMask:backing:defer:"),
            rect,
            _NS_WINDOW_STYLE_NONACTIVATING_PANEL,
            _NS_BACKING_STORE_BUFFERED,
            False,
        )
        if not panel:
            return None
        bridge["void_bool"](panel, sel(b"setReleasedWhenClosed:"), False)
        bridge["void_bool"](panel, sel(b"setOpaque:"), False)
        bridge["void_ptr"](
            panel,
            sel(b"setBackgroundColor:"),
            bridge["ptr"](bridge["cls"](b"NSColor"), sel(b"clearColor")),
        )
        bridge["void_bool"](panel, sel(b"setHasShadow:"), False)
        bridge["void_bool"](panel, sel(b"setIgnoresMouseEvents:"), True)
        bridge["void_long"](panel, sel(b"setLevel:"), _NS_POPUP_MENU_WINDOW_LEVEL)
        bridge["void_ulong"](panel, sel(b"setCollectionBehavior:"), _NS_ANCHOR_COLLECTION_BEHAVIOR)
        bridge["void_ptr"](panel, sel(b"setAppearance:"), _appearance_for_mode(bridge, self._color_mode))
        return panel

    def popup(self, global_pos):
        """在指定 Qt 全局坐标弹出原生 NSMenu，阻塞至用户选择或取消，返回选中的 QAction。"""
        if self._closed or not self._ns_menu:
            return None
        bridge = self._bridge
        sel = bridge["sel"]
        self.selected_action = None
        pool = bridge["pool_push"]()
        panel = None
        try:
            panel = self._create_anchor_panel(global_pos)
            self._anchor_panel = panel
            if panel:
                bridge["void_ptr"](panel, sel(b"orderFrontRegardless"), None)
                content_view = bridge["ptr"](panel, sel(b"contentView"))
                location = _NSPoint(0.0, 1.0)
            else:
                primary_h = _primary_screen_height(bridge)
                cocoa_x, cocoa_y = qt_point_to_cocoa(global_pos.x(), global_pos.y(), primary_h)
                content_view = None
                location = _NSPoint(cocoa_x, cocoa_y - _MENU_TOP_INSET_PT)
            self._tracking = True
            bridge["popup"](
                self._ns_menu,
                sel(b"popUpMenuPositioningItem:atLocation:inView:"),
                None,
                location,
                content_view,
            )
            return self.selected_action
        finally:
            self._tracking = False
            self._anchor_panel = None
            if panel:
                bridge["void_ptr"](panel, sel(b"orderOut:"), None)
                bridge["void"](panel, sel(b"release"))
            _release_stale_qt_mouse_buttons(bridge, self._source_window)
            bridge["pool_pop"](pool)

    def cancel(self, *, animated: bool = False) -> None:
        """程序化收起当前正在跟踪的原生 NSMenu。"""
        if self._closed or not self._ns_menu or not self._tracking:
            return
        sel_name = b"cancelTracking" if animated else b"cancelTrackingWithoutAnimation"
        self._bridge["void"](self._ns_menu, self._bridge["sel"](sel_name))

    def close(self) -> None:
        if self._closed:
            return
        self._closed = True
        bridge = self._bridge
        sel = bridge["sel"]
        release_sel = sel(b"release")
        if self._ns_menu:
            bridge["void"](self._ns_menu, release_sel)
            self._ns_menu = None
        if self._target:
            _TARGET_SESSIONS.pop(int(self._target), None)
            bridge["void"](self._target, release_sel)
            self._target = None
        self._actions_by_tag.clear()


def popup_native_menu(qmenu, global_pos, *, color_mode: str = "system", on_session=None):
    """在 macOS Cocoa 上弹出原生 NSMenu。

    返回 (handled, selected_action)：
    - 若当前环境不支持原生 NSMenu，返回 (False, None)，由调用方回退至 Qt 菜单。
    - 否则构建并运行原生 NSMenu，对称清理后返回 (True, selected_action)。
    """
    if not macos_native_menu_supported():
        return False, None
    try:
        session = NativeMacMenu(qmenu, color_mode=color_mode)
    except Exception:
        logging.getLogger(__name__).debug("构建 macOS 原生菜单失败，回退至 Qt 菜单", exc_info=True)
        return False, None
    if callable(on_session):
        on_session(session)
    try:
        selected = session.popup(global_pos)
        return True, selected
    finally:
        if callable(on_session):
            on_session(None)
        session.close()
