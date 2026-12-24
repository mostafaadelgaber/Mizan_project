# -*- coding: utf-8 -*-
"""Native Windows file drag & drop (WM_DROPFILES) for a Tk window.

Ported unchanged from the Invoice Renamer project (64-bit safe). Attach it ONCE to
the main window; the app routes the dropped paths to the active module.
"""

import ctypes
import sys
import tkinter as tk
from collections import deque

from core.log import get_logger

log = get_logger("dnd")
IS_WINDOWS = sys.platform == "win32"

WM_DROPFILES = 0x0233
WM_COPYGLOBALDATA = 0x0049
WM_COPYDATA = 0x004A
MSGFLT_ALLOW = 1
GWLP_WNDPROC = -4

LRESULT_T = ctypes.c_ssize_t
WPARAM_T = ctypes.c_size_t
LPARAM_T = ctypes.c_ssize_t
HWND_T = ctypes.c_void_p
HDROP_T = ctypes.c_void_p


def enable_windows_drag_drop(window, on_files_dropped_callback):
    """
    Attach a 64-bit safe native Windows WM_DROPFILES hook to `window`.
    Returns a controller dict with `.restore()` to unhook cleanly on close.
    """
    if not IS_WINDOWS or window is None:
        return None

    window.update_idletasks()

    user32 = ctypes.windll.user32
    shell32 = ctypes.windll.shell32

    user32.GetParent.argtypes = [HWND_T]
    user32.GetParent.restype = HWND_T

    raw_hwnd = int(window.winfo_id())
    parent_hwnd = user32.GetParent(HWND_T(raw_hwnd))
    hwnd_val = int(parent_hwnd) if parent_hwnd else raw_hwnd

    if hasattr(user32, "ChangeWindowMessageFilterEx"):
        user32.ChangeWindowMessageFilterEx.argtypes = [
            HWND_T,
            ctypes.c_uint,
            ctypes.c_uint32,
            ctypes.c_void_p,
        ]
        user32.ChangeWindowMessageFilterEx.restype = ctypes.c_int
        for msg_id in (WM_DROPFILES, WM_COPYGLOBALDATA, WM_COPYDATA):
            user32.ChangeWindowMessageFilterEx(HWND_T(hwnd_val), msg_id, MSGFLT_ALLOW, None)
    elif hasattr(user32, "ChangeWindowMessageFilter"):
        user32.ChangeWindowMessageFilter.argtypes = [ctypes.c_uint, ctypes.c_uint32]
        user32.ChangeWindowMessageFilter.restype = ctypes.c_int
        for msg_id in (WM_DROPFILES, WM_COPYGLOBALDATA, WM_COPYDATA):
            user32.ChangeWindowMessageFilter(msg_id, MSGFLT_ALLOW)

    shell32.DragAcceptFiles.argtypes = [HWND_T, ctypes.c_int]
    shell32.DragAcceptFiles.restype = None

    shell32.DragQueryFileW.argtypes = [
        HDROP_T,
        ctypes.c_uint,
        ctypes.c_wchar_p,
        ctypes.c_uint,
    ]
    shell32.DragQueryFileW.restype = ctypes.c_uint

    shell32.DragFinish.argtypes = [HDROP_T]
    shell32.DragFinish.restype = None

    WNDPROC = ctypes.WINFUNCTYPE(
        LRESULT_T,
        HWND_T,
        ctypes.c_uint,
        WPARAM_T,
        LPARAM_T,
    )

    set_wndproc = (
        user32.SetWindowLongPtrW
        if hasattr(user32, "SetWindowLongPtrW")
        else user32.SetWindowLongW
    )
    set_wndproc.argtypes = [HWND_T, ctypes.c_int, WNDPROC]
    set_wndproc.restype = LRESULT_T

    restore_wndproc = (
        user32.SetWindowLongPtrW
        if hasattr(user32, "SetWindowLongPtrW")
        else user32.SetWindowLongW
    )
    restore_wndproc.argtypes = [HWND_T, ctypes.c_int, ctypes.c_void_p]
    restore_wndproc.restype = LRESULT_T

    call_wndproc = user32.CallWindowProcW
    call_wndproc.argtypes = [
        ctypes.c_void_p,
        HWND_T,
        ctypes.c_uint,
        WPARAM_T,
        LPARAM_T,
    ]
    call_wndproc.restype = LRESULT_T

    def_wndproc = user32.DefWindowProcW
    def_wndproc.argtypes = [
        HWND_T,
        ctypes.c_uint,
        WPARAM_T,
        LPARAM_T,
    ]
    def_wndproc.restype = LRESULT_T

    pending: deque = deque()
    hook_state = {
        "hwnd": hwnd_val,
        "prev_proc": 0,
        "restored": False,
    }

    def _wnd_proc(h_wnd, msg, wparam, lparam):
        try:
            if int(msg) == WM_DROPFILES:
                h_drop = HDROP_T(int(wparam))
                dropped_paths = []
                try:
                    item_count = shell32.DragQueryFileW(h_drop, 0xFFFFFFFF, None, 0)
                    for idx in range(int(item_count)):
                        char_len = shell32.DragQueryFileW(h_drop, idx, None, 0)
                        buf = ctypes.create_unicode_buffer(int(char_len) + 1)
                        shell32.DragQueryFileW(h_drop, idx, buf, int(char_len) + 1)
                        if buf.value:
                            dropped_paths.append(buf.value)
                finally:
                    shell32.DragFinish(h_drop)

                if dropped_paths and callable(on_files_dropped_callback):
                    # no Tk call here: re-entering Tcl inside a window procedure can crash Python
                    pending.append(dropped_paths)
                return int(0)

            prev_val = int(hook_state["prev_proc"])
            if prev_val:
                return int(
                    call_wndproc(
                        ctypes.c_void_p(prev_val),
                        HWND_T(int(h_wnd)),
                        ctypes.c_uint(int(msg)),
                        WPARAM_T(int(wparam)),
                        LPARAM_T(int(lparam)),
                    )
                )
            return int(
                def_wndproc(
                    HWND_T(int(h_wnd)),
                    ctypes.c_uint(int(msg)),
                    WPARAM_T(int(wparam)),
                    LPARAM_T(int(lparam)),
                )
            )
        except Exception as exc:
            log.exception("Unhandled error in _wnd_proc (msg=%s): %s", msg, exc)
            try:
                return int(
                    def_wndproc(
                        HWND_T(int(h_wnd)),
                        ctypes.c_uint(int(msg)),
                        WPARAM_T(int(wparam)),
                        LPARAM_T(int(lparam)),
                    )
                )
            except Exception:
                return int(0)

    def _restore():
        if hook_state["restored"]:
            return
        hook_state["restored"] = True
        try:
            window.after_cancel(hook_state["poll"])
        except (KeyError, tk.TclError):
            pass
        try:
            shell32.DragAcceptFiles(HWND_T(hwnd_val), 0)
        except Exception:
            pass
        prev_val = int(hook_state["prev_proc"])
        if prev_val:
            try:
                restore_wndproc(HWND_T(hwnd_val), GWLP_WNDPROC, ctypes.c_void_p(prev_val))
            except Exception:
                pass
        window._wnd_proc_ref = None

    hook_state["restore"] = _restore

    def _poll():
        hook_state["poll"] = window.after(100, _poll)
        while pending:
            on_files_dropped_callback(pending.popleft())

    callback_obj = WNDPROC(_wnd_proc)
    window._wnd_proc_ref = callback_obj
    prev_proc = set_wndproc(HWND_T(hwnd_val), GWLP_WNDPROC, callback_obj)
    hook_state["prev_proc"] = int(prev_proc)

    if not hasattr(window, "_native_dnd_controllers"):
        window._native_dnd_controllers = []
    window._native_dnd_controllers.append(hook_state)

    shell32.DragAcceptFiles(HWND_T(hwnd_val), 1)
    tk.Misc.bind(window, "<Destroy>", lambda e: _restore() if e.widget is window else None, "+")
    _poll()
    return hook_state


# ==============================================================================
