# -*- coding: utf-8 -*-
"""Green toast shown for two seconds in the bottom-right corner, above the taskbar clock."""

import tkinter as tk

from core import theme


def _work_area(widget):
    """Return (left, top, right, bottom) of the primary work area (excludes the taskbar)."""
    try:
        import ctypes
        from ctypes import wintypes
        rect = wintypes.RECT()
        if ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0):
            return rect.left, rect.top, rect.right, rect.bottom
    except Exception:
        pass
    return 0, 0, widget.winfo_screenwidth(), widget.winfo_screenheight()


class Toast:
    def __init__(self, root) -> None:
        self.root = root
        self._win = None
        self._timer = None

    def show(self, message: str, ms: int = theme.TOAST_MS, bg: str = theme.TOAST_BG) -> None:
        self.dismiss()
        win = tk.Toplevel(self.root)
        win.overrideredirect(True)
        win.attributes("-topmost", True)
        try:
            win.attributes("-alpha", 0.96)
        except tk.TclError:
            pass
        label = tk.Label(win, text=message, bg=bg, fg=theme.TOAST_FG,
                         font=(theme.FONT, 12, "bold"), padx=22, pady=12)
        label.pack()
        win.update_idletasks()
        width, height = win.winfo_reqwidth(), win.winfo_reqheight()
        _left, _top, right, bottom = _work_area(win)
        win.geometry(f"{width}x{height}+{right - width - 16}+{bottom - height - 16}")
        self._win = win
        self._timer = self.root.after(ms, self.dismiss)

    def dismiss(self) -> None:
        if self._timer is not None:
            try:
                self.root.after_cancel(self._timer)
            except tk.TclError:
                pass
            self._timer = None
        if self._win is not None:
            try:
                self._win.destroy()
            except tk.TclError:
                pass
            self._win = None
