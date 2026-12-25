# -*- coding: utf-8 -*-
"""Message / confirmation boxes in the app identity; same call signatures as tkinter.messagebox."""

import tkinter as tk
from typing import Optional

import customtkinter as ctk

from core import theme


def _show(title: str, message: str, kind: str, buttons: tuple, parent=None) -> bool:
    master = parent or tk._default_root
    previous_grab = master.grab_current() if master is not None else None
    win = ctk.CTkToplevel(master)
    win.title(title)
    win.resizable(False, False)
    result = {"ok": False}

    def close(ok: bool) -> None:
        result["ok"] = ok
        win.grab_release()
        win.destroy()

    color = {"error": theme.C_DANGER, "warning": theme.C_WARN}.get(kind, theme.C_PRIMARY)
    ctk.CTkFrame(win, height=6, corner_radius=0, fg_color=color).pack(fill="x")
    ctk.CTkLabel(win, text=title, font=ctk.CTkFont(theme.FONT, 16, "bold"), anchor="e").pack(fill="x", padx=22, pady=(16, 4))
    ctk.CTkLabel(win, text=message, font=ctk.CTkFont(theme.FONT, 13), justify="right", anchor="e",
                 wraplength=420).pack(fill="x", padx=22, pady=(0, 14))
    row = ctk.CTkFrame(win, fg_color="transparent")
    row.pack(fill="x", padx=18, pady=(0, 16))
    for text, value in buttons:
        primary = value
        ctk.CTkButton(row, text=text, width=110, command=lambda v=value: close(v),
                      fg_color=color if primary else theme.C_TINT, text_color="#FFFFFF" if primary else theme.C_TEXT,
                      hover_color=theme.C_PRIMARY_HOVER if primary else theme.C_TINT_2).pack(side="right", padx=4)
    win.bind("<Return>", lambda _e: close(True))
    win.bind("<Escape>", lambda _e: close(False))
    win.protocol("WM_DELETE_WINDOW", lambda: close(False))

    if master is not None:  # centred over the window that asked
        win.update_idletasks()
        x = master.winfo_rootx() + (master.winfo_width() - win.winfo_reqwidth()) // 2
        y = master.winfo_rooty() + (master.winfo_height() - win.winfo_reqheight()) // 3
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    def grab() -> None:
        if win.winfo_exists():
            win.lift()
            win.focus_force()
            try:
                win.grab_set()
            except tk.TclError:
                win.after(100, grab)

    win.after(80, grab)
    win.wait_window()
    if previous_grab is not None and previous_grab.winfo_exists():
        previous_grab.grab_set()
    return result["ok"]


def showinfo(title: str, message: str, parent: Optional[tk.Misc] = None) -> None:
    _show(title, message, "info", (("حسناً", True),), parent)


def showwarning(title: str, message: str, parent: Optional[tk.Misc] = None) -> None:
    _show(title, message, "warning", (("حسناً", True),), parent)


def showerror(title: str, message: str, parent: Optional[tk.Misc] = None) -> None:
    _show(title, message, "error", (("حسناً", True),), parent)


def askyesno(title: str, message: str, parent: Optional[tk.Misc] = None) -> bool:
    return _show(title, message, "warning", (("نعم", True), ("لا", False)), parent)


def askokcancel(title: str, message: str, parent: Optional[tk.Misc] = None) -> bool:
    return _show(title, message, "warning", (("متابعة", True), ("إلغاء", False)), parent)
