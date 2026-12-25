# -*- coding: utf-8 -*-
"""Right-to-left table and popup window shared by the dashboard."""

from __future__ import annotations

from decimal import Decimal, InvalidOperation
from tkinter import ttk
from typing import Callable, Optional

import customtkinter as ctk

from core import theme

CHUNK = 500


def sort_value(value: str):
    text = str(value).replace(",", "").replace("%", "").strip()
    try:
        return (0, Decimal(text), "")
    except InvalidOperation:
        return (1, Decimal(0), text)


def popup(master, title: str, width: int, height: int) -> ctk.CTkToplevel:
    win = ctk.CTkToplevel(master)
    win.title(title)
    width, height = min(width, win.winfo_screenwidth() - 40), min(height, win.winfo_screenheight() - 80)
    win.geometry(f"{width}x{height}")
    win.after(120, lambda: win.winfo_exists() and (win.lift(), win.focus_force()))
    win.bind("<Escape>", lambda _e: win.destroy())
    return win


class RtlTable(ctk.CTkFrame):
    """columns: [(title, width)] listed right-to-left. Every row is inserted (in chunks), none is dropped."""

    def __init__(self, parent, columns: list, on_open: Optional[Callable[[int], None]] = None, height: int = 8) -> None:
        super().__init__(parent, fg_color=theme.C_CARD, border_width=1, border_color=theme.C_BORDER)
        self.titles = [c[0] for c in columns]
        self.rows: list = []
        self.order: list[int] = []
        self._job = None
        self._sort: tuple = (None, False)
        ids = [str(i) for i in range(len(columns))]
        self.tree = ttk.Treeview(self, columns=ids, show="headings", style="Mizan.Treeview", height=height)
        self.tree.configure(displaycolumns=ids[::-1])  # first column on the right
        for i, (title, width) in enumerate(columns):
            self.tree.heading(str(i), text=title, anchor="e", command=lambda n=i: self.sort_by(n))
            self.tree.column(str(i), width=width, minwidth=60, anchor="e", stretch=True)
        scroll = ctk.CTkScrollbar(self, command=self.tree.yview)
        across = ctk.CTkScrollbar(self, orientation="horizontal", command=self.tree.xview, height=12)
        self.tree.configure(yscrollcommand=scroll.set, xscrollcommand=across.set)
        across.pack(side="bottom", fill="x", padx=8, pady=(0, 4))
        scroll.pack(side="left", fill="y", pady=8, padx=(4, 0))
        self.tree.pack(side="right", fill="both", expand=True, padx=(0, 8), pady=(8, 2))
        self.tree.tag_configure("even", background=theme.pick(theme.C_CARD_ALT))
        if on_open:
            def activate(event=None) -> None:
                if event is not None and event.keysym != "Return" and self.tree.identify_region(event.x, event.y) != "cell":
                    return
                if self.tree.focus():
                    on_open(int(self.tree.focus()))
            self.tree.bind("<Double-1>", activate)
            self.tree.bind("<Return>", activate)

    def set_rows(self, rows: list) -> None:
        self.rows = rows
        self.order = list(range(len(rows)))
        self._sort = (None, False)
        self._fill()

    def sort_by(self, column: int) -> None:
        reverse = self._sort == (column, False)
        self._sort = (column, reverse)
        self.order.sort(key=lambda i: sort_value(self.rows[i][column]), reverse=reverse)
        self._fill()

    def _fill(self) -> None:
        if self._job:
            self.after_cancel(self._job)
            self._job = None
        self.tree.delete(*self.tree.get_children())
        self._insert(0)

    def _insert(self, start: int) -> None:
        self._job = None
        for position in range(start, min(start + CHUNK, len(self.order))):
            index = self.order[position]
            self.tree.insert("", "end", iid=str(index), values=self.rows[index], tags=("even",) if position % 2 else ())
        if start + CHUNK < len(self.order):
            self._job = self.after(1, self._insert, start + CHUNK)
