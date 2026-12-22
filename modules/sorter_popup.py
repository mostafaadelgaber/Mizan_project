# -*- coding: utf-8 -*-
"""Floating, draggable popup shown above the clock when an eInvoices workbook is detected
(ported from the original Sorting Tool: run now / dismiss / backup / auto-run options)."""

import tkinter as tk
from typing import Callable

from core.toast import _work_area

BG, CARD, ACCENT = "#1E293B", "#0F172A", "#38BDF8"
WIDTH = 365


class SorterPopup(tk.Toplevel):
    def __init__(self, master, backup_var: tk.BooleanVar, auto_var: tk.BooleanVar,
                 on_run: Callable[[str], None], on_dismiss: Callable[[str], None]) -> None:
        super().__init__(master)
        self._on_run, self._on_dismiss = on_run, on_dismiss
        self.path = ""
        self.name = ""
        self._dx = self._dy = 0
        self._moved = False
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.configure(bg=BG)

        card = tk.Frame(self, bg=CARD, padx=16, pady=14)
        card.pack(fill="both", expand=True, padx=1, pady=1)
        head = tk.Frame(card, bg=CARD)
        head.pack(fill="x")
        close = tk.Label(head, text="✕", font=("Segoe UI", 10, "bold"), fg="#94A3B8", bg=CARD, cursor="hand2")
        close.pack(side="left")
        close.bind("<Button-1>", lambda _e: self.dismiss())
        badge = tk.Label(head, text="● تم اكتشاف ملف Excel (اسحب لتحريك)", font=("Segoe UI", 9, "bold"),
                         fg=ACCENT, bg=CARD, cursor="fleur")
        badge.pack(side="right")
        title = tk.Label(card, text="أتمتة شيت الفواتير الإلكترونية", font=("Segoe UI", 11, "bold"),
                         fg="#F8FAFC", bg=CARD, anchor="e", cursor="fleur")
        title.pack(fill="x", pady=(4, 2))
        self.file_lbl = tk.Label(card, text="", font=("Consolas", 10, "bold"), fg="#4ADE80", bg=BG,
                                 padx=8, pady=4, anchor="e")
        self.file_lbl.pack(fill="x", pady=(4, 8))

        opts = tk.Frame(card, bg=CARD)
        opts.pack(fill="x", pady=(0, 10))
        for text, var in (("نسخة احتياطية قبل التعديل", backup_var), ("تنفيذ تلقائي في المرة القادمة", auto_var)):
            tk.Checkbutton(opts, text=text, variable=var, font=("Segoe UI", 9), fg="#CBD5E1", bg=CARD,
                           selectcolor=BG, activebackground=CARD, activeforeground="#FFFFFF",
                           cursor="hand2", anchor="e").pack(fill="x")

        row = tk.Frame(card, bg=CARD)
        row.pack(fill="x")
        tk.Button(row, text="تجاهل", font=("Segoe UI", 9), fg="#E2E8F0", bg="#334155", activebackground="#475569",
                  activeforeground="#FFFFFF", relief="flat", padx=12, pady=6, cursor="hand2",
                  command=self.dismiss).pack(side="left")
        tk.Button(row, text="تعديل البيانات الآن", font=("Segoe UI", 9, "bold"), fg="#FFFFFF", bg="#16A34A",
                  activebackground="#15803D", activeforeground="#FFFFFF", relief="flat", padx=10, pady=6,
                  cursor="hand2", command=self._run).pack(side="right", fill="x", expand=True, padx=(6, 0))

        for widget in (self, card, head, badge, title, opts, row):
            widget.bind("<ButtonPress-1>", self._start_drag, add="+")
            widget.bind("<B1-Motion>", self._drag, add="+")
        self.withdraw()

    def _start_drag(self, event) -> None:
        self._dx, self._dy = event.x_root - self.winfo_x(), event.y_root - self.winfo_y()

    def _drag(self, event) -> None:
        x = max(0, min(event.x_root - self._dx, self.winfo_screenwidth() - self.winfo_width()))
        y = max(0, min(event.y_root - self._dy, self.winfo_screenheight() - self.winfo_height()))
        self._moved = True
        self.geometry(f"+{x}+{y}")

    def show_for_file(self, name: str, path: str) -> None:
        self.name, self.path = name, path
        self.file_lbl.configure(text=f"📄 {name}")
        self.update_idletasks()
        height = self.winfo_reqheight()
        if self._moved:
            self.geometry(f"{WIDTH}x{height}+{self.winfo_x()}+{self.winfo_y()}")
        else:
            _l, _t, right, bottom = _work_area(self)
            self.geometry(f"{WIDTH}x{height}+{right - WIDTH - 16}+{bottom - height - 16}")
        try:
            self.deiconify()
            self.lift()
            self.attributes("-topmost", True)
        except tk.TclError:
            pass  # the main window is closing

    def _run(self) -> None:
        path = self.path
        self.withdraw()
        if path:
            self._on_run(path)

    def dismiss(self) -> None:
        self.withdraw()
        if self.name:
            self._on_dismiss(self.name)
