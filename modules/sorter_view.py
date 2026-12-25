# -*- coding: utf-8 -*-
"""E-invoice Excel automation page. The monitor itself runs in app.sorter (SorterService)."""

from __future__ import annotations

import tkinter as tk
from datetime import datetime
from core import dialogs as messagebox

import customtkinter as ctk

from core import theme
from core.ui import ProgressRow, button, card, label, page_header
from modules import sorter_engine as eng
from modules.sorter_popup import SorterPopup


class SorterView(ctk.CTkFrame):
    def __init__(self, parent, app) -> None:
        super().__init__(parent, fg_color="transparent")
        self.app = app
        self.auto_var = tk.BooleanVar(value=False)
        self.backup_var = tk.BooleanVar(value=False)
        self.save_var = tk.BooleanVar(value=False)
        self.detected: dict[str, str] = {}  # name -> path
        for var in (self.auto_var, self.backup_var, self.save_var):
            var.trace_add("write", lambda *_: self._sync())
        self.popup = SorterPopup(app, self.backup_var, self.auto_var, on_run=self._popup_run,
                                 on_dismiss=lambda name: self._log(f"تم تجاهل الإشعار للملف {name}"))
        self._build()

    def _build(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)
        page_header(self, "أتمتة شيتات الفواتير الإلكترونية",
                    "مراقبة ملفات Excel المفتوحة (eInvoices) وتنسيق شيت «بيانات الفواتير» تلقائياً").grid(
            row=0, column=0, sticky="ew", pady=(0, 8))

        status = card(self)
        status.grid(row=1, column=0, sticky="ew")
        row = ctk.CTkFrame(status, fg_color="transparent")
        row.pack(fill="x", padx=14, pady=(12, 4))
        self.state_label = label(row, "● المراقبة متوقفة", 14, True, text_color=theme.C_MUTED)
        self.state_label.pack(side="right")
        self.file_label = label(row, "لا يوجد ملف مكتشف", 12, muted=True)
        self.file_label.pack(side="left")
        self.progress = ProgressRow(status)
        self.progress.pack(fill="x", padx=14, pady=(0, 6))
        btns = ctk.CTkFrame(status, fg_color="transparent")
        btns.pack(fill="x", padx=14, pady=(0, 12))
        self.toggle_btn = button(btns, "تشغيل المراقبة", self._toggle_monitor, width=140)
        self.toggle_btn.pack(side="right")
        self.run_btn = button(btns, "تنفيذ على الملف المفتوح", self._run_now, "neutral", width=170, state="disabled")
        self.run_btn.pack(side="right", padx=6)
        button(btns, "إعادة ضبط الاكتشاف", self._reset, "neutral", width=140).pack(side="right")

        opts = card(self)
        opts.grid(row=2, column=0, sticky="ew", pady=8)
        for text, var, cb in (
            ("تنفيذ تلقائي عند اكتشاف الملف", self.auto_var, self._sync),
            ("نسخة احتياطية قبل التعديل", self.backup_var, self._sync),
            ("حفظ الملف بعد التعديل", self.save_var, self._sync),
        ):
            ctk.CTkCheckBox(opts, text=text, variable=var, command=cb, fg_color=theme.C_PRIMARY,
                            font=ctk.CTkFont(theme.FONT, 12)).pack(side="right", padx=14, pady=10)

        logs = card(self)
        logs.grid(row=3, column=0, sticky="nsew")
        label(logs, "سجل الأحداث", 13, True).pack(fill="x", padx=12, pady=(8, 0))
        self.log_box = ctk.CTkTextbox(logs, height=120, font=ctk.CTkFont(theme.FONT, 12), wrap="word")
        self.log_box.pack(fill="both", expand=True, padx=10, pady=8)
        self.log_box.configure(state="disabled")
        self._sync()

    def _sync(self) -> None:
        svc = self.app.sorter
        svc.auto_run = self.auto_var.get()
        svc.create_backup = self.backup_var.get()
        svc.save_after = self.save_var.get()

    def _toggle_monitor(self) -> None:
        svc = self.app.sorter
        if svc.running:
            svc.stop(wait=False)  # never block the UI thread while a COM call finishes
        else:
            if eng.xw is None:
                messagebox.showerror("مكتبة ناقصة", "مكتبتا xlwings و pywin32 مطلوبتان لهذه الوحدة (ويندوز + Excel).")
                return
            svc.start()

    def _run_now(self) -> None:
        if not self.detected:
            return
        path = next(reversed(self.detected.values()))
        self.progress.reset("جاري التنفيذ...")
        self.app.sorter.run_now(path)

    def _popup_run(self, path: str) -> None:
        self.progress.reset("جاري التنفيذ...")
        self.app.sorter.run_now(path)

    def _reset(self) -> None:
        self.app.sorter.reset_memory()
        self.detected.clear()
        self.file_label.configure(text="لا يوجد ملف مكتشف")
        self.run_btn.configure(state="disabled")
        self._log("تمت إعادة ضبط ذاكرة الاكتشاف")

    def _log(self, line: str) -> None:
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"[{datetime.now():%H:%M:%S}] {line}\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def is_busy(self) -> bool:
        return False

    def handle_event(self, kind: str, payload: dict) -> None:
        if kind == "state":
            running = payload["running"]
            self.state_label.configure(text="● المراقبة تعمل" if running else "● المراقبة متوقفة",
                                       text_color=theme.C_GREEN if running else theme.C_MUTED)
            self.toggle_btn.configure(text="إيقاف المراقبة" if running else "تشغيل المراقبة")
            self._log("بدأت مراقبة ملفات Excel" if running else "تم إيقاف المراقبة")
        elif kind == "detected":
            self.detected[payload["name"]] = payload["path"]
            self.file_label.configure(text=payload["name"])
            self.run_btn.configure(state="normal")
            self._log(f"تم اكتشاف الملف: {payload['name']}")
            if self.auto_var.get():
                self.app.toast.show("✔  تم اكتشاف ملف الفواتير: " + payload["name"])
            else:
                self.popup.show_for_file(payload["name"], payload["path"])
        elif kind == "log":
            self._log(payload["line"])  # Excel cleanup status, shown in full (English technical line)
        elif kind == "progress":
            self.progress.update_progress(payload["value"], f"جاري معالجة {payload['name']}")
        elif kind == "done":
            ok = payload["ok"]
            self.progress.update_progress(1.0 if ok else 0.0, payload["message"])
            self._log(f"{payload['name']}: {payload['message']}")
            if payload.get("detail") and not payload["ok"]:
                self._log(payload["detail"])  # full error text, not shortened
            self.popup.withdraw()
            if ok:
                self.app.toast.show("✔  تمت معالجة ملف الفواتير")
                self.app.record_activity("فرز الإكسل", f"تمت معالجة {payload['name']}")
            elif payload["code"] not in ("ALREADY_EXECUTED",):
                self.app.toast_error(payload["message"])
