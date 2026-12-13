# -*- coding: utf-8 -*-
"""Invoice PDF renamer page (UI only; logic lives in renamer_engine)."""

from __future__ import annotations

import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Optional

import customtkinter as ctk

from core import theme
from core.log import get_logger
from core.ui import ProgressRow, button, card, label, page_header
from modules import renamer_engine as eng

log = get_logger("renamer_ui")


class _CachedOnly:
    """Translator facade for the UI thread: never touches the network."""

    def __init__(self, translator: eng.Translator) -> None:
        self.t = translator

    def translate(self, text: str) -> str:
        return self.t.cached(text) or text


class RenamerView(ctk.CTkFrame):
    def __init__(self, parent, app) -> None:
        super().__init__(parent, fg_color="transparent")
        self.app = app
        self.translator = eng.Translator()
        self.items: list[dict] = []
        self._keys: set[str] = set()
        self._busy = False
        self.template_var = tk.StringVar(value=eng.DEFAULT_TEMPLATE)
        self.translate_var = tk.BooleanVar(value=False)
        self.template_var.trace_add("write", lambda *_: self._on_template_changed())
        self._build()
        self.translator.ensure_library_async(lambda: self.app.post(self._on_template_changed))
        eng.refresh_context_menu_if_stale()
        self._refresh_menu_button()

    # ---------------------------------------------------------------- layout
    def _build(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(3, weight=1)
        page_header(self, "إعادة تسمية فواتير PDF", "اسحب الملفات أو المجلدات هنا وسيتم تسميتها تلقائياً بحسب القالب").grid(
            row=0, column=0, sticky="ew", pady=(0, 8))

        top = card(self)
        top.grid(row=1, column=0, sticky="ew")
        self.drop_label = label(top, "⇩  اسحب ملفات PDF أو مجلدات وأفلتها في أي مكان داخل البرنامج", 13, True,
                                text_color=theme.C_PRIMARY, anchor="center")
        self.drop_label.pack(fill="x", padx=12, pady=(12, 4))
        row = ctk.CTkFrame(top, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=(0, 12))
        button(row, "إضافة ملفات", self._select_files, width=110).pack(side="right")
        button(row, "إضافة مجلد", self._select_folder, "neutral", width=100).pack(side="right", padx=6)
        button(row, "مسح القائمة", self._clear, "neutral", width=100).pack(side="right")
        self.menu_btn = button(row, "", self._toggle_menu, "neutral", width=190)
        self.menu_btn.pack(side="left")

        tpl = card(self)
        tpl.grid(row=2, column=0, sticky="ew", pady=8)
        head = ctk.CTkFrame(tpl, fg_color="transparent")
        head.pack(fill="x", padx=12, pady=(8, 0))
        label(head, "قالب التسمية", 13, True).pack(side="right")
        button(head, "قالب التسمية الافتراضي", self._reset_template, "neutral", width=160, height=28).pack(side="right", padx=10)
        ctk.CTkCheckBox(head, text="ترجمة أسماء الشركات الإنجليزية للعربية", variable=self.translate_var,
                        command=self._on_translate_toggled, fg_color=theme.C_PRIMARY,
                        font=ctk.CTkFont(theme.FONT, 12)).pack(side="left")
        ctk.CTkEntry(tpl, textvariable=self.template_var, justify="right", height=32).pack(fill="x", padx=12, pady=6)
        chips = ctk.CTkFrame(tpl, fg_color="transparent")
        chips.pack(fill="x", padx=12)
        for key, title in eng.TEMPLATE_FIELDS.items():
            ctk.CTkButton(chips, text=title, width=10, height=24, corner_radius=12,
                          fg_color=theme.C_CARD_ALT, hover_color=theme.C_BORDER, text_color=theme.C_TEXT,
                          font=ctk.CTkFont(theme.FONT, 11),
                          command=lambda k=key: self._insert_field(k)).pack(side="right", padx=2, pady=2)
        self.preview = label(tpl, "", 12, muted=True)
        self.preview.pack(fill="x", padx=12, pady=(6, 10))

        table = card(self)
        table.grid(row=3, column=0, sticky="nsew")
        table.grid_columnconfigure(0, weight=1)
        table.grid_rowconfigure(0, weight=1)
        style = ttk.Style()
        style.configure("Mizan.Treeview", rowheight=26, font=(theme.FONT, 10))
        style.configure("Mizan.Treeview.Heading", font=(theme.FONT, 10, "bold"))
        self.tree = ttk.Treeview(table, columns=("new", "old", "status"), show="headings", style="Mizan.Treeview", height=6)
        for col, text, width in (("status", "الحالة", 110), ("old", "الاسم الحالي", 280), ("new", "الاسم الجديد", 380)):
            self.tree.heading(col, text=text, anchor="e")
            self.tree.column(col, width=width, anchor="e")
        self.tree["displaycolumns"] = ("status", "old", "new")
        self.tree.grid(row=0, column=0, sticky="nsew", padx=6, pady=6)
        self.tree.tag_configure("ready", foreground="#1F7A3D")
        self.tree.tag_configure("skip", foreground="#B7791F")
        self.tree.tag_configure("done", foreground="#1F8A8A")
        self.tree.tag_configure("error", foreground="#C0392B")

        bottom = ctk.CTkFrame(self, fg_color="transparent")
        bottom.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        self.progress = ProgressRow(bottom)
        self.progress.pack(fill="x", pady=(0, 6))
        actions = ctk.CTkFrame(bottom, fg_color="transparent")
        actions.pack(fill="x")
        self.rename_btn = button(actions, "ابدأ إعادة التسمية", self._start_rename, width=170)
        self.rename_btn.pack(side="right")
        self.undo_btn = button(actions, "تراجع عن آخر دفعة", self._undo, "neutral", width=150)
        self.undo_btn.pack(side="right", padx=6)
        self.counter = label(actions, "", 12, muted=True)
        self.counter.pack(side="left")
        self._on_template_changed()
        self._update_counter()

    # ---------------------------------------------------------------- template and preview
    def _reset_template(self) -> None:
        self.template_var.set(eng.DEFAULT_TEMPLATE)  # the write trace refreshes preview and queued names

    def _insert_field(self, key: str) -> None:
        self.template_var.set(self.template_var.get() + " {" + key + "}")

    def _on_template_changed(self) -> None:
        template = self.template_var.get()
        error = eng.validate_template(template)
        sample = eng.render_name(template, eng.SAMPLE_VALUES) if not error or error.startswith("يُفضّل") else ""
        if self.items:
            first = next((i for i in self.items if i["parsed"]), None)
            if first and (not error or error.startswith("يُفضّل")):
                sample = eng.render_name(template, eng.values_for(first["parsed"], self._facade()), first["folder"])
        text = ("المعاينة: " + sample) if sample else ""
        if error:
            text = (text + "   ⚠ " + error).strip()
        self.preview.configure(text=text, text_color=theme.C_DANGER if error and not error.startswith("يُفضّل") else theme.C_MUTED)
        self._recompute_names()

    def _facade(self):
        return _CachedOnly(self.translator) if self.translate_var.get() else None

    def _recompute_names(self) -> None:
        template = self.template_var.get()
        if eng.validate_template(template) and not eng.validate_template(template).startswith("يُفضّل"):
            return
        facade = self._facade()
        for item in self.items:
            if item["parsed"] and item["status"] == "ready":
                item["new_name"] = eng.render_name(template, eng.values_for(item["parsed"], facade), item["folder"])
                self.tree.item(item["iid"], values=(item["new_name"], item["old_name"], "جاهز للتسمية"))

    def _on_translate_toggled(self) -> None:
        if self.translate_var.get():
            self._translate_pending()
        self._recompute_names()
        self._on_template_changed()

    def _translate_pending(self) -> None:
        names = {n for item in self.items if item["parsed"] for n in (item["parsed"].seller, item["parsed"].buyer)
                 if eng.Translator.needs_translation(n) and not self.translator.cached(n)}
        if not names:
            return
        self.progress.reset("جاري ترجمة الأسماء...")

        def work() -> None:
            done = 0
            for name in sorted(names):
                self.translator.translate(name)
                done += 1
                self.app.post(lambda d=done: self.progress.update_progress(d / len(names), f"ترجمة الأسماء {d}/{len(names)}"))
            self.translator.save()
            error = self.translator.last_error
            self.app.post(lambda: self._after_translate(error))

        threading.Thread(target=work, daemon=True, name="translator").start()

    def _after_translate(self, error: str) -> None:
        self.progress.reset(error or "تمت الترجمة")
        self._recompute_names()
        self._on_template_changed()

    # ---------------------------------------------------------------- queue
    def add_paths(self, entries) -> int:
        """Entry point for drag & drop, IPC and buttons: files or folders."""
        pdfs = eng.collect_pdf_paths(entries)
        template = self.template_var.get()
        facade = self._facade()
        added = 0
        for path in pdfs:
            key = os.path.normcase(path)
            if key in self._keys or not os.path.isfile(path):
                continue
            self._keys.add(key)
            folder, old_name = os.path.split(path)
            outcome = eng.parse_invoice_name(old_name)
            if outcome.parsed:
                new_name = eng.render_name(template, eng.values_for(outcome.parsed, facade), folder)
                iid = self.tree.insert("", "end", values=(new_name, old_name, "جاهز للتسمية"), tags=("ready",))
                self.items.append({"path": path, "folder": folder, "old_name": old_name, "parsed": outcome.parsed,
                                   "new_name": new_name, "status": "ready", "iid": iid})
            else:
                iid = self.tree.insert("", "end", values=("--- " + outcome.reason + " ---", old_name, "تخطي"), tags=("skip",))
                self.items.append({"path": path, "folder": folder, "old_name": old_name, "parsed": None,
                                   "new_name": None, "status": "skip", "iid": iid})
            added += 1
        self._update_counter()
        if added:
            self._on_template_changed()
            if self.translate_var.get():
                self._translate_pending()
        return added

    def _select_files(self) -> None:
        files = filedialog.askopenfilenames(title="اختر ملفات PDF", filetypes=[("PDF", "*.pdf")])
        if files:
            self.add_paths(files)

    def _select_folder(self) -> None:
        folder = filedialog.askdirectory(title="اختر مجلداً يحتوي فواتير PDF")
        if folder:
            self.add_paths([folder])

    def _clear(self) -> None:
        if self._busy:
            return
        self.tree.delete(*self.tree.get_children())
        self.items.clear()
        self._keys.clear()
        self.progress.reset("")
        self._update_counter()
        self._on_template_changed()

    def _update_counter(self) -> None:
        ready = sum(1 for i in self.items if i["status"] == "ready")
        done = sum(1 for i in self.items if i["status"] == "done")
        self.counter.configure(text=f"الإجمالي {len(self.items)}  •  جاهز {ready}  •  تمت {done}")
        self.undo_btn.configure(state="normal" if eng.has_undo() and not self._busy else "disabled")

    def is_busy(self) -> bool:
        return self._busy

    # ---------------------------------------------------------------- rename + undo
    def _start_rename(self) -> None:
        if self._busy:
            return
        error = eng.validate_template(self.template_var.get())
        if error and not error.startswith("يُفضّل"):
            messagebox.showwarning("قالب غير صالح", error)
            return
        if self.translate_var.get():
            self._translate_pending()
        self._recompute_names()
        ready = [i for i in self.items if i["status"] == "ready"]
        if not ready:
            messagebox.showwarning("تنبيه", "لا توجد ملفات صالحة وجاهزة لإعادة التسمية في القائمة.")
            return
        batch = [{"id": i["iid"], "path": i["path"], "new_name": i["new_name"]} for i in ready]
        self._set_busy(True)
        self.progress.reset("جاري إعادة التسمية...")

        def work() -> None:
            done, errors = eng.rename_batch(
                batch, lambda cur, tot: self.app.post(lambda: self.progress.update_progress(cur / tot, f"{cur}/{tot}")))
            self.app.post(lambda: self._after_rename(done, errors))

        threading.Thread(target=work, daemon=True, name="renamer-worker").start()

    def _after_rename(self, done: list[dict], errors: list[str]) -> None:
        by_id = {i["iid"]: i for i in self.items}
        ok = 0
        for rec in done:
            item = by_id.get(rec["id"])
            if not item:
                continue
            if rec.get("new"):
                previous = item["old_name"]
                item["status"], item["path"] = "done", rec["new"]
                item["old_name"] = os.path.basename(rec["new"])
                self.tree.item(item["iid"], values=(item["old_name"], previous, "تمت التسمية ✓"), tags=("done",))
                ok += 1
            else:
                item["status"] = "error"
                self.tree.item(item["iid"], values=(item["new_name"], item["old_name"], "فشل ✕"), tags=("error",))
        self._set_busy(False)
        self.progress.update_progress(1.0, f"اكتملت العملية: تمت إعادة تسمية {ok} ملف")
        self._update_counter()
        self.app.record_activity("إعادة التسمية", f"تمت إعادة تسمية {ok} فاتورة")
        if ok:
            self.app.toast.show(f"✔  تمت إعادة تسمية {ok} ملف")
        if errors:
            messagebox.showwarning("اكتملت مع أخطاء", f"حدثت أخطاء في {len(errors)} ملف:\n" + "\n".join(errors[:5]))

    def _undo(self) -> None:
        if self._busy or not messagebox.askyesno("تراجع", "سيتم إرجاع أسماء آخر دفعة تمت إعادة تسميتها. هل تريد المتابعة؟"):
            return
        restored, errors = eng.undo_last_batch()
        self._clear()
        self.app.toast.show(f"✔  تم التراجع عن {restored} ملف")
        if errors:
            messagebox.showwarning("تعذر إرجاع بعض الملفات", "\n".join(errors[:5]))

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        self.app.set_busy("renamer", busy)
        self.rename_btn.configure(state="disabled" if busy else "normal")

    # ---------------------------------------------------------------- context menu
    def _refresh_menu_button(self) -> None:
        on = eng.is_context_menu_enabled()
        self.menu_btn.configure(text="إلغاء قائمة كليك يمين" if on else "تفعيل قائمة كليك يمين")

    def _toggle_menu(self) -> None:
        try:
            eng.set_context_menu_enabled(not eng.is_context_menu_enabled())
        except Exception as exc:
            log.error("Context menu toggle failed: %s", exc)
            messagebox.showerror("خطأ", f"تعذر تحديث سجل Windows:\n{exc}")
        self._refresh_menu_button()
