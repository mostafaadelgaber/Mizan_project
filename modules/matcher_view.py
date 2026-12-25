# -*- coding: utf-8 -*-
"""Invoice review & matching page (UI only; logic lives in matcher_engine)."""

from __future__ import annotations

import threading
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog
from typing import Optional

import customtkinter as ctk

from core import theme
from core.log import get_logger
from core.ui import ProgressRow, button, card, label, page_header
from modules import matcher_engine as eng
from core import dialogs as messagebox
from core import reports
from modules import report_data
from modules.widgets import popup
from modules import word_report

log = get_logger("matcher")

STAGES_PER_JOB = 8  # 7 engine stages + report writing
TILE_META = {
    eng.SOURCE_SAP: ("▦", "ملف Excel الخاص بـ SAP"),
    eng.SOURCE_EINV: ("▤", "ملف الفواتير الإلكترونية"),
    eng.SOURCE_DUMP: ("⇩", "ملف Excel التفريغ"),
}
FILETYPES = [("Excel / CSV", "*.xlsx *.xlsm *.xls *.csv"), ("All files", "*.*")]
EXCEL_SUFFIXES = (".xlsx", ".xlsm", ".xls", ".csv")


class MatcherView(ctk.CTkFrame):
    def __init__(self, parent, app) -> None:
        super().__init__(parent, fg_color="transparent")
        self.app = app
        self.paths: dict[str, Optional[Path]] = {s: None for s in eng.SOURCE_TYPES}
        self.tx_vars = {s: tk.StringVar(value="") for s in eng.SOURCE_TYPES}
        self.name_labels: dict[str, ctk.CTkLabel] = {}
        self.tiles: dict[str, ctk.CTkFrame] = {}
        self.output_dir: Optional[Path] = None
        self.last_report: Optional[Path] = None
        self._busy = False
        self._want_word = True
        self._outcomes: list[eng.ComparisonOutcome] = []
        self.company_var = tk.StringVar()
        self.period_var = tk.StringVar()
        self.opt_vars = {
            "cents": tk.BooleanVar(value=True),
            "separators": tk.BooleanVar(value=True),
            "typos": tk.BooleanVar(value=True),
            "merge": tk.BooleanVar(value=True),
            "normalize_ids": tk.BooleanVar(value=True),
            "exclude_totals": tk.BooleanVar(value=True),
            "fill_names": tk.BooleanVar(value=True),
            "word_report": tk.BooleanVar(value=True),
            "translate": tk.BooleanVar(value=False),
        }
        self.col_vars = {c: tk.BooleanVar(value=True) for c in eng.COMPARABLE_COLUMNS}
        self.open_vars = {k: tk.BooleanVar(value=v) for k, v in reports.load_settings().items()}
        self._build()

    # ---------------------------------------------------------------- layout
    def _build(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        page_header(self, "مراجعة ومطابقة الفواتير", "قارن ملفات SAP والفواتير الإلكترونية وإكسل التفريغ بدقة محاسبية").grid(
            row=0, column=0, sticky="ew", pady=(0, 8))

        form = ctk.CTkScrollableFrame(self, fg_color="transparent", height=100)
        form.grid(row=1, column=0, sticky="nsew")
        self.grid_rowconfigure(1, weight=1)
        tiles = ctk.CTkFrame(form, fg_color="transparent")
        tiles.pack(fill="x")
        for i in range(3):
            tiles.grid_columnconfigure(i, weight=1, uniform="tile")
        for col, source in enumerate(reversed(eng.SOURCE_TYPES)):  # RTL: first source on the right
            self._build_tile(tiles, source, col)

        middle = ctk.CTkFrame(form, fg_color="transparent")
        middle.pack(fill="x", pady=8)
        middle.grid_columnconfigure(0, weight=3, uniform="mid")
        middle.grid_columnconfigure(1, weight=2, uniform="mid")
        left = ctk.CTkFrame(middle, fg_color="transparent")
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        self._build_columns(left).pack(fill="x")
        self._build_cleanup_options(left).pack(fill="x", pady=(6, 0))
        self._build_options(middle).grid(row=0, column=1, sticky="nsew")

        bottom = card(self)
        bottom.grid(row=3, column=0, sticky="ew")
        self.progress = ProgressRow(bottom)
        self.progress.pack(fill="x", padx=14, pady=(10, 4))
        switches = ctk.CTkFrame(bottom, fg_color="transparent")
        switches.pack(fill="x", padx=14)
        actions = ctk.CTkFrame(bottom, fg_color="transparent")
        actions.pack(fill="x", padx=14, pady=(4, 12))
        self.run_btn = button(actions, "ابدأ المطابقة", self._start, width=150)
        self.run_btn.pack(side="right")
        for key, text in (("open_word", "فتح Word تلقائياً"), ("open_excel", "فتح Excel تلقائياً")):
            ctk.CTkSwitch(switches, text=text, variable=self.open_vars[key], command=self._save_open_settings,
                          font=ctk.CTkFont(theme.FONT, 11), switch_width=34, switch_height=18).pack(side="right", padx=(12, 0))
        self.open_btn = button(actions, "فتح التقرير", self._open_report, "neutral", width=110, state="disabled")
        self.open_btn.pack(side="right", padx=6)
        button(actions, "التقارير المجمعة", self._open_consolidated, "neutral", width=130).pack(side="right")
        button(actions, "السجل", self._open_history, "neutral", width=80).pack(side="left")
        button(actions, "دمج ملفات SAP", self._open_sap_merger, "neutral", width=120).pack(side="left", padx=6)
        self.summary = label(actions, "", 12, muted=True)
        self.summary.pack(side="left", padx=12)

    def _save_open_settings(self) -> None:
        reports.save_settings({k: v.get() for k, v in self.open_vars.items()})

    def _open_if_enabled(self, excel: list, word: list = ()) -> None:
        for setting, paths in (("open_excel", excel), ("open_word", word)):
            if self.open_vars[setting].get():
                for path in paths:
                    if not eng.open_with_default_app(path):
                        self.app.toast_error("تعذر فتح الملف: " + path.name)

    def _build_tile(self, parent, source: str, column: int) -> None:
        icon, caption = TILE_META[source]
        tile = card(parent)
        tile.grid(row=0, column=column, sticky="nsew", padx=4)
        self.tiles[source] = tile
        head = ctk.CTkFrame(tile, fg_color="transparent")
        head.pack(fill="x", padx=12, pady=(10, 0))
        label(head, f"{icon}  {source}", 14, True).pack(side="right")
        label(tile, caption, 11, muted=True).pack(fill="x", padx=12)
        self.name_labels[source] = label(tile, "لم يتم اختيار ملف", 12, muted=True)
        self.name_labels[source].pack(fill="x", padx=12, pady=(6, 4))
        seg = ctk.CTkSegmentedButton(
            tile, values=list(eng.TRANSACTION_TYPES), variable=self.tx_vars[source],
            font=ctk.CTkFont(theme.FONT, 12), selected_color=theme.C_PRIMARY,
            selected_hover_color=theme.C_PRIMARY_HOVER)
        seg.pack(fill="x", padx=12, pady=4)
        row = ctk.CTkFrame(tile, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=(2, 10))
        button(row, "اختيار ملف", lambda s=source: self._choose(s), width=100).pack(side="right")
        button(row, "مسح", lambda s=source: self._clear(s), "neutral", width=60).pack(side="right", padx=6)

    def _build_columns(self, parent):
        box = card(parent)
        head = ctk.CTkFrame(box, fg_color="transparent")
        head.pack(fill="x", padx=12, pady=(8, 2))
        label(head, "الأعمدة المطلوب مقارنتها", 13, True).pack(side="right")
        button(head, "إلغاء الكل", lambda: self._set_all(False), "neutral", width=70).pack(side="left")
        button(head, "تحديد الكل", lambda: self._set_all(True), "neutral", width=70).pack(side="left", padx=4)
        grid = ctk.CTkFrame(box, fg_color="transparent")
        grid.pack(fill="x", padx=12, pady=(0, 8))
        per_row = 3
        for i in range(per_row):
            grid.grid_columnconfigure(i, weight=1)
        for idx, name in enumerate(eng.COMPARABLE_COLUMNS):
            ctk.CTkCheckBox(
                grid, text=name, variable=self.col_vars[name], font=ctk.CTkFont(theme.FONT, 12),
                fg_color=theme.C_PRIMARY, checkbox_width=18, checkbox_height=18,
            ).grid(row=idx // per_row, column=per_row - 1 - idx % per_row, sticky="e", padx=6, pady=3)
        return box

    def _build_cleanup_options(self, parent):
        box = card(parent)
        label(box, "خيارات التوحيد والتنظيف", 13, True).pack(fill="x", padx=12, pady=(8, 2))
        texts = {
            "normalize_ids": "توحيد أرقام الفواتير / استخراج الرقم الجوهري",
            "exclude_totals": "استبعاد صفوف الإجماليات Total",
            "fill_names": "تعبئة أسماء Pivot الفارغة",
            "word_report": "إنشاء تقرير Word مختصر",
        }
        for key, text in texts.items():
            ctk.CTkCheckBox(box, text=text, variable=self.opt_vars[key], font=ctk.CTkFont(theme.FONT, 12),
                            fg_color=theme.C_PRIMARY, checkbox_width=18, checkbox_height=18).pack(anchor="e", padx=12, pady=2)
        ctk.CTkFrame(box, height=6, fg_color="transparent").pack()
        return box

    def _build_options(self, parent):
        box = card(parent)
        label(box, "خيارات المراجعة", 13, True).pack(fill="x", padx=12, pady=(8, 2))
        texts = {
            "cents": "تجاهل فروق القروش الصغيرة",
            "separators": "تجاهل فواصل الرقم الضريبي",
            "typos": "تجاهل الأخطاء الإملائية الطفيفة",
            "merge": "دمج البنود المعفاة والخاضعة",
            "translate": "ترجمة الأسماء الإنجليزية للعربية (عبر الإنترنت)",
        }
        for key, text in texts.items():
            ctk.CTkCheckBox(box, text=text, variable=self.opt_vars[key], font=ctk.CTkFont(theme.FONT, 12),
                            fg_color=theme.C_PRIMARY, checkbox_width=18, checkbox_height=18).pack(anchor="e", padx=12, pady=2)
        row = ctk.CTkFrame(box, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=(6, 0))
        row.grid_columnconfigure((0, 1), weight=1, uniform="fields")
        for col, (title, var, hint) in enumerate((
            ("اسم الشركة", self.company_var, "مثال: شركة النور"),
            ("التاريخ / الشهر", self.period_var, "مثال: 11-2026"),
        )):
            cell = ctk.CTkFrame(row, fg_color="transparent")
            # RTL: the first field sits on the right, so it takes the last grid column
            cell.grid(row=0, column=1 - col, sticky="ew", padx=(0, 6) if col == 0 else (6, 0))
            label(cell, title, 12, True).pack(fill="x")
            ctk.CTkEntry(cell, textvariable=var, placeholder_text=hint, justify="right").pack(fill="x", pady=(2, 0))
        out = ctk.CTkFrame(box, fg_color="transparent")
        out.pack(fill="x", padx=12, pady=(6, 10))
        button(out, "مجلد الحفظ", self._choose_output, "neutral", width=90).pack(side="right")
        self.out_label = label(out, "Documents\\المراجعة", 11, muted=True)
        self.out_label.pack(side="right", padx=8)
        return box

    # ---------------------------------------------------------------- file handling
    def source_at(self, widget) -> Optional[str]:
        """The source tile that contains widget (the drop target), if any."""
        while widget is not None:
            for source, tile in self.tiles.items():
                if widget is tile:
                    return source
            widget = widget.master
        return None

    def add_dropped(self, paths: list[str], target: Optional[str] = None) -> None:
        """A drop on a tile fills that tile; anywhere else the file's headers choose the tile."""
        valid = [Path(p) for p in paths if Path(p).suffix.lower() in EXCEL_SUFFIXES and Path(p).is_file()]
        if len(valid) < len(paths):
            log.warning("Dropped items ignored (not an Excel/CSV file): %d", len(paths) - len(valid))
            self.app.toast_error("المسموح: ملفات Excel أو CSV فقط")
        if target and valid:
            self._set_file(target, valid.pop(0))
        if not valid:
            return

        def detect() -> None:  # reading headers can be slow: keep it off the UI thread
            found = [(path, eng.guess_source_type(path)) for path in valid]
            self.app.post(lambda: self._place(found, target))

        threading.Thread(target=detect, daemon=True, name="drop-detect").start()

    def _place(self, found: list, taken: Optional[str]) -> None:
        used = {taken} if taken else set()
        for path, kind in sorted(found, key=lambda item: item[1] is None):  # recognised templates first
            slot = kind if kind and kind not in used else next(
                (s for s in (eng.SOURCE_DUMP, eng.SOURCE_SAP, eng.SOURCE_EINV)
                 if self.paths[s] is None and s not in used), None)
            if slot is None:
                log.warning("No free slot for dropped file: %s", path)
                self.app.toast_error("لا توجد خانة فارغة: " + path.name)
                continue
            used.add(slot)
            self._set_file(slot, path)

    def _choose(self, source: str) -> None:
        chosen = filedialog.askopenfilename(title=f"اختر ملف {source}", filetypes=FILETYPES)
        if chosen:
            self._set_file(source, Path(chosen))

    def _set_file(self, source: str, path: Path) -> None:
        self.paths[source] = path
        self.name_labels[source].configure(text=eng.shorten_filename(path.name, 34), text_color=theme.C_TEXT)
        self.tiles[source].configure(border_color=theme.C_PRIMARY)
        log.info("Source file #%d selected: %s", eng.SOURCE_TYPES.index(source) + 1, path)

    def _clear(self, source: str) -> None:
        self.paths[source] = None
        self.tx_vars[source].set("")
        self.name_labels[source].configure(text="لم يتم اختيار ملف", text_color=theme.C_MUTED)
        self.tiles[source].configure(border_color=theme.C_BORDER)

    def _set_all(self, value: bool) -> None:
        for var in self.col_vars.values():
            var.set(value)

    def _choose_output(self) -> None:
        folder = filedialog.askdirectory(title="اختر مجلد حفظ التقارير")
        if folder:
            self.output_dir = Path(folder)
            self.out_label.configure(text=eng.shorten_filename(self.output_dir.name or str(self.output_dir), 24))

    # ---------------------------------------------------------------- run
    def _start(self) -> None:
        if self._busy:
            return
        selected = [s for s in eng.SOURCE_TYPES if self.paths[s] is not None]
        three_way = eng.is_three_way(selected)
        pairs = eng.plan_comparisons(selected)
        if not pairs:
            messagebox.showwarning("بيانات ناقصة", "اختر ملفين على الأقل من الأقسام الثلاثة قبل البدء.")
            return
        missing = [s for s in selected if self.tx_vars[s].get() not in eng.TRANSACTION_TYPES]
        if missing:
            messagebox.showwarning("نوع الملف إلزامي", "حدد نوع الملف (بيع أو شراء) لكل ملف مختار:\n" + "\n".join(f"• {s}" for s in missing))
            return
        for s in selected:
            if not self.paths[s].exists():
                messagebox.showerror("ملف غير موجود", f"تعذر العثور على ملف {s}:\n{self.paths[s]}")
                return
        if three_way:
            # 3 files: one reconciliation workbook (SAP + e-invoice + dump)
            pairs = list(eng.THREE_WAY_PAIRS)
        jobs = [eng.ComparisonJob(a, b, self.paths[a], self.paths[b], self.tx_vars[a].get(), self.tx_vars[b].get()) for a, b in pairs]
        if any(eng.same_file(j.path_1, j.path_2) for j in jobs) and not messagebox.askyesno("نفس الملف", "اخترت الملف نفسه مرتين. هل تريد المتابعة؟"):
            return
        columns = tuple(c for c in eng.COMPARABLE_COLUMNS if self.col_vars[c].get())
        if not columns:
            messagebox.showwarning("لا توجد أعمدة", "حدد عموداً واحداً على الأقل للمقارنة.")
            return
        options = eng.ComparisonOptions(
            ignore_small_cent_differences=self.opt_vars["cents"].get(),
            ignore_tax_id_separators=self.opt_vars["separators"].get(),
            ignore_minor_text_typos=self.opt_vars["typos"].get(),
            merge_exempt_and_taxable_lines=self.opt_vars["merge"].get(),
            normalize_invoice_numbers=self.opt_vars["normalize_ids"].get(),
            exclude_total_rows=self.opt_vars["exclude_totals"].get(),
            fill_pivot_names=self.opt_vars["fill_names"].get(),
            translate_names=self.opt_vars["translate"].get(),
            selected_columns=columns,
        )
        company = self.company_var.get().strip() or "شركة غير محددة"
        self._want_word = self.opt_vars["word_report"].get()  # read on the UI thread
        self._outcomes = []
        self._views = []
        output_dir = self.output_dir or reports.reports_dir()
        self._set_busy(True)
        self.progress.reset("جاري البدء...")
        target = self._worker_three_way if three_way else self._worker
        threading.Thread(
            target=target, args=(jobs, company, self.period_var.get().strip(), options, output_dir),
            daemon=True, name="matcher-worker").start()

    def _worker(self, jobs, company, period, options, output_dir) -> None:
        total = len(jobs)
        try:
            for index, job in enumerate(jobs, start=1):
                stage = {"n": 0}
                base = (index - 1) / total

                def on_progress(msg: str, base=base) -> None:
                    stage["n"] += 1
                    value = base + min(stage["n"], STAGES_PER_JOB - 1) / STAGES_PER_JOB / total
                    self.app.post(lambda: self.progress.update_progress(value, msg))

                comparer = eng.InvoiceComparer(options, progress=on_progress)
                label_1, label_2 = f"{job.type_1} ({job.tx_1})", f"{job.type_2} ({job.tx_2})"
                result = comparer.compare(job.path_1, job.path_2, label_1, label_2, job.tx_1, job.tx_2,
                                          company_name=company, period=period)
                self.app.post(lambda b=base: self.progress.update_progress(b + (STAGES_PER_JOB - 1) / STAGES_PER_JOB / total, "جاري إنشاء تقرير Excel وتنسيقه..."))
                sources = [report_data.eng.SHORT_SOURCE[job.type_1], report_data.eng.SHORT_SOURCE[job.type_2]]
                filename = reports.report_name("مراجعة", (job.tx_1, job.tx_2), sources, company)
                report_path = eng.save_report(result, filename, [output_dir])
                word_path = self._save_word(
                    lambda: word_report.build_two_way_docx(result, company, job.path_1.name, job.path_2.name), report_path)
                record = eng.build_review_record(
                    result=result, company_name=company, transaction_type=job.tx_1, period=result.detected_period,
                    file_1_name=job.path_1.name, file_2_name=job.path_2.name, report_path=report_path)
                eng.persist_review_record(record)
                eng.add_history_entry(
                    job.path_1.name, job.path_2.name, file_1_path=job.path_1, file_2_path=job.path_2,
                    file_1_type=job.type_1, file_2_type=job.type_2, report_path=report_path,
                    company_name=company, period=result.detected_period, summary=str(record.get("notes_summary", "")))
                outcome = eng.ComparisonOutcome(result=result, report_path=report_path, job=job,
                                                company_name=company, summary=str(record.get("notes_summary", "")),
                                                word_report_path=word_path)
                self._outcomes.append(outcome)  # read by the UI only after _on_done
            self._views = report_data.build_views(self._outcomes)
            self.app.post(self._on_done)
        except Exception as exc:
            trace = traceback.format_exc()
            log.error("Matching failed: %s", exc)
            self.app.post(lambda e=exc, t=trace: self._on_error(e, t))

    def _save_word(self, build, excel_path: Path) -> Optional[Path]:
        """Short Word summary next to the Excel report. Never lets a Word problem break the comparison."""
        if not self._want_word:
            return None
        if not word_report.DOCX_AVAILABLE:
            log.warning("python-docx is not installed; the Word summary was skipped (pip install python-docx)")
            self.app.post(lambda: self.app.toast_error("مكتبة python-docx غير مثبتة: لم يتم إنشاء تقرير Word"))
            return None
        try:
            return word_report.save_document(build(), excel_path.with_suffix(".docx"))
        except Exception as exc:
            log.error("Word summary failed: %s", exc)
            self.app.post(lambda: self.app.toast_error("تعذر إنشاء تقرير Word المختصر (تم حفظ تقرير Excel)"))
            return None

    def _worker_three_way(self, jobs, company, period, options, output_dir) -> None:
        """SAP + e-invoice + dump in one session and one Excel workbook."""
        try:
            paths: dict = {}
            tx_types: dict = {}
            for job in jobs:  # values were captured on the UI thread (Tk variables are not thread-safe)
                paths[job.type_1], paths[job.type_2] = job.path_1, job.path_2
                tx_types[job.type_1], tx_types[job.type_2] = job.tx_1, job.tx_2
            total_stages = 3 * (STAGES_PER_JOB - 1) + 1
            stage = {"n": 0}

            def on_progress(msg: str) -> None:
                stage["n"] += 1
                value = min(stage["n"], total_stages) / (total_stages + 1)
                self.app.post(lambda: self.progress.update_progress(value, msg))

            result = eng.ThreeWayComparer(options, progress=on_progress).compare(paths, tx_types, company_name=company, period=period)
            self.app.post(lambda: self.progress.update_progress(0.96, "جاري إنشاء تقرير Excel وتنسيقه..."))
            workbook = eng.build_three_way_workbook(result)
            filename = reports.report_name("مراجعة", [j.tx_1 for j in jobs] + [j.tx_2 for j in jobs],
                                           [eng.SHORT_SOURCE[s] for s in eng.SOURCE_TYPES], company)
            report_path = eng.save_workbook(workbook, filename, [output_dir])
            summary = (f"مطابقة في الثلاثة {result.counts[eng.STATE_OK]} | اختلافات {result.counts[eng.STATE_DIFF]} | "
                       f"ناقصة {result.counts[eng.STATE_MISSING]}")
            eng.add_history_entry(
                paths[eng.SOURCE_SAP].name, paths[eng.SOURCE_EINV].name,
                file_1_path=paths[eng.SOURCE_SAP], file_2_path=paths[eng.SOURCE_EINV],
                file_1_type=eng.SOURCE_SAP, file_2_type=eng.SOURCE_EINV,
                file_3=paths[eng.SOURCE_DUMP].name, file_3_path=paths[eng.SOURCE_DUMP], file_3_type=eng.SOURCE_DUMP,
                report_path=report_path, company_name=company, period=result.detected_period, summary=summary)
            word_path = self._save_word(lambda: word_report.build_three_way_docx(
                result, company, {s: p.name for s, p in paths.items()}, list(eng.SOURCE_TYPES), eng.SHORT_SOURCE,
                list(eng.THREE_WAY_PAIRS),
                {"ok": eng.STATE_OK, "diff": eng.STATE_DIFF, "missing": eng.STATE_MISSING}), report_path)
            outcome = eng.ThreeWayOutcome(result=result, report_path=report_path, company_name=company, summary=summary,
                                          word_report_path=word_path)
            self._outcomes.append(outcome)  # read by the UI only after _on_done
            self._views = report_data.build_views(self._outcomes)
            self.app.post(self._on_done)
        except Exception as exc:
            trace = traceback.format_exc()
            log.error("Three-way matching failed: %s", exc)
            self.app.post(lambda e=exc, t=trace: self._on_error(e, t))

    def _on_done(self) -> None:
        self._set_busy(False)
        self.progress.update_progress(1.0, "اكتملت المراجعة")
        if not self._outcomes:
            return
        self.last_report = self._outcomes[-1].report_path
        self.open_btn.configure(state="normal")
        parts = []
        for o in self._outcomes:
            r = o.result
            if isinstance(o, eng.ThreeWayOutcome):
                parts.append(f"ثلاثي: مطابق {r.counts[eng.STATE_OK]} • اختلاف {r.counts[eng.STATE_DIFF]} • ناقص {r.counts[eng.STATE_MISSING]}")
                continue
            parts.append(f"مطابق {r.matched_count} • مختلف {r.modified_count} • ناقص {r.missing_count} • مكرر {r.duplicates_count}")
        self.summary.configure(text="   |   ".join(parts))
        word_files = [o.word_report_path for o in self._outcomes if o.word_report_path]
        names = "، ".join(o.report_path.name for o in self._outcomes)
        if word_files:
            names += "\nتقرير Word المختصر: " + "، ".join(p.name for p in word_files)
        self.app.toast.show("✔  تمت المراجعة بنجاح")
        self.app.record_activity("المطابقة", f"تم حفظ التقرير: {names}")
        self._open_if_enabled([o.report_path for o in self._outcomes], word_files)
        self.app.show_results(self._views)

    def _on_error(self, exc: Exception, trace: str) -> None:
        self._set_busy(False)
        self.progress.reset("")
        path = eng.log_exception(trace)
        message = eng.describe_error(exc)
        if path and not isinstance(exc, eng.ComparisonError):
            message += f"\n\n(التفاصيل التقنية محفوظة في:\n{path})"
        messagebox.showerror("تعذر إكمال المطابقة", message)

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        self.app.set_busy("matcher", busy)
        self.run_btn.configure(state="disabled" if busy else "normal", text="جاري المراجعة..." if busy else "ابدأ المطابقة")

    def is_busy(self) -> bool:
        return self._busy

    def _open_report(self) -> None:
        if self.last_report and not eng.open_with_default_app(self.last_report):
            messagebox.showerror("تعذر الفتح", "تعذر فتح التقرير، ربما تم نقله أو حذفه.")

    # ---------------------------------------------------------------- history and consolidated reports
    def _open_sap_merger(self) -> None:
        """Open the SAP Excel merger window (self-contained: modules/sap_excel_merger.py)."""
        try:
            from modules.sap_excel_merger import open_sap_merger_window
            open_sap_merger_window(self.winfo_toplevel(), on_merged=self._on_sap_merged)
        except Exception as exc:
            log.error("SAP merger could not be opened: %s", exc)
            messagebox.showerror("دمج ملفات SAP", f"تعذر فتح نافذة دمج ملفات SAP:\n{exc}")

    def _on_sap_merged(self, summary: str, out_path: str) -> None:
        self.app.toast.show("✔  تم دمج ملفات SAP")
        self._open_if_enabled([Path(out_path)])
        self.app.record_activity("دمج SAP", f"{summary} — {Path(out_path).name}")

    def _open_history(self) -> None:
        win = popup(self, "سجل المراجعات", 620, 560)
        box = ctk.CTkScrollableFrame(win, fg_color="transparent")
        box.pack(fill="both", expand=True, padx=10, pady=10)
        entries = list(reversed(eng.load_history()))[: eng.HISTORY_VISIBLE_ENTRIES]
        if not entries:
            label(box, "لا توجد مراجعات سابقة بعد", 13, muted=True).pack(pady=30)
            return
        reviews = eng.load_saved_reviews()
        for entry in entries:
            info = eng.describe_history_entry(entry, reviews)
            item = card(box)
            item.pack(fill="x", pady=4)
            label(item, info["title"], 13, True).pack(fill="x", padx=10, pady=(8, 0))
            sub = "  •  ".join(x for x in (info["subtitle"], info["timestamp"]) if x)
            label(item, sub, 11, muted=True).pack(fill="x", padx=10)
            report = info["report"]
            if report["path"] and report["state"] == eng.FILE_STATE_AVAILABLE:
                button(item, "فتح التقرير", lambda p=Path(report["path"]): eng.open_with_default_app(p), "neutral", width=100).pack(anchor="e", padx=10, pady=8)
            else:
                label(item, "التقرير غير متاح", 11, muted=True).pack(fill="x", padx=10, pady=(0, 8))

    def _target_dirs(self) -> list[Path]:
        return [self.output_dir or reports.reports_dir()]

    def _open_consolidated(self) -> None:
        records = eng.load_saved_reviews()
        if not records:
            messagebox.showinfo("لا توجد بيانات", "لا توجد مراجعات محفوظة لإنشاء تقارير مجمعة.")
            return
        win = popup(self, "التقارير المجمعة", 440, 460)
        companies = sorted({str(r.get("company_name", "")).strip() for r in records if str(r.get("company_name", "")).strip()})
        company_var = tk.StringVar(value=companies[0] if companies else "")
        period_vars: dict[str, tk.BooleanVar] = {}
        button(win, "شيت مجمع لكل المراجعات", lambda: self._master_sheet(records), width=240).pack(pady=(14, 8))
        ctk.CTkOptionMenu(win, values=companies or [""], variable=company_var, width=240,
                          command=lambda _c: fill_periods()).pack(pady=4)
        periods_box = ctk.CTkScrollableFrame(win, height=190)
        periods_box.pack(fill="x", padx=16, pady=6)

        def fill_periods() -> None:
            for child in periods_box.winfo_children():
                child.destroy()
            period_vars.clear()
            norm = eng.normalize_arabic_text(company_var.get())
            periods = sorted({str(r.get("period", "")).strip() for r in records
                              if eng.normalize_arabic_text(r.get("company_name", "")) == norm and str(r.get("period", "")).strip()})
            for p in periods:
                period_vars[p] = tk.BooleanVar(value=True)
                ctk.CTkCheckBox(periods_box, text=p, variable=period_vars[p], fg_color=theme.C_PRIMARY).pack(anchor="e", pady=2)

        fill_periods()
        button(win, "تقرير مجمع للشهور المحددة",
               lambda: self._multimonth(records, company_var.get(), [p for p, v in period_vars.items() if v.get()]), width=240).pack(pady=10)

    def _master_sheet(self, records) -> None:
        try:
            wb = eng.build_master_workbook(records)
            saved = eng.save_workbook(wb, reports.report_name("الشيت_المجمع"), self._target_dirs())
            self.last_report = saved
            self.open_btn.configure(state="normal")
            self.app.toast.show("✔  تم إنشاء الشيت المجمع")
            self._open_if_enabled([saved])
        except Exception as exc:
            log.exception("Master sheet failed")
            messagebox.showerror("خطأ", eng.describe_error(exc))

    def _multimonth(self, records, company: str, periods: list[str]) -> None:
        if not company or not periods:
            messagebox.showwarning("بيانات ناقصة", "اختر شركة وشهراً واحداً على الأقل.")
            return
        rows = eng.build_multimonth_difference_rows(records, company, periods)
        if not rows:
            messagebox.showinfo("لا توجد اختلافات", "لا توجد اختلافات محفوظة للشركة والشهور المحددة.")
            return
        try:
            wb = eng.build_multimonth_workbook(records, company, periods)
            saved = eng.save_workbook(wb, reports.report_name("تقرير_الشهور", company=company), self._target_dirs())
            self.last_report = saved
            self.open_btn.configure(state="normal")
            self.app.toast.show("✔  تم إنشاء التقرير المجمع")
            self._open_if_enabled([saved])
        except Exception as exc:
            log.exception("Multi-month report failed")
            messagebox.showerror("خطأ", eng.describe_error(exc))
