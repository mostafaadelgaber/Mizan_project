# -*- coding: utf-8 -*-
"""The dashboard: the one place where the results of every comparison mode are shown."""

from __future__ import annotations

import csv
import tkinter as tk
from datetime import datetime

import customtkinter as ctk
from PIL import Image, ImageDraw

from core import dialogs, reports, theme
from core.log import get_logger
from core.ui import button, card, label
from modules import matcher_engine as eng
from modules import report_data as data
from modules.widgets import RtlTable, popup

log = get_logger("dashboard")

ALL_MONTHS, ALL_TYPES, ALL_PARTIES = "جميع الشهور", "جميع أنواع الاختلافات", "جميع الأطراف"
TABS = {"overview": "نظرة عامة", "diffs": "سجل الفواتير المختلفة", "matched": "الفواتير المطابقة",
        "monthly": "التحليل الشهري", "log": "سجل العمليات"}


class DashboardView(ctk.CTkFrame):
    def __init__(self, parent, app, home_factory) -> None:
        super().__init__(parent, fg_color="transparent")
        self.app = app
        self.views: list[data.Model] = []
        self.view = 0
        self.tab = "overview"
        self.month = None
        self._shown: list = []
        self._search_job = None
        self.home = home_factory(self)

        self.head = ctk.CTkFrame(self, fg_color="transparent")
        titles = ctk.CTkFrame(self.head, fg_color="transparent")
        titles.pack(side="right")
        self.title_lbl = label(titles, "", 19, True)
        self.title_lbl.pack(anchor="e")
        self.sub_lbl = label(titles, "", 11, muted=True)
        self.sub_lbl.pack(anchor="e")
        button(self.head, "الملخص الذكي", self._summary, width=105).pack(side="left")
        button(self.head, "تصدير CSV", self._export, "neutral", width=90).pack(side="left", padx=6)
        self.month_menu = ctk.CTkOptionMenu(self.head, width=125, command=self._set_month)
        self.month_menu.pack(side="left")
        self.view_menu = ctk.CTkOptionMenu(self.head, width=170, command=self._set_view)

        self.kpis = ctk.CTkFrame(self, fg_color="transparent")
        self.body = ctk.CTkFrame(self, fg_color="transparent")
        self.render()

    # ------------------------------------------------------------------ state
    @property
    def model(self) -> data.Model:
        return self.views[self.view].filtered(self.month)

    def set_views(self, views: list) -> None:
        """Replace everything with the results of one run (nothing survives from the previous run)."""
        self.views, self.view, self.month, self.tab = views, 0, None, "overview"
        if len(views) > 1:
            self.view_menu.configure(values=[v.title for v in views])
            self.view_menu.set(views[0].title)
            self.view_menu.pack(side="left", padx=6)
        else:
            self.view_menu.pack_forget()
        self.render()

    def show_tab(self, tab: str) -> None:
        self.tab = tab
        self.render()

    def _set_view(self, title: str) -> None:
        self.view = [v.title for v in self.views].index(title)
        self.month = None
        self.render()

    def _set_month(self, value: str) -> None:
        self.month = None if value == ALL_MONTHS else value
        self.render()

    # ------------------------------------------------------------------ rendering
    def render(self) -> None:
        for widget in (self.home, self.head, self.kpis, self.body):
            widget.pack_forget()
        if not self.views:
            self.home.pack(fill="both", expand=True)
            self.home.refresh()
            return
        model = self.model
        self.head.pack(fill="x", pady=(0, 8))
        self.kpis.pack(fill="x", pady=(0, 8))
        self.body.pack(fill="both", expand=True)
        self.title_lbl.configure(text=f"{TABS[self.tab]}: {model.title}")
        self.sub_lbl.configure(text=f"{len(model.items):,} سجل في هذه المراجعة")
        self.month_menu.configure(values=[ALL_MONTHS] + self.views[self.view].months())
        self.month_menu.set(self.month or ALL_MONTHS)
        self._render_kpis(model)
        for child in self.body.winfo_children():
            child.destroy()
        getattr(self, f"_tab_{self.tab}")(model)

    def _kpi(self, column: int, tone: str, title: str, value: str, note: str, command=None, size: int = 20) -> None:
        fill, border, color = theme.KPI[tone]
        box = ctk.CTkFrame(self.kpis, fg_color=fill, border_color=border, border_width=1, corner_radius=16)
        box.grid(row=0, column=column, sticky="nsew", padx=3)
        parts = [box, label(box, title, 11, True, text_color=color),
                 ctk.CTkLabel(box, text=value, font=ctk.CTkFont(theme.FONT, size, "bold"), text_color=theme.C_TEXT, anchor="e"),
                 label(box, note, 10, text_color=color)]
        for widget in parts[1:]:
            widget.pack(fill="x", padx=6, pady=(6, 0) if widget is parts[1] else 0)
        ctk.CTkFrame(box, height=6, fg_color="transparent").pack()
        if command:
            for widget in parts:
                widget.bind("<Button-1>", lambda _e: command())
                widget.configure(cursor="hand2")

    def _render_kpis(self, model: data.Model) -> None:
        for child in self.kpis.winfo_children():
            child.destroy()
        counts, total = model.counts(), len(model.items)
        duplicates = counts[data.DUPLICATE] if len(model.sources) == 2 else sum("⚠️ مكررة" in i.reason for i in model.items)
        invoices = total - counts[data.DUPLICATE]
        share = f"{counts[data.MATCHED] / invoices:.1%}" if invoices else "0%"
        cards = [
            ("blue", "إجمالي الفواتير", f"{invoices:,}", " + ".join(model.sources), None),
            ("green", "مطابقة 100%", f"{counts[data.MATCHED]:,}", f"نسبة التطابق {share}", lambda: self._open_tab("matched")),
            ("rose", "بها اختلافات", f"{counts[data.DIFF]:,}", "اضغط للعرض", lambda: self._open_diffs("بها اختلاف")),
            ("pink", "مفقودة", f"{counts[data.MISSING]:,}", "من أحد المصادر", lambda: self._open_diffs("مفقودة")),
            ("indigo", "مكررة", f"{duplicates:,}", "داخل المصدر", lambda: self._open_diffs("مكررة")),
        ]
        if len(model.sources) == 2:
            net, vat = model.net(), model.net_vat()
            cards += [
                ("amber", "صافي الإجمالي", data.signed(net), f"{model.sources[0]} − {model.sources[1]}",
                 lambda: self._net_window(model)),
                ("indigo", "صافي الضريبة", data.signed(vat), "اضغط للتفاصيل", lambda: self._net_window(model, vat=True)),
            ]
        else:  # three sources: one net per pair, each opening that pair's own breakdown
            for pair in self.views[1:]:
                part = pair.filtered(self.month)
                cards.append(("amber", f"{pair.sources[0]} − {pair.sources[1]}".replace("ال", ""), data.signed(part.net()), "صافي الإجمالي",
                              lambda m=part: self._net_window(m)))
        for column in range(len(cards)):
            self.kpis.grid_columnconfigure(len(cards) - 1 - column, weight=1, uniform="kpi")
        for index, spec in enumerate(cards):
            self._kpi(len(cards) - 1 - index, *spec, size=15 if len(cards) > 7 else 20)

    def _open_tab(self, tab: str) -> None:
        self.app.show_results_tab(tab)

    def _open_diffs(self, kind: str = ALL_TYPES, party: str = ALL_PARTIES) -> None:
        self._preset = (kind, party)
        self.app.show_results_tab("diffs")

    # ------------------------------------------------------------------ overview
    def _donut(self, categories: list, total: int) -> ctk.CTkImage:
        size = 190 * 3
        image = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        draw, angle = ImageDraw.Draw(image), -90.0
        for index, (_name, count, _net) in enumerate(categories):
            sweep = 360.0 * count / max(total, 1)
            draw.pieslice((0, 0, size - 1, size - 1), angle, angle + sweep, fill=theme.CHART[index % len(theme.CHART)])
            angle += sweep
        draw.ellipse((size * .17, size * .17, size * .83, size * .83), fill=theme.pick(theme.C_CARD))
        return ctk.CTkImage(image, size=(190, 190))

    def _tab_overview(self, model: data.Model) -> None:
        page = ctk.CTkScrollableFrame(self.body, fg_color="transparent")
        page.pack(fill="both", expand=True)
        categories, total = model.categories(), len(model.items)

        summary = card(page)
        summary.pack(fill="x", pady=(0, 8))
        chart = ctk.CTkFrame(summary, fg_color="transparent")
        chart.pack(side="right", padx=14, pady=12)
        label(chart, "توزيع حالات المطابقة", 14, True).pack(anchor="e")
        ctk.CTkLabel(chart, text=f"{total:,}\nإجمالي السجلات", image=self._donut(categories, total), compound="center",
                     font=ctk.CTkFont(theme.FONT, 14, "bold")).pack(pady=8)
        table = ctk.CTkFrame(summary, fg_color="transparent")
        table.pack(side="right", fill="both", expand=True, padx=10, pady=12)
        heads = ("الحالة / نوع الاختلاف", "العدد", "الأثر على الصافي", "النسبة", "إجراء")
        for column, text in enumerate(heads):
            label(table, text, 11, True, muted=True).grid(row=0, column=4 - column, sticky="e", padx=8, pady=(0, 4))
        table.grid_columnconfigure(4, weight=1)
        for row, (name, count, net) in enumerate(categories, start=1):
            dot = theme.CHART[(row - 1) % len(theme.CHART)]
            label(table, f"{name}  ●", 12, True, text_color=(theme.C_TEXT[0], dot)).grid(row=row, column=4, sticky="e", padx=8)
            for column, text in ((3, f"{count:,}"), (2, data.signed(net) if len(model.sources) == 2 else "—"),
                                 (1, f"{count / max(total, 1):.1%}")):
                label(table, text, 12).grid(row=row, column=column, sticky="e", padx=8)
            target = (lambda: self._open_tab("matched")) if name == "مطابقة 100%" else (lambda n=name: self._open_diffs(n))
            button(table, "عرض", target, "neutral", width=54, height=24).grid(row=row, column=0, padx=4, pady=2)

        lower = ctk.CTkFrame(page, fg_color="transparent")
        lower.pack(fill="x")
        lower.grid_columnconfigure(0, weight=2, uniform="low")
        lower.grid_columnconfigure(1, weight=3, uniform="low")
        urgent = card(lower)
        urgent.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        label(urgent, "فواتير تحتاج مراجعة فورية", 14, True).pack(fill="x", padx=12, pady=(10, 2))
        label(urgent, "أكبر الفروقات أولاً. انقر مرتين لفتح المقارنة. القائمة الكاملة في سجل الفواتير المختلفة.", 10,
              muted=True).pack(fill="x", padx=12)
        first = sorted(model.of(data.DIFF, data.MISSING, data.DUPLICATE), key=lambda i: -abs(i.delta))[:8]
        table2 = RtlTable(urgent, [("رقم الفاتورة", 110), ("الطرف", 190), ("الفرق", 90), ("نوع الاختلاف", 170)],
                          on_open=lambda n: self._detail(model, first[n]))
        table2.pack(fill="both", expand=True, padx=8, pady=8)
        table2.set_rows([(i.invoice, i.party, data.signed(i.delta) if len(model.sources) == 2 else "—", "، ".join(i.types))
                         for i in first])

        insights = card(lower)
        insights.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        label(insights, "ملاحظات من نتائج المقارنة", 14, True).pack(fill="x", padx=12, pady=(10, 6))
        tones = ("amber", "blue", "pink", "indigo")
        found = self._insights(model)
        if not found:
            label(insights, "لا توجد اختلافات في هذه المراجعة", 12, muted=True).pack(padx=12, pady=20)
        for position, (name, count, net) in enumerate(found[:4]):
            fill, border, color = theme.KPI[tones[position]]
            box = ctk.CTkFrame(insights, fg_color=fill, border_color=border, border_width=1, corner_radius=12)
            box.pack(fill="x", padx=10, pady=4)
            button(box, "مراجعة", lambda n=name: self._open_diffs(n), "neutral", width=64, height=26).pack(side="left", padx=8, pady=8)
            text = f"{count:,} سجل: {name}" + (f"\nصافي الأثر {data.signed(net)}" if net else "")
            label(box, text, 12, True, text_color=color).pack(side="right", padx=10, pady=6)

    @staticmethod
    def _insights(model: data.Model) -> list:
        found: dict[str, list] = {}
        for item in model.of(data.DIFF, data.MISSING, data.DUPLICATE):
            for name in item.types:
                entry = found.setdefault(name, [0, data.ZERO])
                entry[0] += 1
                entry[1] += item.delta
        return sorted(((k, v[0], v[1]) for k, v in found.items()), key=lambda f: -f[1])

    # ------------------------------------------------------------------ lists
    def _rows(self, model: data.Model, items: list) -> tuple[list, list]:
        columns = [("م", 55), ("رقم الفاتورة", 120), ("التاريخ", 95), ("العميل / المورد", 210)]
        columns += [(f"الإجمالي ({s})", 115) for s in model.sources]
        if len(model.sources) == 2:
            columns.append(("الفرق", 90))
        columns.append(("الحالة / نوع الاختلاف", 230))
        rows = []
        for number, item in enumerate(items, start=1):
            row = [number, item.invoice, item.date, item.party] + [data.money(t) for t in item.totals]
            if len(model.sources) == 2:
                row.append(data.signed(item.delta))
            row.append("، ".join(item.types) or data.KIND_LABELS[item.kind])
            rows.append(row)
        return columns, rows

    def _tab_diffs(self, model: data.Model) -> None:
        base = model.of(data.DIFF, data.MISSING, data.DUPLICATE)
        kind_preset, party_preset = getattr(self, "_preset", (ALL_TYPES, ALL_PARTIES))
        self._preset = (ALL_TYPES, ALL_PARTIES)
        bar = ctk.CTkFrame(self.body, fg_color="transparent")
        bar.pack(fill="x", pady=(0, 6))
        kind, party = tk.StringVar(value=kind_preset), tk.StringVar(value=party_preset)
        entry = ctk.CTkEntry(bar, width=220, justify="right")
        entry.pack(side="right")
        label(bar, "بحث:", 12, muted=True).pack(side="right", padx=6)
        names = sorted({t for i in base for t in i.types} | {i.category for i in base})
        kinds = [ALL_TYPES, "بها اختلاف", "مفقودة", "مكررة"] + names
        ctk.CTkOptionMenu(bar, values=kinds, variable=kind, width=200, command=lambda _v: apply()).pack(side="right", padx=4)
        parties = [ALL_PARTIES] + sorted({i.party for i in base if i.party})
        ctk.CTkComboBox(bar, values=parties, variable=party, width=200, command=lambda _v: apply()).pack(side="right", padx=4)
        badge = label(bar, "", 12, True)
        badge.pack(side="left")

        columns, _rows = self._rows(model, [])
        table = RtlTable(self.body, columns, on_open=lambda n: self._detail(model, self._shown[n]))
        table.pack(fill="both", expand=True)

        def wanted(item) -> bool:
            choice = kind.get()
            if choice != ALL_TYPES:
                by_kind = {"بها اختلاف": data.DIFF, "مفقودة": data.MISSING, "مكررة": data.DUPLICATE}
                if choice == "مكررة" and len(model.sources) == 3:
                    if "⚠️ مكررة" not in item.reason:
                        return False
                elif choice in by_kind:
                    if item.kind != by_kind[choice]:
                        return False
                elif choice not in item.types and choice != item.category:
                    return False
            if party.get() not in (ALL_PARTIES, "") and party.get() not in item.party:
                return False
            text = eng.normalize_arabic_text(entry.get())
            return not text or text in eng.normalize_arabic_text(f"{item.invoice} {item.party} {item.tax_id}")

        def apply() -> None:
            self._search_job = None
            if not table.winfo_exists():
                return
            self._shown = [i for i in base if wanted(i)]
            table.set_rows(self._rows(model, self._shown)[1])
            badge.configure(text=f"{len(self._shown):,} من {len(base):,}  (انقر مرتين للتفاصيل)")

        def typed(_event) -> None:
            if self._search_job:
                self.after_cancel(self._search_job)
            self._search_job = self.after(250, apply)

        def reset() -> None:
            entry.delete(0, "end")
            kind.set(ALL_TYPES)
            party.set(ALL_PARTIES)
            apply()

        entry.bind("<KeyRelease>", typed)
        button(bar, "إعادة تعيين", reset, "neutral", width=90).pack(side="right", padx=4)
        apply()

    def _tab_matched(self, model: data.Model) -> None:
        items = self._shown = model.of(data.MATCHED)
        amount = sum((i.totals[0] or data.ZERO for i in items), data.ZERO)
        label(self.body, f"{len(items):,} فاتورة مطابقة، بإجمالي {data.money(amount)} ({model.sources[0]})", 13, True).pack(
            fill="x", pady=(0, 6))
        columns, rows = self._rows(model, items)
        table = RtlTable(self.body, columns, on_open=lambda n: self._detail(model, items[n]))
        table.pack(fill="both", expand=True)
        table.set_rows(rows)

    def _tab_monthly(self, model: data.Model) -> None:
        months: dict[str, list] = {}
        for item in model.items:
            entry = months.setdefault(item.month, [0, 0, data.ZERO])
            entry[0 if item.kind == data.MATCHED else 1] += 1
            entry[2] += item.totals[0] or data.ZERO
        ordered = sorted(months.items())
        chart = card(self.body)
        chart.pack(fill="x", pady=(0, 8))
        label(chart, "المطابقة (أخضر) مقابل ما يحتاج مراجعة (وردي) شهرياً", 13, True).pack(fill="x", padx=12, pady=(8, 0))
        canvas = tk.Canvas(chart, height=200, highlightthickness=0, bg=theme.pick(theme.C_CARD))
        canvas.pack(fill="x", padx=12, pady=8)

        def draw(event) -> None:
            canvas.delete("all")
            slot = (event.width - 10) / max(len(ordered), 1)
            peak = max((v[0] + v[1] for _m, v in ordered), default=1)
            for index, (month, (ok, bad, _v)) in enumerate(ordered):
                middle = event.width - slot * (index + .5) - 5  # right to left
                half = min(slot * .3, 24)
                y = 172
                for count, color in ((ok, theme.CHART[0]), (bad, theme.CHART[3])):
                    height = 150 * count / peak
                    canvas.create_rectangle(middle - half, y - height, middle + half, y, fill=color, width=0)
                    y -= height
                canvas.create_text(middle, y - 9, text=str(ok + bad), fill=theme.pick(theme.C_TEXT), font=(theme.FONT, 9))
                canvas.create_text(middle, 188, text=month, fill=theme.pick(theme.C_MUTED), font=(theme.FONT, 9))

        canvas.bind("<Configure>", draw)
        table = RtlTable(self.body, [("الشهر", 90), ("إجمالي السجلات", 110), ("مطابق", 90), ("يحتاج مراجعة", 110),
                                     ("نسبة التطابق", 100), (f"إجمالي القيمة ({model.sources[0]})", 150)])
        table.pack(fill="both", expand=True)
        table.set_rows([(m, ok + bad, ok, bad, f"{ok / (ok + bad):.1%}", data.money(v)) for m, (ok, bad, v) in ordered])

    def _tab_log(self, model: data.Model) -> None:
        table = RtlTable(self.body, [("الوقت", 140), ("نوع العملية", 200), ("التفاصيل", 900)],
                         on_open=lambda n: dialogs.showinfo(model.logs[n].category, model.logs[n].details, parent=self.app))
        table.pack(fill="both", expand=True)
        table.set_rows([(e.timestamp, e.category, e.details) for e in model.logs])

    # ------------------------------------------------------------------ popups
    def _detail(self, model: data.Model, item: data.Item) -> None:
        win = popup(self.app, f"تفاصيل الفاتورة {item.invoice}", 860, 620)
        label(win, f"فاتورة {item.invoice or 'بدون رقم'}  |  {item.party}", 17, True).pack(fill="x", padx=16, pady=(14, 2))
        reason = item.reason or "مطابقة بين المصدرين"
        if item.cause:
            reason += f"\nسبب فرق الإجمالي ({data.signed(item.delta)}): {item.cause}"
        box = ctk.CTkTextbox(win, height=90, font=ctk.CTkFont(theme.FONT, 12), fg_color=theme.C_TINT, wrap="word")
        box.pack(fill="x", padx=16, pady=6)
        box.tag_config("rtl", justify="right")
        box.insert("1.0", reason, "rtl")
        box.configure(state="disabled")
        if len(model.sources) == 3:
            row = item.rows[0]
            table = RtlTable(win, [("البند", 200)] + [(s, 180) for s in model.sources])
            table.pack(fill="both", expand=True, padx=16, pady=8)
            table.set_rows([[name] + [row.get(f"{name} في {s}", "—") or "—" for s in model.sources]
                            for name in ("رقم الفاتورة", "الإجمالي")])
            pairs = RtlTable(win, [("المقارنة", 160), ("النتيجة", 620)])
            pairs.pack(fill="both", expand=True, padx=16, pady=(0, 12))
            pairs.set_rows([(h, row.get(h, "")) for h in row.get("_pair_states", {})])
            return
        first, second = item.rows
        lines = []
        for column in eng.COMPARABLE_COLUMNS:
            values = [str(r.get(column, "")) if r is not None else "غير موجودة" for r in (first, second)]
            if all(v in ("", "0") for v in values):
                continue
            state = ("مفقودة" if item.kind == data.MISSING else "مكررة" if item.kind == data.DUPLICATE else
                     "مختلف" if column in item.types else "غير مقارن" if column not in model.columns else "مطابق")
            lines.append((column, values[0], values[1], state))
        table = RtlTable(win, [("البند / الحقل", 170), (model.sources[0], 220), (model.sources[1], 220), ("الحالة", 110)])
        table.pack(fill="both", expand=True, padx=16, pady=(4, 14))
        table.set_rows(lines)

    def _net_window(self, model: data.Model, vat: bool = False) -> None:
        name = "الضريبة" if vat else "الإجمالي"
        net = model.net_vat() if vat else model.net()
        first, second = model.sources
        win = popup(self.app, f"تحليل صافي فروقات {name}", 960, 640)
        total_of = (lambda n: sum((i.vats[n] or data.ZERO for i in model.items), data.ZERO)) if vat else model.total
        label(win, f"صافي فروقات {name}: {data.signed(net)}", 18, True).pack(fill="x", padx=16, pady=(14, 0))
        label(win, f"إجمالي {first}: {data.money(total_of(0))}   −   إجمالي {second}: {data.money(total_of(1))}   =   {data.signed(net)}",
              13).pack(fill="x", padx=16)
        label(win, "يشمل المفقود والمكرر وفروق السماحية. الفواتير المستبعدة (غير Valid) لا تدخل فيه.", 11,
              muted=True).pack(fill="x", padx=16, pady=(0, 6))
        items = sorted((i for i in model.items if (i.vat_delta if vat else i.delta)),
                       key=lambda i: -abs(i.vat_delta if vat else i.delta))
        causes: dict[str, list] = {}
        for item in items:
            cause = item.cause or "اختلاف ضريبي لا يغير الإجمالي"
            entry = causes.setdefault(cause, [0, data.ZERO])
            entry[0] += 1
            entry[1] += item.vat_delta if vat else item.delta
        by_cause = RtlTable(win, [("السبب", 330), ("عدد الفواتير", 110), ("الأثر على الصافي", 140)], height=4)
        by_cause.pack(fill="x", padx=16, pady=(0, 8))
        by_cause.set_rows([(k, v[0], data.signed(v[1])) for k, v in causes.items()])
        table = RtlTable(win, [("رقم الفاتورة", 120), ("الطرف", 190), (first, 100), (second, 100), ("الفرق", 90), ("السبب", 240)],
                         on_open=lambda n: self._detail(model, items[n]))
        table.pack(fill="both", expand=True, padx=16, pady=(0, 14))
        pick = (lambda i: (i.vats, i.vat_delta)) if vat else (lambda i: (i.totals, i.delta))
        table.set_rows([(i.invoice, i.party, data.money(pick(i)[0][0]), data.money(pick(i)[0][1]), data.signed(pick(i)[1]),
                         i.cause or "اختلاف ضريبي") for i in items])

    def _summary(self) -> None:
        model = self.model
        counts = model.counts()
        lines = [f"• {len(model.items):,} سجل: {counts[data.MATCHED]:,} مطابق، {counts[data.DIFF]:,} بها اختلاف، "
                 f"{counts[data.MISSING]:,} مفقود، {counts[data.DUPLICATE]:,} مكرر."]
        if len(model.sources) == 2:
            lines.append(f"• صافي فرق الإجمالي {data.signed(model.net())} وصافي فرق الضريبة {data.signed(model.net_vat())} "
                         f"({model.sources[0]} − {model.sources[1]}).")
        lines += [f"• {name}: {count:,} سجل." for name, count, _net in self._insights(model)[:4]]
        dialogs.showinfo("الملخص التنفيذي", "\n".join(lines), parent=self.app)

    def _export(self) -> None:
        model = self.model
        columns, rows = self._rows(model, model.items)
        target = reports.unique_path(reports.reports_dir() / reports.report_name(
            "لوحة_المعلومات", sources=model.sources, ext=".csv"))

        def safe(value) -> str:
            text = str(value)  # a cell starting with = or @ must not run as a formula in Excel
            return "'" + text if text[:1] in ("=", "@", "\t") else text

        try:
            with target.open("w", newline="", encoding="utf-8-sig") as handle:
                writer = csv.writer(handle)
                writer.writerow([c[0] for c in columns])
                writer.writerows([[safe(v) for v in row] for row in rows])
        except OSError as exc:
            log.warning("CSV export failed: %s", exc)
            dialogs.showerror("تعذر التصدير", str(exc), parent=self.app)
            return
        self.app.toast.show("✔  تم التصدير: " + target.name)
        self.app.record_activity("تصدير", f"{target.name} ({datetime.now():%H:%M})")
