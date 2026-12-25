# -*- coding: utf-8 -*-
"""Turns engine results into what the dashboard shows. No GUI, no recomputed accounting rules."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from decimal import Decimal
from typing import Optional

from modules import matcher_engine as eng

ZERO = Decimal("0")
TOLERANCE = Decimal("0.05")
MATCHED, DIFF, MISSING, DUPLICATE = "matched", "diff", "missing", "duplicate"
KIND_LABELS = {MATCHED: "مطابقة", DIFF: "بها اختلاف", MISSING: "مفقودة", DUPLICATE: "مكررة"}
_PRIMARY_ORDER = (eng.COL_TOTAL, eng.COL_VAT, eng.COL_NET, eng.COL_INVOICE_DISCOUNT, eng.COL_WHT_DISCOUNT,
                  eng.COL_EXTRA_DISCOUNT, eng.COL_TABLE_TAX, eng.COL_OTHER_FEES, eng.COL_TAX_ID, eng.COL_PARTY,
                  eng.COL_DATE, eng.COL_INVOICE)


def money(value) -> str:
    return "—" if value is None else f"{value:,.2f}"


def signed(value: Decimal) -> str:
    return "0.00" if not value else f"{value:+,.2f}"


@dataclass
class Item:
    kind: str
    invoice: str
    date: str
    party: str
    tax_id: str
    types: tuple = ()            # differing columns, or a status text
    category: str = ""           # one label per item (chart / summary)
    reason: str = ""
    totals: tuple = ()           # one Decimal/None per source
    vats: tuple = ()
    cause: str = ""              # why the two totals differ
    rows: tuple = ()             # raw engine rows, one per source (None when absent)

    @property
    def delta(self) -> Decimal:
        if len(self.totals) != 2:
            return ZERO
        return (self.totals[0] or ZERO) - (self.totals[1] or ZERO)

    @property
    def vat_delta(self) -> Decimal:
        if len(self.vats) != 2:
            return ZERO
        return (self.vats[0] or ZERO) - (self.vats[1] or ZERO)

    @property
    def month(self) -> str:
        return self.date[:7] if len(self.date) >= 7 else "غير محدد"


@dataclass
class Model:
    title: str
    sources: tuple               # short names, 2 or 3
    items: list
    logs: list = field(default_factory=list)
    columns: tuple = ()          # compared columns (two sources)

    def months(self) -> list[str]:
        return sorted({i.month for i in self.items})

    def filtered(self, month: Optional[str]) -> "Model":
        if not month:
            return self
        return Model(self.title, self.sources, [i for i in self.items if i.month == month], self.logs, self.columns)

    def of(self, *kinds) -> list:
        return [i for i in self.items if i.kind in kinds]

    def total(self, source: int) -> Decimal:
        return sum((i.totals[source] or ZERO for i in self.items), ZERO)

    def net(self) -> Decimal:
        """Source 1 total - source 2 total == the sum of every item's delta."""
        return sum((i.delta for i in self.items), ZERO)

    def net_vat(self) -> Decimal:
        return sum((i.vat_delta for i in self.items), ZERO)

    def contributors(self) -> list:
        return sorted((i for i in self.items if i.delta), key=lambda i: -abs(i.delta))

    def counts(self) -> Counter:
        return Counter(i.kind for i in self.items)

    def categories(self) -> list[tuple[str, int, Decimal]]:
        """(category, count, net total effect), matched first, then by count."""
        out: dict[str, list] = {}
        for item in self.items:
            entry = out.setdefault(item.category, [0, ZERO])
            entry[0] += 1
            entry[1] += item.delta
        return sorted(((k, v[0], v[1]) for k, v in out.items()), key=lambda c: (c[0] != "مطابقة 100%", -c[1]))


def _dec(row: Optional[dict], column: str) -> Optional[Decimal]:
    return None if row is None else eng.to_decimal(row.get(column, 0))


def _item(kind: str, sources: tuple, rows: tuple, **extra) -> Item:
    base = next(r for r in rows if r is not None)
    return Item(kind, str(base.get(eng.COL_INVOICE, "")), str(base.get(eng.COL_DATE, "")),
                str(base.get(eng.COL_PARTY, "")), str(base.get(eng.COL_TAX_ID, "")), rows=rows,
                totals=tuple(_dec(r, eng.COL_TOTAL) for r in rows),
                vats=tuple(_dec(r, eng.COL_VAT) for r in rows), **extra)


def _cause(item: Item, sources: tuple) -> str:
    if not item.delta:
        return ""
    first, second = item.rows
    if item.kind == MISSING:
        return f"فاتورة مفقودة من {sources[1] if first is not None else sources[0]}"
    if item.kind == DUPLICATE:
        return f"تكرار داخل {sources[0] if first is not None else sources[1]}"
    wht = max(abs(_dec(first, eng.COL_WHT_DISCOUNT) or ZERO), abs(_dec(second, eng.COL_WHT_DISCOUNT) or ZERO))
    if wht and abs(abs(item.delta) - wht) <= TOLERANCE:
        return "خصم تحت حساب الضريبة" + (" (ليست ملاحظة)" if item.kind == MATCHED else "")
    if item.kind == MATCHED:
        return "فرق ضمن سماحية المطابقة"
    if item.vat_delta:
        return "اختلاف ضريبي"
    return "اختلاف قيمة"


def two_way(result, title: str = "") -> Model:
    a, b = result.label_1.split(" (")[0], result.label_2.split(" (")[0]
    sources = (eng.SHORT_SOURCE.get(a, a), eng.SHORT_SOURCE.get(b, b))
    items: list[Item] = []
    for row in result.matched_rows:
        other = dict(row)
        other[eng.COL_TOTAL] = row.get("_other_total", row.get(eng.COL_TOTAL))
        other[eng.COL_VAT] = row.get("_other_vat", row.get(eng.COL_VAT))
        other[eng.COL_WHT_DISCOUNT] = row.get("_other_wht", row.get(eng.COL_WHT_DISCOUNT))
        items.append(_item(MATCHED, sources, (row, other), category="مطابقة 100%"))
    index, rows, styles = 0, result.report_rows, result.row_styles
    while index < len(rows):
        row, style = rows[index], styles[index]
        note = str(row.get(eng.REPORT_NOTE_COL, ""))
        if style.kind == "pair":
            types = tuple(c for c in _PRIMARY_ORDER if c in style.diff_columns)
            items.append(_item(DIFF, sources, (row, rows[index + 1]), types=types,
                               category=types[0] if types else "اختلاف", reason=note))
            index += 2
            continue
        side = 0 if row.get(eng.REPORT_SOURCE_COL) == result.label_1 else 1
        pair = (row, None) if side == 0 else (None, row)
        if style.kind == "dup":
            items.append(_item(DUPLICATE, sources, pair, types=("مكررة",), category=f"مكررة في {sources[side]}", reason=note))
        else:
            items.append(_item(MISSING, sources, pair, types=(f"مفقودة من {sources[1 - side]}",),
                               category=f"مفقودة من {sources[1 - side]}", reason=note))
        index += 1
    for item in items:
        item.cause = _cause(item, sources)
    return Model(title or f"{sources[0]} مقابل {sources[1]}", sources, items, result.logs, tuple(result.compared_columns))


def three_way(result) -> Model:
    order = list(eng.SOURCE_TYPES)
    sources = tuple(eng.SHORT_SOURCE[s] for s in order)
    kinds = {eng.STATE_OK: MATCHED, eng.STATE_DIFF: DIFF, eng.STATE_MISSING: MISSING}
    items = []
    for row in result.rows:
        kind = kinds[row["_overall_state"]]
        totals = tuple(None if row.get(f"رقم الفاتورة في {s}") == "غير موجودة" else eng.to_decimal(row.get(f"الإجمالي في {s}", 0))
                       for s in sources)
        states = row.get("_pair_states", {})
        differing = tuple(h for h, s in states.items() if s == eng.STATE_DIFF)
        missing = [s for s, t in zip(sources, totals) if t is None]
        category = ("مطابقة 100%" if kind == MATCHED else "اختلاف بين المصادر" if kind == DIFF
                    else "مفقودة من " + " و".join(missing))
        reason = " | ".join(f"{h}: {row.get(h, '')}" for h in states) + f" | {row.get('الحالة العامة', '')}"
        items.append(Item(kind, str(row.get("رقم الفاتورة", "")), str(row.get(eng.COL_DATE, "")),
                          str(row.get(eng.COL_PARTY, "")), "", differing or ((category,) if missing else ()),
                          category, reason, totals, rows=(row,)))
    return Model("المقارنة الثلاثية", sources, items, result.logs)


def build_views(outcomes: list) -> list[Model]:
    """The views of ONE run: a two-way result, or the three-way table followed by its three pairs."""
    views: list[Model] = []
    for outcome in outcomes:
        result = outcome.result
        if isinstance(outcome, eng.ThreeWayOutcome):
            views.append(three_way(result))
            views += [two_way(r) for r in result.pair_results.values() if r is not None]
        else:
            views.append(two_way(result))
    return views
