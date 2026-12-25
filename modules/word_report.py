# -*- coding: utf-8 -*-
"""Short, readable Word (.docx) summary of a comparison (no LOG content). Uses python-docx."""

from __future__ import annotations

import re
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Optional

from core.log import get_logger
from core.reports import unique_path
from modules.matcher_engine import COL_INVOICE, COL_PARTY
from version import APP_VERSION

log = get_logger("word_report")

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    DOCX_AVAILABLE = True
except ImportError:  # python-docx is optional: the Excel report never depends on it
    DOCX_AVAILABLE = False

FONT = "Arial"
TEAL, DARK, GRAY = "1F8A8A", "1B2733", "66737F"
FILL = {"head": "1F8A8A", "ok": "D9F2E1", "warn": "FFF2CC", "bad": "FADBD8", "info": "EEF2F5"}
MAX_ISSUES = 8
MAX_DIFFS = 8


def _money(value: object) -> str:
    try:
        return f"{float(value):,.2f}"
    except (TypeError, ValueError):
        return str(value)


# ----------------------------------------------------------------------------- RTL helpers
def _rtl_paragraph(paragraph) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        pPr.insert(0, OxmlElement("w:bidi"))


def _style_run(run, size: float = 11, bold: bool = False, color: str = DARK) -> None:
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    rPr = run._r.get_or_add_rPr()
    fonts = rPr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rPr.insert(0, fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs"):
        fonts.set(qn(attr), FONT)
    for tag in ("w:rtl", "w:bCs", "w:szCs"):
        if rPr.find(qn(tag)) is None:
            element = OxmlElement(tag)
            if tag == "w:szCs":
                element.set(qn("w:val"), str(int(size * 2)))
            rPr.append(element)


def _para(doc_or_cell, text: str = "", size: float = 11, bold: bool = False, color: str = DARK,
          space_after: float = 4, space_before: float = 0, bullet: bool = False):
    paragraph = doc_or_cell.add_paragraph()
    _rtl_paragraph(paragraph)
    fmt = paragraph.paragraph_format
    fmt.space_after, fmt.space_before = Pt(space_after), Pt(space_before)
    if bullet:
        text = "•  " + text
    run = paragraph.add_run(text)
    _style_run(run, size, bold, color)
    return paragraph


def _shade(cell, hex_fill: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), hex_fill)
    tcPr.append(shading)


def _table(doc, headers: list[str], rows: list[list[str]], widths_cm: list[float], fills: Optional[list[Optional[str]]] = None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = table._tbl.tblPr
    tblPr.append(OxmlElement("w:bidiVisual"))  # columns run right-to-left
    table.autofit = False

    def fill_cell(cell, text: str, bold: bool = False, color: str = DARK, shade: Optional[str] = None) -> None:
        cell.text = ""
        paragraph = cell.paragraphs[0]
        _rtl_paragraph(paragraph)
        paragraph.paragraph_format.space_after = Pt(2)
        paragraph.paragraph_format.space_before = Pt(2)
        run = paragraph.add_run(str(text))
        _style_run(run, 10.5, bold, color)
        if shade:
            _shade(cell, shade)

    for idx, header in enumerate(headers):
        fill_cell(table.rows[0].cells[idx], header, True, "FFFFFF", FILL["head"])
    for r_idx, row in enumerate(rows):
        cells = table.add_row().cells
        shade = fills[r_idx] if fills else None
        for idx, value in enumerate(row):
            fill_cell(cells[idx], value, bold=(idx == 0), shade=shade)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    for idx, width in enumerate(widths_cm):
        table.columns[idx].width = Cm(width)  # also writes tblGrid, which LibreOffice/Word use for fixed layout
    for row in table.rows:
        for idx, width in enumerate(widths_cm):
            row.cells[idx].width = Cm(width)
    return table


def _heading(doc, text: str) -> None:
    paragraph = _para(doc, text, 13, True, TEAL, space_after=3, space_before=10)
    pPr = paragraph._p.get_or_add_pPr()
    border = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    for key, value in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", TEAL)):
        bottom.set(qn(key), value)
    border.append(bottom)
    pPr.append(border)


def _new_document(title: str, company: str, period: str):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2)
    section.top_margin = section.bottom_margin = Cm(1.8)
    section.footer_distance = Cm(0.8)
    doc.styles["Normal"].font.name = FONT
    doc.styles["Normal"].font.size = Pt(11)
    _para(doc, title, 20, True, DARK, space_after=2)
    parts = [f"الشركة: {company}"] if company else []
    if period:
        parts.append(f"الفترة: {period}")
    parts.append(f"تاريخ التقرير: {datetime.now():%Y-%m-%d %H:%M}")
    _para(doc, "   |   ".join(parts), 10, False, GRAY, space_after=6)
    footer = section.footer.paragraphs[0]
    _rtl_paragraph(footer)
    _style_run(footer.add_run(f"ميزان v{APP_VERSION}   •   تقرير مختصر، والتفاصيل الكاملة في تقرير الإكسل المرفق"), 8.5, False, GRAY)
    return doc


def _verdict(doc, text: str, level: str) -> None:
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table._tbl.tblPr.append(OxmlElement("w:bidiVisual"))
    cell = table.rows[0].cells[0]
    cell.text = ""
    paragraph = cell.paragraphs[0]
    _rtl_paragraph(paragraph)
    paragraph.paragraph_format.space_after = paragraph.paragraph_format.space_before = Pt(4)
    _style_run(paragraph.add_run(text), 11.5, True)
    _shade(cell, FILL[level])
    cell.width = Cm(17)


def _short(label: str) -> str:
    return label.split(" (")[0]


def _clean_type(text: str) -> str:
    """'موجود في [إكسل التفريغ (بيع (Sales))] فقط' -> 'موجود في إكسل التفريغ فقط'."""
    return re.sub(r"\[([^\[\]]+)\]", lambda m: m.group(1).split(" (")[0], text or "-")


# ----------------------------------------------------------------------------- two files
def build_two_way_docx(result, company: str, file_1: str, file_2: str, excel_name: str = "") -> "Document":
    doc = _new_document("تقرير مراجعة الفواتير المختصر", company, result.detected_period)
    label_1, label_2 = _short(result.label_1), _short(result.label_2)

    _heading(doc, "الملفات المقارَنة")
    _table(doc, ["المصدر", "الملف", "عدد الفواتير بعد التنقية"],
           [[label_1, file_1, str(result.unique_1)], [label_2, file_2, str(result.unique_2)]], [3.4, 10.4, 3.2])

    problems = result.modified_count + result.only_1_count + result.only_2_count
    _heading(doc, "النتيجة في سطور")
    rows = [
        ["فواتير مطابقة تماماً", str(result.matched_count)],
        ["فواتير بها اختلاف في البيانات", str(result.modified_count)],
        [f"موجودة في {label_1} فقط", str(result.only_1_count)],
        [f"موجودة في {label_2} فقط", str(result.only_2_count)],
        ["فواتير مكررة", str(result.duplicates_count)],
        ["فرق إجمالي الضريبة", _money(result.vat_difference)],
        ["فرق إجمالي المبالغ", _money(result.total_difference)],
    ]
    fills = ["ok", "warn" if result.modified_count else "ok", "bad" if result.only_1_count else "ok",
             "bad" if result.only_2_count else "ok", "warn" if result.duplicates_count else "ok",
             "warn" if result.vat_difference else "ok", "warn" if result.total_difference else "ok"]
    _table(doc, ["البند", "العدد / القيمة"], rows, [11, 6], [FILL[f] for f in fills])

    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    if problems == 0 and not result.duplicates_count:
        _verdict(doc, "الخلاصة: الملفان متطابقان تماماً ولا توجد ملاحظات.", "ok")
    else:
        _verdict(doc, f"الخلاصة: يلزم مراجعة {problems} فاتورة"
                      + (f" وتوجد {result.duplicates_count} فاتورة مكررة." if result.duplicates_count else "."), "warn")

    notes: list[str] = []
    for column, count in result.error_counter.most_common(MAX_ISSUES):
        notes.append(f"اختلاف في «{column}»: {count} فاتورة")
    if result.excluded_1 or result.excluded_2:
        notes.append(f"تم استبعاد {result.excluded_1 + result.excluded_2} سجل غير صالح (غير Valid أو ملغي)")
    if notes:
        _heading(doc, "أبرز الملاحظات")
        for note in notes[:MAX_ISSUES]:
            _para(doc, note, 11, bullet=True, space_after=2)

    items = sorted(result.difference_items, key=lambda i: abs(i.diff_value or 0), reverse=True)[:MAX_DIFFS]
    if items:
        _heading(doc, f"أكبر الفروقات (أول {len(items)})")
        _table(doc, ["رقم الفاتورة", "العميل / المورد", "نوع الاختلاف", "قيمة الفرق"],
               [[i.invoice_no or "-", (i.party_name or "-")[:26], _clean_type(i.diff_type), _money(i.diff_value)] for i in items],
               [2.8, 4.2, 7.6, 2.4])
    return doc


# ----------------------------------------------------------------------------- three files
def build_three_way_docx(result, company: str, files: dict, source_order: list, short_names: dict,
                         pairs: list, states: dict, excel_name: str = "") -> "Document":
    doc = _new_document("تقرير المقارنة الثلاثية المختصر", company, result.detected_period)
    ok, diff, missing = (result.counts.get(states[k], 0) for k in ("ok", "diff", "missing"))

    _heading(doc, "المصادر الثلاثة")
    rows = []
    for source in source_order:
        total, excluded, duplicates, unique = result.source_stats.get(source, (0, 0, 0, 0))
        rows.append([short_names[source], files.get(source, "-"), str(unique), str(excluded)])
    _table(doc, ["المصدر", "الملف", "فواتير صالحة", "مستبعدة"], rows, [3.2, 9.0, 2.8, 2.0])

    _heading(doc, "النتيجة في سطور")
    _table(doc, ["البند", "العدد"],
           [["إجمالي الفواتير", str(result.total_invoices)], ["مطابقة في المصادر الثلاثة", str(ok)],
            ["بها اختلافات", str(diff)], ["ناقصة في مصدر أو أكثر", str(missing)]],
           [11, 6], [FILL["info"], FILL["ok"], FILL["warn" if diff else "ok"], FILL["bad" if missing else "ok"]])

    _heading(doc, "نتيجة كل زوج")
    pair_rows = []
    for a, b in pairs:
        res = result.pair_results.get((a, b))
        name = f"{short_names[a]} ↔ {short_names[b]}"
        if res is None:
            pair_rows.append([name, "-", "-", "-", "تعذرت المقارنة"])
        else:
            pair_rows.append([name, str(res.matched_count), str(res.modified_count),
                              str(res.only_1_count + res.only_2_count), "سليم" if not (res.modified_count or res.only_1_count or res.only_2_count) else "يحتاج مراجعة"])
    _table(doc, ["الزوج", "مطابق", "مختلف", "ناقص", "الحالة"], pair_rows, [5.0, 2.6, 2.6, 2.6, 4.2])

    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    if diff == 0 and missing == 0:
        _verdict(doc, "الخلاصة: المصادر الثلاثة متطابقة تماماً ولا توجد ملاحظات.", "ok")
    else:
        _verdict(doc, f"الخلاصة: يلزم مراجعة {diff + missing} فاتورة من أصل {result.total_invoices}.", "warn")

    problem_rows = [r for r in result.rows if r.get("_overall_state") != states["ok"]][:MAX_DIFFS]
    if problem_rows:
        _heading(doc, f"فواتير تحتاج مراجعة (أول {len(problem_rows)})")
        _table(doc, ["رقم الفاتورة", "العميل / المورد", "الحالة العامة"],
               [[str(r.get(COL_INVOICE, "") or r.get("رقم الفاتورة", "-")), str(r.get(COL_PARTY, "-"))[:30], str(r.get("الحالة العامة", "-"))] for r in problem_rows],
               [4.0, 7.0, 6.0])
    return doc


def save_document(doc, path: Path) -> Path:
    path = unique_path(Path(path))
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    log.info("Word summary saved: %s", path)
    return path
