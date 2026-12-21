# -*- coding: utf-8 -*-
"""Builders for SAP / e-invoice purchase workbooks that follow the fixed templates."""

import os
import sys
import tempfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
os.environ.setdefault("APPDATA", tempfile.mkdtemp(prefix="mizan_test_"))

from modules import matcher_engine as eng  # noqa: E402

LABEL_SAP = "SAP (شراء (Purchases))"
LABEL_EINV = "الفاتورة الإلكترونية (شراء (Purchases))"
TX = "شراء (Purchases)"
OUR_TAX_ID = "999888777"


def _sap_headers() -> list[str]:
    swap = {"اسم العميل": "اسم المورد", "رقم التسجيل الضريبي للعميل": "رقم التسجيل الضريبي للمورد",
            "رقم الملف الضريبي للعميل": "رقم الملف الضريبي للمورد"}
    return [swap.get(h, h) for h in eng.SAP_FIXED_HEADERS]


def inv(number, supplier="شركة النور", tax="123456789", date="2026-07-05", net=1000.0, vat=140.0, total=None):
    return {"number": number, "supplier": supplier, "tax": tax, "date": date, "net": net, "vat": vat,
            "total": round(net + vat, 2) if total is None else total}


def write_sap(path: Path, invoices: list[dict]) -> Path:
    rows = []
    for item in invoices:
        row = {h: "" for h in _sap_headers()}
        row.update({
            "نوع المستند": "فاتورة مشتريات", "رقم الفاتورة": item["number"], "اسم المورد": item["supplier"],
            "رقم التسجيل الضريبي للمورد": item["tax"], "تاريخ الفاتورة": item["date"], "إسم المنتج": "صنف",
            "المبلغ الصافي": item["net"], "قيمة الضريبة": item["vat"], "إجمالي": item["total"],
            "كمية المنتج": 1, "سعر الوحدة": item["net"], "المبلغ الإجمالي": item["total"], "قيمة الخصم": 0,
        })
        rows.append(row)
    pd.DataFrame(rows, columns=_sap_headers()).to_excel(path, index=False)
    return path


def write_einv(path: Path, invoices: list[dict]) -> Path:
    rows = []
    for item in invoices:
        row = {h: "" for h in eng.EINV_FIXED_HEADERS}
        row.update({
            "مسلسل": 1, "تفاصيل": "صنف", "نوع المستند": "فاتورة", "نسخة المستند": "1.0", "الحالة": "Valid",
            "تاريخ الإصدار": item["date"], "تاريخ التقديم": item["date"], "عملة الفاتورة": "EGP",
            "قيمة الفاتورة": item["net"], "ضريبة القيمة المضافة": item["vat"], "إجمالى الفاتورة": item["total"],
            "الرقم الداخلى": item["number"], "الرقم الإلكترونى": "UUID" + str(item["number"]),
            "الرقم الضريبى للبائع": item["tax"], "إسم البائع": item["supplier"],
            "الرقم الضريبى للمشترى": OUR_TAX_ID, "إسم المشترى": "شركتنا",
            "الخصم تحت حساب الضريبة": 0, "خصم الفاتورة": 0, "خصم إضافي": 0, "ضريبة الجدول النسبية": 0, "الرسوم الأخرى": 0,
        })
        rows.append(row)
    pd.DataFrame(rows, columns=eng.EINV_FIXED_HEADERS).to_excel(path, index=False)
    return path


def run_purchase(sap: list[dict], einv: list[dict], options=None):
    folder = Path(tempfile.mkdtemp(prefix="mizan_case_"))
    sap_path = write_sap(folder / "sap.xlsx", sap)
    einv_path = write_einv(folder / "einv.xlsx", einv)
    comparer = eng.InvoiceComparer(options or eng.ComparisonOptions())
    result = comparer.compare(sap_path, einv_path, LABEL_SAP, LABEL_EINV, TX, TX, company_name="اختبار")
    return result


def pair_rows(result):
    """Group report rows into logical pairs: [(row_sap, row_einv)], plus single rows."""
    rows = result.report_rows
    link_col = eng.PURCHASE_LINK_ID_COL
    groups: dict[str, list[dict]] = {}
    for row in rows:
        groups.setdefault(row.get(link_col, ""), []).append(row)
    return groups
