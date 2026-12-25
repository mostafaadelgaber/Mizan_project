# -*- coding: utf-8 -*-
"""Invoice matching engine (pure logic, no GUI).

Moved as-is from invoice_matcher.py: Decimal-based accounting matching, Arabic
normalization, synonym column mapping, report workbooks and review history.
Changes: storage moved to %APPDATA%, progress callback is stage-numbered.
"""

from __future__ import annotations

import difflib
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import warnings
import zipfile
from collections import Counter, defaultdict, deque
from dataclasses import asdict, dataclass, field
from datetime import date, datetime, timedelta
from decimal import Context, Decimal, InvalidOperation, ROUND_HALF_UP
from functools import lru_cache
from pathlib import Path
from typing import Callable, Optional

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core.paths import app_data_dir
from core.log import get_logger
from core.reports import unique_path
from modules.translation import Translator
from version import APP_VERSION, LAST_UPDATE

log = get_logger("matcher_engine")

APP_TITLE = "invoice matcher"
APP_SUBTITLE = "أداة مطابقة الفواتير"
FOOTER_TEXT = "Version 0.9_11122026  |  mostafaadel"

SOURCE_TYPES = ["SAP", "الفاتورة الإلكترونية", "إكسل التفريغ"]
SOURCE_SAP, SOURCE_EINV, SOURCE_DUMP = SOURCE_TYPES
TRANSACTION_TYPES = ["بيع (Sales)", "شراء (Purchases)"]
PARTY_SIMILARITY_THRESHOLD = 0.55

# Unified standard column names used inside the report
COL_DATE = "التاريخ"
COL_INVOICE = "رقم الفاتورة"
COL_PARTY = "اسم العميل / المورد"
COL_TAX_ID = "رقم التسجيل"
COL_EXEMPT_NET = "إجمالي المعفي"
COL_TAXABLE_NET = "إجمالي الخاضع"
COL_NET = "المبلغ الصافي"
COL_WHT_DISCOUNT = "الخصم تحت حساب الضريبة"
COL_INVOICE_DISCOUNT = "خصم الفاتورة"
COL_EXTRA_DISCOUNT = "خصم إضافي"
COL_TABLE_TAX = "ضريبة الجدول النسبية"
COL_OTHER_FEES = "الرسوم الأخرى"
COL_VAT = "الضريبة"
COL_TOTAL = "الإجمالي"
COL_DOC_TYPE = "نوع المستند"
COL_STATUS = "الحالة"
COL_CURRENCY = "العملة"
COL_ITEMS = "الأصناف"
COL_MONTH = "الشهر"

EXTRA_FINANCIAL_COLUMNS = [
    COL_WHT_DISCOUNT,
    COL_INVOICE_DISCOUNT,
    COL_EXTRA_DISCOUNT,
    COL_TABLE_TAX,
    COL_OTHER_FEES,
]

# Columns the user can choose to compare (also the report column order)
COMPARABLE_COLUMNS = [
    COL_DATE,
    COL_INVOICE,
    COL_PARTY,
    COL_TAX_ID,
    COL_NET,
    COL_WHT_DISCOUNT,
    COL_INVOICE_DISCOUNT,
    COL_EXTRA_DISCOUNT,
    COL_TABLE_TAX,
    COL_OTHER_FEES,
    COL_VAT,
    COL_TOTAL,
]

REPORT_SOURCE_COL = "المصدر"
REPORT_NOTE_COL = "شرح الحالة والاختلاف"
PURCHASE_LINK_ID_COL = "رقم الربط"
PURCHASE_INVOICE_RESULT_COL = "نتيجة مطابقة رقم الفاتورة"
PURCHASE_NAME_RESULT_COL = "نتيجة مطابقة اسم البائع والمورد"
PURCHASE_TAX_RESULT_COL = "نتيجة مطابقة الرقم الضريبي"
PURCHASE_DIFF_TYPE_COL = "نوع الاختلاف"
PURCHASE_BASIS_COL = "أساس الربط"
PURCHASE_SOURCES_COL = "مصدر كل قيمة"

SHEET_DETAILS = "تفاصيل الاختلافات والتكرار"
SHEET_SUMMARY = "ملخص الإحصائيات"
SHEET_MATCHED = "الفواتير المطابقة (100%)"
SHEET_MASTER = "الشيت المجمع"
SHEET_MULTIMONTH = "التقرير المجمع للشهور"
SHEET_LOG = "LOG"

SCHEMA_SAP = "قالب SAP الثابت"
SCHEMA_EINV = "قالب الفاتورة الإلكترونية الثابت"
SCHEMA_RECEIPT = "قالب الإيصالات الإلكترونية"

# Electronic receipts workbook: line-level tab + all-receipts tab (holds the status)
SHEET_RECEIPT_DATA = "بيانات الإيصالات"
SHEET_RECEIPT_ALL = "جميع الإيصالات"
RECEIPT_COLUMN_MAP = {
    "رقم الإيصال": COL_INVOICE,
    "تاريخ الإصدار": COL_DATE,
    "إسم المشترى": COL_PARTY,
    "الرقم الضريبى للمشترى": COL_TAX_ID,
    "الإجمالى": COL_TOTAL,
    "القيمة": COL_NET,
    "ضريبة القيمة المضافة": COL_VAT,
    "نوع الإيصال": COL_DOC_TYPE,
    "الحالة": COL_STATUS,
}
RECEIPT_META_COLUMNS = {
    "تاريخ الإستلام", "كود الصنف", "إسم الكود", "الوصف", "الكمية", "السعر",
    "سيريال نقطة البيع", "إسم نقطة البيع", "الرقم الضريبى للبائع", "إسم البائع",
    "عنوان البائع", "رقم المشترى",
}
RETAIL_SALES_TEXT = "مبيعات افراد"  # normalized form of «مبيعات أفراد»
RETAIL_ALERT_LIMIT = 300
CANCELLED_STATUS_WORDS = ("لاغي", "لاغى", "ملغي", "ملغى", "cancel")

STRICT_COLUMNS = frozenset({COL_DATE, COL_INVOICE, COL_TAX_ID})
AMOUNT_COLUMNS = frozenset({
    COL_EXEMPT_NET,
    COL_TAXABLE_NET,
    COL_NET,
    COL_WHT_DISCOUNT,
    COL_INVOICE_DISCOUNT,
    COL_EXTRA_DISCOUNT,
    COL_TABLE_TAX,
    COL_OTHER_FEES,
    COL_VAT,
    COL_TOTAL,
})
BLOCK_COLUMN_PRIORITY = (COL_INVOICE, COL_TAX_ID, COL_DATE)
VALID_STATUSES = ("valid", "صحيح", "معتمد")

RAW_PREFIX = "_raw_"
RAW_TAX_TYPE = RAW_PREFIX + "نوع الضريبة"
RAW_TAX_RATE = RAW_PREFIX + "فئة الضريبة"

MIN_PAIR_SCORE = 1.5
TEXT_SIMILARITY_THRESHOLD = 0.90
HEADER_SCAN_ROWS = 20

# Fixed SAP template (24 columns)
SAP_FIXED_HEADERS = [
    "نوع المستند", "نوع الضريبة", "نوع سلع الجدول", "رقم الفاتورة", "اسم العميل",
    "رقم التسجيل الضريبي للعميل", "رقم الملف الضريبي للعميل", "العنوان", "الرقم القومي",
    "رقم الموبيل", "تاريخ الفاتورة", "إسم المنتج", "كود المنتج", "نوع البيان",
    "نوع السلعة", "وحدة قياس المنتج", "سعر الوحدة", "فئة الضريبة", "كمية المنتج",
    "المبلغ الإجمالي", "قيمة الخصم", "المبلغ الصافي", "قيمة الضريبة", "إجمالي",
]

# Fixed e-invoice template (22+ columns including additional financial columns)
EINV_FIXED_HEADERS = [
    "مسلسل", "تفاصيل", "نوع المستند", "نسخة المستند", "الحالة",
    "تاريخ الإصدار", "تاريخ التقديم", "عملة الفاتورة", "قيمة الفاتورة",
    "ضريبة القيمة المضافة", "إجمالى الفاتورة", "الرقم الداخلى", "الرقم الإلكترونى",
    "الرقم الضريبى للبائع", "إسم البائع", "عنوان البائع",
    "الرقم الضريبى للمشترى", "إسم المشترى", "عنوان المشترى",
    "مرجع طلب الشراء", "مرجع طلب المبيعات", "الرابط الخارجى",
    "الخصم تحت حساب الضريبة", "خصم الفاتورة", "خصم إضافي",
    "ضريبة الجدول النسبية", "الرسوم الأخرى",
]

SAP_COLUMN_MAP = {
    "رقم الفاتورة": COL_INVOICE,
    "تاريخ الفاتورة": COL_DATE,
    "اسم العميل": COL_PARTY,
    "اسم المورد": COL_PARTY,
    "رقم التسجيل الضريبي للعميل": COL_TAX_ID,
    "رقم التسجيل الضريبي للمورد": COL_TAX_ID,
    "المبلغ الصافي": COL_NET,
    "قيمة الضريبة": COL_VAT,
    "إجمالي": COL_TOTAL,
    "نوع المستند": COL_DOC_TYPE,
    "إسم المنتج": COL_ITEMS,
    "الخصم تحت حساب الضريبة": COL_WHT_DISCOUNT,
    "خصم الفاتورة": COL_INVOICE_DISCOUNT,
    "خصم إضافي": COL_EXTRA_DISCOUNT,
    "ضريبة الجدول النسبية": COL_TABLE_TAX,
    "الرسوم الأخرى": COL_OTHER_FEES,
}

SAP_META_COLUMNS = {
    "نوع الضريبة", "نوع سلع الجدول", "رقم الملف الضريبي للعميل", "رقم الملف الضريبي للمورد", "العنوان",
    "الرقم القومي", "رقم الموبيل", "كود المنتج", "نوع البيان", "نوع السلعة",
    "وحدة قياس المنتج", "سعر الوحدة", "فئة الضريبة", "كمية المنتج",
    "المبلغ الإجمالي", "قيمة الخصم",
}

SAP_RAW_EXTRAS = ("نوع الضريبة", "فئة الضريبة", "المبلغ الإجمالي", "قيمة الخصم")

EINV_META_COLUMNS = {
    "مسلسل", "نسخة المستند", "تاريخ التقديم", "الرقم الإلكترونى",
    "الرقم الضريبى للبائع", "إسم البائع", "عنوان البائع",
    "الرقم الضريبى للمشترى", "إسم المشترى", "عنوان المشترى",
    "مرجع طلب الشراء", "مرجع طلب المبيعات", "الرابط الخارجى",
}

ACCOUNTING_SYNONYMS: dict[str, list[str]] = {
    COL_DATE: [
        "تاريخ الاصدار", "invoice date", "document date",
        "تاريخ", "التاريخ", "تاريخ الفاتورة", "تاريخ المستند", "تاريخ الإصدار", "تاريخ التقديم",
        "date", "inv date", "posting date", "doc date", "issue date", "submission date",
    ],
    COL_INVOICE: [
        "invoice number", "رقم فاتوره المورد", "internal number", "billing document", "رقم الفاتورة الداخلي",
        "فاتوره", "الفاتوره", "فاتورة", "الفاتورة", "رقم الفاتورة", "رقم الفاتوره",
        "رقم المستند", "رقم فاتورة المورد", "رقم المستند (رقم فاتورة المورد)", "الرقم الداخلي",
        "الرقم الداخلى", "رقم الإيصال", "invoice", "invoice no", "inv no",
        "doc no", "document", "internal id", "internalid",
    ],
    COL_TAX_ID: [
        "رقم التسجيل الضريبي للمورد", "الرقم الضريبي للمورد", "الرقم الضريبي للعميل", "رقم تسجيل المورد", "رقم تسجيل العميل", "tax registration number", "customer tax id", "vendor tax id", "supplier tax id", "buyer tax id", "seller tax id",
        "تسجيل", "رقم التسجيل", "التسجيل الضريبي", "رقم التسجيل الضريبي", "رقم التسجيل الضريبي للعميل",
        "البطاقة الضريبية", "رقم تسجيل البائع", "رقم تسجيل المشتري", "الرقم الضريبى للمشترى",
        "الرقم الضريبى للبائع", "الرقم الضريبي", "الرقم الضريبى",
        "tax id", "vat reg", "vat no", "reg no", "tin", "registration",
    ],
    COL_NET: [
        "الإجمالي قبل الضريبة", "المبلغ قبل الضريبة", "net value", "total before tax",
        "المبلغ الصافي", "قيمة الفاتورة", "صافي القيمة", "صافي", "القيمة بعد الخصم", "القيمه بعد الخصم",
        "صافي المبلغ", "net", "net amount", "subtotal",
    ],
    COL_WHT_DISCOUNT: [
        "خصم من المنبع", "الخصم من المنبع", "الخصم من المنبع تحت حساب الضريبة", "ضريبة خصم المنبع", "withholding",
        "الخصم تحت حساب الضريبة", "خصم تحت حساب الضريبة", "تحت حساب الضريبة",
        "ضريبة الخصم", "خصم المنبع", "خصم ارباح تجارية وصناعية", "خصم أرباح تجارية وصناعية",
        "sum of ا ت ص", "ا ت ص", "ا.ت.ص", "أ.ت.ص", "أ ت ص", "withholding tax", "wht",
    ],
    COL_INVOICE_DISCOUNT: [
        "خصم على الفاتورة", "header discount",
        "خصم الفاتورة", "الخصم التجاري", "خصم تجاري", "invoice discount", "trade discount",
    ],
    COL_EXTRA_DISCOUNT: [
        "خصومات إضافية",
        "خصم إضافي", "خصم اضافي", "الخصم الإضافي", "الخصم الاضافي", "extra discount", "additional discount",
    ],
    COL_TABLE_TAX: [
        "ضريبة الجدول النسبية", "ضريبة الجدول", "ضريبة جدول", "سلع الجدول", "table tax", "schedule tax",
    ],
    COL_OTHER_FEES: [
        "مصروفات أخرى", "service charge",
        "الرسوم الأخرى", "الرسوم الاخرى", "رسوم أخرى", "رسوم اخرى", "مصاريف أخرى", "مصاريف اخرى",
        "other charges", "other fees",
    ],
    COL_VAT: [
        "vat value",
        "ضريبة", "الضريبة", "ضريبه", "الضريبه", "ضريبة القيمة المضافة", "قيمة الضريبة",
        "إجمالي الضريبة", "ض.ق.م", "ض ق م", "ض.ق.م.", "ضريبة ق.م", "vat", "tax", "vat amount",
        "tax amount", "total tax",
    ],
    COL_TOTAL: [
        "الإجمالي شامل الضريبة", "المبلغ شامل الضريبة", "total incl vat", "invoice total",
        "اجمالي", "الإجمالي", "لاجمالي", "الاجمالي", "إجمالي الفاتورة", "إجمالى الفاتورة",
        "الإجمالي الكلي", "إجمالي", "إجمالى", "الإجمالى", "اجمالي القيمة", "إجمالي المبيعات",
        "المبلغ", "total", "amount", "gross", "total amount", "grand total",
    ],
    COL_PARTY: [
        "supplier", "supplier name", "customer name", "vendor name", "buyer name", "seller name",
        "العميل", "اسم العميل", "المورد", "اسم المورد", "الشركة", "اسم البائع", "إسم البائع",
        "اسم المشترى", "إسم المشترى", "اسم المشتري", "الاسم", "العميل / المورد", "العميل/المورد",
        "customer", "vendor", "client", "name", "vendor/customer", "issuer name", "receiver name",
    ],
    COL_MONTH: ["الشهر", "month"],
    COL_DOC_TYPE: ["نوع المستند", "document type", "doc type"],
    COL_STATUS: ["الحالة", "status"],
    COL_CURRENCY: ["عملة الفاتورة", "العملة", "currency"],
    COL_ITEMS: ["إسم المنتج", "اسم المنتج", "اسم الصنف", "الصنف", "المنتج", "البيان", "item name", "description"],
}

HEADER_KEYWORDS = (
    "فاتور", "تاريخ", "التاريخ", "تسجيل", "ضريب", "اجمال", "داخلي", "اصدار",
    "مستند", "منتج", "صافي", "خصم", "رسوم", "invoice", "date", "vat", "total", "internal",
)


# =============================================================================
# 2) Text, number and date helpers
# =============================================================================

_DIGIT_TRANSLATION = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "0123456789" * 2)
_LETTER_TRANSLATION = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ة": "ه", "ى": "ي"})
_DIACRITICS_RE = re.compile("[\u064B-\u065F\u0670\u0640]")
_PUNCTUATION_RE = re.compile(r"[^\w\s]", flags=re.UNICODE)
_ILLEGAL_XML_RE = re.compile(r"[\000-\010\013\014\016-\037]")
_NUMBER_RE = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$")
_THOUSANDS_RE = re.compile(r"^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$")
_ISO_DATE_RE = re.compile(r"^\s*(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})")
_PERIOD_RE = re.compile(r"^(20\d{2})[-/](0[1-9]|1[0-2])$")

_DECIMAL_CONTEXT = Context(prec=60)
_TWO_PLACES = Decimal("0.01")
_ZERO = Decimal("0")
_EXCEL_EPOCH = datetime(1899, 12, 30)


def _is_blank(value: object) -> bool:
    if value is None:
        return True
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


@lru_cache(maxsize=100_000)
def _normalize_text_cached(text: str) -> str:
    result = text.translate(_DIGIT_TRANSLATION).strip().lower()
    result = _DIACRITICS_RE.sub("", result)
    result = result.translate(_LETTER_TRANSLATION)
    return " ".join(result.split())


def normalize_arabic_text(text: object) -> str:
    if _is_blank(text):
        return ""
    return _normalize_text_cached(str(text))


@lru_cache(maxsize=100_000)
def _normalize_party_cached(text: str) -> str:
    cleaned = _normalize_text_cached(text)
    cleaned = _PUNCTUATION_RE.sub(" ", cleaned)
    return " ".join(cleaned.split())


def normalize_party_name(text: object) -> str:
    if _is_blank(text):
        return ""
    return _normalize_party_cached(str(text))


def party_similarity_ratio(name_a: str, name_b: str) -> float:
    na, nb = normalize_party_name(name_a), normalize_party_name(name_b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    return difflib.SequenceMatcher(None, na, nb, autojunk=False).ratio()


def party_similarity_percent(name_a: str, name_b: str) -> float:
    return round(party_similarity_ratio(name_a, name_b) * 100.0, 1)


@lru_cache(maxsize=200_000)
def parse_decimal(text: str) -> Optional[Decimal]:
    cleaned = text.translate(_DIGIT_TRANSLATION).replace("٫", ".").replace("٬", ",").strip()
    if cleaned.startswith("(") and cleaned.endswith(")") and len(cleaned) > 2:
        cleaned = "-" + cleaned[1:-1].strip()
    if not cleaned:
        return None
    if _THOUSANDS_RE.match(cleaned):
        cleaned = cleaned.replace(",", "")
    if not _NUMBER_RE.match(cleaned):
        return None
    try:
        number = Decimal(cleaned)
    except InvalidOperation:
        return None
    return number if number.is_finite() else None


def to_decimal(value: object) -> Decimal:
    if _is_blank(value):
        return _ZERO
    if isinstance(value, Decimal):
        return value if value.is_finite() else _ZERO
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            number = Decimal(str(value))
            return number if number.is_finite() else _ZERO
        except InvalidOperation:
            return _ZERO
    parsed = parse_decimal(str(value))
    return parsed if parsed is not None else _ZERO


def format_decimal(number: Decimal) -> str:
    try:
        rounded = number.quantize(_TWO_PLACES, rounding=ROUND_HALF_UP, context=_DECIMAL_CONTEXT)
    except InvalidOperation:
        return "0"
    text = f"{rounded:f}"
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return "0" if text in ("", "-0") else text


def normalize_cell(value: object, *, strip_id_separators: bool = False) -> str:
    if _is_blank(value):
        return ""
    text = _ILLEGAL_XML_RE.sub("", " ".join(str(value).split()))
    if strip_id_separators:
        text = text.replace("-", "").replace(" ", "")
    number = parse_decimal(text)
    if number is not None:
        return format_decimal(number)
    return text


@lru_cache(maxsize=65536, typed=True)
def normalize_invoice_id(value: object) -> str:
    """Normalize an invoice number (whitespace, digits, trailing '.0')."""
    if _is_blank(value):
        return ""
    text = _ILLEGAL_XML_RE.sub("", " ".join(str(value).split())).translate(_DIGIT_TRANSLATION)
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text.strip()


def normalize_period(period_text: str, fallback_dates: Optional[list[str]] = None) -> str:
    cleaned = (period_text or "").translate(_DIGIT_TRANSLATION).strip().replace("/", "-")
    match = _PERIOD_RE.match(cleaned)
    if match:
        return f"{match.group(1)}-{match.group(2)}"
    if fallback_dates:
        periods = [d[:7] for d in fallback_dates if isinstance(d, str) and len(d) >= 7 and _PERIOD_RE.match(d[:7])]
        if periods:
            return Counter(periods).most_common(1)[0][0]
    return datetime.now().strftime("%Y-%m")


def _date_from_number(number: float) -> Optional[str]:
    if number.is_integer() and 19000101 <= number <= 21001231:
        try:
            return datetime.strptime(str(int(number)), "%Y%m%d").strftime("%Y-%m-%d")
        except ValueError:
            return None
    if 20000 <= number <= 80000:
        try:
            return (_EXCEL_EPOCH + timedelta(days=number)).strftime("%Y-%m-%d")
        except (OverflowError, ValueError):
            return None
    return None


@lru_cache(maxsize=50_000)
def _normalize_date_text(text: str) -> str:
    if not text:
        return ""
    text = text.translate(_DIGIT_TRANSLATION)
    number = parse_decimal(text)
    if number is not None:
        return _date_from_number(float(number)) or text
    match = _ISO_DATE_RE.match(text)
    if match:
        try:
            return date(int(match[1]), int(match[2]), int(match[3])).isoformat()
        except ValueError:
            pass
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        parsed = pd.to_datetime(text, dayfirst=True, errors="coerce")
    if pd.isna(parsed):
        return text
    return parsed.strftime("%Y-%m-%d")


def normalize_date(value: object) -> str:
    if _is_blank(value):
        return ""
    try:
        if isinstance(value, datetime):
            return value.strftime("%Y-%m-%d")
        if isinstance(value, date):
            return value.isoformat()
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return _date_from_number(float(value)) or normalize_cell(value)
    except (ValueError, OverflowError):
        pass
    return _normalize_date_text(" ".join(str(value).split()))


def _build_synonym_index() -> list[tuple[str, str, Optional[re.Pattern]]]:
    index = []
    for standard_name, synonyms in ACCOUNTING_SYNONYMS.items():
        for synonym in synonyms:
            normalized = normalize_arabic_text(synonym)
            pattern = (
                re.compile(rf"(?<![a-z0-9]){re.escape(normalized)}(?![a-z0-9])")
                if synonym.isascii() else None
            )
            index.append((standard_name, normalized, pattern))
    return index


_SYNONYM_INDEX = sorted(_build_synonym_index(), key=lambda item: -len(item[1]))
_EXACT_SYNONYMS: dict[str, str] = {}
for _std, _syn, _pattern in _SYNONYM_INDEX:
    _EXACT_SYNONYMS.setdefault(_syn, _std)


@lru_cache(maxsize=4096)
def map_to_standard_column(column_name: str) -> tuple[str, bool]:
    """Return (standard name, recognized?) for a raw column header."""
    cleaned = " ".join(str(column_name).split())
    normalized = normalize_arabic_text(cleaned)

    exact = _EXACT_SYNONYMS.get(normalized)
    if exact:
        return exact, True

    for standard_name, synonym, pattern in _SYNONYM_INDEX:
        if pattern is not None:
            if pattern.search(normalized):
                return standard_name, True
        elif synonym in normalized:
            return standard_name, True

    best_name, best_ratio = cleaned, 0.0
    for standard_name, synonym, _pattern in _SYNONYM_INDEX:
        matcher = difflib.SequenceMatcher(None, normalized, synonym)
        if matcher.real_quick_ratio() > 0.82 and matcher.quick_ratio() > 0.82:
            ratio = matcher.ratio()
            if ratio > 0.82 and ratio > best_ratio:
                best_ratio, best_name = ratio, standard_name
    return best_name, best_ratio > 0.82


# =============================================================================
# 3) File loading (Excel & CSV) and schema detection
# =============================================================================

class ComparisonError(Exception):
    """Expected error with a user-friendly message."""


TOTAL_ROW_RE = re.compile(r"(?<!\w)(grand\s*total|sub\s*total|total|الاجمالي|اجمالي|المجموع|مجموع)(?!\w)")


def _core_invoice_number(value: object) -> str:
    """Core number at the end of an invoice id: 'E.Re-2026- 1833' -> '1833' (year is not merged)."""
    text = normalize_invoice_id(value)
    match = re.search(r"(\d+)\s*$", text)
    return (match.group(1).lstrip("0") or "0") if match else ""


PURCHASE_TEXT = "شراء"
_ALNUM_STRIP_RE = re.compile(r"[^0-9A-Za-z\u0600-\u06FF]")
PURCHASE_NEAR_DAYS = 3        # "same date" tolerance used as supporting evidence only
PURCHASE_AMBIGUITY_GAP = 5    # best and runner-up closer than this => no automatic link
LINK_KIND_LABELS = {
    "exact": "تطابق حرفي",
    "format": "تطابق بعد توحيد الرموز والمسافات",
    "numeric_core": "تطابق بالرقم الجوهري في نهاية الرقم",
    "digits": "تطابق بتجميع الأرقام",
    "suffix": "تشابه جزئي في الأرقام (لا يكفي وحده)",
    "": "لا يوجد تطابق في رقم الفاتورة",
}
STRONG_LINK_KINDS = ("exact", "format", "numeric_core", "digits")


def _alnum_id(value: object) -> str:
    return _ALNUM_STRIP_RE.sub("", normalize_invoice_id(value)).lower()


def _digits_only(value: object) -> str:
    return re.sub(r"\D", "", normalize_invoice_id(value))


def invoice_link_kind(a: object, b: object) -> str:
    """How two invoice ids relate. Invoice ids are text identifiers: nothing here uses
    numeric conversion, leading zeros are kept in the display and only dropped inside the core test.

    exact / format / numeric_core / digits are strong evidence; suffix is weak; '' means no relation.
    """
    text_a, text_b = normalize_invoice_id(a), normalize_invoice_id(b)
    if not text_a or not text_b:
        return ""
    if text_a == text_b:
        return "exact"
    na, nb = _alnum_id(text_a), _alnum_id(text_b)
    if na and na == nb:
        return "format"
    for plain, other in ((na, nb), (nb, na)):
        if plain.isdigit():  # one side is only a number: it must equal the number at the end of the other
            tail = re.search(r"(\d+)$", other)
            if tail and other != plain:
                core = tail.group(1).lstrip("0") or "0"
                if len(core) >= 2 and core == (plain.lstrip("0") or "0"):
                    return "numeric_core"
    da, db = _digits_only(text_a), _digits_only(text_b)
    if len(da) >= 5 and da == db:
        return "digits"
    short, long_ = sorted((da, db), key=len)
    if len(short) >= 6 and long_.endswith(short):
        return "suffix"
    return ""


def _tax_digits(value: object) -> str:
    return re.sub(r"\D", "", str(value or ""))


def _date_gap_days(a: object, b: object) -> Optional[int]:
    try:
        return abs((date.fromisoformat(str(a)[:10]) - date.fromisoformat(str(b)[:10])).days)
    except ValueError:
        return None


def _literal_invoice_id(value: object) -> str:
    """Invoice id compared as written: only outer spaces (and the numeric '.0' artifact) are removed."""
    if _is_blank(value):
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text


_LEGAL_FORM_WORDS = frozenset({"شركه", "مؤسسه", "موسسه", "ش", "م", "ذ", "شمم", "ذمم"})


def _name_core(name: object) -> str:
    return " ".join(w for w in normalize_party_name(name).split() if w not in _LEGAL_FORM_WORDS)


def _is_total_text(value: object) -> bool:
    return bool(TOTAL_ROW_RE.search(normalize_arabic_text(value).lower()))


@dataclass
class LoadedSource:
    path: Path
    source_type: str
    transaction_type: str
    schema_detected: str
    sheets_read: list[str]
    raw_row_count: int
    raw_columns: list[str]
    mapped_columns: dict[str, str]
    unknown_columns: list[str]
    frame: pd.DataFrame
    receipt_info: Optional[dict] = None
    excluded_total_rows: int = 0
    filled_party_rows: int = 0
    filled_date_rows: int = 0


def _detect_header_row(raw: pd.DataFrame) -> tuple[int, bool]:
    """Header = the row (within the first rows) with the most header keywords, at least two.

    The earliest matching row is not used because pivot exports start with filter/notes rows
    that mention words like "فاتورة" in a sentence, while the real header row matches many more.
    """
    best_position, best_hits = 0, 0
    for position in range(min(HEADER_SCAN_ROWS, len(raw))):
        values = [str(v) for v in raw.iloc[position].tolist() if not _is_blank(v)]
        row_text = normalize_arabic_text(" ".join(values))
        hits = sum(1 for keyword in HEADER_KEYWORDS if keyword in row_text)
        if hits >= 2 and hits > best_hits:
            best_position, best_hits = position, hits
    return (best_position, True) if best_hits else (0, False)


def _read_csv_with_fallback(path: Path) -> pd.DataFrame:
    for encoding in ("utf-8-sig", "utf-8", "cp1256", "windows-1256", "latin1"):
        try:
            return pd.read_csv(path, header=None, dtype=object, encoding=encoding)
        except UnicodeDecodeError:
            continue
    raise ComparisonError(f"تعذرت قراءة ترميز ملف CSV «{path.name}».")


def _sheet_to_raw(ws) -> Optional[pd.DataFrame]:
    """Read one worksheet (read_only mode) into a raw header-less DataFrame."""
    rows_buf: list[list[object]] = []
    max_cols = 0
    for r_idx, row_vals in enumerate(ws.iter_rows(values_only=True)):
        if r_idx > 250_000:
            break
        row_list = list(row_vals)
        if any(v is not None and str(v).strip() != "" for v in row_list):
            rows_buf.append(row_list)
            if len(row_list) > max_cols:
                max_cols = len(row_list)
    if not rows_buf or max_cols == 0:
        return None
    padded = [r + [None] * (max_cols - len(r)) for r in rows_buf]
    raw_sheet = pd.DataFrame(padded).dropna(how="all").dropna(axis=1, how="all")
    if raw_sheet.empty:
        return None
    raw_sheet = raw_sheet.reset_index(drop=True)
    raw_sheet.columns = range(raw_sheet.shape[1])
    return raw_sheet


def _read_xlsx_streaming(path: Path) -> tuple[Optional[pd.DataFrame], int, list[str]]:
    """Stream .xlsx rows with openpyxl read_only mode to reduce memory usage."""
    sheets_read: list[str] = []
    fallback: Optional[tuple[pd.DataFrame, int]] = None
    wb = None
    try:
        wb = load_workbook(filename=path, read_only=True, data_only=True)
        for sheet_name in wb.sheetnames:
            raw_sheet = _sheet_to_raw(wb[sheet_name])
            if raw_sheet is None:
                continue
            sheets_read.append(sheet_name)
            sheet_header_row, found = _detect_header_row(raw_sheet)
            if found:
                return raw_sheet, sheet_header_row, sheets_read
            if fallback is None:
                fallback = (raw_sheet, sheet_header_row)
    except Exception:
        return None, 0, sheets_read
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass

    if fallback is not None:
        return fallback[0], fallback[1], sheets_read
    return None, 0, sheets_read


def _is_cancelled_status(status: object) -> bool:
    text = normalize_arabic_text(status).lower()
    return bool(text) and any(normalize_arabic_text(w).lower() in text for w in CANCELLED_STATUS_WORDS)


def _read_receipt_workbook(path: Path) -> Optional[tuple[pd.DataFrame, int, list[str], dict]]:
    """Detect the electronic receipts workbook (tab 'بيانات الإيصالات') and read it.

    Returns (raw, header_row, sheets_read, receipt_info) or None when the tab is absent.
    receipt_info["status"] maps receipt number -> status taken from the all-receipts tab.
    """
    wb = None
    try:
        wb = load_workbook(filename=path, read_only=True, data_only=True)
        wanted_data = normalize_arabic_text(SHEET_RECEIPT_DATA)
        wanted_all = normalize_arabic_text(SHEET_RECEIPT_ALL)
        data_name = next((n for n in wb.sheetnames if normalize_arabic_text(n) == wanted_data), None)
        if data_name is None:
            return None
        all_name = next((n for n in wb.sheetnames if normalize_arabic_text(n) == wanted_all), None)
        raw = _sheet_to_raw(wb[data_name])
        if raw is None:
            return None
        header_row, _found = _detect_header_row(raw)
        sheets_read = [data_name]
        info: dict = {"status": {}, "sheet_all": all_name or "", "sheet_data": data_name}
        if all_name is not None:
            raw_all = _sheet_to_raw(wb[all_name])
            if raw_all is not None:
                all_header_row, _ = _detect_header_row(raw_all)
                headers = [normalize_arabic_text(v) for v in raw_all.iloc[all_header_row].tolist()]
                no_col = headers.index(normalize_arabic_text("رقم الإيصال")) if normalize_arabic_text("رقم الإيصال") in headers else None
                st_col = headers.index(normalize_arabic_text("الحالة")) if normalize_arabic_text("الحالة") in headers else None
                if no_col is not None and st_col is not None:
                    for _, row in raw_all.iloc[all_header_row + 1:].iterrows():
                        number = normalize_invoice_id(row.iloc[no_col])
                        if number:
                            info["status"][number] = normalize_cell(row.iloc[st_col])
                    sheets_read.append(all_name)
        return raw, header_row, sheets_read, info
    except Exception:
        return None
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def _identify_schema(headers: list[str], user_hint: str) -> str:
    norm_headers = {normalize_arabic_text(h) for h in headers if h}
    sap_hits = sum(1 for h in SAP_FIXED_HEADERS if normalize_arabic_text(h) in norm_headers)
    einv_hits = sum(1 for h in EINV_FIXED_HEADERS if normalize_arabic_text(h) in norm_headers)
    internal_id = normalize_arabic_text("الرقم الداخلى")
    electronic_id = normalize_arabic_text("الرقم الإلكترونى")
    if all(normalize_arabic_text(h) in norm_headers for h in ("رقم الإيصال", "إسم المشترى", "الإجمالى")):
        return SCHEMA_RECEIPT
    if einv_hits >= 8 and (internal_id in norm_headers or electronic_id in norm_headers):
        return SCHEMA_EINV
    if (
        sap_hits >= 10
        and normalize_arabic_text("رقم الفاتورة") in norm_headers
        and normalize_arabic_text("المبلغ الصافي") in norm_headers
    ):
        return SCHEMA_SAP
    return f"هيكل عام ({user_hint})"


def guess_source_type(path: Path) -> Optional[str]:
    """SOURCE_SAP / SOURCE_EINV when the headers are a known template, else None (e.g. a dump file)."""
    try:
        if path.suffix.lower() in (".xlsx", ".xlsm"):
            book = load_workbook(path, read_only=True, data_only=True)
            try:
                frames = [pd.DataFrame(list(ws.iter_rows(max_row=HEADER_SCAN_ROWS, values_only=True))) for ws in book]
            finally:
                book.close()
        elif path.suffix.lower() == ".csv":
            frames = [_read_csv_with_fallback(path).head(HEADER_SCAN_ROWS)]
        else:
            frames = list(pd.read_excel(path, sheet_name=None, header=None, nrows=HEADER_SCAN_ROWS).values())
        for raw in frames:
            if raw.empty:
                continue
            row, found = _detect_header_row(raw)
            if found:
                schema = _identify_schema([str(v) for v in raw.iloc[row] if not _is_blank(v)], "")
                if schema == SCHEMA_SAP:
                    return SOURCE_SAP
                if schema in (SCHEMA_EINV, SCHEMA_RECEIPT):
                    return SOURCE_EINV
    except Exception as exc:  # unreadable here: the comparison itself reports the real error
        log.warning("Could not read headers of %s: %s", path.name, exc)
    return None


def _find_column(df: pd.DataFrame, header: str) -> Optional[str]:
    target = normalize_arabic_text(header)
    return next((c for c in df.columns if normalize_arabic_text(c) == target), None)


def _detect_einv_direction(df: pd.DataFrame, transaction_type: str = "") -> str:
    """Detect whether an e-invoice file is 'sales' or 'purchases'."""
    tx_norm = normalize_arabic_text(transaction_type)
    if "شراء" in tx_norm or "purchase" in tx_norm:
        return "purchases"
    if "بيع" in tx_norm or "sale" in tx_norm:
        return "sales"

    seller_col = _find_column(df, "الرقم الضريبى للبائع")
    buyer_col = _find_column(df, "الرقم الضريبى للمشترى")
    if not seller_col or not buyer_col:
        return "sales"
    sellers = [normalize_cell(v, strip_id_separators=True) for v in df[seller_col] if not _is_blank(v)]
    buyers = [normalize_cell(v, strip_id_separators=True) for v in df[buyer_col] if not _is_blank(v)]
    top_seller = Counter(sellers).most_common(1)[0][1] if sellers else 0
    top_buyer = Counter(buyers).most_common(1)[0][1] if buyers else 0
    return "sales" if top_seller >= top_buyer else "purchases"


def _map_fixed_schema(
    raw_df: pd.DataFrame,
    column_map: dict[str, str],
    meta_columns: set[str],
    meta_label: str,
) -> tuple[dict[str, pd.Series], dict[str, str], list[str]]:
    standardized: dict[str, pd.Series] = {}
    mapped: dict[str, str] = {}
    unknown: list[str] = []
    norm_map = {normalize_arabic_text(k): v for k, v in column_map.items()}
    norm_meta = {normalize_arabic_text(m) for m in meta_columns}
    for orig_col in raw_df.columns:
        norm = normalize_arabic_text(orig_col)
        std = norm_map.get(norm)
        if not std:
            syn_std, recognized = map_to_standard_column(orig_col)
            if recognized and syn_std in EXTRA_FINANCIAL_COLUMNS:
                std = syn_std
        if std:
            mapped[orig_col] = std
            standardized.setdefault(std, raw_df[orig_col])
        elif norm in norm_meta:
            mapped[orig_col] = f"{meta_label} ({orig_col})"
        else:
            unknown.append(orig_col)
    return standardized, mapped, unknown


def load_invoice_file(
    path: Path,
    user_source_type: str,
    transaction_type: str = "",
    options: Optional["ComparisonOptions"] = None,
) -> LoadedSource:
    options = options or ComparisonOptions()
    if not path.exists() or not path.is_file():
        raise ComparisonError(f"الملف «{path.name}» غير موجود أو لا يمكن الوصول إليه.")
    if path.stat().st_size == 0:
        raise ComparisonError(f"الملف «{path.name}» فارغ (حجمه 0 بايت).")

    sheets_read: list[str] = []
    raw: Optional[pd.DataFrame] = None
    header_row = 0
    receipt_info: Optional[dict] = None

    if path.suffix.lower() == ".xlsx":
        receipt_book = _read_receipt_workbook(path)
        if receipt_book is not None:
            raw, header_row, sheets_read, receipt_info = receipt_book

    if raw is not None:
        pass
    elif path.suffix.lower() == ".csv":
        raw = _read_csv_with_fallback(path)
        raw = raw.dropna(how="all").dropna(axis=1, how="all")
        if raw.empty:
            raise ComparisonError(f"ملف CSV «{path.name}» فارغ.")
        raw = raw.reset_index(drop=True)
        raw.columns = range(raw.shape[1])
        header_row, _ = _detect_header_row(raw)
        sheets_read.append("CSV_Data")
    elif path.suffix.lower() == ".xlsx":
        raw, header_row, sheets_read = _read_xlsx_streaming(path)

    if raw is None:
        fallback: Optional[tuple[pd.DataFrame, int]] = None
        sheets_read = []
        try:
            with pd.ExcelFile(path) as workbook:
                for sheet_name in workbook.sheet_names:
                    raw_sheet = workbook.parse(sheet_name, header=None, dtype=object)
                    raw_sheet = raw_sheet.dropna(how="all").dropna(axis=1, how="all")
                    if raw_sheet.empty:
                        continue
                    sheets_read.append(sheet_name)
                    raw_sheet = raw_sheet.reset_index(drop=True)
                    raw_sheet.columns = range(raw_sheet.shape[1])
                    sheet_header_row, found = _detect_header_row(raw_sheet)
                    if found:
                        raw, header_row = raw_sheet, sheet_header_row
                        break
                    if fallback is None:
                        fallback = (raw_sheet, sheet_header_row)
        except Exception as exc:
            raise ComparisonError(f"تعذرت قراءة ملف Excel «{path.name}»؛ قد يكون تالفاً أو محمياً.") from exc
        if raw is None:
            if fallback is None:
                raise ComparisonError(f"الملف «{path.name}» فارغ ولا يحتوي على بيانات.")
            raw, header_row = fallback

    if header_row >= len(raw):
        raise ComparisonError(f"صف العناوين خارج نطاق البيانات في الملف «{path.name}».")

    headers_raw = raw.iloc[header_row].tolist()
    body = raw.iloc[header_row + 1:].reset_index(drop=True)

    col_series: dict[str, pd.Series] = {}
    clean_headers: list[str] = []
    for pos, header in enumerate(headers_raw):
        if pos >= body.shape[1]:
            continue
        name = "" if _is_blank(header) else " ".join(str(header).split())
        if not name:
            continue
        clean_headers.append(name)
        if name not in col_series:
            col_series[name] = body.iloc[:, pos]

    if not col_series:
        raise ComparisonError(f"لم يتم العثور على عناوين أعمدة واضحة في «{path.name}».")

    raw_df = pd.DataFrame(col_series).dropna(how="all").reset_index(drop=True)
    if raw_df.empty:
        raise ComparisonError(f"الملف «{path.name}» لا يحتوي على صفوف بيانات تحت العناوين.")

    schema_detected = _identify_schema(clean_headers, user_source_type)
    mapped_columns: dict[str, str] = {}
    unknown_columns: list[str] = []
    standardized_data: dict[str, pd.Series] = {}

    if schema_detected == SCHEMA_SAP:
        standardized_data, mapped_columns, unknown_columns = _map_fixed_schema(
            raw_df, SAP_COLUMN_MAP, SAP_META_COLUMNS, "بيان تفصيلي",
        )
        # both customer and supplier columns in one file: the transaction type decides which is the other party
        side = "مورد" if PURCHASE_TEXT in transaction_type else "عميل"
        for header, std in ((f"اسم ال{side}", COL_PARTY), (f"رقم التسجيل الضريبي ل{'لمورد' if side == 'مورد' else 'لعميل'}", COL_TAX_ID)):
            col_match = _find_column(raw_df, header)
            if col_match:
                standardized_data[std] = raw_df[col_match]
        for extra in SAP_RAW_EXTRAS:
            col_match = _find_column(raw_df, extra)
            if col_match:
                standardized_data[f"{RAW_PREFIX}{extra}"] = raw_df[col_match]

    elif schema_detected == SCHEMA_EINV:
        direction = _detect_einv_direction(raw_df, transaction_type)
        is_sales = direction == "sales"
        party_source = "إسم المشترى" if is_sales else "إسم البائع"
        tax_source = "الرقم الضريبى للمشترى" if is_sales else "الرقم الضريبى للبائع"
        schema_detected += " (مبيعات)" if is_sales else " (مشتريات)"
        einv_map = {
            "الرقم الداخلى": COL_INVOICE,
            "تاريخ الإصدار": COL_DATE,
            party_source: COL_PARTY,
            tax_source: COL_TAX_ID,
            "قيمة الفاتورة": COL_NET,
            "ضريبة القيمة المضافة": COL_VAT,
            "إجمالى الفاتورة": COL_TOTAL,
            "نوع المستند": COL_DOC_TYPE,
            "الحالة": COL_STATUS,
            "عملة الفاتورة": COL_CURRENCY,
            "تفاصيل": COL_ITEMS,
            "الخصم تحت حساب الضريبة": COL_WHT_DISCOUNT,
            "خصم الفاتورة": COL_INVOICE_DISCOUNT,
            "خصم إضافي": COL_EXTRA_DISCOUNT,
            "ضريبة الجدول النسبية": COL_TABLE_TAX,
            "الرسوم الأخرى": COL_OTHER_FEES,
        }
        standardized_data, mapped_columns, unknown_columns = _map_fixed_schema(
            raw_df, einv_map, EINV_META_COLUMNS, "بيان مرجعي",
        )

    elif schema_detected == SCHEMA_RECEIPT:
        standardized_data, mapped_columns, unknown_columns = _map_fixed_schema(
            raw_df, RECEIPT_COLUMN_MAP, RECEIPT_META_COLUMNS, "بيان مرجعي",
        )
        if receipt_info is not None and receipt_info["status"]:
            status_map = receipt_info["status"]
            invoice_series = standardized_data.get(COL_INVOICE)
            if invoice_series is not None and COL_STATUS not in standardized_data:
                standardized_data[COL_STATUS] = invoice_series.map(lambda v: status_map.get(normalize_invoice_id(v), ""))
                mapped_columns["الحالة (من تاب جميع الإيصالات)"] = COL_STATUS
        elif receipt_info is None:
            receipt_info = {"status": {}, "sheet_all": "", "sheet_data": ""}

    else:
        for orig_col in raw_df.columns:
            std_name, recognized = map_to_standard_column(orig_col)
            if recognized:
                mapped_columns[orig_col] = std_name
                standardized_data.setdefault(std_name, raw_df[orig_col])
            else:
                unknown_columns.append(orig_col)
                standardized_data.setdefault(orig_col, raw_df[orig_col])

    final_df = pd.DataFrame(standardized_data).reset_index(drop=True)
    excluded_total_rows = filled_party_rows = filled_date_rows = 0
    if COL_INVOICE in final_df.columns:
        # Total / Grand Total rows: text in the invoice column, or no invoice number and no (or "Total") party
        invoice_blank = final_df[COL_INVOICE].map(_is_blank)
        party_series = final_df[COL_PARTY] if COL_PARTY in final_df.columns else pd.Series([None] * len(final_df))
        party_blank = party_series.map(_is_blank)
        total_mask = (
            final_df[COL_INVOICE].map(_is_total_text)
            | (invoice_blank & (party_blank | party_series.map(_is_total_text)))
        )
        if options.fill_pivot_names and COL_PARTY in final_df.columns and not (
            schema_detected.startswith(SCHEMA_EINV) or schema_detected == SCHEMA_RECEIPT
        ):
            # Pivot export: the customer name is written once; never carry it into total/empty rows
            others = [c for c in final_df.columns if c != COL_PARTY]
            has_data = final_df[others].apply(lambda col: ~col.map(_is_blank)).any(axis=1) if others else party_blank & False
            carried = final_df[COL_PARTY].where(~total_mask & ~party_blank).ffill()
            to_fill = party_blank & ~total_mask & has_data & carried.notna()
            if to_fill.any():
                final_df.loc[to_fill, COL_PARTY] = carried[to_fill]
                filled_party_rows = int(to_fill.sum())
            if COL_DATE in final_df.columns:
                # the date is also written once per day group in pivot exports ("02/05/2026 Total" rows are skipped)
                date_blank = final_df[COL_DATE].map(_is_blank)
                carried_date = final_df[COL_DATE].where(~date_blank & ~total_mask).ffill()
                date_fill = date_blank & ~total_mask & has_data & carried_date.notna()
                if date_fill.any():
                    final_df.loc[date_fill, COL_DATE] = carried_date[date_fill]
                    filled_date_rows = int(date_fill.sum())
        if options.exclude_total_rows and total_mask.any():
            excluded_total_rows = int(total_mask.sum())
            final_df = final_df[~total_mask].reset_index(drop=True)
    key_cols = [c for c in (COL_INVOICE, COL_DATE, COL_PARTY) if c in final_df.columns]
    if key_cols:  # pivot "Grand Total" / empty trailer rows are not invoices
        no_key = pd.concat([final_df[c].map(_is_blank) for c in key_cols], axis=1).all(axis=1)
        final_df = final_df[~no_key].reset_index(drop=True)
    return LoadedSource(
        path=path,
        source_type=user_source_type,
        transaction_type=transaction_type,
        schema_detected=schema_detected,
        sheets_read=sheets_read,
        raw_row_count=len(raw_df),
        raw_columns=clean_headers,
        mapped_columns=mapped_columns,
        unknown_columns=unknown_columns,
        frame=final_df,
        receipt_info=receipt_info,
        excluded_total_rows=excluded_total_rows,
        filled_party_rows=filled_party_rows,
        filled_date_rows=filled_date_rows,
    )


# =============================================================================
# 4) Invoice merging engine and smart matching
# =============================================================================

@dataclass(frozen=True)
class ComparisonOptions:
    ignore_small_cent_differences: bool = True
    ignore_tax_id_separators: bool = True
    ignore_minor_text_typos: bool = True
    merge_exempt_and_taxable_lines: bool = True
    normalize_invoice_numbers: bool = True
    exclude_total_rows: bool = True
    fill_pivot_names: bool = True
    translate_names: bool = False  # EN -> AR before comparing party names (sends names to Google)
    cents_tolerance: Decimal = Decimal("0.05")
    party_similarity_threshold: float = PARTY_SIMILARITY_THRESHOLD
    selected_columns: tuple[str, ...] = tuple(COMPARABLE_COLUMNS)


@dataclass
class RowStyle:
    kind: str                          # pair | single | dup
    group_id: int
    diff_columns: frozenset = frozenset()


@dataclass
class LogEntry:
    timestamp: str
    category: str
    details: str


@dataclass
class DifferenceItem:
    period: str
    company_name: str
    transaction_type: str
    invoice_no: str
    invoice_date: str
    party_name: str
    tax_id: str
    diff_type: str
    diff_value: float
    source: str
    note: str
    signature: str


@dataclass
class ComparisonResult:
    label_1: str
    label_2: str
    columns: list[str]
    report_rows: list[dict]
    row_styles: list[RowStyle]
    matched_rows: list[dict]
    logs: list[LogEntry] = field(default_factory=list)
    compared_columns: list[str] = field(default_factory=list)
    ignored_columns: list[str] = field(default_factory=list)
    total_rows_1: int = 0
    total_rows_2: int = 0
    excluded_1: int = 0
    excluded_2: int = 0
    merged_invoices_1: int = 0
    merged_invoices_2: int = 0
    duplicates_1: int = 0
    duplicates_2: int = 0
    unique_1: int = 0
    unique_2: int = 0
    modified_count: int = 0
    only_1_count: int = 0
    only_2_count: int = 0
    vat_difference: Decimal = Decimal("0")
    total_difference: Decimal = Decimal("0")
    error_counter: Counter = field(default_factory=Counter)
    detected_period: str = ""
    difference_items: list[DifferenceItem] = field(default_factory=list)
    total_rows_excluded_1: int = 0
    total_rows_excluded_2: int = 0
    filled_party_rows_1: int = 0
    filled_party_rows_2: int = 0
    normalized_invoice_matches: int = 0
    exclude_total_rows_on: bool = False
    purchase_mode: bool = False
    extra_columns: list[str] = field(default_factory=list)
    ambiguous_links: int = 0

    @property
    def matched_count(self) -> int:
        return len(self.matched_rows)

    @property
    def duplicates_count(self) -> int:
        return self.duplicates_1 + self.duplicates_2

    @property
    def missing_count(self) -> int:
        return self.only_1_count + self.only_2_count

    @property
    def reviewed_invoices_count(self) -> int:
        return self.matched_count + self.modified_count + self.missing_count + self.duplicates_count

    @property
    def differences_total_count(self) -> int:
        return self.modified_count + self.missing_count + self.duplicates_count


def _is_similar_text(a: str, b: str, threshold: float = TEXT_SIMILARITY_THRESHOLD) -> bool:
    matcher = difflib.SequenceMatcher(None, a, b, autojunk=False)
    return (
        matcher.real_quick_ratio() >= threshold
        and matcher.quick_ratio() >= threshold
        and matcher.ratio() >= threshold
    )


def _item_similarity_score(item_a: str, item_b: str) -> float:
    na, nb = normalize_arabic_text(item_a), normalize_arabic_text(item_b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 100.0
    return round(difflib.SequenceMatcher(None, na, nb, autojunk=False).ratio() * 100, 1)


class CellComparator:
    def __init__(self, options: ComparisonOptions):
        self.options = options
        self.receipt_mode = False  # electronic receipts: retail buyers have no tax id
        self.purchase_mode = False  # purchases: invoice ids relate by invoice_link_kind (stricter than the core test)
        self.ignore_legal_form = False  # SAP vs dump: "شركة النور ش.م.م" is "النور"
        self.translator: Optional[Translator] = None
        self.translations: dict[tuple[str, str], str] = {}  # (english, arabic) -> translation that matched

    def party_ratio(self, a: str, b: str) -> float:
        ratio = party_similarity_ratio(a, b)
        if self.ignore_legal_form and _name_core(a) and _name_core(a) == _name_core(b):
            return 1.0
        threshold = self.options.party_similarity_threshold
        if not self.options.translate_names or ratio >= threshold:
            return ratio
        for english, arabic in ((a, b), (b, a)):
            if Translator.needs_translation(english) and not Translator.needs_translation(arabic):
                if self.translator is None:
                    self.translator = Translator()
                translated = self.translator.translate(english)
                translated_ratio = party_similarity_ratio(translated, arabic)
                if translated_ratio >= threshold:
                    self.translations[(english, arabic)] = translated
                    return translated_ratio
        return ratio

    def equal(self, column: str, a: str, b: str) -> bool:
        if a == b:
            return True
        if column == COL_INVOICE and self.purchase_mode and a and b:
            return self.options.normalize_invoice_numbers and invoice_link_kind(a, b) in STRONG_LINK_KINDS
        if column == COL_INVOICE and self.options.normalize_invoice_numbers and a and b:
            core = _core_invoice_number(a)
            if core and core == _core_invoice_number(b):
                return True
        if column == COL_TAX_ID and self.receipt_mode and (a in ("", "0") or b in ("", "0")):
            # retail receipt: empty buyer tax id (0) vs a text placeholder (e.g. "مبيعات افراد") in the dump
            other = b if a in ("", "0") else a
            return other in ("", "0") or not any(ch.isdigit() for ch in other)
        if column == COL_DATE:
            return False
        if column == COL_PARTY:
            if not a or not b:
                return False
            if normalize_party_name(a) == normalize_party_name(b):
                return True
            required = self.options.party_similarity_threshold if self.options.ignore_minor_text_typos else 1.0
            return self.party_ratio(a, b) >= required
        is_strict = column in STRICT_COLUMNS
        number_a = None if is_strict else parse_decimal(a)
        number_b = None if is_strict else parse_decimal(b)
        if number_a is not None and number_b is not None:
            return (
                self.options.ignore_small_cent_differences
                and abs(number_a - number_b) <= self.options.cents_tolerance
            )
        if not self.options.ignore_minor_text_typos or not a or not b:
            return False
        norm_a, norm_b = normalize_arabic_text(a), normalize_arabic_text(b)
        if norm_a == norm_b:
            return True
        if is_strict or number_a is not None or number_b is not None:
            return False
        return len(norm_a) > 3 and _is_similar_text(norm_a, norm_b)


def _row_key(row: dict, columns: list[str]) -> tuple:
    return tuple(row.get(column, "") for column in columns)


class InvoiceComparer:
    def __init__(self, options: ComparisonOptions, progress: Callable[[str], None] = lambda _msg: None):
        self.options = options
        self.progress = progress
        self.comparator = CellComparator(options)
        self.logs: list[LogEntry] = []
        self.cancelled_receipts: dict[str, str] = {}
        self._sap_side: Optional[int] = None  # 1 or 2 when the pair is SAP vs e-invoice

    def _wht_explains(self, row_1: dict, row_2: dict) -> bool:
        """SAP vs e-invoice: e-invoice total + withholding tax == SAP total is not a difference."""
        if self._sap_side is None:
            return False
        sap, einv = (row_1, row_2) if self._sap_side == 1 else (row_2, row_1)
        wht = abs(to_decimal(einv.get(COL_WHT_DISCOUNT, 0)))
        tolerance = self.options.cents_tolerance if self.options.ignore_small_cent_differences else _ZERO
        gap = to_decimal(einv.get(COL_TOTAL, 0)) + wht - to_decimal(sap.get(COL_TOTAL, 0))
        return wht != _ZERO and abs(gap) <= tolerance

    def _same(self, column: str, row_1: dict, row_2: dict) -> bool:
        if self.comparator.equal(column, row_1.get(column, ""), row_2.get(column, "")):
            return True
        if column not in (COL_TOTAL, COL_WHT_DISCOUNT) or not self._wht_explains(row_1, row_2):
            return False
        sap = row_1 if self._sap_side == 1 else row_2
        return column == COL_TOTAL or to_decimal(sap.get(COL_WHT_DISCOUNT, 0)) == _ZERO

    def _log_wht(self, row_1: dict, row_2: dict) -> None:
        if self._wht_explains(row_1, row_2):
            sap, einv = (row_1, row_2) if self._sap_side == 1 else (row_2, row_1)
            self._log(
                "إيضاح خصم تحت حساب الضريبة",
                f"الفاتورة ({sap.get(COL_INVOICE, '')}): إجمالي الإلكترونية {einv.get(COL_TOTAL, '')} + الخصم "
                f"{einv.get(COL_WHT_DISCOUNT, '')} = إجمالي SAP {sap.get(COL_TOTAL, '')} — لا يُعد اختلافاً",
            )

    def _log(self, category: str, details: str) -> None:
        self.logs.append(LogEntry(
            timestamp=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            category=category,
            details=details,
        ))

    @staticmethod
    def _is_receipt_source(source: LoadedSource) -> bool:
        return source.schema_detected.startswith(SCHEMA_RECEIPT)

    @staticmethod
    def _is_einvoice_source(source: LoadedSource) -> bool:
        return (
            source.schema_detected.startswith(SCHEMA_EINV)
            or source.schema_detected.startswith(SCHEMA_RECEIPT)
            or normalize_arabic_text(source.source_type) == normalize_arabic_text("الفاتورة الإلكترونية")
        )

    def _build_raw_records(
        self,
        source: LoadedSource,
        label: str,
    ) -> tuple[list[dict], int]:
        df = source.frame
        strip_tax = self.options.ignore_tax_id_separators
        has_tax_type = RAW_TAX_TYPE in df.columns
        has_tax_rate = RAW_TAX_RATE in df.columns
        has_total = COL_TOTAL in df.columns
        has_status = COL_STATUS in df.columns
        is_einv = self._is_einvoice_source(source)
        is_receipt = self._is_receipt_source(source)

        records: list[dict] = []
        excluded_count = 0
        has_tax_col = COL_TAX_ID in df.columns
        zero_filled_docs: list[str] = []
        retail_rows = retail_with_id = 0

        for idx, row in enumerate(df.to_dict("records"), start=1):
            inv_no = (
                normalize_invoice_id(row.get(COL_INVOICE, ""))
                if self.options.normalize_invoice_numbers
                else _literal_invoice_id(row.get(COL_INVOICE, ""))
            )
            inv_date = normalize_date(row.get(COL_DATE, ""))
            party = normalize_cell(row.get(COL_PARTY, ""))
            tax_id = normalize_cell(row.get(COL_TAX_ID, ""), strip_id_separators=strip_tax)
            doc_type = normalize_cell(row.get(COL_DOC_TYPE, ""))
            status = normalize_cell(row.get(COL_STATUS, ""))
            currency = normalize_cell(row.get(COL_CURRENCY, ""))
            item_name = normalize_cell(row.get(COL_ITEMS, ""))

            net_val = to_decimal(row.get(COL_NET, 0))
            wht_val = to_decimal(row.get(COL_WHT_DISCOUNT, 0))
            inv_disc_val = to_decimal(row.get(COL_INVOICE_DISCOUNT, 0))
            extra_disc_val = to_decimal(row.get(COL_EXTRA_DISCOUNT, 0))
            table_tax_val = to_decimal(row.get(COL_TABLE_TAX, 0))
            other_fees_val = to_decimal(row.get(COL_OTHER_FEES, 0))
            vat_val = to_decimal(row.get(COL_VAT, 0))
            tot_val = to_decimal(row.get(COL_TOTAL, 0)) if has_total else net_val + vat_val

            if is_receipt and has_status and _is_cancelled_status(status):
                excluded_count += 1  # logged once per receipt by _audit_receipts
                if inv_no:
                    self.cancelled_receipts.setdefault(inv_no, status)
                continue

            if is_einv and has_status and not (is_receipt and not status):
                if status.strip().lower() != "valid":
                    excluded_count += 1
                    display_inv = inv_no or f"صف #{idx}"
                    display_status = status if status else "غير محددة"
                    self._log(
                        "استبعاد فاتورة",
                        f"[{label}] تم استبعاد الفاتورة ({display_inv}) | الحالة: ({display_status}) | "
                        f"السبب: حالة الفاتورة ليست Valid (لن تُعد خطأ مطابقة)",
                    )
                    continue

            if has_tax_col:
                display_doc = inv_no or f"صف #{idx}"
                tax_digits = re.sub(r"\D", "", tax_id)
                if RETAIL_SALES_TEXT in normalize_arabic_text(party):
                    # "مبيعات أفراد": the registration number must be empty or 0
                    retail_rows += 1
                    if tax_digits.strip("0"):
                        retail_with_id += 1
                        if retail_with_id <= RETAIL_ALERT_LIMIT:
                            self._log(
                                "تنبيه مبيعات أفراد",
                                f"[{label}] مبيعات أفراد برقم تسجيل/رقم قومي غير صفري | المستند: ({display_doc}) | "
                                f"الصف: {idx} | التاريخ: {inv_date or 'غير محدد'} | الاسم: ({party}) | "
                                f"رقم التسجيل: ({tax_id}) | الإجمالي: {format_decimal(tot_val)}",
                            )
                    else:
                        tax_id = "0"
                elif not tax_id:
                    tax_id = "0"  # an empty registration number is treated as 0
                    zero_filled_docs.append(display_doc)

            tax_type = normalize_arabic_text(row.get(RAW_TAX_TYPE, "")) if has_tax_type else ""
            rate_raw = row.get(RAW_TAX_RATE, None) if has_tax_rate else None
            tax_rate = Decimal("-1") if _is_blank(rate_raw) else to_decimal(rate_raw)
            is_exempt = vat_val == _ZERO and (
                "معف" in tax_type
                or "exempt" in tax_type
                or tax_rate == _ZERO
                or not has_tax_type
            )

            records.append({
                COL_DATE: inv_date,
                COL_INVOICE: inv_no,
                COL_PARTY: party,
                COL_TAX_ID: tax_id,
                COL_EXEMPT_NET: net_val if is_exempt else _ZERO,
                COL_TAXABLE_NET: _ZERO if is_exempt else net_val,
                COL_NET: net_val,
                COL_WHT_DISCOUNT: wht_val,
                COL_INVOICE_DISCOUNT: inv_disc_val,
                COL_EXTRA_DISCOUNT: extra_disc_val,
                COL_TABLE_TAX: table_tax_val,
                COL_OTHER_FEES: other_fees_val,
                COL_VAT: vat_val,
                COL_TOTAL: tot_val,
                "_doc_type": doc_type,
                "_status": status,
                "_currency": currency,
                "_items": [item_name] if item_name else [],
                "_line_count": 1,
                "_src_row": idx,
                "_raw_signature": (
                    inv_no, inv_date, party, tax_id, format_decimal(net_val),
                    format_decimal(wht_val), format_decimal(inv_disc_val),
                    format_decimal(extra_disc_val), format_decimal(table_tax_val),
                    format_decimal(other_fees_val), format_decimal(vat_val),
                    format_decimal(tot_val), item_name,
                ),
            })
        self._log_registration_rules(label, zero_filled_docs, retail_rows, retail_with_id)
        return records, excluded_count

    def _log_registration_rules(self, label: str, zero_docs: list[str], retail_rows: int, retail_with_id: int) -> None:
        if retail_rows:
            overflow = max(0, retail_with_id - RETAIL_ALERT_LIMIT)
            self._log(
                "فحص مبيعات أفراد",
                f"[{label}] عدد سجلات مبيعات أفراد: {retail_rows} | بها رقم تسجيل/رقم قومي غير صفري: {retail_with_id}"
                + (f" (تم عرض أول {RETAIL_ALERT_LIMIT} تنبيهاً فقط)" if overflow else "")
                + ("" if retail_with_id else " | جميعها بدون رقم تسجيل (0) وهذا هو الوضع الصحيح"),
            )
        if zero_docs:
            self._log(
                "رقم التسجيل الفارغ = 0",
                f"[{label}] تم اعتبار رقم التسجيل الفارغ (0) في {len(zero_docs)} مستند",
            )
            chunk = 30
            for start in range(0, min(len(zero_docs), chunk * 20), chunk):
                part = zero_docs[start:start + chunk]
                self._log("رقم التسجيل الفارغ = 0", f"[{label}] المستندات: {' ، '.join(part)}")
            if len(zero_docs) > chunk * 20:
                self._log("رقم التسجيل الفارغ = 0", f"[{label}] تم عرض أول {chunk * 20} مستنداً فقط من أصل {len(zero_docs)}")

    def _prepare_invoices(
        self,
        source: LoadedSource,
        label: str,
    ) -> tuple[list[dict], list[dict], int, int]:
        raw_records, excluded_count = self._build_raw_records(source, label)

        if not self.options.merge_exempt_and_taxable_lines:
            seen: set[tuple] = set()
            unique_list: list[dict] = []
            dup_list: list[dict] = []
            for rec in raw_records:
                finalized = self._finalize_record(rec)
                invoice = rec[COL_INVOICE]
                if invoice and invoice in seen:
                    dup_list.append(finalized)
                else:
                    if invoice:
                        seen.add(invoice)
                    unique_list.append(finalized)
            return unique_list, dup_list, 0, excluded_count

        grouped: dict[tuple, list[dict]] = defaultdict(list)
        unkeyed: list[dict] = []
        for rec in raw_records:
            if not rec[COL_INVOICE]:
                unkeyed.append(rec)
                continue
            group_key = (rec[COL_INVOICE], rec[COL_DATE], normalize_party_name(rec[COL_PARTY]))
            grouped[group_key].append(rec)

        unique_invoices: list[dict] = []
        duplicate_invoices: list[dict] = []
        merged_count = 0

        for lines in grouped.values():
            if len(lines) == 1:
                unique_invoices.append(self._finalize_record(lines[0]))
                continue

            signatures = {ln["_raw_signature"] for ln in lines}
            if len(signatures) == 1:
                unique_invoices.append(self._finalize_record(lines[0]))
                for dup_line in lines[1:]:
                    duplicate_invoices.append(self._finalize_record(dup_line))
                self._log("تحذير تكرار", f"[{label}] الفاتورة ({lines[0][COL_INVOICE]}) مكررة حرفياً {len(lines)} مرات.")
                continue

            merged = dict(lines[0])
            for column in (
                COL_EXEMPT_NET,
                COL_TAXABLE_NET,
                COL_NET,
                COL_WHT_DISCOUNT,
                COL_INVOICE_DISCOUNT,
                COL_EXTRA_DISCOUNT,
                COL_TABLE_TAX,
                COL_OTHER_FEES,
                COL_VAT,
                COL_TOTAL,
            ):
                merged[column] = sum((ln[column] for ln in lines), _ZERO)
            merged["_line_count"] = len(lines)
            merged["_items"] = [item for ln in lines for item in ln["_items"]]
            if not merged[COL_TAX_ID]:
                merged[COL_TAX_ID] = next((ln[COL_TAX_ID] for ln in lines if ln[COL_TAX_ID]), "")
            merged_count += 1
            unique_invoices.append(self._finalize_record(merged))
            self._log(
                "دمج بنود فاتورة",
                f"[{label}] تم دمج {len(lines)} بنود للفاتورة ({merged[COL_INVOICE]}) | "
                f"معفي: {format_decimal(merged[COL_EXEMPT_NET])} | "
                f"خاضع: {format_decimal(merged[COL_TAXABLE_NET])} | "
                f"ضريبة: {format_decimal(merged[COL_VAT])} | "
                f"إجمالي: {format_decimal(merged[COL_TOTAL])}",
            )

        for rec in unkeyed:
            unique_invoices.append(self._finalize_record(rec))
        return unique_invoices, duplicate_invoices, merged_count, excluded_count

    @staticmethod
    def _finalize_record(rec: dict) -> dict:
        return {
            COL_DATE: rec[COL_DATE],
            COL_INVOICE: rec[COL_INVOICE],
            COL_PARTY: rec[COL_PARTY],
            COL_TAX_ID: rec[COL_TAX_ID],
            COL_EXEMPT_NET: format_decimal(rec[COL_EXEMPT_NET]),
            COL_TAXABLE_NET: format_decimal(rec[COL_TAXABLE_NET]),
            COL_NET: format_decimal(rec[COL_NET]),
            COL_WHT_DISCOUNT: format_decimal(rec[COL_WHT_DISCOUNT]),
            COL_INVOICE_DISCOUNT: format_decimal(rec[COL_INVOICE_DISCOUNT]),
            COL_EXTRA_DISCOUNT: format_decimal(rec[COL_EXTRA_DISCOUNT]),
            COL_TABLE_TAX: format_decimal(rec[COL_TABLE_TAX]),
            COL_OTHER_FEES: format_decimal(rec[COL_OTHER_FEES]),
            COL_VAT: format_decimal(rec[COL_VAT]),
            COL_TOTAL: format_decimal(rec[COL_TOTAL]),
            "_doc_type": rec["_doc_type"],
            "_status": rec["_status"],
            "_currency": rec["_currency"],
            "_items": rec["_items"],
            "_line_count": rec["_line_count"],
            "_src_row": rec.get("_src_row", ""),
        }

    def _resolve_columns(self, src_1: LoadedSource, src_2: LoadedSource) -> tuple[list[str], list[str], list[str]]:
        selected = [c for c in COMPARABLE_COLUMNS if c in self.options.selected_columns]
        ignored = [c for c in COMPARABLE_COLUMNS if c not in self.options.selected_columns]
        if not selected:
            raise ComparisonError("لم يتم تحديد أي عمود للمقارنة. اختر عموداً واحداً على الأقل.")
        if self._sap_side is not None:  # SAP vs e-invoice: party name + tax id are always compared
            forced = [c for c in (COL_PARTY, COL_TAX_ID) if c in src_1.frame.columns and c in src_2.frame.columns]
            selected = [c for c in COMPARABLE_COLUMNS if c in selected or c in forced]
            ignored = [c for c in ignored if c not in forced]
            purchases = PURCHASE_TEXT in src_1.transaction_type + src_2.transaction_type
            self._log(
                "قاعدة الربط الإجباري",
                "مشتريات: اسم البائع ↔ اسم المورد، والرقم الضريبي للبائع ↔ رقم تسجيل المورد" if purchases
                else "مبيعات: اسم المشتري ↔ اسم العميل، والرقم الضريبي للمشتري ↔ رقم تسجيل العميل",
            )

        all_present_1 = set(src_1.frame.columns)
        all_present_2 = set(src_2.frame.columns)
        columns: list[str] = []
        missing: list[str] = []
        for c in selected:
            if c in all_present_1 and c in all_present_2:
                columns.append(c)
            elif c in EXTRA_FINANCIAL_COLUMNS and (c in all_present_1 or c in all_present_2):
                columns.append(c)
            else:
                missing.append(c)

        if not columns:
            raise ComparisonError(
                "الأعمدة التي حددتها غير موجودة في الملفين معاً.\n\n"
                f"الأعمدة المحددة: {', '.join(selected)}\n\n"
                f"أعمدة الملف الأول: {', '.join(src_1.raw_columns)}\n"
                f"أعمدة الملف الثاني: {', '.join(src_2.raw_columns)}"
            )
        return columns, ignored, missing

    def compare(
        self,
        path_1: Path,
        path_2: Path,
        label_1: str,
        label_2: str,
        tx_type_1: str = "",
        tx_type_2: str = "",
        company_name: str = "شركة غير محددة",
        period: str = "",
    ) -> ComparisonResult:
        self.logs.clear()
        tx_desc = f" | النوع: [{tx_type_1 or 'غير محدد'} ↔ {tx_type_2 or 'غير محدد'}]"
        self._log("إصدار البرنامج", f"ميزان v{APP_VERSION} (آخر تحديث {LAST_UPDATE})")
        self._log("بدء العملية", f"بدء مقارنة [{label_1}] مع [{label_2}]{tx_desc}")

        self.progress("جاري قراءة الملف الأول وتحليل هيكله...")
        src_1 = load_invoice_file(path_1, label_1, tx_type_1, self.options)
        self._log_source("1", path_1, src_1)

        self.progress("جاري قراءة الملف الثاني وتحليل هيكله...")
        src_2 = load_invoice_file(path_2, label_2, tx_type_2, self.options)
        self._log_source("2", path_2, src_2)

        self._log_option_status(src_1, src_2)
        self.cancelled_receipts = {}
        receipt_mode = self._is_receipt_source(src_1) or self._is_receipt_source(src_2)
        self.comparator.receipt_mode = receipt_mode
        purchase_mode = PURCHASE_TEXT in (tx_type_1 or "") and PURCHASE_TEXT in (tx_type_2 or "")
        self.comparator.purchase_mode = purchase_mode
        kinds = [label_1.split(" (")[0], label_2.split(" (")[0]]
        self._sap_side = kinds.index(SOURCE_SAP) + 1 if set(kinds) == {SOURCE_SAP, SOURCE_EINV} else None
        self.comparator.ignore_legal_form = set(kinds) == {SOURCE_SAP, SOURCE_DUMP}
        self.comparator.translations.clear()
        columns, ignored, missing = self._resolve_columns(src_1, src_2)
        self._log("الأعمدة المقارَنة", ", ".join(columns))
        if ignored:
            self._log("الأعمدة المتجاهلة", ", ".join(ignored))
        if missing:
            self._log("تحذير أعمدة ناقصة", f"أعمدة محددة لكنها غير موجودة في الملفين وتم تجاهلها: {', '.join(missing)}")

        has_breakdown = any(
            col in src.frame.columns for src in (src_1, src_2) for col in (RAW_TAX_TYPE, RAW_TAX_RATE)
        )
        display_columns = list(columns)
        if has_breakdown and COL_NET in display_columns:
            net_idx = display_columns.index(COL_NET)
            display_columns[net_idx:net_idx] = [COL_EXEMPT_NET, COL_TAXABLE_NET]
        # discount / fee columns are shown whenever either side has them, compared or not
        for extra in (COL_WHT_DISCOUNT, COL_INVOICE_DISCOUNT, COL_EXTRA_DISCOUNT, COL_OTHER_FEES):
            if extra not in display_columns and (extra in src_1.frame.columns or extra in src_2.frame.columns):
                at = next((i for i, c in enumerate(display_columns) if c in (COL_VAT, COL_TOTAL)), len(display_columns))
                display_columns.insert(at, extra)

        self.progress("جاري تجميع البنود المعفاة والخاضعة وتنظيف الفواتير...")
        rows_1, duplicates_1, merged_1, excluded_1 = self._prepare_invoices(src_1, label_1)
        rows_2, duplicates_2, merged_2, excluded_2 = self._prepare_invoices(src_2, label_2)

        if receipt_mode:
            receipt_is_first = self._is_receipt_source(src_1)
            self._audit_receipts(
                src_1 if receipt_is_first else src_2,
                label_1 if receipt_is_first else label_2,
                label_2 if receipt_is_first else label_1,
                [*rows_2, *duplicates_2] if receipt_is_first else [*rows_1, *duplicates_1],
            )

        candidate_dates = [r.get(COL_DATE, "") for r in (*rows_1, *rows_2) if r.get(COL_DATE)]
        resolved_period = normalize_period(period, candidate_dates)

        result = ComparisonResult(
            label_1=label_1,
            label_2=label_2,
            columns=display_columns,
            report_rows=[],
            row_styles=[],
            matched_rows=[],
            logs=self.logs,
            compared_columns=columns,
            ignored_columns=ignored + missing,
            total_rows_1=src_1.raw_row_count,
            total_rows_2=src_2.raw_row_count,
            excluded_1=excluded_1,
            excluded_2=excluded_2,
            merged_invoices_1=merged_1,
            merged_invoices_2=merged_2,
            duplicates_1=len(duplicates_1),
            duplicates_2=len(duplicates_2),
            unique_1=len(rows_1),
            unique_2=len(rows_2),
            detected_period=resolved_period,
            total_rows_excluded_1=src_1.excluded_total_rows,
            total_rows_excluded_2=src_2.excluded_total_rows,
            filled_party_rows_1=src_1.filled_party_rows,
            filled_party_rows_2=src_2.filled_party_rows,
            exclude_total_rows_on=self.options.exclude_total_rows,
            purchase_mode=purchase_mode,
        )
        normalized_pairs: list[tuple[str, str]] = []
        if purchase_mode:
            self._log_purchase_mode(label_1, label_2, rows_1, rows_2, columns)

        self._log_status_and_currency(label_1, rows_1, is_einv=self._is_einvoice_source(src_1))
        self._log_status_and_currency(label_2, rows_2, is_einv=self._is_einvoice_source(src_2))

        compare_order = sorted(columns, key=lambda c: 0 if c in STRICT_COLUMNS else 1)
        invoice_col = COL_INVOICE if COL_INVOICE in columns else None
        block_col = next((c for c in BLOCK_COLUMN_PRIORITY if c in columns), None)

        # --- Stage 1: exact matches ---
        self.progress("جاري البحث عن الفواتير المتطابقة تماماً...")
        index_2: dict[tuple, deque] = defaultdict(deque)
        for j, row in enumerate(rows_2):
            index_2[_row_key(row, columns)].append(j)

        used_2: set[int] = set()
        matched: list[tuple[int, dict]] = []
        unmatched_1: list[int] = []
        for i, row in enumerate(rows_1):
            bucket = index_2.get(_row_key(row, columns))
            if bucket:
                j_match = bucket.popleft()
                used_2.add(j_match)
                matched.append((i, self._merge_display_amounts(row, rows_2[j_match])))
            else:
                unmatched_1.append(i)

        # --- Stage 1b: tolerant matches ---
        fuzzy_enabled = self.options.ignore_small_cent_differences or self.options.ignore_minor_text_typos
        if fuzzy_enabled and unmatched_1:
            self.progress("جاري تطبيق قواعد التسامح الذكي (القروش والإملاء وتشابه الأسماء)...")

            def block_key(row: dict) -> Optional[str]:
                if block_col and row.get(block_col):
                    return normalize_arabic_text(row[block_col])
                return None

            blocks: dict[Optional[str], list[int]] = defaultdict(list)
            for j, row in enumerate(rows_2):
                if j not in used_2:
                    blocks[block_key(row)].append(j)

            still_unmatched: list[int] = []
            for i in unmatched_1:
                row_1 = rows_1[i]
                for j in blocks.get(block_key(row_1), ()):
                    if j in used_2:
                        continue
                    row_2 = rows_2[j]
                    if all(self._same(c, row_1, row_2) for c in compare_order):
                        used_2.add(j)
                        matched.append((i, self._merge_display_amounts(row_1, row_2)))
                        self._log_wht(row_1, row_2)
                        break
                else:
                    still_unmatched.append(i)
            unmatched_1 = still_unmatched

        # --- Stage 1c: second pass, match by the core invoice number (option) ---
        if self.options.normalize_invoice_numbers and invoice_col and unmatched_1 and not purchase_mode:
            self.progress("جاري مطابقة الفواتير بعد توحيد صيغة أرقامها (الرقم الجوهري)...")
            core_2: dict[str, list[int]] = defaultdict(list)
            for j, row in enumerate(rows_2):
                if j not in used_2:
                    core = _core_invoice_number(row.get(COL_INVOICE, ""))
                    if core:
                        core_2[core].append(j)
            core_1_count = Counter(_core_invoice_number(rows_1[i].get(COL_INVOICE, "")) for i in unmatched_1)
            still_after_core: list[int] = []
            for i in unmatched_1:
                row_1 = rows_1[i]
                core = _core_invoice_number(row_1.get(COL_INVOICE, ""))
                candidates_2 = [j for j in core_2.get(core, ()) if j not in used_2] if core else []
                if core and len(candidates_2) == 1 and core_1_count[core] == 1:
                    j = candidates_2[0]
                    row_2 = rows_2[j]
                    if all(self._same(c, row_1, row_2) for c in compare_order):
                        used_2.add(j)
                        matched.append((i, self._merge_display_amounts(row_1, row_2)))
                        self._log_wht(row_1, row_2)
                        normalized_pairs.append((row_1.get(COL_INVOICE, ""), row_2.get(COL_INVOICE, "")))
                        continue
                still_after_core.append(i)
            unmatched_1 = still_after_core

        matched.sort(key=lambda item: item[0])
        result.matched_rows = [row for _, row in matched]

        # --- Stage 2: analyse different / missing invoices ---
        self.progress("جاري تحليل الفواتير المختلفة والناقصة...")
        remaining_2 = [j for j in range(len(rows_2)) if j not in used_2]
        typos_on = self.options.ignore_minor_text_typos

        def index_key(column: str, value: str) -> tuple[str, str]:
            if column == COL_PARTY:
                return column, normalize_party_name(value)
            return column, (normalize_arabic_text(value) if typos_on else value)

        value_index: dict[tuple, list[int]] = defaultdict(list)
        for j in remaining_2:
            for column in columns:
                value = rows_2[j].get(column, "")
                if value and value != "0":
                    value_index[index_key(column, value)].append(j)

        core_index_2: dict[str, list[int]] = defaultdict(list)
        if self.options.normalize_invoice_numbers and invoice_col:
            for j in remaining_2:
                core = _core_invoice_number(rows_2[j].get(COL_INVOICE, ""))
                if core:
                    core_index_2[core].append(j)

        purchase_links: dict[int, tuple[int, dict]] = {}
        ambiguous_1: dict[int, str] = {}
        ambiguous_2: dict[int, str] = {}
        if purchase_mode:
            self.progress("جاري ربط فواتير الشراء بالمفتاح المركب (المورد + الرقم + المبالغ + التاريخ)...")
            purchase_links, ambiguous_1, ambiguous_2 = self._link_purchase_invoices(
                rows_1, rows_2, unmatched_1, remaining_2, label_1, label_2,
            )
            result.ambiguous_links = len(ambiguous_1)

        min_score = min(MIN_PAIR_SCORE, float(len(columns)))
        # rows of side 2 by invoice number: the only ones whose invoice column can count as equal
        invoice_index: dict[str, set[int]] = defaultdict(set)
        if invoice_col and not purchase_mode:
            for j in remaining_2:
                number = rows_2[j].get(COL_INVOICE, "")
                invoice_index[normalize_invoice_id(number)].add(j)
                if _core_invoice_number(number):
                    invoice_index[_core_invoice_number(number)].add(j)
        pairs: list[tuple] = []
        paired_2: set[int] = set()
        late_matched: list[dict] = []

        for i in unmatched_1:
            row_1 = rows_1[i]
            if purchase_mode:
                link = purchase_links.get(i)
                best_j, best_score = (link[0], 99.0) if link else (None, 0.0)
                core_1 = ""
                candidates = set()
            else:
                candidates = set()
            for column in ([] if purchase_mode else columns):
                value = row_1.get(column, "")
                if value and value != "0":
                    candidates.update(value_index.get(index_key(column, value), ()))
            if not purchase_mode:
                core_1 = _core_invoice_number(row_1.get(COL_INVOICE, "")) if core_index_2 else ""
                if core_1:
                    candidates.update(core_index_2.get(core_1, ()))
                best_j, best_score = None, 0.0
            number = row_1.get(COL_INVOICE, "")
            same_number: set[int] = set()
            if invoice_col and number and not purchase_mode:
                same_number = invoice_index.get(normalize_invoice_id(number), set()) | invoice_index.get(
                    _core_invoice_number(number) or normalize_invoice_id(number), set())

            def score_of(j: int) -> float:
                row_2 = rows_2[j]
                score = float(sum(1 for c in columns if row_1.get(c, "") != "" and self._same(c, row_1, row_2)))
                if invoice_col and row_1.get(invoice_col, "") != "" and row_1.get(invoice_col, "") == row_2.get(invoice_col, ""):
                    score += 2.0
                elif core_1 and core_1 == _core_invoice_number(row_2.get(COL_INVOICE, "")):
                    score += 2.0
                return score

            # same-number rows first: any other row scores at most len(columns) - 1
            for group in (sorted(same_number), None):
                if group is None:
                    if best_score > sum(row_1.get(c, "") != "" for c in columns) - 1 and same_number:
                        break
                    group = sorted(candidates - same_number)
                for j in group:
                    if j in paired_2:
                        continue
                    score = score_of(j)
                    # ties keep the earliest row, as a single ordered pass would
                    if score > best_score or (score == best_score and best_j is not None and j < best_j):
                        best_score, best_j = score, j

            if best_j is not None and best_score >= min_score:
                paired_2.add(best_j)
                row_2 = rows_2[best_j]
                diff_columns = [c for c in columns if not self._same(c, row_1, row_2)]
                self._log_wht(row_1, row_2)
                invoice_1, invoice_2 = row_1.get(COL_INVOICE, ""), row_2.get(COL_INVOICE, "")
                normalized_note = ""
                if purchase_mode:
                    kind = invoice_link_kind(invoice_1, invoice_2)
                    if invoice_1 != invoice_2 and kind in STRONG_LINK_KINDS and self.options.normalize_invoice_numbers:
                        normalized_pairs.append((invoice_1, invoice_2))
                        normalized_note = f"تمت مطابقة رقمي الفاتورة بعد توحيد الصيغة: «{invoice_1}» ≈ «{invoice_2}»"
                elif core_1 and invoice_1 != invoice_2 and core_1 == _core_invoice_number(invoice_2):
                    normalized_pairs.append((invoice_1, invoice_2))
                    normalized_note = f"تمت مطابقة رقمي الفاتورة بعد توحيد الصيغة: «{invoice_1}» ≈ «{invoice_2}»"
                if not diff_columns:
                    late_matched.append(self._merge_display_amounts(row_1, row_2))
                    continue

                details = []
                numeric_diff_sum = _ZERO
                for column in diff_columns:
                    result.error_counter[column] += 1
                    val_1 = row_1.get(column, "")
                    val_2 = row_2.get(column, "")
                    if column == COL_PARTY:
                        sim_pct = round(self.comparator.party_ratio(val_1, val_2) * 100.0, 1)
                        text = (
                            f"{column}: [{label_1}: «{val_1 or 'فارغ'}» ≠ {label_2}: «{val_2 or 'فارغ'}»] "
                            f"(نسبة التشابه: {sim_pct}% < {self.options.party_similarity_threshold * 100:.0f}%)"
                        )
                    else:
                        text = f"{column}: ({val_1} ≠ {val_2})"
                        if column not in STRICT_COLUMNS:
                            n1, n2 = parse_decimal(val_1), parse_decimal(val_2)
                            if n1 is not None and n2 is not None:
                                diff = n1 - n2
                                numeric_diff_sum += abs(diff)
                                if column == COL_VAT:
                                    result.vat_difference += diff
                                elif column == COL_TOTAL:
                                    result.total_difference += diff
                                text += f" [فرق: {diff:+,.2f}]"
                    details.append(text)

                extra_notes = self._build_context_notes(row_1, row_2)
                note_text = f"اختلاف في: {' | '.join(details)}"
                if extra_notes:
                    note_text += f" ({' ؛ '.join(extra_notes)})"
                if normalized_note:
                    note_text += f" ({normalized_note})"
                pairs.append(("paired", row_1, row_2, note_text, diff_columns, float(numeric_diff_sum)))
            else:
                extra_notes = self._build_context_notes(row_1, None)
                note_text = f"موجودة في [{label_1}] فقط — لا يوجد ما يماثلها في [{label_2}]"
                if i in ambiguous_1:
                    note_text += f" | ⚠️ {ambiguous_1[i]}"
                if extra_notes:
                    note_text += f" ({' ؛ '.join(extra_notes)})"
                tot_val = float(to_decimal(row_1.get(COL_TOTAL, 0)))
                pairs.append(("only_1", row_1, None, note_text, [], tot_val))

        result.matched_rows.extend(late_matched)

        for j in remaining_2:
            if j not in paired_2:
                row_2 = rows_2[j]
                extra_notes = self._build_context_notes(None, row_2)
                note_text = f"موجودة في [{label_2}] فقط — لا يوجد ما يماثلها في [{label_1}]"
                if j in ambiguous_2:
                    note_text += f" | ⚠️ {ambiguous_2[j]}"
                if extra_notes:
                    note_text += f" ({' ؛ '.join(extra_notes)})"
                tot_val = float(to_decimal(row_2.get(COL_TOTAL, 0)))
                pairs.append(("only_2", None, row_2, note_text, [], tot_val))

        # --- Build report rows & structured difference items ---
        self.progress("جاري تجهيز صفوف التقرير...")
        group_id = 0
        name_1, name_2 = src_1.path.name, src_2.path.name
        if purchase_mode:
            result.extra_columns = self._purchase_headers(label_1, label_2)[0]

        def extras_for(pair_no: int, first: Optional[dict], second: Optional[dict], diff_cols=None, note_text: str = "") -> dict:
            if not purchase_mode:
                return {}
            return self._purchase_extras(pair_no, first, second, label_1, label_2, name_1, name_2, diff_cols, note_text)

        for kind, row_1, row_2, note, diff_columns, diff_val in pairs:
            group_id += 1
            if kind == "paired":
                result.modified_count += 1
                pair_extras = extras_for(group_id, row_1, row_2, diff_columns)
                result.report_rows.append({**row_1, REPORT_SOURCE_COL: label_1, REPORT_NOTE_COL: note, **pair_extras})
                result.row_styles.append(RowStyle("pair", group_id, frozenset(diff_columns)))
                result.report_rows.append({**row_2, REPORT_SOURCE_COL: label_2, REPORT_NOTE_COL: "⬆️ مقارنة بالصف أعلاه", **pair_extras})
                result.row_styles.append(RowStyle("pair", group_id, frozenset(diff_columns)))
                diff_type = "اختلاف بيانات/مبالغ (" + "، ".join(diff_columns) + ")"
                result.difference_items.append(self._make_diff_item(
                    resolved_period, company_name, tx_type_1 or tx_type_2,
                    row_1, diff_type, diff_val, f"{label_1} ↔ {label_2}", note,
                ))
            elif kind == "only_1":
                result.only_1_count += 1
                result.report_rows.append({**row_1, REPORT_SOURCE_COL: label_1, REPORT_NOTE_COL: note, **extras_for(group_id, row_1, None, None, note)})
                result.row_styles.append(RowStyle("single", group_id))
                result.difference_items.append(self._make_diff_item(
                    resolved_period, company_name, tx_type_1,
                    row_1, f"موجودة في [{label_1}] فقط", diff_val, label_1, note,
                ))
            else:
                result.only_2_count += 1
                result.report_rows.append({**row_2, REPORT_SOURCE_COL: label_2, REPORT_NOTE_COL: note, **extras_for(group_id, None, row_2, None, note)})
                result.row_styles.append(RowStyle("single", group_id))
                result.difference_items.append(self._make_diff_item(
                    resolved_period, company_name, tx_type_2,
                    row_2, f"موجودة في [{label_2}] فقط", diff_val, label_2, note,
                ))

        for label, tx_lbl, dup_rows in ((label_1, tx_type_1, duplicates_1), (label_2, tx_type_2, duplicates_2)):
            for row in dup_rows:
                group_id += 1
                note_dup = f"⚠️ فاتورة مكررة داخل [{label}]"
                is_first = label == label_1
                result.report_rows.append({
                    **row,
                    REPORT_SOURCE_COL: label,
                    REPORT_NOTE_COL: note_dup,
                    **extras_for(group_id, row if is_first else None, None if is_first else row, None, note_dup),
                })
                result.row_styles.append(RowStyle("dup", group_id))
                result.difference_items.append(self._make_diff_item(
                    resolved_period, company_name, tx_lbl,
                    row, "فاتورة مكررة", float(to_decimal(row.get(COL_TOTAL, 0))), label, note_dup,
                ))

        for (english, arabic), translated in self.comparator.translations.items():
            self._log("ترجمة اسم", f"تمت ترجمة «{english}» إلى «{translated}» وطابقت «{arabic}»")
        if self.comparator.translator is not None:
            self.comparator.translator.save()
        result.normalized_invoice_matches = len(normalized_pairs)
        if self.options.normalize_invoice_numbers:
            self._log(
                "توحيد أرقام الفواتير",
                f"تمت مطابقة {len(normalized_pairs)} فاتورة/إيصال بعد توحيد صيغة الرقم (الرقم الجوهري)",
            )
            for number_1, number_2 in normalized_pairs[:100]:
                self._log("مطابقة بعد توحيد الرقم", f"[{label_1}] «{number_1}» ≈ [{label_2}] «{number_2}»")
            if len(normalized_pairs) > 100:
                self._log("مطابقة بعد توحيد الرقم", f"تم عرض أول 100 حالة فقط من أصل {len(normalized_pairs)}")
        self._log(
            "ملخص النتائج",
            f"متطابقة: {result.matched_count} | مختلفة: {result.modified_count} | "
            f"ناقصة: {result.missing_count} | مكررة: {result.duplicates_count} | "
            f"مستبعدة: {excluded_1 + excluded_2} | مدمجة (معفي/خاضع): {merged_1 + merged_2}",
        )
        return result

    @staticmethod
    def _make_diff_item(
        period: str,
        company_name: str,
        tx_type: str,
        row: dict,
        diff_type: str,
        diff_value: float,
        source: str,
        note: str,
    ) -> DifferenceItem:
        inv_no = str(row.get(COL_INVOICE, ""))
        inv_date = str(row.get(COL_DATE, ""))
        party = str(row.get(COL_PARTY, ""))
        tax_id = str(row.get(COL_TAX_ID, ""))
        sig_src = f"{period}|{company_name}|{inv_no}|{inv_date}|{party}|{diff_type}|{note}"
        sig = hashlib.sha256(sig_src.encode("utf-8")).hexdigest()[:16]
        return DifferenceItem(
            period=period,
            company_name=company_name,
            transaction_type=tx_type,
            invoice_no=inv_no,
            invoice_date=inv_date,
            party_name=party,
            tax_id=tax_id,
            diff_type=diff_type,
            diff_value=round(diff_value, 2),
            source=source,
            note=note,
            signature=sig,
        )

    # ------------------------------------------------------------------ purchases: composite-key linking
    def _log_purchase_mode(self, label_1: str, label_2: str, rows_1: list[dict], rows_2: list[dict], columns: list[str]) -> None:
        self._log(
            "وضع مقارنة المشتريات",
            "الربط بالمفتاح المركب: المورد (الرقم الضريبي) + رقم الفاتورة (كمعرّف نصي) + المبالغ + التاريخ، "
            "ولا يعتمد على ترتيب الصفوف. التشابه النصي يُستخدم لأسماء الموردين فقط ولا يُثبت تطابق رقم الفاتورة.",
        )
        for column, title in ((COL_PARTY, "اسم البائع/المورد"), (COL_TAX_ID, "الرقم الضريبي للبائع/المورد")):
            if column not in columns:
                self._log("تحذير مشتريات", f"عمود {title} غير موجود في أحد الملفين، لذلك لن تتم مقارنته")
        for label, rows in ((label_1, rows_1), (label_2, rows_2)):
            counts = Counter(r.get(COL_INVOICE, "") for r in rows if r.get(COL_INVOICE))
            repeated = {number: count for number, count in counts.items() if count > 1}
            if repeated:
                self._log(
                    "تكرار رقم فاتورة داخل المصدر",
                    f"[{label}] {len(repeated)} رقم فاتورة يتكرر في سجلات مختلفة (موردون/تواريخ مختلفة): "
                    + " ، ".join(f"{n} ×{c}" for n, c in list(repeated.items())[:30]),
                )

    def _purchase_evidence(self, row_1: dict, row_2: dict) -> Optional[dict]:
        """Evidence that two purchase rows are the same invoice; None when it is not enough to link them."""
        kind = invoice_link_kind(row_1.get(COL_INVOICE, ""), row_2.get(COL_INVOICE, ""))
        money = 0
        for column in (COL_TOTAL, COL_NET, COL_VAT):
            v1, v2 = row_1.get(column, ""), row_2.get(column, "")
            if v1 not in ("", "0") and v2 not in ("", "0") and self._same(column, row_1, row_2):
                money += 1
        gap = _date_gap_days(row_1.get(COL_DATE, ""), row_2.get(COL_DATE, ""))
        near = gap is not None and gap <= PURCHASE_NEAR_DAYS
        t1, t2 = _tax_digits(row_1.get(COL_TAX_ID, "")).strip("0"), _tax_digits(row_2.get(COL_TAX_ID, "")).strip("0")
        tax = "unknown" if not (t1 and t2) else ("equal" if t1 == t2 else "different")
        n1, n2 = row_1.get(COL_PARTY, ""), row_2.get(COL_PARTY, "")
        name_ok = bool(n1 and n2 and self.comparator.party_ratio(n1, n2) >= self.options.party_similarity_threshold)

        if kind in STRONG_LINK_KINDS and self.options.normalize_invoice_numbers or kind == "exact":
            accept = money >= 1 or (gap is not None and gap <= 5) or tax == "equal"
            if tax == "different" and money == 0:
                accept = False
        elif kind == "suffix" and self.options.normalize_invoice_numbers:
            accept = money >= 2 or (money >= 1 and near and tax == "equal")
        else:
            accept = (money >= 2 and near and (tax != "different" or name_ok)) or (money == 3 and gap is None and tax == "equal")
        if not accept:
            return None
        level = {"exact": 4, "format": 4, "numeric_core": 3, "digits": 3, "suffix": 2}.get(kind, 0)
        if level == 4 and tax == "different" and not name_ok and money == 0:
            return None
        score = (
            level * 100 + money * 20
            + {"equal": 15, "unknown": 0, "different": -30}[tax]
            + (10 - min(gap, 10) if gap is not None else 0)
            + (5 if name_ok else 0)
        )
        return {"kind": kind, "money": money, "gap": gap, "tax": tax, "name_ok": name_ok, "score": score}

    def _link_purchase_invoices(
        self, rows_1: list[dict], rows_2: list[dict], idx_1: list[int], idx_2: list[int],
        label_1: str, label_2: str,
    ) -> tuple[dict[int, tuple[int, dict]], dict[int, str], dict[int, str]]:
        """One-to-one assignment by score (best pairs first), independent of row order.

        A pair is linked only when its best score clearly beats every rival of both rows;
        otherwise both rows stay unlinked and are listed for manual review (no guessing).
        """
        by_money: dict[tuple, list[int]] = defaultdict(list)
        by_tail: dict[str, list[int]] = defaultdict(list)
        by_tax: dict[str, list[int]] = defaultdict(list)

        def money_keys(row: dict):
            for column in (COL_TOTAL, COL_NET, COL_VAT):
                value = row.get(column, "")
                if value not in ("", "0"):
                    base = int(float(parse_decimal(value) or 0))
                    for bucket in (base - 1, base, base + 1):
                        yield (column, bucket)

        def tail_keys(row: dict):
            digits = _digits_only(row.get(COL_INVOICE, ""))
            if len(digits) >= 2:
                yield digits[-3:]

        for j in idx_2:
            for key in money_keys(rows_2[j]):
                by_money[key].append(j)
            for key in tail_keys(rows_2[j]):
                by_tail[key].append(j)
            tax = _tax_digits(rows_2[j].get(COL_TAX_ID, "")).strip("0")
            if tax:
                by_tax[tax].append(j)

        candidates: list[tuple[float, int, int, dict]] = []
        for i in idx_1:
            row_1 = rows_1[i]
            pool: set[int] = set()
            for column in (COL_TOTAL, COL_NET, COL_VAT):
                value = row_1.get(column, "")
                if value not in ("", "0"):
                    pool.update(by_money.get((column, int(float(parse_decimal(value) or 0))), ()))
            for key in tail_keys(row_1):
                pool.update(by_tail.get(key, ()))
            for j in pool:
                evidence = self._purchase_evidence(row_1, rows_2[j])
                if evidence:
                    candidates.append((evidence["score"], i, j, evidence))

        per_1: dict[int, list[tuple[float, int]]] = defaultdict(list)
        per_2: dict[int, list[tuple[float, int]]] = defaultdict(list)
        for score, i, j, _ev in candidates:
            per_1[i].append((score, j))
            per_2[j].append((score, i))

        links: dict[int, tuple[int, dict]] = {}
        ambiguous_1: dict[int, str] = {}
        ambiguous_2: dict[int, str] = {}
        done_1: set[int] = set()
        done_2: set[int] = set()
        for score, i, j, evidence in sorted(candidates, key=lambda item: (-item[0], item[1], item[2])):
            if i in done_1 or j in done_2:
                continue
            rivals = [sc for sc, jj in per_1[i] if jj != j and jj not in done_2]
            rivals += [sc for sc, ii in per_2[j] if ii != i and ii not in done_1]
            if rivals and max(rivals) >= score - PURCHASE_AMBIGUITY_GAP:
                reason = "يوجد أكثر من فاتورة محتملة المقابلة بنفس القوة، لم يتم الربط تلقائياً لتفادي الربط الخاطئ (راجع LOG)"
                ambiguous_1[i] = reason
                ambiguous_2[j] = reason
                done_1.add(i)
                done_2.add(j)
                self._log(
                    "ربط ملتبس يحتاج مراجعة يدوية",
                    f"[{label_1}] «{rows_1[i].get(COL_INVOICE, '')}» ↔ [{label_2}] «{rows_2[j].get(COL_INVOICE, '')}» "
                    f"| درجة الربط {score:.0f} ومنافس قريب {max(rivals):.0f} | المورد: «{rows_1[i].get(COL_PARTY, '')}» "
                    f"| الإجمالي: {rows_1[i].get(COL_TOTAL, '')}",
                )
                continue
            links[i] = (j, evidence)
            done_1.add(i)
            done_2.add(j)
        # report every link that is not backed by a matching invoice number (needs a human look)
        weak = [(i, j, ev) for i, (j, ev) in links.items() if ev["kind"] not in STRONG_LINK_KINDS]
        for i, j, ev in weak[:100]:
            self._log(
                "ربط بدون تطابق رقم الفاتورة",
                f"[{label_1}] «{rows_1[i].get(COL_INVOICE, '')}» ↔ [{label_2}] «{rows_2[j].get(COL_INVOICE, '')}» "
                f"| {LINK_KIND_LABELS[ev['kind']]} | تطابق مبالغ: {ev['money']}/3 | فرق التاريخ: "
                f"{'غير معروف' if ev['gap'] is None else str(ev['gap']) + ' يوم'} | الرقم الضريبي: "
                f"{ {'equal': 'متطابق', 'different': 'مختلف', 'unknown': 'غير متاح'}[ev['tax']] }",
            )
        if len(weak) > 100:
            self._log("ربط بدون تطابق رقم الفاتورة", f"تم عرض أول 100 حالة فقط من أصل {len(weak)}")
        return links, ambiguous_1, ambiguous_2

    # ------------------------------------------------------------------ purchases: report columns
    @staticmethod
    def _purchase_titles(label: str) -> tuple[str, str, str]:
        short = label.split(" (")[0]
        if "إلكترون" in label:
            return "رقم الفاتورة الإلكترونية", "اسم البائع", "الرقم الضريبي للبائع"
        if "SAP" in label:
            return "رقم الفاتورة في SAP", "اسم المورد", "رقم التسجيل الضريبي للمورد"
        return f"رقم الفاتورة في {short}", f"اسم البائع/المورد في {short}", f"الرقم الضريبي في {short}"

    def _purchase_headers(self, label_1: str, label_2: str) -> tuple[list[str], tuple[int, int]]:
        order = (2, 1) if ("إلكترون" in label_2 and "إلكترون" not in label_1) else (1, 2)
        titles = {1: self._purchase_titles(label_1), 2: self._purchase_titles(label_2)}
        first, second = titles[order[0]], titles[order[1]]
        headers = [
            PURCHASE_LINK_ID_COL, first[0], second[0], first[1], second[1], first[2], second[2],
            PURCHASE_INVOICE_RESULT_COL, PURCHASE_NAME_RESULT_COL, PURCHASE_TAX_RESULT_COL,
            PURCHASE_DIFF_TYPE_COL, PURCHASE_BASIS_COL, PURCHASE_SOURCES_COL,
        ]
        return headers, order

    def _purchase_extras(
        self, pair_no: int, row_1: Optional[dict], row_2: Optional[dict], label_1: str, label_2: str,
        file_1: str, file_2: str, diff_columns: Optional[list[str]] = None, note: str = "",
    ) -> dict[str, str]:
        headers, order = self._purchase_headers(label_1, label_2)
        sides = {1: row_1, 2: row_2}
        labels = {1: label_1, 2: label_2}
        files = {1: file_1, 2: file_2}
        short = {k: v.split(" (")[0] for k, v in labels.items()}
        a, b = order
        extras = {h: "" for h in headers}
        extras[headers[0]] = f"P{pair_no:03d}"
        for pos, side in zip((1, 2), (a, b)):
            row = sides[side]
            extras[headers[pos]] = row.get(COL_INVOICE, "") if row else "—"
            extras[headers[2 + pos]] = row.get(COL_PARTY, "") if row else "—"
            extras[headers[4 + pos]] = row.get(COL_TAX_ID, "") if row else "—"
        sources = []
        for side in (a, b):
            row = sides[side]
            sources.append(f"{short[side]}: {files[side]} (السطر {row.get('_src_row', '؟')} بعد صف العناوين)" if row else f"{short[side]}: —")
        extras[PURCHASE_SOURCES_COL] = " | ".join(sources)

        if row_1 is None or row_2 is None:
            own = 1 if row_1 is not None else 2
            other = 2 if own == 1 else 1
            text = f"❌ غير موجودة في {short[other]}"
            extras[PURCHASE_INVOICE_RESULT_COL] = extras[PURCHASE_NAME_RESULT_COL] = extras[PURCHASE_TAX_RESULT_COL] = text
            extras[PURCHASE_DIFF_TYPE_COL] = f"موجودة في {short[own]} فقط" if not note.startswith("⚠️ فاتورة مكررة") else "فاتورة مكررة"
            extras[PURCHASE_BASIS_COL] = "لا توجد فاتورة مقابلة" + (" | " + note.split("⚠️ ", 1)[1] if "⚠️ " in note and "مكررة" not in note else "")
            return extras

        evidence = self._purchase_evidence(row_1, row_2) or {}
        kind = evidence.get("kind", invoice_link_kind(row_1.get(COL_INVOICE, ""), row_2.get(COL_INVOICE, "")))
        inv_1, inv_2 = row_1.get(COL_INVOICE, ""), row_2.get(COL_INVOICE, "")
        if inv_1 == inv_2:
            extras[PURCHASE_INVOICE_RESULT_COL] = "✅ متطابق"
        elif kind in STRONG_LINK_KINDS and self.options.normalize_invoice_numbers:
            extras[PURCHASE_INVOICE_RESULT_COL] = f"✅ متطابق بعد التوحيد ({LINK_KIND_LABELS[kind]})"
        else:
            extras[PURCHASE_INVOICE_RESULT_COL] = "❌ مختلف (الربط تم بالمورد والمبالغ والتاريخ وليس بالرقم)"

        name_1, name_2 = row_1.get(COL_PARTY, ""), row_2.get(COL_PARTY, "")
        if not name_1 and not name_2:
            extras[PURCHASE_NAME_RESULT_COL] = "— لا توجد بيانات اسم"
        elif not name_1 or not name_2:
            missing_side = 1 if not name_1 else 2
            extras[PURCHASE_NAME_RESULT_COL] = f"⚠️ الاسم فارغ في {short[missing_side]}"
        elif name_1 == name_2:
            extras[PURCHASE_NAME_RESULT_COL] = "✅ متطابق"
        elif normalize_party_name(name_1) == normalize_party_name(name_2):
            extras[PURCHASE_NAME_RESULT_COL] = "✅ متطابق بعد التطبيع"
        else:
            ratio = self.comparator.party_ratio(name_1, name_2)
            pct = round(ratio * 100.0, 1)
            ok = ratio >= self.options.party_similarity_threshold
            extras[PURCHASE_NAME_RESULT_COL] = f"✅ متقارب ({pct}%)" if ok else f"❌ مختلف ({pct}%)"

        tax_1, tax_2 = _tax_digits(row_1.get(COL_TAX_ID, "")), _tax_digits(row_2.get(COL_TAX_ID, ""))
        has_1, has_2 = bool(tax_1.strip("0")), bool(tax_2.strip("0"))
        if not has_1 and not has_2:
            extras[PURCHASE_TAX_RESULT_COL] = "— لا توجد بيانات رقم ضريبي"
        elif has_1 != has_2:
            extras[PURCHASE_TAX_RESULT_COL] = f"⚠️ الرقم الضريبي غير موجود في {short[2 if has_1 else 1]}"
        elif tax_1 == tax_2:
            same = row_1.get(COL_TAX_ID, "") == row_2.get(COL_TAX_ID, "")
            extras[PURCHASE_TAX_RESULT_COL] = "✅ متطابق" if same else "✅ متطابق بعد التطبيع"
        else:
            extras[PURCHASE_TAX_RESULT_COL] = "❌ مختلف"

        types: list[str] = []
        if extras[PURCHASE_INVOICE_RESULT_COL].startswith("❌"):
            types.append(COL_INVOICE)
        types += [c for c in (diff_columns or []) if c not in types]
        extras[PURCHASE_DIFF_TYPE_COL] = "، ".join(types) if types else "لا يوجد اختلاف"
        if evidence:
            gap = evidence["gap"]
            extras[PURCHASE_BASIS_COL] = (
                f"{LINK_KIND_LABELS[evidence['kind']]} | تطابق مبالغ: {evidence['money']}/3 | فرق التاريخ: "
                f"{'غير معروف' if gap is None else str(gap) + ' يوم'} | الرقم الضريبي: "
                f"{ {'equal': 'متطابق', 'different': 'مختلف', 'unknown': 'غير متاح'}[evidence['tax']] }"
            )
        else:
            extras[PURCHASE_BASIS_COL] = LINK_KIND_LABELS.get(kind, "")
        return extras

    def _log_option_status(self, src_1: LoadedSource, src_2: LoadedSource) -> None:
        opts = self.options

        def state(flag: bool) -> str:
            return "مفعّل" if flag else "معطّل"

        self._log(
            "خيار توحيد أرقام الفواتير",
            f"{state(opts.normalize_invoice_numbers)} | " + (
                "مطابقة على مرحلتين: مباشرة ثم بالرقم الجوهري (يُعرض عدد الحالات المتأثرة في نهاية السجل)"
                if opts.normalize_invoice_numbers else "مقارنة الأرقام حرفياً بعد إزالة المسافات الطرفية فقط"
            ),
        )
        self._log(
            "خيار استبعاد صفوف الإجماليات",
            f"{state(opts.exclude_total_rows)} | الصفوف المستبعدة: "
            f"[{src_1.path.name}] {src_1.excluded_total_rows} ، [{src_2.path.name}] {src_2.excluded_total_rows}",
        )
        self._log(
            "خيار تعبئة أسماء Pivot",
            f"{state(opts.fill_pivot_names)} | الصفوف التي تمت تعبئة اسمها: "
            f"[{src_1.path.name}] {src_1.filled_party_rows} ، [{src_2.path.name}] {src_2.filled_party_rows} | "
            f"الصفوف التي تمت تعبئة تاريخها: "
            f"[{src_1.path.name}] {src_1.filled_date_rows} ، [{src_2.path.name}] {src_2.filled_date_rows}",
        )

    @staticmethod
    def _receipt_sort_key(number: str) -> tuple[str, int]:
        groups = re.findall(r"\d+", number)
        if not groups:
            return number, -1
        return re.sub(r"\d+$", "", number), int(groups[-1])

    def _audit_receipts(self, src: LoadedSource, label: str, other_label: str, other_rows: list[dict]) -> None:
        """LOG entries for cancelled receipts and gaps in the receipt-number sequence."""
        info = src.receipt_info or {}
        status_map: dict[str, str] = dict(info.get("status", {}))
        other_numbers = {r.get(COL_INVOICE, "") for r in other_rows if r.get(COL_INVOICE)}
        other_cores = {_core_invoice_number(n) for n in other_numbers} - {""}

        def in_other_file(number: str) -> bool:
            # with number normalization on, "E.Re-2026- 1930" in the dump is receipt 1930
            if number in other_numbers:
                return True
            return self.options.normalize_invoice_numbers and _core_invoice_number(number) in other_cores

        present = {normalize_invoice_id(v) for v in src.frame[COL_INVOICE] if not _is_blank(v)} if COL_INVOICE in src.frame.columns else set()

        # --- 1) cancelled receipts: state of each one + its presence in the other file ---
        cancelled = dict(self.cancelled_receipts)
        for number, status in status_map.items():
            if _is_cancelled_status(status):
                cancelled.setdefault(number, status)
        for number in sorted(cancelled, key=self._receipt_sort_key):
            where = "موجود في تاب بيانات الإيصالات" if number in present else "غير موجود في تاب بيانات الإيصالات (يظهر في تاب جميع الإيصالات فقط)"
            if in_other_file(number):
                self._log(
                    "إيصال لاغي مدرج بالتفريغ",
                    f"[{label}] الإيصال رقم ({number}) حالته ({cancelled[number]}) أي إيصال لاغي، {where} — "
                    f"ومع ذلك تم إدراجه بالخطأ في [{other_label}] ويجب حذفه من التفريغ",
                )
            else:
                self._log(
                    "إيصال لاغي",
                    f"[{label}] الإيصال رقم ({number}) حالته ({cancelled[number]}) أي إيصال لاغي، {where} — "
                    f"وهو غير مدرج في [{other_label}] وهذا وضع طبيعي للإيصال اللاغي",
                )
        if not cancelled:
            self._log("إيصالات لاغية", f"[{label}] لا توجد إيصالات بحالة لاغي في الملف")

        # --- 2) sequence check on the receipt-number column ---
        sequences: dict[str, set[int]] = defaultdict(set)
        for number in present:
            prefix, value = self._receipt_sort_key(number)
            if value >= 0:
                sequences[prefix].add(value)
        usable = {prefix: values for prefix, values in sequences.items() if len(values) >= 2}
        if not usable:
            self._log("فحص تسلسل الإيصالات", f"[{label}] لم يتم فحص التسلسل: لا توجد أرقام إيصالات رقمية كافية")
            return
        total_missing = 0
        for prefix, values in sorted(usable.items()):
            low, high = min(values), max(values)
            missing = sorted(set(range(low, high + 1)) - values)
            shown_prefix = f"البادئة ({prefix}) " if prefix else ""
            self._log(
                "فحص تسلسل الإيصالات",
                f"[{label}] {shown_prefix}من {low} إلى {high} | عدد الأرقام الموجودة: {len(values)} | "
                f"عدد الأرقام المفقودة: {len(missing)}",
            )
            total_missing += len(missing)
            for number_value in missing[:150]:
                number = f"{prefix}{number_value}"
                status = next((st for key, st in status_map.items() if self._receipt_sort_key(key) == (prefix, number_value)), None)
                in_other = in_other_file(number)
                if status is not None and _is_cancelled_status(status):
                    state = f"موجود في الملف الإلكتروني كإيصال لاغي (الحالة: {status})"
                elif status is not None:
                    state = f"موجود في تاب جميع الإيصالات بحالة ({status}) لكنه غير موجود في تاب بيانات الإيصالات"
                else:
                    state = "غير موجود نهائياً في الملف الإلكتروني (لا كإيصال صحيح ولا كإيصال لاغي)"
                other_state = f"مدرج في [{other_label}]" if in_other else f"غير مدرج في [{other_label}]"
                self._log(
                    "فجوة في تسلسل الإيصالات",
                    f"[{label}] الرقم المفقود ({number}) بين {self._neighbors(sorted(values), number_value)} | "
                    f"{state} | {other_state}",
                )
            if len(missing) > 150:
                self._log("فجوة في تسلسل الإيصالات", f"[{label}] تم عرض أول 150 رقماً مفقوداً فقط من أصل {len(missing)}")
        if total_missing == 0:
            self._log("فحص تسلسل الإيصالات", f"[{label}] التسلسل سليم ولا توجد أرقام مفقودة")

    @staticmethod
    def _neighbors(sorted_values: list[int], missing_value: int) -> str:
        before = max((v for v in sorted_values if v < missing_value), default=None)
        after = min((v for v in sorted_values if v > missing_value), default=None)
        return f"({before}) و ({after})"

    def _log_source(self, number: str, path: Path, src: LoadedSource) -> None:
        tx_info = f" | نوع المعاملة: {src.transaction_type}" if src.transaction_type else ""
        self._log(
            f"قراءة ملف {number}",
            f"الملف: {path.name}{tx_info} | الشيتات: {', '.join(src.sheets_read)} | "
            f"الهيكل: {src.schema_detected} | الصفوف: {src.raw_row_count}",
        )
        self._log(
            f"ربط أعمدة {number}",
            ", ".join(f"{k} -> {v}" for k, v in src.mapped_columns.items()) or "لا يوجد",
        )
        if src.unknown_columns:
            self._log(f"أعمدة غير معروفة {number}", ", ".join(src.unknown_columns))

    def _log_status_and_currency(self, label: str, rows: list[dict], *, is_einv: bool = False) -> None:
        if not is_einv:
            invalid_docs = [
                r[COL_INVOICE] for r in rows
                if r["_status"] and normalize_arabic_text(r["_status"]) not in VALID_STATUSES
            ]
            if invalid_docs:
                self._log(
                    "تنبيه حالة مستند",
                    f"[{label}] توجد {len(invalid_docs)} فاتورة بحالة غير معتمدة/ملغاة: {', '.join(invalid_docs[:15])}",
                )
        foreign_docs = [r[COL_INVOICE] for r in rows if r["_currency"] and r["_currency"].upper() != "EGP"]
        if foreign_docs:
            self._log(
                "تنبيه عملة أجنبية",
                f"[{label}] توجد {len(foreign_docs)} فاتورة بعملة غير EGP: {', '.join(foreign_docs[:15])}",
            )

    @staticmethod
    def _merge_display_amounts(row_1: dict, row_2: dict) -> dict:
        out = dict(row_1)
        out["_other_total"], out["_other_vat"] = row_2.get(COL_TOTAL, "0"), row_2.get(COL_VAT, "0")
        out["_other_wht"] = row_2.get(COL_WHT_DISCOUNT, "0")
        if to_decimal(row_1.get(COL_EXEMPT_NET, 0)) == _ZERO and to_decimal(row_1.get(COL_TAXABLE_NET, 0)) == _ZERO:
            out[COL_EXEMPT_NET] = row_2.get(COL_EXEMPT_NET, "0")
            out[COL_TAXABLE_NET] = row_2.get(COL_TAXABLE_NET, "0")
        return out

    @staticmethod
    def _build_context_notes(row_1: Optional[dict], row_2: Optional[dict]) -> list[str]:
        notes: list[str] = []
        for row in (row_1, row_2):
            if not row:
                continue
            if row.get("_line_count", 1) > 1:
                notes.append(
                    f"مُجمّعة من {row['_line_count']} بنود "
                    f"(معفي: {row[COL_EXEMPT_NET]} / خاضع: {row[COL_TAXABLE_NET]})"
                )
            status = row.get("_status", "")
            if status and status.strip().lower() != "valid" and normalize_arabic_text(status) not in VALID_STATUSES:
                notes.append(f"حالة الفاتورة الإلكترونية: {status}")
            currency = row.get("_currency", "")
            if currency and currency.upper() != "EGP":
                notes.append(f"العملة: {currency}")
        if row_1 and row_2 and row_1.get("_items") and row_2.get("_items"):
            confidence = _item_similarity_score(" ".join(row_1["_items"]), " ".join(row_2["_items"]))
            if confidence > 0:
                notes.append(f"نسبة ثقة تطابق الصنف: {confidence}%")
        return notes


# =============================================================================
# 5) Persistent review store, Master Sheet & Multi-Month aggregation
# =============================================================================

HISTORY_FILENAME = "invoice_matcher_history.json"
REVIEWS_FILENAME = "invoice_matcher_reviews.json"
HISTORY_MAX_ENTRIES = 500
HISTORY_VISIBLE_ENTRIES = 100
REVIEWS_MAX_ENTRIES = 1000


def _storage_candidates(filename: str) -> list[Path]:
    return [app_data_dir() / filename]


def load_history() -> list[dict]:
    for path in _storage_candidates(HISTORY_FILENAME):
        try:
            if not path.exists():
                continue
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if isinstance(data, list):
            return [
                entry for entry in data
                if isinstance(entry, dict) and "file_1" in entry and "file_2" in entry
            ]
    return []


def save_history(entries: list[dict]) -> bool:
    payload = json.dumps(entries[-HISTORY_MAX_ENTRIES:], ensure_ascii=False, indent=2)
    for path in _storage_candidates(HISTORY_FILENAME):
        try:
            temp_path = path.with_suffix(".tmp")
            temp_path.write_text(payload, encoding="utf-8")
            os.replace(temp_path, path)
            return True
        except OSError:
            continue
    return False


HISTORY_DETAIL_KEYS = (
    "file_1_path", "file_2_path", "file_1_type", "file_2_type",
    "file_3", "file_3_path", "file_3_type",
    "report_path", "company_name", "period", "summary",
)

FILE_STATE_AVAILABLE = "available"
FILE_STATE_MISSING = "missing"
FILE_STATE_UNRECORDED = "unrecorded"


def add_history_entry(file_1: str, file_2: str, **details: object) -> None:
    """Append a history entry.

    `file_1` / `file_2` keep their original meaning (file names), so old history files stay valid.
    Optional details (full paths, source types, report path, ...) are stored only when provided.
    """
    entries = load_history()
    entry: dict = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "file_1": file_1,
        "file_2": file_2,
    }
    for key in HISTORY_DETAIL_KEYS:
        value = details.get(key)
        if value not in (None, ""):
            entry[key] = str(value)
    entries.append(entry)
    save_history(entries)


def classify_file_state(path_text: str) -> str:
    """Return whether a stored path is available, missing, or was never recorded."""
    if not path_text:
        return FILE_STATE_UNRECORDED
    try:
        return FILE_STATE_AVAILABLE if Path(path_text).exists() else FILE_STATE_MISSING
    except (OSError, ValueError):
        return FILE_STATE_MISSING


def _parse_history_timestamp(text: object) -> Optional[datetime]:
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return datetime.strptime(str(text), pattern)
        except ValueError:
            continue
    return None


def find_review_for_entry(entry: dict, reviews: list[dict]) -> Optional[dict]:
    """Find the saved review that belongs to a history entry (used for entries saved by older versions)."""
    candidates = [
        review for review in reviews
        if review.get("file_1_name") == entry.get("file_1") and review.get("file_2_name") == entry.get("file_2")
    ]
    if not candidates:
        return None
    target = _parse_history_timestamp(entry.get("timestamp"))
    if target is None:
        return candidates[-1]

    def distance(review: dict) -> float:
        stamp = _parse_history_timestamp(review.get("timestamp"))
        return abs((stamp - target).total_seconds()) if stamp else float("inf")

    return min(candidates, key=distance)


def _guess_sibling_file(report_path_text: str, file_name: str) -> str:
    """Older entries stored only file names; reports are saved next to the first file by default."""
    if not report_path_text or not file_name:
        return ""
    try:
        candidate = Path(report_path_text).parent / file_name
        return str(candidate) if candidate.is_file() else ""
    except (OSError, ValueError):
        return ""


def describe_history_entry(entry: dict, reviews: Optional[list[dict]] = None) -> dict:
    """Turn a raw history entry into a display model (never raises for missing / moved files)."""
    reviews = reviews or []
    report_path = str(entry.get("report_path", "") or "")
    company = str(entry.get("company_name", "") or "")
    period = str(entry.get("period", "") or "")
    summary = str(entry.get("summary", "") or "")

    if not (report_path and company and summary):
        review = find_review_for_entry(entry, reviews)
        if review:
            report_path = report_path or str(review.get("report_path", "") or "")
            company = company or str(review.get("company_name", "") or "")
            period = period or str(review.get("period", "") or "")
            summary = summary or str(review.get("notes_summary", "") or "")

    files: list[dict] = []
    for slot in (1, 2, 3):
        name = str(entry.get(f"file_{slot}", "") or "")
        if not name:
            continue
        path_text = str(entry.get(f"file_{slot}_path", "") or "")
        guessed = False
        if not path_text:
            path_text = _guess_sibling_file(report_path, name)
            guessed = bool(path_text)
        kind = str(entry.get(f"file_{slot}_type", "") or "")
        if kind not in SOURCE_TYPES:
            kind = ""
        files.append({
            "kind": kind,
            "label": kind or ("الملف الأول", "الملف الثاني", "الملف الثالث")[slot - 1],
            "name": name,
            "path": path_text,
            "state": classify_file_state(path_text),
            "guessed": guessed,
        })

    kinds = [item["kind"] for item in files]
    if len(files) in (2, 3) and all(kinds):
        title = "  ↔  ".join(item["kind"] for item in files)
    else:
        title = "  ↔  ".join(shorten_filename(item["name"], 22) for item in files) or "مقارنة"

    return {
        "timestamp": str(entry.get("timestamp", "") or ""),
        "title": title,
        "subtitle": "  •  ".join(part for part in (company, period) if part),
        "summary": summary,
        "report": {
            "label": "تقرير المقارنة (Excel Report)",
            "name": Path(report_path).name if report_path else "",
            "path": report_path,
            "state": classify_file_state(report_path),
        },
        "files": files,
    }


def load_saved_reviews() -> list[dict]:
    for path in _storage_candidates(REVIEWS_FILENAME):
        try:
            if not path.exists():
                continue
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return [r for r in data if isinstance(r, dict) and "review_id" in r]
        except (OSError, ValueError):
            continue
    return []


def save_reviews(records: list[dict]) -> bool:
    payload = json.dumps(records[-REVIEWS_MAX_ENTRIES:], ensure_ascii=False, indent=2)
    for path in _storage_candidates(REVIEWS_FILENAME):
        try:
            temp_path = path.with_suffix(".tmp")
            temp_path.write_text(payload, encoding="utf-8")
            os.replace(temp_path, path)
            return True
        except OSError:
            continue
    return False


def build_review_record(
    result: ComparisonResult,
    company_name: str,
    transaction_type: str,
    period: str,
    file_1_name: str,
    file_2_name: str,
    report_path: Optional[Path] = None,
) -> dict:
    clean_company = (company_name or "").strip() or "شركة غير محددة"
    clean_period = normalize_period(period, [result.detected_period])
    notes_parts = []
    if result.modified_count:
        notes_parts.append(f"اختلافات: {result.modified_count}")
    if result.missing_count:
        notes_parts.append(f"ناقصة: {result.missing_count} ({result.only_1_count}/{result.only_2_count})")
    if result.duplicates_count:
        notes_parts.append(f"مكررة: {result.duplicates_count}")
    if result.excluded_1 + result.excluded_2:
        notes_parts.append(f"مستبعدة غير Valid: {result.excluded_1 + result.excluded_2}")
    if result.error_counter:
        top_cols = "، ".join(f"{col} ({cnt})" for col, cnt in result.error_counter.most_common(4))
        notes_parts.append(f"أعمدة الاختلاف: {top_cols}")
    summary_note = " | ".join(notes_parts) if notes_parts else "مطابقة كاملة بدون ملاحظات"

    run_fingerprint = hashlib.sha256(
        f"{clean_company}|{transaction_type}|{clean_period}|{file_1_name}|{file_2_name}|"
        f"{result.matched_count}|{result.modified_count}|{result.missing_count}|{result.duplicates_count}".encode("utf-8")
    ).hexdigest()[:16]

    return {
        "review_id": f"REV-{datetime.now().strftime('%Y%m%d%H%M%S')}-{run_fingerprint[:6]}",
        "fingerprint": run_fingerprint,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "company_name": clean_company,
        "transaction_type": transaction_type,
        "period": clean_period,
        "file_1_name": file_1_name,
        "file_2_name": file_2_name,
        "reviewed_invoices_count": result.reviewed_invoices_count,
        "matched_count": result.matched_count,
        "differences_count": result.differences_total_count,
        "modified_count": result.modified_count,
        "missing_count": result.missing_count,
        "duplicates_count": result.duplicates_count,
        "notes_summary": summary_note,
        "vat_difference": float(result.vat_difference),
        "total_difference": float(result.total_difference),
        "report_path": str(report_path) if report_path else "",
        "difference_items": [asdict(item) for item in result.difference_items],
        "logs": [asdict(entry) for entry in result.logs],
    }


def persist_review_record(record: dict) -> list[dict]:
    """Save a review record without duplicating an identical run while allowing multiple files per month."""
    records = load_saved_reviews()
    fp = record.get("fingerprint")
    if fp and any(existing.get("fingerprint") == fp for existing in records):
        for idx, existing in enumerate(records):
            if existing.get("fingerprint") == fp:
                records[idx] = {**existing, "report_path": record.get("report_path") or existing.get("report_path", "")}
                break
        save_reviews(records)
        return records

    records.append(record)
    save_reviews(records)
    return records


def build_master_sheet_rows(records: list[dict]) -> list[dict]:
    """Build rows for the Master Sheet from saved review records without re-running comparisons."""
    rows: list[dict] = []
    for rec in records:
        rows.append({
            "اسم الشركة": rec.get("company_name", ""),
            "نوع الملف": rec.get("transaction_type", ""),
            "الشهر والسنة": rec.get("period", ""),
            "ملفات المراجعة": f"{rec.get('file_1_name', '')} ↔ {rec.get('file_2_name', '')}",
            "عدد الفواتير التي تمت مراجعتها": int(rec.get("reviewed_invoices_count", 0)),
            "عدد الفواتير المتطابقة": int(rec.get("matched_count", 0)),
            "عدد الفواتير التي بها اختلافات": int(rec.get("differences_count", 0)),
            "ملخص الملاحظات والاختلافات": rec.get("notes_summary", ""),
            "تاريخ المراجعة": rec.get("timestamp", ""),
        })
    return rows


def build_multimonth_difference_rows(
    records: list[dict],
    company_name: str,
    selected_periods: list[str],
) -> list[dict]:
    """Aggregate differences across 1+ selected months for a company from saved review records."""
    period_set = set(selected_periods)
    target_company_norm = normalize_arabic_text(company_name)

    grouped_diffs: dict[str, dict] = {}
    for rec in records:
        rec_company_norm = normalize_arabic_text(rec.get("company_name", ""))
        if target_company_norm and rec_company_norm != target_company_norm:
            continue
        rec_period = str(rec.get("period", ""))
        if period_set and rec_period not in period_set:
            continue

        for raw_item in rec.get("difference_items", []):
            if not isinstance(raw_item, dict):
                continue
            item_period = str(raw_item.get("period") or rec_period)
            if period_set and item_period not in period_set:
                continue

            inv_no = str(raw_item.get("invoice_no", ""))
            inv_date = str(raw_item.get("invoice_date", ""))
            party = str(raw_item.get("party_name", ""))
            tax_id = str(raw_item.get("tax_id", ""))
            diff_type = str(raw_item.get("diff_type", ""))
            note = str(raw_item.get("note", ""))
            tx_type = str(raw_item.get("transaction_type") or rec.get("transaction_type", ""))
            diff_val = float(raw_item.get("diff_value", 0.0) or 0.0)

            group_key = hashlib.sha256(
                f"{item_period}|{inv_no}|{inv_date}|{normalize_party_name(party)}|{diff_type}|{note}".encode("utf-8")
            ).hexdigest()

            if group_key not in grouped_diffs:
                grouped_diffs[group_key] = {
                    "الشهر": item_period,
                    "اسم الشركة": rec.get("company_name", company_name),
                    "نوع الملف": tx_type,
                    "رقم الفاتورة": inv_no,
                    "تاريخ الفاتورة": inv_date,
                    "اسم العميل / المورد": party,
                    "رقم التسجيل": tax_id,
                    "نوع الاختلاف": diff_type,
                    "قيمة الفرق": round(diff_val, 2),
                    "الملاحظات": note,
                    "عدد مرات التكرار": 1,
                }
            else:
                existing = grouped_diffs[group_key]
                existing["عدد مرات التكرار"] += 1
                if abs(diff_val) > abs(float(existing["قيمة الفرق"])):
                    existing["قيمة الفرق"] = round(diff_val, 2)

    rows = list(grouped_diffs.values())
    rows.sort(key=lambda r: (r.get("الشهر", ""), r.get("رقم الفاتورة", ""), r.get("نوع الاختلاف", "")))
    return rows


# =============================================================================
# 6) Excel report builder (including LOG, Master Sheet & Multi-Month reports)
# =============================================================================

_THIN = Side(style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_CENTER = Alignment(horizontal="center", vertical="center")
_FONT_NORMAL = Font(color="000000")
_FONT_BOLD = Font(bold=True, color="000000")
_MONEY_FORMAT = "#,##0.00"
_SIGNED_MONEY_FORMAT = "+#,##0.00;-#,##0.00;0.00"


@lru_cache(maxsize=64)
def _fill(hex_color: str) -> PatternFill:
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


_THICK = Side(style="thick", color="000000")


def _box_pairs(ws, styles: list[RowStyle], width: int) -> None:
    """Thick outside border around the two rows of every compared pair."""
    for index, style in enumerate(styles):
        if style.kind != "pair":
            continue
        first = index == 0 or styles[index - 1].group_id != style.group_id
        for column in range(1, width + 1):
            cell = ws.cell(row=index + 2, column=column)
            old = cell.border
            cell.border = Border(
                left=_THICK if column == 1 else old.left, right=_THICK if column == width else old.right,
                top=_THICK if first else old.top, bottom=old.bottom if first else _THICK)


def _set_cell(cell, value, *, is_amount: bool = False) -> None:
    if is_amount:
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            cell.value = float(value)
            cell.number_format = _MONEY_FORMAT
            return
        if isinstance(value, str):
            number = parse_decimal(value)
            if number is not None:
                cell.value = float(number)
                cell.number_format = _MONEY_FORMAT
                return
    cell.value = value
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"


def _style_header(ws, fill_hex: str, font: Font) -> None:
    for cell in ws[1]:
        cell.fill = _fill(fill_hex)
        cell.font = font
        cell.alignment = _CENTER
        cell.border = _BORDER


def _apply_widths(ws, widths: list[int], minimum: int = 12, maximum: int = 65) -> None:
    for position, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(position)].width = max(minimum, min(maximum, width + 5))


def _write_table(ws, headers: list[str], rows: list[dict], styler) -> None:
    ws.append(headers)
    widths = [len(str(h)) for h in headers]
    for row_number, row in enumerate(rows, start=2):
        for column_number, header in enumerate(headers, start=1):
            value = row.get(header, "")
            cell = ws.cell(row=row_number, column=column_number)
            _set_cell(cell, value, is_amount=(header in AMOUNT_COLUMNS or header == "قيمة الفرق" or header.startswith("الإجمالي في ")))
            cell.border = _BORDER
            styler(row_number - 2, header, cell)
            widths[column_number - 1] = max(widths[column_number - 1], len(str(value)))
    _apply_widths(ws, widths)
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.rightToLeft = True


def _populate_log_sheet(ws, logs: list[LogEntry]) -> None:
    ws.append(["التاريخ والوقت", "نوع العملية", "التفاصيل"])
    for idx, entry in enumerate(logs, start=2):
        c1 = ws.cell(row=idx, column=1, value=entry.timestamp)
        c2 = ws.cell(row=idx, column=2, value=entry.category)
        c3 = ws.cell(row=idx, column=3, value=entry.details)
        for cell in (c1, c2, c3):
            cell.border = _BORDER
            cell.font = _FONT_NORMAL
        c1.alignment = _CENTER
        c2.font = _FONT_BOLD
        if "خطأ" in entry.category:
            c2.fill = _fill("FFC7CE")
        elif "تحذير" in entry.category or "تنبيه" in entry.category or "غير معروفة" in entry.category:
            c2.fill = _fill("FFEB9C")
        elif "استبعاد" in entry.category:
            c2.fill = _fill("FCE4D6")
        elif "دمج" in entry.category:
            c2.fill = _fill("D9E1F2")
        elif "نجاح" in entry.category:
            c2.fill = _fill("C6EFCE")
    _style_header(ws, "333F4F", Font(color="FFFFFF", bold=True))
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 110
    ws.freeze_panes = "A2"
    ws.sheet_view.rightToLeft = True


def build_report_workbook(result: ComparisonResult) -> Workbook:
    workbook = Workbook()

    # 1. Differences and duplicates sheet
    details_ws = workbook.active
    details_ws.title = SHEET_DETAILS
    headers = result.columns + [REPORT_SOURCE_COL, REPORT_NOTE_COL] + list(result.extra_columns)
    pair_colors = ("D9E1F2", "FFFFFF")

    def style_details(index: int, header: str, cell) -> None:
        style = result.row_styles[index]
        if header in style.diff_columns:
            cell.fill, cell.font = _fill("FFFF00"), _FONT_BOLD
            return
        if header == COL_TOTAL and style.kind == "pair" and COL_TOTAL in result.compared_columns:
            cell.fill, cell.font = _fill("C6EFCE"), _FONT_BOLD
            return
        if style.kind == "dup":
            cell.fill, cell.font = _fill("FCE4D6"), _FONT_BOLD
        else:
            cell.fill = _fill(pair_colors[(style.group_id - 1) % 2])
            cell.font = _FONT_NORMAL

    _write_table(details_ws, headers, result.report_rows, style_details)
    _box_pairs(details_ws, result.row_styles, len(headers))
    _style_header(details_ws, "D9D9D9", Font(color="000000", bold=True))

    # 2. Summary sheet
    summary_ws = workbook.create_sheet(SHEET_SUMMARY)
    l1, l2 = result.label_1, result.label_2
    summary: list[tuple[str, object, str, str]] = [
        ("طرفا المقارنة في هذا التقرير", f"{l1}  🆚  {l2}", "info", ""),
        ("الشهر والسنة", result.detected_period, "info", ""),
        ("الأعمدة التي تمت مقارنتها", " ، ".join(result.compared_columns), "info", ""),
    ]
    if result.ignored_columns:
        summary.append(("الأعمدة المتجاهلة", " ، ".join(result.ignored_columns), "info", ""))
    summary += [
        (f"إجمالي السطور الخام في [{l1}]", result.total_rows_1, "", ""),
        (f"إجمالي السطور الخام في [{l2}]", result.total_rows_2, "", ""),
        (f"فواتير مستبعدة (غير Valid) في [{l1}]", result.excluded_1, "info", ""),
        (f"فواتير مستبعدة (غير Valid) في [{l2}]", result.excluded_2, "info", ""),
        *(
            [
                (f"صفوف إجماليات تم استبعادها تلقائياً من [{l1}]", result.total_rows_excluded_1, "info", ""),
                (f"صفوف إجماليات تم استبعادها تلقائياً من [{l2}]", result.total_rows_excluded_2, "info", ""),
            ] if result.exclude_total_rows_on else []
        ),
        (f"فواتير تم دمج بنودها (معفي + خاضع) في [{l1}]", result.merged_invoices_1, "info", ""),
        (f"فواتير تم دمج بنودها (معفي + خاضع) في [{l2}]", result.merged_invoices_2, "info", ""),
        (f"عدد الفواتير المكررة حرفياً داخل [{l1}]", result.duplicates_1, "warn", ""),
        (f"عدد الفواتير المكررة حرفياً داخل [{l2}]", result.duplicates_2, "warn", ""),
        (f"صافي الفواتير الفريدة في [{l1}]", result.unique_1, "", ""),
        (f"صافي الفواتير الفريدة في [{l2}]", result.unique_2, "", ""),
        ("✅ الفواتير الصحيحة والمتطابقة تماماً في الملفين", result.matched_count, "ok", ""),
        ("⚠️ الفواتير المتقارنة وبها اختلافات في البيانات", result.modified_count, "warn", ""),
        (f"❌ فواتير موجودة في [{l1}] فقط", result.only_1_count, "bad", ""),
        (f"❌ فواتير موجودة في [{l2}] فقط", result.only_2_count, "bad", ""),
    ]
    if COL_VAT in result.compared_columns:
        summary.append((f"💰 صافي فروقات الضريبة ({l1} - {l2})", float(result.vat_difference), "money", _SIGNED_MONEY_FORMAT))
    if COL_TOTAL in result.compared_columns:
        summary.append((f"💰 صافي فروقات الإجمالي ({l1} - {l2})", float(result.total_difference), "money", _SIGNED_MONEY_FORMAT))

    if result.error_counter:
        summary.append(("--- تحليل تفصيلي لأنواع الأخطاء المكتشفة ---", "---", "sep", ""))
        for column, count in result.error_counter.most_common():
            summary.append((f"🔍 فواتير بها خطأ/اختلاف في عمود [{column}]", count, "detail", ""))

    fills = {
        "info": "E9EDF4", "sep": "EDEDED", "ok": "C6EFCE", "warn": "FFEB9C",
        "bad": "FFC7CE", "money": "D9E1F2", "detail": "FFF2CC",
    }
    summary_ws.append(["البند الإحصائي والمالي", "القيمة / العدد"])
    for row_number, (label, value, kind, number_format) in enumerate(summary, start=2):
        label_cell = summary_ws.cell(row=row_number, column=1, value=label)
        value_cell = summary_ws.cell(row=row_number, column=2, value=value)
        for cell in (label_cell, value_cell):
            cell.border = _BORDER
            cell.font = Font(bold=True, size=11)
        value_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if number_format:
            value_cell.number_format = number_format
        if kind in fills:
            value_cell.fill = _fill(fills[kind])
        if kind == "sep":
            label_cell.fill = _fill(fills[kind])
    _style_header(summary_ws, "2F5597", Font(color="FFFFFF", bold=True, size=12))
    summary_ws.column_dimensions["A"].width = 62
    summary_ws.column_dimensions["B"].width = 48
    summary_ws.sheet_view.rightToLeft = True

    # 3. Matched invoices sheet
    matched_ws = workbook.create_sheet(SHEET_MATCHED)
    _write_table(matched_ws, result.columns, result.matched_rows, lambda _i, _h, c: setattr(c, "font", _FONT_NORMAL))
    _style_header(matched_ws, "217346", Font(color="FFFFFF", bold=True))

    # 4. LOG sheet
    _populate_log_sheet(workbook.create_sheet(SHEET_LOG), result.logs)
    return workbook


def build_master_workbook(records: list[dict]) -> Workbook:
    workbook = Workbook()
    ws = workbook.active
    ws.title = SHEET_MASTER
    headers = [
        "اسم الشركة",
        "نوع الملف",
        "الشهر والسنة",
        "ملفات المراجعة",
        "عدد الفواتير التي تمت مراجعتها",
        "عدد الفواتير المتطابقة",
        "عدد الفواتير التي بها اختلافات",
        "ملخص الملاحظات والاختلافات",
        "تاريخ المراجعة",
    ]
    rows = build_master_sheet_rows(records)

    def style_master(row_idx: int, header: str, cell) -> None:
        cell.font = _FONT_BOLD if header in ("اسم الشركة", "عدد الفواتير التي بها اختلافات") else _FONT_NORMAL
        if row_idx % 2 == 1:
            cell.fill = _fill("F8FAFC")
        if header == "عدد الفواتير التي بها اختلافات" and isinstance(cell.value, (int, float)) and cell.value > 0:
            cell.fill = _fill("FFEB9C")
            cell.font = _FONT_BOLD

    _write_table(ws, headers, rows, style_master)
    _style_header(ws, "2F5597", Font(color="FFFFFF", bold=True))
    return workbook


def build_multimonth_workbook(records: list[dict], company_name: str, selected_periods: list[str]) -> Workbook:
    workbook = Workbook()
    ws = workbook.active
    ws.title = SHEET_MULTIMONTH
    headers = [
        "الشهر",
        "اسم الشركة",
        "نوع الملف",
        "رقم الفاتورة",
        "تاريخ الفاتورة",
        "اسم العميل / المورد",
        "رقم التسجيل",
        "نوع الاختلاف",
        "قيمة الفرق",
        "الملاحظات",
        "عدد مرات التكرار",
    ]
    rows = build_multimonth_difference_rows(records, company_name, selected_periods)

    def style_mm(row_idx: int, header: str, cell) -> None:
        cell.font = _FONT_BOLD if header in ("الشهر", "رقم الفاتورة", "قيمة الفرق") else _FONT_NORMAL
        if row_idx % 2 == 1:
            cell.fill = _fill("FFFDF5")
        if header == "قيمة الفرق":
            cell.fill = _fill("FFEB9C")

    _write_table(ws, headers, rows, style_mm)
    _style_header(ws, "1F4E78", Font(color="FFFFFF", bold=True))
    return workbook


def build_report_filename(label_1: str, label_2: str, prefix: str = "Report") -> str:
    def safe(label: str) -> str:
        return re.sub(r'[\\/:*?"<>|\s]+', "_", label).strip("_")

    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    return f"{prefix}_{safe(label_1)}_{safe(label_2)}_{stamp}.xlsx"


def save_workbook(workbook: Workbook, filename: str, directories: list[Path]) -> Path:
    candidates = [*directories, Path.home() / "Documents", Path.home(), Path(tempfile.gettempdir())]
    last_error: Optional[Exception] = None
    for directory in candidates:
        try:
            directory.mkdir(parents=True, exist_ok=True)
            target = unique_path(directory / filename)  # never overwrite an older report
            partial = target.with_name(target.name + ".tmp")
            workbook.save(partial)
            os.replace(partial, target)
            return target
        except (PermissionError, OSError) as exc:
            last_error = exc
    raise ComparisonError(f"تعذر حفظ التقرير في أي مجلد.\nآخر خطأ: {last_error}")


def save_report(result: ComparisonResult, filename: str, directories: list[Path]) -> Path:
    return save_workbook(build_report_workbook(result), filename, directories)


# =============================================================================
# 7) General helpers
# =============================================================================

@dataclass
class ComparisonJob:
    """One pair of sources to compare (the UI may run one or two of them per click)."""

    type_1: str
    type_2: str
    path_1: Path
    path_2: Path
    tx_1: str
    tx_2: str


@dataclass
class ComparisonOutcome:
    """Everything the UI needs after one comparison finished and its report was saved."""

    result: ComparisonResult
    report_path: Path
    job: ComparisonJob
    company_name: str
    summary: str = ""
    word_report_path: Optional[Path] = None


# ----------------------------------------------------------------------------- 3-way reconciliation
SHEET_THREE = "المقارنة الثلاثية"
SHEET_THREE_SUMMARY = "ملخص المصادر الثلاثة"
SHORT_SOURCE = {SOURCE_SAP: "SAP", SOURCE_EINV: "الإلكتروني", SOURCE_DUMP: "التفريغ"}
THREE_WAY_PAIRS = [(SOURCE_SAP, SOURCE_EINV), (SOURCE_SAP, SOURCE_DUMP), (SOURCE_EINV, SOURCE_DUMP)]
STATE_OK, STATE_DIFF, STATE_MISSING, STATE_NA = "ok", "diff", "missing", "na"


def is_three_way(selected_types: list[str]) -> bool:
    return all(source in selected_types for source in SOURCE_TYPES)


@dataclass
class ThreeWayResult:
    labels: dict
    pair_results: dict
    rows: list
    counts: Counter
    logs: list
    company_name: str
    detected_period: str = ""
    source_stats: dict = field(default_factory=dict)

    @property
    def total_invoices(self) -> int:
        return len(self.rows)


@dataclass
class ThreeWayOutcome:
    result: ThreeWayResult
    report_path: Path
    company_name: str
    summary: str = ""
    word_report_path: Optional[Path] = None


class ThreeWayComparer:
    """SAP + e-invoice + dump reconciled in one report.

    Each pair (SAP/e-invoice, SAP/dump, e-invoice/dump) is compared by the normal InvoiceComparer
    (same rules: Valid filter, tax/discount columns, 55% Arabic name similarity, number
    normalization...). The pair outcomes are then merged per invoice into one consolidated table.
    """

    def __init__(self, options: ComparisonOptions, progress: Callable[[str], None] = lambda _msg: None):
        self.options = options
        self.progress = progress
        self.logs: list[LogEntry] = []

    def _log(self, category: str, details: str) -> None:
        self.logs.append(LogEntry(datetime.now().strftime("%Y-%m-%d %H:%M:%S"), category, details))

    def _key(self, invoice: object, fallback: str) -> str:
        text = str(invoice or "").strip()
        if not text:
            return fallback
        if self.options.normalize_invoice_numbers:
            core = _core_invoice_number(text)
            if core:
                return core
        return text.lower()

    def compare(self, paths: dict, tx_types: dict, company_name: str = "شركة غير محددة", period: str = "") -> ThreeWayResult:
        labels = {s: f"{s} ({tx_types.get(s) or 'غير محدد'})" for s in SOURCE_TYPES}
        self._log("إصدار البرنامج", f"ميزان v{APP_VERSION} (آخر تحديث {LAST_UPDATE})")
        self._log(
            "بدء العملية",
            "بدء المقارنة الثلاثية: " + "  🆚  ".join(f"[{labels[s]}]" for s in SOURCE_TYPES),
        )
        pair_results: dict[tuple[str, str], Optional[ComparisonResult]] = {}
        errors: list[str] = []
        for number, (a, b) in enumerate(THREE_WAY_PAIRS, start=1):
            self.progress(f"المقارنة {number}/3: {SHORT_SOURCE[a]} ↔ {SHORT_SOURCE[b]}")
            self._log("مقارنة ثنائية", f"({number}/3) {SHORT_SOURCE[a]} ↔ {SHORT_SOURCE[b]}")
            comparer = InvoiceComparer(self.options, progress=self.progress)
            try:
                result = comparer.compare(
                    paths[a], paths[b], labels[a], labels[b], tx_types.get(a, ""), tx_types.get(b, ""),
                    company_name=company_name, period=period,
                )
                pair_results[(a, b)] = result
            except ComparisonError as exc:
                pair_results[(a, b)] = None
                errors.append(f"{SHORT_SOURCE[a]} ↔ {SHORT_SOURCE[b]}: {exc}")
                self._log("خطأ مقارنة ثنائية", f"{SHORT_SOURCE[a]} ↔ {SHORT_SOURCE[b]}: {str(exc).splitlines()[0]}")
            seen_logs = {(e.category, e.details) for e in self.logs}
            for entry in comparer.logs:
                # every source is read by two pair comparisons: keep each identical log line once
                if entry.category != "إصدار البرنامج" and (entry.category, entry.details) not in seen_logs:
                    seen_logs.add((entry.category, entry.details))
                    self.logs.append(entry)
        if all(r is None for r in pair_results.values()):
            raise ComparisonError("تعذرت المقارنة الثلاثية:\n" + "\n".join(errors))

        self.progress("جاري دمج نتائج المصادر الثلاثة في تقرير واحد...")
        rows, counts = self._merge(pair_results, labels)
        stats = {}
        for (a, b), res in pair_results.items():
            if res is None:
                continue
            stats.setdefault(a, (res.total_rows_1, res.excluded_1, res.duplicates_1, res.unique_1))
            stats.setdefault(b, (res.total_rows_2, res.excluded_2, res.duplicates_2, res.unique_2))
        dates = [str(r.get("_date", "")) for r in rows if r.get("_date")]
        resolved_period = normalize_period(period, dates)
        self._log(
            "ملخص المقارنة الثلاثية",
            f"إجمالي الفواتير: {len(rows)} | مطابقة في الثلاثة: {counts[STATE_OK]} | "
            f"بها اختلافات: {counts[STATE_DIFF]} | ناقصة في مصدر أو أكثر: {counts[STATE_MISSING]}",
        )
        return ThreeWayResult(
            labels=labels, pair_results=pair_results, rows=rows, counts=counts, logs=self.logs,
            company_name=company_name, detected_period=resolved_period, source_stats=stats,
        )

    def _merge(self, pair_results: dict, labels: dict) -> tuple[list, Counter]:
        # 1) union keys of rows that a pair matched although their invoice numbers differ
        parent: dict[str, str] = {}

        def find(k: str) -> str:
            parent.setdefault(k, k)
            while parent[k] != k:
                parent[k] = parent[parent[k]]
                k = parent[k]
            return k

        unkeyed = Counter()

        def key_of(row: dict, source: str) -> str:
            fallback = ""
            if not str(row.get(COL_INVOICE, "") or "").strip():
                unkeyed[source] += 1
                fallback = f"__{source}_{unkeyed[source]}"
            return self._key(row.get(COL_INVOICE, ""), fallback)

        events: list[tuple] = []
        for pair_index, ((a, b), res) in enumerate(pair_results.items()):
            if res is None:
                continue
            label_a = labels[a]
            idx = 0
            while idx < len(res.report_rows):
                row, style = res.report_rows[idx], res.row_styles[idx]
                if style.kind == "pair" and idx + 1 < len(res.report_rows):
                    row_b = res.report_rows[idx + 1]
                    ka, kb = key_of(row, a), key_of(row_b, b)
                    find(ka), find(kb)
                    parent[find(kb)] = find(ka)
                    events.append(("pair", pair_index, a, b, ka, row, row_b, str(row.get(REPORT_NOTE_COL, "")), style.diff_columns))
                    idx += 2
                    continue
                source = a if row.get(REPORT_SOURCE_COL) == label_a else b
                k = key_of(row, source)
                find(k)
                if style.kind == "dup":
                    events.append(("dup", pair_index, source, k))
                else:
                    events.append(("single", pair_index, a, b, source, k, row, str(row.get(REPORT_NOTE_COL, ""))))
                idx += 1
            for row in res.matched_rows:
                k = key_of(row, a)
                find(k)
                events.append(("ok", pair_index, a, b, k, row))

        presence: dict[str, dict] = defaultdict(dict)
        pair_state: dict[str, dict] = defaultdict(dict)
        dups: dict[str, set] = defaultdict(set)
        for event in events:
            kind = event[0]
            if kind == "pair":
                _k, pi, a, b, k, row_a, row_b, note, cols = event
                root = find(k)
                presence[root][a], presence[root][b] = row_a, row_b
                text = note[len("اختلاف في: "):] if note.startswith("اختلاف في: ") else note
                pair_state[root][pi] = (STATE_DIFF, text, cols)
            elif kind == "single":
                _k, pi, a, b, source, k, row, note = event
                root = find(k)
                presence[root][source] = row
                pair_state[root][pi] = (STATE_MISSING, note, frozenset())
            elif kind == "dup":
                _k, _pi, source, k = event
                dups[find(k)].add(source)
            else:
                _k, pi, a, b, k, row = event
                root = find(k)
                presence[root].setdefault(a, row)
                presence[root].setdefault(b, row)
                pair_state[root].setdefault(pi, (STATE_OK, "", frozenset()))

        counts: Counter = Counter()
        table: list[dict] = []

        def sort_key(k: str):
            return (0, int(k), "") if k.isdigit() else (1, 0, k)

        pair_headers = [f"{SHORT_SOURCE[a]} ↔ {SHORT_SOURCE[b]}" for a, b in THREE_WAY_PAIRS]
        for root in sorted(presence, key=sort_key):
            have = presence[root]
            order = [SOURCE_EINV, SOURCE_SAP, SOURCE_DUMP]
            first = next((have[s] for s in order if s in have), {})
            row_out: dict = {
                "رقم الفاتورة": next((str(have[s].get(COL_INVOICE, "")) for s in order if s in have and have[s].get(COL_INVOICE)), ""),
                COL_DATE: first.get(COL_DATE, ""),
                COL_PARTY: first.get(COL_PARTY, ""),
                "_date": first.get(COL_DATE, ""),
            }
            for s in SOURCE_TYPES:
                row_out[f"رقم الفاتورة في {SHORT_SOURCE[s]}"] = str(have[s].get(COL_INVOICE, "")) if s in have else "غير موجودة"
            for s in SOURCE_TYPES:
                row_out[f"الإجمالي في {SHORT_SOURCE[s]}"] = have[s].get(COL_TOTAL, "") if s in have else ""
            diff_pairs: list[str] = []
            row_out["_pair_states"] = {}
            row_out["_diff_cols"] = {}
            for pi, ((a, b), header) in enumerate(zip(THREE_WAY_PAIRS, pair_headers)):
                if a in have and b in have:
                    state, text, cols = pair_state[root].get(pi, (STATE_NA, "", frozenset()))
                    if state == STATE_OK:
                        shown = "مطابق ✔"
                    elif state == STATE_DIFF:
                        shown = "اختلاف: " + text
                        diff_pairs.append(header)
                    else:
                        shown = "غير مقارن"
                        state = STATE_NA
                    row_out["_diff_cols"][pi] = cols
                else:
                    missing_in = [SHORT_SOURCE[x] for x in (a, b) if x not in have]
                    state, shown = STATE_MISSING, "— غير موجودة في " + " و".join(missing_in)
                row_out[header] = shown
                row_out["_pair_states"][header] = state
            present = [s for s in SOURCE_TYPES if s in have]
            if len(present) == 3:
                if diff_pairs:
                    overall_state, overall = STATE_DIFF, "موجودة في المصادر الثلاثة وبها اختلاف بين: " + " ، ".join(diff_pairs)
                else:
                    overall_state, overall = STATE_OK, "مطابقة في المصادر الثلاثة"
            elif len(present) == 2:
                missing_source = next(s for s in SOURCE_TYPES if s not in have)
                pi = next(i for i, (a, b) in enumerate(THREE_WAY_PAIRS) if a in have and b in have)
                state_two = pair_state[root].get(pi, (STATE_NA, "", frozenset()))[0]
                relation = "متطابقة" if state_two == STATE_OK else "وبها اختلاف"
                overall_state = STATE_MISSING
                overall = f"موجودة في {SHORT_SOURCE[present[0]]} و{SHORT_SOURCE[present[1]]} ({relation}) وناقصة في {SHORT_SOURCE[missing_source]}"
            else:
                others = [SHORT_SOURCE[s] for s in SOURCE_TYPES if s not in have]
                overall_state = STATE_MISSING
                overall = f"موجودة في {SHORT_SOURCE[present[0]]} فقط — ناقصة في {' و'.join(others)}"
            if dups.get(root):
                overall += " | ⚠️ مكررة داخل: " + " ، ".join(SHORT_SOURCE[s] for s in SOURCE_TYPES if s in dups[root])
            row_out["الحالة العامة"] = overall
            row_out["_overall_state"] = overall_state
            counts[overall_state] += 1
            for s in SOURCE_TYPES:
                counts[f"present_{s}"] += 1 if s in have else 0
            table.append(row_out)
        return table, counts


def three_way_headers() -> list[str]:
    return (
        ["رقم الفاتورة", COL_DATE, COL_PARTY]
        + [f"رقم الفاتورة في {SHORT_SOURCE[s]}" for s in SOURCE_TYPES]
        + [f"الإجمالي في {SHORT_SOURCE[s]}" for s in SOURCE_TYPES]
        + [f"{SHORT_SOURCE[a]} ↔ {SHORT_SOURCE[b]}" for a, b in THREE_WAY_PAIRS]
        + ["الحالة العامة"]
    )


def _write_summary_rows(ws, summary: list, header_fill: str = "2F5597") -> None:
    fills = {"info": "E9EDF4", "sep": "EDEDED", "ok": "C6EFCE", "warn": "FFEB9C", "bad": "FFC7CE", "money": "D9E1F2", "detail": "FFF2CC"}
    ws.append(["البند الإحصائي والمالي", "القيمة / العدد"])
    for row_number, (label, value, kind, number_format) in enumerate(summary, start=2):
        label_cell = ws.cell(row=row_number, column=1, value=label)
        value_cell = ws.cell(row=row_number, column=2, value=value)
        for cell in (label_cell, value_cell):
            cell.border = _BORDER
            cell.font = Font(bold=True, size=11)
        value_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if number_format:
            value_cell.number_format = number_format
        if kind in fills:
            value_cell.fill = _fill(fills[kind])
        if kind == "sep":
            label_cell.fill = _fill(fills[kind])
    _style_header(ws, header_fill, Font(color="FFFFFF", bold=True, size=12))
    ws.column_dimensions["A"].width = 62
    ws.column_dimensions["B"].width = 52
    ws.sheet_view.rightToLeft = True


def build_three_way_workbook(result: ThreeWayResult) -> Workbook:
    workbook = Workbook()
    ws = workbook.active
    ws.title = SHEET_THREE
    headers = three_way_headers()
    state_fill = {STATE_OK: "C6EFCE", STATE_DIFF: "FFFF00", STATE_MISSING: "FFC7CE", STATE_NA: "EDEDED"}
    pair_columns = {h: i for i, h in enumerate(headers) if "↔" in h}

    def style_three(index: int, header: str, cell) -> None:
        row = result.rows[index]
        cell.font = _FONT_NORMAL
        if header in pair_columns:
            cell.fill = _fill(state_fill[row["_pair_states"].get(header, STATE_NA)])
            cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        elif header == "الحالة العامة":
            cell.fill = _fill(state_fill[row["_overall_state"]])
            cell.font = _FONT_BOLD
            cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        elif header.startswith("رقم الفاتورة في") and cell.value == "غير موجودة":
            cell.fill = _fill("FFC7CE")

    _write_table(ws, headers, result.rows, style_three)
    for letter_index, header in enumerate(headers, start=1):
        if "↔" in header or header == "الحالة العامة":
            ws.column_dimensions[get_column_letter(letter_index)].width = 58
    _style_header(ws, "D9D9D9", Font(color="000000", bold=True))

    # summary
    sw = workbook.create_sheet(SHEET_THREE_SUMMARY)
    labels = result.labels
    summary: list = [
        ("المصادر الثلاثة في هذا التقرير", "  🆚  ".join(labels[s] for s in SOURCE_TYPES), "info", ""),
        ("الشهر والسنة", result.detected_period, "info", ""),
    ]
    for s in SOURCE_TYPES:
        raw, excluded, dup, unique = result.source_stats.get(s, (0, 0, 0, 0))
        summary += [
            (f"إجمالي السطور الخام في [{SHORT_SOURCE[s]}]", raw, "", ""),
            (f"فواتير مستبعدة (غير Valid) في [{SHORT_SOURCE[s]}]", excluded, "info", ""),
            (f"عدد الفواتير المكررة حرفياً داخل [{SHORT_SOURCE[s]}]", dup, "warn", ""),
            (f"صافي الفواتير الفريدة في [{SHORT_SOURCE[s]}]", unique, "", ""),
        ]
    summary += [
        ("إجمالي الفواتير المختلفة عبر المصادر الثلاثة", result.total_invoices, "info", ""),
        ("✅ مطابقة تماماً في المصادر الثلاثة", result.counts[STATE_OK], "ok", ""),
        ("⚠️ موجودة في الثلاثة وبها اختلافات", result.counts[STATE_DIFF], "warn", ""),
        ("❌ ناقصة في مصدر واحد أو أكثر", result.counts[STATE_MISSING], "bad", ""),
    ]
    for s in SOURCE_TYPES:
        summary.append((f"فواتير موجودة في [{SHORT_SOURCE[s]}]", result.counts[f"present_{s}"], "", ""))
    summary.append(("--- نتيجة كل مقارنة ثنائية ---", "---", "sep", ""))
    for (a, b), res in result.pair_results.items():
        title = f"{SHORT_SOURCE[a]} ↔ {SHORT_SOURCE[b]}"
        if res is None:
            summary.append((f"{title}", "تعذرت المقارنة (لا أعمدة مشتركة)", "bad", ""))
            continue
        summary.append((
            title,
            f"متطابقة {res.matched_count} | مختلفة {res.modified_count} | "
            f"فقط في {SHORT_SOURCE[a]}: {res.only_1_count} | فقط في {SHORT_SOURCE[b]}: {res.only_2_count}",
            "info", "",
        ))
        summary.append((f"الأعمدة المقارنة ({title})", " ، ".join(res.compared_columns), "info", ""))
    _write_summary_rows(sw, summary)

    # pair detail sheets (same layout and colours as the two-file report)
    for (a, b), res in result.pair_results.items():
        if res is None:
            continue
        pws = workbook.create_sheet(f"تفاصيل ({SHORT_SOURCE[a]} ↔ {SHORT_SOURCE[b]})")
        pair_headers = res.columns + [REPORT_SOURCE_COL, REPORT_NOTE_COL]
        pair_colors = ("D9E1F2", "FFFFFF")

        def style_pair(index: int, header: str, cell, res=res, pair_colors=pair_colors) -> None:
            style = res.row_styles[index]
            if header in style.diff_columns:
                cell.fill, cell.font = _fill("FFFF00"), _FONT_BOLD
            elif header == COL_TOTAL and style.kind == "pair" and COL_TOTAL in res.compared_columns:
                cell.fill, cell.font = _fill("C6EFCE"), _FONT_BOLD
            elif style.kind == "dup":
                cell.fill, cell.font = _fill("FCE4D6"), _FONT_BOLD
            else:
                cell.fill, cell.font = _fill(pair_colors[(style.group_id - 1) % 2]), _FONT_NORMAL

        _write_table(pws, pair_headers, res.report_rows, style_pair)
        _box_pairs(pws, res.row_styles, len(pair_headers))
        _style_header(pws, "D9D9D9", Font(color="000000", bold=True))

    _populate_log_sheet(workbook.create_sheet(SHEET_LOG), result.logs)
    return workbook


def plan_comparisons(selected_types: list[str]) -> list[tuple[str, str]]:
    """Decide which pairs of sources to compare for the chosen file slots.

    Two files -> one comparison (in the fixed order SAP, e-invoice, dump).
    Three files -> SAP vs e-invoice, then e-invoice vs dump: the e-invoice file is the common
    reference of both comparison workflows.
    """
    chosen = [source for source in SOURCE_TYPES if source in selected_types]
    if len(chosen) == 2:
        return [(chosen[0], chosen[1])]
    if len(chosen) == 3:
        return [(SOURCE_SAP, SOURCE_EINV), (SOURCE_EINV, SOURCE_DUMP)]
    return []


def same_file(path_a: Path, path_b: Path) -> bool:
    try:
        return path_a.resolve() == path_b.resolve()
    except OSError:
        return path_a == path_b


def resource_path(relative_path: str) -> str:
    base_path = getattr(sys, "_MEIPASS", None) or os.path.abspath(".")
    return os.path.join(base_path, relative_path)


def open_with_default_app(path: Path) -> bool:
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
        return True
    except Exception:
        return False


def shorten_filename(name: str, limit: int = 46) -> str:
    return name if len(name) <= limit else f"{name[:limit - 15]}…{name[-14:]}"


def log_exception(trace_text: str) -> Optional[Path]:
    try:
        log_path = Path(tempfile.gettempdir()) / "mizan_matcher_errors.log"
        with log_path.open("a", encoding="utf-8") as handle:
            handle.write(f"\n--- {datetime.now():%Y-%m-%d %H:%M:%S} ---\n{trace_text}\n")
        return log_path
    except OSError:
        return None


def describe_error(exc: Exception) -> str:
    if isinstance(exc, ComparisonError):
        return str(exc)
    if isinstance(exc, FileNotFoundError):
        return "تعذر العثور على أحد الملفات. ربما تم نقله أو حذفه، أعد اختياره من جديد."
    if isinstance(exc, PermissionError):
        return ("لا يمكن الوصول إلى الملف. تأكد أنه غير مفتوح في Excel أو برنامج آخر، "
                "وأن لديك صلاحية قراءته، ثم أعد المحاولة.")
    if isinstance(exc, ImportError):
        return (f"مكتبة مطلوبة غير مثبتة:\n{exc}\n\n"
                "لملفات .xls القديمة ثبّت:  pip install xlrd")
    if isinstance(exc, (zipfile.BadZipFile, ValueError)):
        return ("تعذرت قراءة الملف؛ قد يكون تالفاً أو محمياً بكلمة مرور أو ليس بصيغة Excel صحيحة.\n"
                "جرّب فتحه في Excel وحفظه بصيغة .xlsx ثم أعد المحاولة.")
    if isinstance(exc, MemoryError):
        return "حجم الملفات كبير جداً على ذاكرة الجهاز. أغلق البرامج الأخرى أو قسّم الملف إلى أجزاء."
    return f"حدث خطأ غير متوقع:\n{exc}"


def to_arabic_digits(value: int) -> str:
    return str(value).translate(str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩"))
