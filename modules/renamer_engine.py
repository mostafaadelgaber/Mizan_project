# -*- coding: utf-8 -*-
"""Invoice PDF renamer engine (no GUI).

Parses names like:  2026-01-05 - (INV-1) - (123 Seller) - (456 Buyer) - (فاتورة).pdf
and builds new names from a user template, with optional EN->AR translation of party
names (cached on disk) and an undo log.
"""

from __future__ import annotations

import json
import os
import re
import sys
import threading
from dataclasses import dataclass
from datetime import datetime
from typing import Callable, Optional

from core.log import get_logger
from core.paths import app_data_dir

try:
    import winreg
except ImportError:  # non-Windows
    winreg = None

log = get_logger("renamer")

IS_WINDOWS = sys.platform == "win32"
CONTEXT_MENU_KEY = "MizanInvoiceRenamer"
CONTEXT_MENU_LABEL = "Rename with Mizan"
REGISTRY_PDF_SHELL = rf"Software\Classes\SystemFileAssociations\.pdf\shell\{CONTEXT_MENU_KEY}"

DEFAULT_TEMPLATE = "{doc_label} {seller} الي {buyer} بتاريخ {date} رقم {number}"
TEMPLATE_FIELDS = {
    "doc_label": "نوع المستند",
    "seller": "البائع",
    "buyer": "المشتري",
    "date": "التاريخ (يوم-شهر-سنة)",
    "iso_date": "التاريخ (سنة-شهر-يوم)",
    "year": "السنة",
    "month": "الشهر",
    "day": "اليوم",
    "number": "رقم الفاتورة",
}
SAMPLE_VALUES = {
    "doc_label": "فاتورة", "seller": "شركة النور", "buyer": "مؤسسة الأمل",
    "date": "5-1-2026", "iso_date": "2026-01-05", "year": "2026", "month": "1",
    "day": "5", "number": "INV-1001",
}

_RE_INVALID = re.compile(r'[\\/*?:"<>|\x00-\x1f]')
_RE_WS = re.compile(r"\s+")
_RE_HEADER = re.compile(r"^(\d{4}-\d{2}-\d{2})\s*-\s*\(")
_RE_DASH_PAREN = re.compile(r"\s*-\s*\(")
_RE_PDF = re.compile(r"\.pdf$", re.IGNORECASE)
_RE_UNDEFINED = re.compile(r"^undefined(?:\s+(.+))?$", re.IGNORECASE)
_RE_REG_PREFIX = re.compile(r"^(?=[A-Za-z_-]*\d)[A-Za-z0-9_-]+\s+(.+)$")  # a registration number has a digit
_RE_LATIN = re.compile(r"[A-Za-z]")
_RE_ARABIC = re.compile(r"[\u0600-\u06FF]")
_RESERVED = {"CON", "PRN", "AUX", "NUL", *(f"COM{i}" for i in range(1, 10)), *(f"LPT{i}" for i in range(1, 10))}
MAX_PATH_SAFE = 250


@dataclass
class ParsedInvoice:
    iso_date: str
    number: str
    seller: str
    buyer: str
    doc_label: str


@dataclass
class ParseOutcome:
    parsed: Optional[ParsedInvoice]
    reason: str = ""  # Arabic reason shown to the user when parsed is None


# ----------------------------------------------------------------------------- parsing

def clean_filename(name: str) -> str:
    return _RE_WS.sub(" ", _RE_INVALID.sub("-", name)).strip().rstrip(". ")


def _extract_blocks(text: str, start: int, expected: int = 4) -> Optional[list[str]]:
    """Balanced '(...)' blocks separated by ' - ', nested parentheses allowed."""
    blocks: list[str] = []
    n = len(text)
    idx = start
    while idx < n and len(blocks) < expected:
        if text[idx] != "(":
            return None
        depth, pos, content_start = 1, idx + 1, idx + 1
        while pos < n and depth > 0:
            ch = text[pos]
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0:
                    blocks.append(text[content_start:pos])
                    pos += 1
                    break
            pos += 1
        if depth != 0:
            return None
        if len(blocks) < expected:
            sep = _RE_DASH_PAREN.match(text, pos)
            if not sep:
                return None
            idx = sep.end() - 1
        else:
            idx = pos
    trailing = text[idx:].strip()
    if trailing and trailing != "-":
        return None
    return blocks


def _clean_party(raw: str) -> str:
    cleaned = _RE_WS.sub(" ", raw).strip()
    if not cleaned:
        return ""
    undefined = _RE_UNDEFINED.match(cleaned)
    if undefined:
        return (undefined.group(1) or "").strip()
    prefixed = _RE_REG_PREFIX.match(cleaned)
    return prefixed.group(1).strip() if prefixed else cleaned


def parse_invoice_name(filename: str) -> ParseOutcome:
    stem = _RE_PDF.sub("", filename).strip()
    header = _RE_HEADER.match(stem)
    if not header:
        return ParseOutcome(None, "لا يطابق الصيغة القياسية")
    blocks = _extract_blocks(stem, header.end() - 1)
    if not blocks or len(blocks) != 4:
        return ParseOutcome(None, "لا يطابق الصيغة القياسية")
    number_raw, seller_raw, buyer_raw, doc_raw = blocks
    number = _RE_WS.sub(" ", number_raw).strip()
    doc_type = _RE_WS.sub(" ", doc_raw).strip()
    seller, buyer = _clean_party(seller_raw), _clean_party(buyer_raw)
    if not number or not seller or not buyer:
        return ParseOutcome(None, "بيانات ناقصة (رقم/بائع/مشتري)")
    try:
        datetime.strptime(header.group(1), "%Y-%m-%d")  # invalid dates become a visible skip row
    except ValueError:
        return ParseOutcome(None, "تاريخ غير صالح في اسم الملف")
    if "فاتورة استيراد" in doc_type:
        label = "فاتورة استيراد"
    elif "اشعار دائن" in doc_type:
        label = "اشعار دائن"
    elif "اشعار مدين" in doc_type:
        label = "اشعار مدين"
    else:
        label = "فاتورة"
    return ParseOutcome(ParsedInvoice(header.group(1), number, seller, buyer, label))


# Translation (3-tier fallback + cache) lives in modules/translation.py
from modules.translation import Translator  # noqa: E402

# ----------------------------------------------------------------------------- naming

def validate_template(template: str) -> str:
    """Return an Arabic error message, or '' when the template is usable."""
    if not template.strip():
        return "القالب فارغ"
    names = re.findall(r"\{(\w*)\}", template)
    unknown = [n for n in names if n not in TEMPLATE_FIELDS]
    if unknown:
        return "حقل غير معروف: {" + unknown[0] + "}"
    if "{number}" not in template and "{iso_date}" not in template and "{date}" not in template:
        return "يُفضّل أن يحتوي القالب على رقم الفاتورة أو التاريخ لتفادي تكرار الأسماء"
    return ""


def render_name(template: str, values: dict[str, str], folder: str = "") -> str:
    class _Safe(dict):
        def __missing__(self, key):
            return ""
    stem = clean_filename(template.format_map(_Safe(values)))
    if not stem:
        stem = "فاتورة"
    if stem.split(".")[0].upper() in _RESERVED:
        stem = "_" + stem
    limit = max(40, MAX_PATH_SAFE - len(folder) - len(".pdf") - 8)
    if len(stem) > limit:
        stem = stem[:limit].rstrip()
    return stem + ".pdf"


def values_for(parsed: ParsedInvoice, translator: Optional[Translator]) -> dict[str, str]:
    seller, buyer = parsed.seller, parsed.buyer
    if translator is not None:
        seller, buyer = translator.translate(seller), translator.translate(buyer)
    dt = datetime.strptime(parsed.iso_date, "%Y-%m-%d")
    return {
        "doc_label": parsed.doc_label, "seller": seller, "buyer": buyer,
        "date": f"{dt.day}-{dt.month}-{dt.year}", "iso_date": parsed.iso_date,
        "year": str(dt.year), "month": str(dt.month), "day": str(dt.day), "number": parsed.number,
    }


def collect_pdf_paths(entries) -> list[str]:
    found: list[str] = []
    for raw in entries or []:
        if not raw:
            continue
        try:
            clean = os.path.abspath(str(raw).strip().strip('"'))
            if os.path.isfile(clean):
                if clean.lower().endswith(".pdf"):
                    found.append(clean)
            elif os.path.isdir(clean):
                for root_dir, _dirs, files in os.walk(clean):
                    found.extend(os.path.join(root_dir, f) for f in files if f.lower().endswith(".pdf"))
        except OSError as exc:
            log.warning("Skipping unreadable entry: %s", exc)
    return found


# ----------------------------------------------------------------------------- renaming + undo

UNDO_FILE = "renamer_undo.json"
UNDO_MAX_BATCHES = 20
_undo_lock = threading.Lock()  # manual renames and zip auto-renames can finish at the same time


def rename_batch(items: list[dict], progress: Callable[[int, int], None]) -> tuple[list[dict], list[str]]:
    """Rename items [{path, new_name}] in place. Returns (done records, error strings)."""
    done: list[dict] = []
    errors: list[str] = []
    total = len(items)
    for index, item in enumerate(items, start=1):
        old_path = item["path"]
        folder = os.path.dirname(old_path)
        new_path = os.path.join(folder, item["new_name"])
        try:
            base, ext = os.path.splitext(item["new_name"])
            counter = 1
            while os.path.exists(new_path) and os.path.normcase(new_path) != os.path.normcase(old_path):
                new_path = os.path.join(folder, f"{base} ({counter}){ext}")
                counter += 1
            if os.path.normcase(new_path) != os.path.normcase(old_path):
                os.rename(old_path, new_path)
            done.append({"id": item.get("id"), "old": old_path, "new": new_path})
        except OSError as exc:
            log.warning("Rename failed (%s): %s", type(exc).__name__, exc)
            reason = "الملف مفتوح في برنامج آخر" if isinstance(exc, PermissionError) else str(exc)
            errors.append(f"{os.path.basename(old_path)}: {reason}")
            done.append({"id": item.get("id"), "old": old_path, "new": None, "error": errors[-1]})
        progress(index, total)
    _push_undo([d for d in done if d.get("new")])
    return done, errors


def _undo_path():
    return app_data_dir() / UNDO_FILE


def _load_undo() -> list[list[dict]]:
    try:
        data = json.loads(_undo_path().read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except (OSError, ValueError):
        return []


def _push_undo(records: list[dict]) -> None:
    if not records:
        return
    with _undo_lock:
        batches = _load_undo()
        batches.append([{"old": r["old"], "new": r["new"]} for r in records])
        try:
            _undo_path().write_text(json.dumps(batches[-UNDO_MAX_BATCHES:], ensure_ascii=False), encoding="utf-8")
        except OSError as exc:
            log.warning("Could not save undo log: %s", exc)


def has_undo() -> bool:
    return bool(_load_undo())


def undo_last_batch() -> tuple[int, list[str]]:
    with _undo_lock:
        batches = _load_undo()
        if not batches:
            return 0, []
        batch = batches.pop()
        restored, errors = 0, []
        for rec in reversed(batch):
            try:
                if os.path.exists(rec["new"]) and not os.path.exists(rec["old"]):
                    os.rename(rec["new"], rec["old"])
                    restored += 1
                else:
                    errors.append(os.path.basename(rec["new"]))
            except OSError as exc:
                errors.append(f"{os.path.basename(rec['new'])}: {exc}")
        try:
            _undo_path().write_text(json.dumps(batches, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass
        return restored, errors




# ----------------------------------------------------------------------------- context menu

def _launch_command() -> str:
    if getattr(sys, "frozen", False):
        return f'"{os.path.abspath(sys.executable)}" --rename "%1"'
    python_exe = os.path.abspath(sys.executable)
    if IS_WINDOWS and python_exe.lower().endswith("python.exe"):
        candidate = python_exe[:-10] + "pythonw.exe"
        if os.path.exists(candidate):
            python_exe = candidate
    main_py = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "main.py")
    return f'"{python_exe}" "{main_py}" --rename "%1"'


def context_menu_registered_command() -> Optional[str]:
    if not IS_WINDOWS or winreg is None:
        return None
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, REGISTRY_PDF_SHELL + r"\command") as key:
            return winreg.QueryValueEx(key, None)[0]
    except OSError:
        return None


def is_context_menu_enabled() -> bool:
    return context_menu_registered_command() is not None


def _delete_tree(root, subkey) -> None:
    with winreg.OpenKey(root, subkey, 0, winreg.KEY_ALL_ACCESS) as key:
        while True:
            try:
                child = winreg.EnumKey(key, 0)
            except OSError:
                break
            _delete_tree(key, child)
    winreg.DeleteKey(root, subkey)


def set_context_menu_enabled(enabled: bool) -> None:
    if not IS_WINDOWS or winreg is None:
        raise RuntimeError("Windows Registry integration is only supported on Windows.")
    if enabled:
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, REGISTRY_PDF_SHELL, 0, winreg.KEY_WRITE) as key:
            winreg.SetValueEx(key, None, 0, winreg.REG_SZ, CONTEXT_MENU_LABEL)
            winreg.SetValueEx(key, "MUIVerb", 0, winreg.REG_SZ, CONTEXT_MENU_LABEL)
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, REGISTRY_PDF_SHELL + r"\command", 0, winreg.KEY_WRITE) as key:
            winreg.SetValueEx(key, None, 0, winreg.REG_SZ, _launch_command())
    else:
        try:
            _delete_tree(winreg.HKEY_CURRENT_USER, REGISTRY_PDF_SHELL)
        except FileNotFoundError:
            pass


def refresh_context_menu_if_stale() -> None:
    """Re-register the menu when the project folder moved (command no longer matches)."""
    current = context_menu_registered_command()
    if current is not None and current != _launch_command():
        try:
            set_context_menu_enabled(True)
            log.info("Context menu command refreshed")
        except OSError as exc:
            log.warning("Context menu refresh failed: %s", exc)
