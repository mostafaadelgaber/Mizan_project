# -*- coding: utf-8 -*-
"""Live Excel e-invoice sheet automation (xlwings / COM), no GUI.

Rules applied to the open workbook's 'بيانات الفواتير' sheet (same as V2):
  1) insert a =INT() date-only column after the issue date column
  2) insert Total/Qty (IFERROR) column after the Total column
  3) swap seller name <-> seller tax id columns
  4) swap buyer name  <-> buyer tax id columns
Improvements: strict file-name match, full-path keys, lock against concurrent runs,
rollback of inserted/swapped columns when a step fails, header-style copy without the
clipboard, optional coloring/hiding of code columns (configure CODE_COLUMNS_*).
"""

from __future__ import annotations

import os
import queue
import re
import shutil
import threading
import time
from datetime import datetime
from typing import Callable, Optional

from core.log import get_logger

log = get_logger("sorter")

try:
    import pythoncom
    import xlwings as xw
except ImportError:  # non-Windows / dependency missing
    pythoncom = None
    xw = None

TARGET_SHEET_NAME = "بيانات الفواتير"
RESULT_COLUMN_HEADER = "الاجمالي علي الكمية"
DATE_ONLY_HEADER = "تاريخ الإصدار (تاريخ فقط)"
EXECUTION_MARKER_NOTE = "MIZAN_SORTING_EXECUTED_V1"
LEGACY_MARKER_NOTE = "SORTING_TOOL_EXECUTED_V1"
POLL_INTERVAL_SEC = 2.0
NAME_PATTERN = re.compile(r"e[\s_\-]?invoices?", re.IGNORECASE)

# Optional: header names of code columns to tint gray and hide (empty = feature off).
CODE_COLUMNS_TO_HIDE: list[str] = []
CODE_COLUMNS_TO_TINT: list[str] = []

XL_TO_RIGHT = -4161
XL_UP = -4162
XL_SOLID = 1
GREEN = (198, 239, 206)
GRAY = (230, 230, 230)

ISSUE_NAMES = ["تاريخ الإصدار", "تاريخ الاصدار"]
SUBMIT_NAMES = ["تاريخ التقديم"]
QTY_NAMES = ["الكمية", "الكميه"]
TOTAL_NAMES = ["الإجمالي", "الإجمالى", "الاجمالي", "الاجمالى"]
SELLER_NAME = ["إسم البائع", "اسم البائع"]
SELLER_TAX = ["الرقم الضريبى للبائع", "الرقم الضريبي للبائع"]
BUYER_NAME = ["إسم المشترى", "اسم المشتري", "إسم المشتري", "اسم المشترى"]
BUYER_TAX = ["الرقم الضريبى للمشترى", "الرقم الضريبي للمشتري"]

ARABIC_STATUS = {
    "SUCCESS": "تمت المعالجة بنجاح",
    "ALREADY_EXECUTED": "تمت معالجة هذا الملف من قبل",
    "EXCEL_BUSY": "Excel مشغول أو في وضع تحرير خلية، اضغط Enter ثم أعد المحاولة",
    "NOT_FOUND": "الملف لم يعد مفتوحاً في Excel",
    "MISSING_SHEET": "لم يتم العثور على شيت «بيانات الفواتير»",
    "MISSING_COLS": "أعمدة مطلوبة غير موجودة في الشيت",
    "EMPTY_DATA": "لا توجد صفوف فواتير في الشيت",
    "ERROR": "حدث خطأ غير متوقع أثناء المعالجة",
    "UNAVAILABLE": "مكتبات التحكم في Excel غير مثبتة (xlwings / pywin32)",
}


def normalize_arabic(text) -> str:
    if text is None:
        return ""
    s = re.sub(r"\s+", " ", str(text).strip())
    return s.replace("ى", "ي").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")


def is_target_name(name: str) -> bool:
    return bool(NAME_PATTERN.search(name or ""))


def col_letter(idx: int) -> str:
    out = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out = chr(65 + rem) + out
    return out


def _bgr(rgb: tuple[int, int, int]) -> int:
    r, g, b = rgb
    return r + (g << 8) + (b << 16)


def _book_path(wb) -> str:
    try:
        return str(wb.fullname)
    except Exception:
        return str(wb.name)


def _has_target_sheet(wb) -> bool:
    target = normalize_arabic(TARGET_SHEET_NAME)
    try:
        return any(normalize_arabic(s.name) == target for s in wb.sheets)
    except Exception:
        return False


def find_matching_workbooks() -> list[tuple[str, str]]:
    """Open workbooks whose name matches eInvoices and that contain the target sheet."""
    matches: list[tuple[str, str]] = []
    if xw is None:
        return matches
    seen: set[str] = set()
    try:
        for app in xw.apps:
            for wb in app.books:
                name = str(wb.name)
                if not is_target_name(name):
                    continue
                path = _book_path(wb)
                key = os.path.normcase(path)
                if key in seen or not _has_target_sheet(wb):
                    continue
                seen.add(key)
                matches.append((name, path))
    except Exception as exc:  # Excel closed or locked while a cell is being edited
        log.debug("Excel scan skipped: %s", type(exc).__name__)
    return matches


# ----------------------------------------------------------------------------- column helpers

def _header_map(ws, max_col: int) -> dict[str, int]:
    values = ws.Range(ws.Cells(1, 1), ws.Cells(1, max_col)).Value
    row = values[0] if isinstance(values, tuple) and values and isinstance(values[0], tuple) else (values,)
    result: dict[str, int] = {}
    for idx, raw in enumerate(row, start=1):
        norm = normalize_arabic(raw)
        if norm and norm not in result:
            result[norm] = idx
    return result


def _max_col(ws) -> int:
    used = ws.UsedRange
    return max(1, used.Columns.Count + used.Column - 1)


def _headers(ws) -> dict[str, int]:
    return _header_map(ws, _max_col(ws))


def _find(header_map: dict[str, int], names: list[str]) -> Optional[int]:
    for name in names:
        hit = header_map.get(normalize_arabic(name))
        if hit:
            return hit
    return None


def _swap(ws, col_a: int, col_b: int) -> None:
    if not col_a or not col_b or col_a == col_b:
        return
    left, right = min(col_a, col_b), max(col_a, col_b)
    ws.Columns(right).Cut()
    ws.Columns(left).Insert(Shift=XL_TO_RIGHT)
    if right - left > 1:
        ws.Columns(left + 1).Cut()
        ws.Columns(right + 1).Insert(Shift=XL_TO_RIGHT)


def _copy_header_style(ws, src: int, dst: int) -> None:
    """Copy header look without touching the Windows clipboard."""
    try:
        s, d = ws.Cells(1, src), ws.Cells(1, dst)
        d.Interior.Color = s.Interior.Color
        d.Font.Name, d.Font.Size = s.Font.Name, s.Font.Size
        d.Font.Bold, d.Font.Color = s.Font.Bold, s.Font.Color
        d.HorizontalAlignment = s.HorizontalAlignment
        d.WrapText = s.WrapText
    except Exception as exc:
        log.debug("Header style copy skipped: %s", type(exc).__name__)


def _has_marker(ws, header_map: dict[str, int]) -> bool:
    col = header_map.get(normalize_arabic(RESULT_COLUMN_HEADER))
    if not col:
        return False
    try:
        comment = ws.Cells(1, col).Comment
        text = str(comment.Text()) if comment else ""
        return EXECUTION_MARKER_NOTE in text or LEGACY_MARKER_NOTE in text
    except Exception:
        return False


def _set_marker(ws, col: int) -> None:
    try:
        cell = ws.Cells(1, col)
        if cell.Comment is not None:
            cell.Comment.Delete()
        cell.AddComment(EXECUTION_MARKER_NOTE)
        cell.Comment.Visible = False
    except Exception as exc:
        log.debug("Marker not set: %s", type(exc).__name__)


def _delete_column_by_header(ws, header: str) -> None:
    col = _headers(ws).get(normalize_arabic(header))
    if col:
        ws.Columns(col).Delete()


# ----------------------------------------------------------------------------- processing

def process_workbook(path_or_name: str, create_backup: bool = False, save_after: bool = False) -> tuple[bool, str, str]:
    """Run the rules on one open workbook. Returns (ok, status_code, English message)."""
    if xw is None:
        return False, "UNAVAILABLE", "xlwings / pywin32 are not installed."
    target_app = target_wb = None
    wanted = os.path.normcase(path_or_name)
    try:
        for app in xw.apps:
            for wb in app.books:
                if os.path.normcase(_book_path(wb)) == wanted or str(wb.name).lower() == path_or_name.lower():
                    target_app, target_wb = app, wb
                    break
            if target_wb is not None:
                break
    except Exception:
        return False, "EXCEL_BUSY", "Excel is closed or busy."
    if target_wb is None:
        return False, "NOT_FOUND", f"Workbook '{path_or_name}' is no longer open."

    target_ws = next((s for s in target_wb.sheets if normalize_arabic(s.name) == normalize_arabic(TARGET_SHEET_NAME)), None)
    if target_ws is None:
        return False, "MISSING_SHEET", f"Sheet '{TARGET_SHEET_NAME}' not found in '{target_wb.name}'."

    backup_note = ""
    if create_backup:
        try:
            full = str(target_wb.fullname)
            if os.path.isfile(full):
                folder, fname = os.path.split(full)
                stem, ext = os.path.splitext(fname)
                backup = os.path.join(folder, f"{stem}_backup_{datetime.now():%Y%m%d_%H%M%S}{ext}")
                shutil.copy2(full, backup)
                backup_note = f" Backup: {os.path.basename(backup)}."
        except Exception as exc:
            backup_note = f" Backup skipped: {exc}."

    excel = target_app.api
    ws = target_ws.api
    try:
        _ = ws.Cells(1, 1).Value
    except Exception:
        return False, "EXCEL_BUSY", "Excel is editing a cell."

    prev_screen, prev_alerts = excel.ScreenUpdating, excel.DisplayAlerts
    inserted: list[str] = []
    swapped: list[tuple[list[str], list[str]]] = []
    try:
        excel.ScreenUpdating = False
        excel.DisplayAlerts = False
        hm = _headers(ws)
        if _has_marker(ws, hm):
            return False, "ALREADY_EXECUTED", f"'{target_wb.name}' was already processed."
        if normalize_arabic(RESULT_COLUMN_HEADER) in hm or normalize_arabic(DATE_ONLY_HEADER) in hm:
            return False, "ALREADY_EXECUTED", f"'{target_wb.name}' already contains the generated columns."

        issue = _find(hm, ISSUE_NAMES)
        required = {
            "تاريخ الإصدار": issue, "تاريخ التقديم": _find(hm, SUBMIT_NAMES),
            "الكمية": _find(hm, QTY_NAMES), "الإجمالي": _find(hm, TOTAL_NAMES),
            "إسم البائع": _find(hm, SELLER_NAME), "الرقم الضريبى للبائع": _find(hm, SELLER_TAX),
            "إسم المشترى": _find(hm, BUYER_NAME), "الرقم الضريبى للمشترى": _find(hm, BUYER_TAX),
        }
        missing = [name for name, col in required.items() if not col]
        if missing:
            return False, "MISSING_COLS", "Missing required column(s): " + ", ".join(missing)

        last_row = ws.Cells(ws.Rows.Count, issue).End(XL_UP).Row
        if last_row < 2:
            return False, "EMPTY_DATA", f"No invoice rows in '{TARGET_SHEET_NAME}'."

        # Rule 1: =INT() date-only column
        date_idx = issue + 1
        ws.Columns(date_idx).Insert(Shift=XL_TO_RIGHT)
        inserted.append(DATE_ONLY_HEADER)
        _copy_header_style(ws, issue, date_idx)
        ws.Cells(1, date_idx).Value = DATE_ONLY_HEADER
        date_range = ws.Range(ws.Cells(2, date_idx), ws.Cells(last_row, date_idx))
        date_range.Formula = f"=INT({col_letter(issue)}2)"
        date_range.NumberFormat = "mm-dd-yy"
        date_range.Interior.Pattern = XL_SOLID
        date_range.Interior.Color = _bgr(GREEN)

        # Rule 2: Total / Qty column
        hm = _headers(ws)
        qty, total = _find(hm, QTY_NAMES), _find(hm, TOTAL_NAMES)
        calc_idx = total + 1
        ws.Columns(calc_idx).Insert(Shift=XL_TO_RIGHT)
        inserted.append(RESULT_COLUMN_HEADER)
        _copy_header_style(ws, total, calc_idx)
        ws.Cells(1, calc_idx).Value = RESULT_COLUMN_HEADER
        hm = _headers(ws)
        qty, total = _find(hm, QTY_NAMES), _find(hm, TOTAL_NAMES)
        ql, tl = col_letter(qty), col_letter(total)
        target_ws.range((2, calc_idx), (last_row, calc_idx)).formula = [
            [f"=IFERROR({tl}{r}/{ql}{r}, 0)"] for r in range(2, last_row + 1)
        ]
        calc_range = ws.Range(ws.Cells(2, calc_idx), ws.Cells(last_row, calc_idx))
        calc_range.NumberFormat = "0.000000"
        calc_range.Interior.Pattern = XL_SOLID
        calc_range.Interior.Color = _bgr(GREEN)

        # Rules 3 and 4: swap name <-> tax id
        for names, taxes in ((SELLER_NAME, SELLER_TAX), (BUYER_NAME, BUYER_TAX)):
            hm = _headers(ws)
            _swap(ws, _find(hm, names), _find(hm, taxes))
            swapped.append((names, taxes))

        # Optional code-column handling
        hm = _headers(ws)
        for header in CODE_COLUMNS_TO_TINT:
            col = hm.get(normalize_arabic(header))
            if col:
                rng = ws.Range(ws.Cells(1, col), ws.Cells(last_row, col))
                rng.Interior.Pattern = XL_SOLID
                rng.Interior.Color = _bgr(GRAY)
        for header in CODE_COLUMNS_TO_HIDE:
            col = hm.get(normalize_arabic(header))
            if col:
                ws.Columns(col).Hidden = True

        hm = _headers(ws)
        final_calc = hm.get(normalize_arabic(RESULT_COLUMN_HEADER))
        if final_calc:
            _set_marker(ws, final_calc)
            ws.Columns(final_calc).AutoFit()
        final_date = hm.get(normalize_arabic(DATE_ONLY_HEADER))
        if final_date:
            ws.Columns(final_date).AutoFit()
        if save_after:
            target_wb.save()
        return True, "SUCCESS", f"Updated '{target_wb.name}' ({last_row - 1} rows).{backup_note}"

    except Exception as exc:
        log.exception("Processing failed; rolling back")
        _rollback(ws, excel, inserted, swapped)
        return False, "ERROR", f"Unexpected error: {exc}"
    finally:
        try:
            excel.CutCopyMode = False
            excel.ScreenUpdating = prev_screen
            excel.DisplayAlerts = prev_alerts
        except Exception:
            pass


def _rollback(ws, excel, inserted: list[str], swapped: list[tuple[list[str], list[str]]]) -> None:
    """Best effort: undo swaps (a swap is its own inverse) then delete inserted columns."""
    try:
        excel.CutCopyMode = False
        for names, taxes in reversed(swapped):
            hm = _headers(ws)
            _swap(ws, _find(hm, names), _find(hm, taxes))
        for header in reversed(inserted):
            _delete_column_by_header(ws, header)
        log.info("Rollback finished")
    except Exception:
        log.exception("Rollback failed; the sheet may be partially modified")


# ----------------------------------------------------------------------------- background service

class SorterService:
    """Background monitor. All results are reported through `emit(kind, payload)` events."""

    def __init__(self, emit: Callable[[str, dict], None]) -> None:
        self.emit = emit
        self.auto_run = True
        self.create_backup = False
        self.save_after = False
        self._stop = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._busy = threading.Lock()
        self._seen: set[str] = set()
        self._executed: set[str] = set()
        self._jobs: "queue.Queue[str]" = queue.Queue()
        self.current: dict[str, str] = {}

    @property
    def running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def start(self) -> None:
        if self.running:
            return
        self._stop.clear()
        self._thread = threading.Thread(target=self._loop, daemon=True, name="excel-monitor")
        self._thread.start()
        self.emit("state", {"running": True})

    def stop(self) -> None:
        self._stop.set()
        if self._thread:
            self._thread.join(timeout=3)
        self._thread = None
        self.emit("state", {"running": False})

    def reset_memory(self) -> None:
        self._seen.clear()
        self._executed.clear()

    def run_now(self, path: str) -> None:
        self._jobs.put(path)

    def _loop(self) -> None:
        if pythoncom is not None:
            pythoncom.CoInitialize()
        try:
            while not self._stop.is_set():
                try:
                    self._tick()
                except Exception:
                    log.exception("Monitor tick failed")
                self._stop.wait(POLL_INTERVAL_SEC)
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def _tick(self) -> None:
        matches = find_matching_workbooks()
        open_keys = {os.path.normcase(p) for _n, p in matches}
        self._seen &= open_keys  # forget closed workbooks so a reopened file is detected again
        self.current = {os.path.normcase(p): n for n, p in matches}
        for name, path in matches:
            key = os.path.normcase(path)
            if key not in self._seen:
                self._seen.add(key)
                self.emit("detected", {"name": name, "path": path})
                if self.auto_run and key not in self._executed:
                    self._jobs.put(path)
        while not self._jobs.empty():
            self._execute(self._jobs.get_nowait())

    def _execute(self, path: str) -> None:
        if not self._busy.acquire(blocking=False):
            return
        try:
            name = os.path.basename(path)
            self.emit("progress", {"name": name, "value": 0.1})
            ok, code, message = process_workbook(path, self.create_backup, self.save_after)
            if ok or code == "ALREADY_EXECUTED":
                self._executed.add(os.path.normcase(path))
            log.info("%s -> %s: %s", name, code, message)
            self.emit("progress", {"name": name, "value": 1.0})
            self.emit("done", {"name": name, "path": path, "ok": ok, "code": code,
                               "message": ARABIC_STATUS.get(code, code), "detail": message})
        finally:
            self._busy.release()
