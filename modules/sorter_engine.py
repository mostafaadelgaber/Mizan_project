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

import gc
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
STOP_JOIN_SEC = 8.0               # how long stop(wait=True) lets a running job roll back and restore Excel
READY_WAIT_SEC = 5.0              # wait for Excel to leave cell-edit mode / modal dialogs before touching it
RESTORE_RETRY_SEC = 10.0          # keep trying to restore Excel flags while Excel is busy
RESTORE_RETRY_STEP = 0.25
PENDING_RESTORE_MAX_TICKS = 90    # a flag that is still busy is retried by the monitor (~3 minutes)
MANUAL_CALCULATION_WHILE_PROCESSING = False  # opt-in: set True for huge sheets (restored afterwards)
XL_CALCULATION_AUTOMATIC = -4105
XL_CALCULATION_MANUAL = -4135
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
    "ABORTED": "تم إيقاف المعالجة قبل اكتمالها وتم التراجع عن التعديلات",
    "SHEET_PROTECTED": "الشيت محمي بكلمة مرور أو بحماية الورقة، لم يتم تعديل أي شيء",
    "READ_ONLY": "الملف مفتوح للقراءة فقط (مقفل بواسطة مستخدم آخر أو برنامج آخر) ولا يمكن حفظه، لم يتم تعديل أي شيء",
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


_SCAN_STATE = {"apps": 0}  # number of Excel instances seen by the last scan (monitor thread only)


def _scan_workbooks() -> tuple[list[tuple[str, str]], bool]:
    """Return (matches, complete). complete=False when Excel was busy/closing during the scan,
    so the caller must not treat missing workbooks as closed."""
    matches: list[tuple[str, str]] = []
    if xw is None:
        return matches, True
    seen: set[str] = set()
    complete = True
    app = wb = None
    _SCAN_STATE["apps"] = 0
    try:
        for app in xw.apps:
            _SCAN_STATE["apps"] += 1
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
        complete = False
        log.debug("Excel scan skipped: %s", type(exc).__name__)
    finally:
        app = wb = None  # drop the COM wrappers now so an Excel the user closed can exit
    return matches, complete


def find_matching_workbooks() -> list[tuple[str, str]]:
    """Open workbooks whose name matches eInvoices and that contain the target sheet."""
    return _scan_workbooks()[0]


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

# HRESULTs that mean "Excel (or the object) no longer exists": there is nothing to restore and the
# reference must be dropped at once, otherwise a closing Excel cannot exit (orphaned EXCEL.EXE).
EXCEL_GONE_HRESULTS = {
    -2147023174,  # 0x800706BA RPC server unavailable
    -2147023170,  # 0x800706BE RPC call failed
    -2147417848,  # 0x80010108 object invoked has disconnected from its clients
    -2146959355,  # 0x80080005 server execution failed
    -2147221021,  # 0x800401E3 operation unavailable (object no longer registered)
}


def _is_excel_gone(exc: BaseException) -> bool:
    code = exc.args[0] if getattr(exc, "args", None) else None
    return isinstance(code, int) and code in EXCEL_GONE_HRESULTS


class _AbortRequested(Exception):
    """Raised at a checkpoint when the app is stopping; the job is rolled back and Excel restored."""


class CleanupReport:
    """Collects the cleanup status of one job; unrestored states are retried by the monitor."""

    def __init__(self) -> None:
        self.lines: list[str] = []
        self.pending: list["_ExcelState"] = []


class _ExcelState:
    """Saves Excel's application flags and restores EACH one on its own.

    A failure while restoring one flag (Excel busy, user editing a cell) never skips the others, and a
    flag that is still busy is retried, first for a few seconds and later by the monitor thread.
    """

    FLAGS = ("ScreenUpdating", "DisplayAlerts", "EnableEvents")

    def __init__(self, excel) -> None:
        self.excel = excel
        self.prev: dict[str, object] = {}
        self.to_restore: list[str] = []
        self.clear_cutcopy = False
        self.ticks = 0
        self.gone = False

    def apply(self) -> None:
        for name in self.FLAGS:
            self.prev[name] = getattr(self.excel, name)
        if MANUAL_CALCULATION_WHILE_PROCESSING:
            self.prev["Calculation"] = self.excel.Calculation
        self.to_restore = list(self.prev)  # from here on every saved flag must be restored
        self.excel.ScreenUpdating = False
        self.excel.DisplayAlerts = False
        self.excel.EnableEvents = False
        if "Calculation" in self.prev and self.prev["Calculation"] == XL_CALCULATION_AUTOMATIC:
            self.excel.Calculation = XL_CALCULATION_MANUAL

    def _try(self, action) -> bool:
        try:
            action()
            return True
        except Exception as exc:
            if _is_excel_gone(exc):
                self.gone = True
            return False

    def restore(self, wait_sec: Optional[float] = None) -> list[str]:
        """Restore what is left; returns the names that are still not restored."""
        deadline = time.time() + (RESTORE_RETRY_SEC if wait_sec is None else wait_sec)
        while True:
            if self.excel is not None:
                if not self._try(lambda: setattr(self.excel, "CutCopyMode", False)):
                    pass  # clearing the marching ants is cosmetic and must never block the real flags
                for name in list(self.to_restore):
                    if self.gone:
                        break
                    if self._try(lambda n=name: setattr(self.excel, n, self.prev[n])):
                        self.to_restore.remove(name)
            if self.gone:  # Excel was closed: nothing to restore, release the reference immediately
                self.to_restore.clear()
                self.excel = None
            if not self.to_restore or time.time() >= deadline:
                return list(self.to_restore)
            time.sleep(RESTORE_RETRY_STEP)


def process_workbook(path_or_name: str, create_backup: bool = False, save_after: bool = False,
                     report: Optional[CleanupReport] = None,
                     should_abort: Optional[Callable[[], bool]] = None) -> tuple[bool, str, str]:
    """Run the rules on one open workbook. Returns (ok, status_code, English message)."""
    if xw is None:
        return False, "UNAVAILABLE", "xlwings / pywin32 are not installed."
    target_app = target_wb = None
    wanted = os.path.normcase(path_or_name)
    app = wb = None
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
    finally:
        app = wb = None  # only target_app / target_wb stay referenced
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
    if not _wait_until_ready(excel, should_abort=should_abort):
        return False, "EXCEL_BUSY", "Excel is editing a cell."
    try:
        _ = ws.Cells(1, 1).Value
    except Exception:
        return False, "EXCEL_BUSY", "Excel is editing a cell."

    # Locks that would make the job fail half-way: refuse BEFORE the first change is made.
    try:
        if bool(ws.ProtectContents):
            return False, "SHEET_PROTECTED", f"Sheet '{TARGET_SHEET_NAME}' is protected; nothing was changed."
    except Exception:
        pass  # property not readable: carry on exactly as before
    try:
        if save_after and bool(target_wb.api.ReadOnly):
            return False, "READ_ONLY", f"'{target_wb.name}' is open read-only (locked); nothing was changed."
    except Exception:
        pass

    def checkpoint() -> None:
        if should_abort is not None and should_abort():
            raise _AbortRequested()

    state = _ExcelState(excel)
    inserted: list[str] = []
    swapped: list[tuple[list[str], list[str]]] = []
    try:
        state.apply()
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

        checkpoint()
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

        checkpoint()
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
            checkpoint()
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
        checkpoint()
        if save_after:
            target_wb.save()
        return True, "SUCCESS", f"Updated '{target_wb.name}' ({last_row - 1} rows).{backup_note}"

    except _AbortRequested:
        log.info("Stop requested; rolling the workbook back")
        _rollback(ws, excel, inserted, swapped)
        return False, "ABORTED", "Processing was stopped before it finished; changes were rolled back."
    except Exception as exc:
        log.exception("Processing failed; rolling back")
        _rollback(ws, excel, inserted, swapped)
        return False, "ERROR", f"Unexpected error: {exc}"
    finally:
        left = state.restore()
        names = ", ".join(_ExcelState.FLAGS)
        if report is not None:
            if state.gone:
                report.lines.append("Excel was closed during the job; nothing is left to restore")
            elif left:
                report.pending.append(state)
                report.lines.append("Excel cleanup incomplete (Excel is busy), still to restore: " + ", ".join(left))
            else:
                report.lines.append("Excel cleanup done: restored " + names)
        if left:
            log.warning("Excel flags not restored yet (will be retried): %s", ", ".join(left))
        else:
            log.info("Excel flags restored")
        target_app = target_wb = target_ws = excel = ws = None  # release the COM wrappers of this job


def _wait_until_ready(excel, timeout: Optional[float] = None,
                      should_abort: Optional[Callable[[], bool]] = None) -> bool:
    """Wait until Excel accepts calls (not in cell-edit mode / modal dialog). Unknown = ready."""
    deadline = time.time() + (READY_WAIT_SEC if timeout is None else timeout)
    while True:
        try:
            if excel.Ready:
                return True
        except Exception:
            pass
        if time.time() >= deadline or (should_abort is not None and should_abort()):
            return False
        time.sleep(0.25)


def _rollback(ws, excel, inserted: list[str], swapped: list[tuple[list[str], list[str]]]) -> None:
    """Best effort: undo swaps (a swap is its own inverse) then delete inserted columns."""
    try:
        try:
            excel.CutCopyMode = False  # cosmetic; must not stop the rollback itself
        except Exception:
            pass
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
        self._pending: list[_ExcelState] = []
        self._scan_ticks = 0
        self._last_apps = 0
        self.current: dict[str, str] = {}

    @property
    def running(self) -> bool:
        return self._thread is not None and self._thread.is_alive() and not self._stop.is_set()

    @property
    def alive(self) -> bool:
        """The monitor thread has not exited yet (it may still be restoring Excel)."""
        thread = self._thread
        return thread is not None and thread.is_alive()

    def start(self) -> None:
        if self.running:
            return
        self._stop.clear()
        if self._thread is None or not self._thread.is_alive():
            self._thread = threading.Thread(target=self._loop, daemon=True, name="excel-monitor")
            self._thread.start()
        # else: the previous loop has not left a blocked COM call yet; it simply continues (never two loops)
        self.emit("state", {"running": True})

    def stop(self, wait: bool = True) -> None:
        """Stop the monitor. wait=False never blocks the caller (the UI thread)."""
        self._stop.set()
        if wait:
            self._join_and_report()
        else:
            threading.Thread(target=self._join_and_report, daemon=True, name="excel-monitor-stop").start()

    def _join_and_report(self) -> None:
        thread = self._thread
        if thread is not None and thread is not threading.current_thread():
            thread.join(timeout=STOP_JOIN_SEC)  # a running job notices the stop at its next checkpoint
            if thread.is_alive():
                log.warning("Excel monitor is still finishing a COM call; it will exit as soon as Excel answers")
            else:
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
            self._finish_pending(final=True)
            gc.collect()  # every COM wrapper must be released BEFORE CoUninitialize, or Excel stays referenced
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def _collect_com_garbage(self) -> None:
        """xlwings wrappers can sit in reference cycles; free them as soon as Excel is not used any more.

        Young generations are cheap and run while Excel is open; a full collection runs the moment the
        last Excel instance disappears, so a closed Excel is not kept alive by this process.
        """
        apps = _SCAN_STATE["apps"]
        if apps:
            self._scan_ticks += 1
            gc.collect(1)
        if (self._last_apps and not apps) or (apps and self._scan_ticks % 30 == 0):
            gc.collect()
        self._last_apps = apps

    def _finish_pending(self, final: bool = False) -> None:
        """Retry flags that Excel refused to restore earlier (user was editing a cell)."""
        for state in list(self._pending):
            state.ticks += 1
            left = state.restore(wait_sec=0.0 if not final else 2.0)
            if not left:
                self._pending.remove(state)
                log.info("Excel flags restored after retry")
                self.emit("log", {"line": "Excel cleanup done after retry"})
            elif final or state.ticks >= PENDING_RESTORE_MAX_TICKS:
                self._pending.remove(state)
                log.error("Excel flags could not be restored: %s", ", ".join(left))
                self.emit("log", {"line": "Excel cleanup FAILED, still not restored: " + ", ".join(left)})

    def _tick(self) -> None:
        self._finish_pending()
        matches, complete = _scan_workbooks()
        self._collect_com_garbage()
        open_keys = {os.path.normcase(p) for _n, p in matches}
        if complete:  # a scan interrupted by a busy Excel must not look like "workbook closed"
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
            report = CleanupReport()
            try:
                ok, code, message = process_workbook(path, self.create_backup, self.save_after, report,
                                                     should_abort=self._stop.is_set)
            except Exception as exc:  # a COM failure outside the guarded block must still end the job visibly
                log.exception("Job crashed before it could start")
                ok, code, message = False, "ERROR", f"Unexpected error: {exc}"
            self._pending.extend(report.pending)
            for line in report.lines:
                self.emit("log", {"line": line})
            if ok or code == "ALREADY_EXECUTED":
                self._executed.add(os.path.normcase(path))
            log.info("%s -> %s: %s", name, code, message)
            self.emit("progress", {"name": name, "value": 1.0})
            self.emit("done", {"name": name, "path": path, "ok": ok, "code": code,
                               "message": ARABIC_STATUS.get(code, code), "detail": message})
        finally:
            self._busy.release()
            gc.collect()
