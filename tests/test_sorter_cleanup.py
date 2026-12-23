# -*- coding: utf-8 -*-
"""Excel COM cleanup tests for sorter_engine, run against an in-memory fake of Excel's object model.

They check what must hold on a real machine too: Excel's flags are always restored (even when a restore
call fails or the job fails half-way), the sheet is rolled back, locks are refused before any change,
the monitor pairs CoInitialize/CoUninitialize, and nothing keeps a closed Excel alive.
Run:  python -m unittest discover -s tests -v
"""

import os
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
os.environ.setdefault("APPDATA", tempfile.mkdtemp(prefix="mizan_test_"))

from modules import sorter_engine as eng  # noqa: E402

BUSY = -2147418111           # 0x80010001 call rejected by callee
RPC_GONE = -2147023174       # 0x800706BA RPC server unavailable
HEADERS = ["تاريخ الإصدار", "تاريخ التقديم", "الكمية", "الإجمالي", "إسم البائع", "الرقم الضريبى للبائع",
           "إسم المشترى", "الرقم الضريبى للمشترى", "ملاحظات"]


class ComErr(Exception):
    pass


class FakeExcel:
    """Application object: flags can be made to fail when they are RESTORED (set back to True)."""

    def __init__(self):
        object.__setattr__(self, "flags", {"ScreenUpdating": True, "DisplayAlerts": True, "EnableEvents": True,
                                           "Calculation": -4105, "CutCopyMode": False, "Ready": True})
        object.__setattr__(self, "busy_on_restore", {})   # attr -> remaining failures
        object.__setattr__(self, "gone_on_restore", set())
        object.__setattr__(self, "always_fail", set())
        object.__setattr__(self, "history", [])

    def __getattr__(self, name):
        return self.flags[name]

    def __setattr__(self, name, value):
        if name in self.always_fail:
            raise ComErr(BUSY, "busy")
        if value is True or value is False:
            if value is True and name in self.gone_on_restore:
                raise ComErr(RPC_GONE, "gone")
            if value is True and self.busy_on_restore.get(name, 0) > 0:
                self.busy_on_restore[name] -= 1
                raise ComErr(BUSY, "busy")
        self.history.append((name, value))
        self.flags[name] = value


class FakeColumn:
    def __init__(self, sheet, index):
        self.sheet, self.index = sheet, index
        self.Hidden = False

    def Insert(self, Shift=None):
        self.sheet.inserts += 1
        if self.sheet.fail_insert_on and self.sheet.inserts == self.sheet.fail_insert_on:
            raise RuntimeError("boom (forced mid-sort error)")
        cols = self.sheet.cols
        if self.sheet.cut is not None:
            header = cols.pop(self.sheet.cut)
            self.sheet.cut = None
            cols.insert(self.index - 1, header)
        else:
            cols.insert(self.index - 1, "")

    def Cut(self):
        self.sheet.cut = self.index - 1

    def Delete(self):
        self.sheet.cols.pop(self.index - 1)

    def AutoFit(self):
        pass


class FakeCell:
    def __init__(self, sheet, row, col):
        self.sheet, self.row, self.col = sheet, row, col
        self.Interior = SimpleNamespace(Color=0, Pattern=0)
        self.Font = SimpleNamespace(Name="Arial", Size=11, Bold=False, Color=0)
        self.HorizontalAlignment = 1
        self.WrapText = False

    @property
    def Value(self):
        if self.row == 1 and 1 <= self.col <= len(self.sheet.cols):
            return self.sheet.cols[self.col - 1]
        return None

    @Value.setter
    def Value(self, value):
        if self.row == 1:
            self.sheet.cols[self.col - 1] = value

    @property
    def Comment(self):
        return self.sheet.comments.get(self.col)

    def AddComment(self, text):
        self.sheet.comments[self.col] = SimpleNamespace(Text=lambda: text, Visible=True, Delete=lambda: None)

    def End(self, _direction):
        return SimpleNamespace(Row=self.sheet.last_row)


class FakeRange:
    def __init__(self, sheet, a, b):
        self.sheet, self.a, self.b = sheet, a, b
        self.Formula = self.NumberFormat = None
        self.Interior = SimpleNamespace(Color=0, Pattern=0)

    @property
    def Value(self):
        width = self.b.col - self.a.col + 1
        row = [self.sheet.cols[i] if i < len(self.sheet.cols) else None for i in range(width)]
        return (tuple(row),)


class FakeSheetApi:
    def __init__(self):
        self.cols = list(HEADERS)
        self.cut = None
        self.inserts = 0
        self.fail_insert_on = 0
        self.last_row = 5
        self.comments = {}
        self.ProtectContents = False
        self.Rows = SimpleNamespace(Count=1048576)

    def Cells(self, row, col):
        return FakeCell(self, row, col)

    def Columns(self, index):
        return FakeColumn(self, index)

    def Range(self, a, b):
        return FakeRange(self, a, b)

    @property
    def UsedRange(self):
        return SimpleNamespace(Columns=SimpleNamespace(Count=len(self.cols)), Column=1)


class FakeXlwingsSheet:
    def __init__(self, api):
        self.name, self.api = eng.TARGET_SHEET_NAME, api

    def range(self, *_args):
        return SimpleNamespace(formula=None)


class FakeWorld:
    """One Excel instance with one workbook named eInvoices_test.xlsx."""

    def __init__(self):
        self.excel = FakeExcel()
        self.sheet = FakeSheetApi()
        self.saved = 0
        book = SimpleNamespace(
            name="eInvoices_test.xlsx", fullname="C:/nonexistent/eInvoices_test.xlsx",
            sheets=[FakeXlwingsSheet(self.sheet)], api=SimpleNamespace(ReadOnly=False),
            save=lambda: setattr(self, "saved", self.saved + 1))
        self.book = book
        self.app = SimpleNamespace(books=[book], api=self.excel)


class SorterCleanupTests(unittest.TestCase):
    def setUp(self):
        self._saved = {k: getattr(eng, k) for k in ("xw", "pythoncom", "RESTORE_RETRY_SEC", "RESTORE_RETRY_STEP",
                                                    "READY_WAIT_SEC", "POLL_INTERVAL_SEC", "STOP_JOIN_SEC")}
        self.world = FakeWorld()
        eng.xw = SimpleNamespace(apps=[self.world.app])
        eng.RESTORE_RETRY_SEC, eng.RESTORE_RETRY_STEP, eng.READY_WAIT_SEC = 1.0, 0.01, 0.2
        eng.POLL_INTERVAL_SEC = 0.05

    def tearDown(self):
        for key, value in self._saved.items():
            setattr(eng, key, value)

    def run_job(self, **kw):
        report = eng.CleanupReport()
        result = eng.process_workbook("C:/nonexistent/eInvoices_test.xlsx", report=report, **kw)
        return result, report

    def assert_flags_restored(self):
        f = self.world.excel.flags
        self.assertEqual((f["ScreenUpdating"], f["DisplayAlerts"], f["EnableEvents"]), (True, True, True))
        self.assertFalse(f["CutCopyMode"])

    # ---- normal sort -------------------------------------------------------------------------
    def test_normal_sort_changes_sheet_and_restores_excel(self):
        (ok, code, _msg), report = self.run_job()
        self.assertEqual((ok, code), (True, "SUCCESS"))
        self.assertIn(eng.DATE_ONLY_HEADER, self.world.sheet.cols)
        self.assertIn(eng.RESULT_COLUMN_HEADER, self.world.sheet.cols)
        self.assert_flags_restored()
        self.assertTrue(any("cleanup done" in line for line in report.lines), report.lines)
        self.assertEqual(report.pending, [])

    # ---- forced error mid-sort ---------------------------------------------------------------
    def test_forced_error_mid_sort_rolls_back_and_restores_flags(self):
        self.world.sheet.fail_insert_on = 3          # fails while swapping seller name / tax id
        (ok, code, msg), _report = self.run_job()
        self.assertEqual((ok, code), (False, "ERROR"))
        self.assertIn("boom", msg)                   # the full error text is returned, not shortened
        self.assertEqual(self.world.sheet.cols, HEADERS)   # inserted columns removed again
        self.assert_flags_restored()

    def test_failure_while_restoring_cutcopy_never_blocks_the_other_flags(self):
        self.world.excel.always_fail.add("CutCopyMode")
        (ok, _code, _m), _r = self.run_job()
        self.assertTrue(ok)
        f = self.world.excel.flags
        self.assertEqual((f["ScreenUpdating"], f["DisplayAlerts"], f["EnableEvents"]), (True, True, True))

    def test_busy_excel_is_retried_until_flags_are_restored(self):
        self.world.excel.busy_on_restore["ScreenUpdating"] = 3
        (ok, _code, _m), report = self.run_job()
        self.assertTrue(ok)
        self.assert_flags_restored()
        self.assertEqual(report.pending, [])

    def test_flags_that_stay_busy_are_handed_to_the_monitor_not_forgotten(self):
        eng.RESTORE_RETRY_SEC = 0.1
        self.world.excel.busy_on_restore["ScreenUpdating"] = 10_000
        (_ok, _code, _m), report = self.run_job()
        self.assertEqual(len(report.pending), 1)
        self.assertTrue(any("incomplete" in line for line in report.lines))
        self.world.excel.busy_on_restore["ScreenUpdating"] = 0   # the user pressed Enter: Excel answers again
        self.assertEqual(report.pending[0].restore(wait_sec=0.5), [])
        self.assert_flags_restored()

    def test_closed_excel_is_released_at_once(self):
        self.world.excel.gone_on_restore.add("ScreenUpdating")
        started = time.time()
        (_ok, _code, _m), report = self.run_job()
        self.assertLess(time.time() - started, 0.8)               # no retry loop against a dead Excel
        self.assertEqual(report.pending, [])                      # no reference kept for later retries
        self.assertTrue(any("closed" in line for line in report.lines), report.lines)

    # ---- locks -------------------------------------------------------------------------------
    def test_protected_sheet_is_refused_before_any_change(self):
        self.world.sheet.ProtectContents = True
        (ok, code, _m), _r = self.run_job()
        self.assertEqual((ok, code), (False, "SHEET_PROTECTED"))
        self.assertEqual(self.world.sheet.cols, HEADERS)
        self.assertEqual(self.world.excel.history, [("CutCopyMode", False)] if self.world.excel.history else [])

    def test_read_only_workbook_is_refused_when_saving_was_requested(self):
        self.world.book.api.ReadOnly = True
        (ok, code, _m), _r = self.run_job(save_after=True)
        self.assertEqual((ok, code), (False, "READ_ONLY"))
        self.assertEqual(self.world.sheet.cols, HEADERS)
        self.assertEqual(self.world.saved, 0)

    def test_excel_in_edit_mode_is_not_touched(self):
        self.world.excel.flags["Ready"] = False
        (ok, code, _m), _r = self.run_job()
        self.assertEqual((ok, code), (False, "EXCEL_BUSY"))
        self.assertEqual(self.world.sheet.cols, HEADERS)
        self.assertEqual(self.world.excel.history, [])

    # ---- stop requested (app closing) ----------------------------------------------------------
    def test_stop_request_rolls_back_and_restores(self):
        calls = {"n": 0}

        def abort():
            calls["n"] += 1
            return calls["n"] >= 3
        (ok, code, _m), _r = self.run_job(should_abort=abort)
        self.assertEqual((ok, code), (False, "ABORTED"))
        self.assertEqual(self.world.sheet.cols, HEADERS)
        self.assert_flags_restored()

    # ---- monitor thread ------------------------------------------------------------------------
    def test_monitor_pairs_coinitialize_and_leaves_no_thread(self):
        counts = {"init": 0, "uninit": 0}
        eng.pythoncom = SimpleNamespace(CoInitialize=lambda: counts.__setitem__("init", counts["init"] + 1),
                                        CoUninitialize=lambda: counts.__setitem__("uninit", counts["uninit"] + 1))
        events = []
        service = eng.SorterService(lambda kind, payload: events.append(kind))
        service.start()
        time.sleep(0.3)
        service.stop()
        self.assertEqual((counts["init"], counts["uninit"]), (1, 1))
        self.assertFalse(any(t.name == "excel-monitor" and t.is_alive() for t in threading.enumerate()))

    def test_stop_without_wait_never_blocks_the_caller(self):
        eng.pythoncom = None
        service = eng.SorterService(lambda *_: None)
        service.start()
        started = time.time()
        service.stop(wait=False)
        self.assertLess(time.time() - started, 0.3)
        time.sleep(0.4)

    def test_job_crash_is_reported_and_releases_the_lock(self):
        eng.pythoncom = None
        events = []
        original = eng.process_workbook
        eng.process_workbook = lambda *a, **k: (_ for _ in ()).throw(RuntimeError("COM exploded"))
        try:
            service = eng.SorterService(lambda kind, payload: events.append((kind, payload)))
            service._execute("C:/nonexistent/eInvoices_test.xlsx")
            done = [p for k, p in events if k == "done"][0]
            self.assertEqual((done["ok"], done["code"]), (False, "ERROR"))
            self.assertIn("COM exploded", done["detail"])
            self.assertTrue(service._busy.acquire(blocking=False))   # lock was released
        finally:
            eng.process_workbook = original


if __name__ == "__main__":
    unittest.main()
