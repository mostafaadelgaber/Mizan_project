# -*- coding: utf-8 -*-
"""Excel COM cleanup tests using fakes (no Excel needed): flags are always restored, rollback is never
skipped, the monitor never runs twice, and COM wrappers are released before CoUninitialize."""

import threading
import time
import unittest
from unittest import mock

from tests.helpers import eng  # sets up sys.path / APPDATA
from modules import sorter_engine as se


class FakeExcel:
    """Application object: every attribute set can be made to fail N times (Excel busy)."""

    def __init__(self, fail=None):
        object.__setattr__(self, "v", {"ScreenUpdating": True, "DisplayAlerts": True, "EnableEvents": True,
                                       "CutCopyMode": False, "Ready": True, "Calculation": se.XL_CALCULATION_AUTOMATIC})
        object.__setattr__(self, "fail", dict(fail or {}))

    def __getattr__(self, name):
        return object.__getattribute__(self, "v")[name]

    def __setattr__(self, name, value):
        fail = object.__getattribute__(self, "fail")
        if fail.get(name, 0) != 0:
            if fail[name] > 0:
                fail[name] -= 1
            raise Exception("Call was rejected by callee")  # what a busy Excel does
        object.__getattribute__(self, "v")[name] = value


class FlagRestoreTests(unittest.TestCase):
    def setUp(self):
        patcher = mock.patch.object(se, "RESTORE_RETRY_STEP", 0.01)
        patcher.start()
        self.addCleanup(patcher.stop)

    def test_failure_of_one_restore_step_does_not_skip_the_others(self):
        excel = FakeExcel(fail={"CutCopyMode": -1})   # CutCopyMode can never be set (permanent failure)
        state = se._ExcelState(excel)
        state.apply()
        self.assertFalse(excel.ScreenUpdating)
        self.assertFalse(excel.DisplayAlerts)
        self.assertFalse(excel.EnableEvents)
        self.assertEqual(state.restore(wait_sec=0.0), [])
        self.assertTrue(excel.ScreenUpdating and excel.DisplayAlerts and excel.EnableEvents)

    def test_busy_excel_is_retried_until_it_accepts(self):
        excel = FakeExcel()
        state = se._ExcelState(excel)
        state.apply()
        excel.fail["ScreenUpdating"] = 3               # Excel rejects the first 3 restore attempts
        self.assertEqual(state.restore(wait_sec=2.0), [])
        self.assertTrue(excel.ScreenUpdating)

    def test_flag_that_stays_busy_is_reported_and_finished_later_by_the_monitor(self):
        excel = FakeExcel()
        state = se._ExcelState(excel)
        state.apply()
        excel.fail["DisplayAlerts"] = 4
        left = state.restore(wait_sec=0.0)
        self.assertIn("DisplayAlerts", left)
        self.assertTrue(excel.ScreenUpdating and excel.EnableEvents)  # the others were not held back
        events = []
        service = se.SorterService(lambda kind, payload: events.append((kind, payload)))
        service._pending.append(state)
        for _ in range(6):                              # monitor ticks retry until Excel is free again
            service._finish_pending()
        self.assertTrue(excel.DisplayAlerts)
        self.assertEqual(service._pending, [])
        self.assertTrue(any(k == "log" and "after retry" in p["line"] for k, p in events))

    def test_calculation_mode_is_opt_in_and_restored(self):
        with mock.patch.object(se, "MANUAL_CALCULATION_WHILE_PROCESSING", True):
            excel = FakeExcel()
            state = se._ExcelState(excel)
            state.apply()
            self.assertEqual(excel.Calculation, se.XL_CALCULATION_MANUAL)
            state.restore(wait_sec=0.0)
            self.assertEqual(excel.Calculation, se.XL_CALCULATION_AUTOMATIC)


def _fake_workbook(excel, ws):
    sheet = mock.MagicMock()
    sheet.name = se.TARGET_SHEET_NAME
    sheet.api = ws
    book = mock.MagicMock()
    book.name = "eInvoices_test.xlsx"
    book.fullname = "C:/x/eInvoices_test.xlsx"
    book.sheets = [sheet]
    app = mock.MagicMock()
    app.api = excel
    app.books = [book]
    return app, book, sheet


class ProcessWorkbookErrorTests(unittest.TestCase):
    def _run(self, fail_swap: bool, excel_fail=None, busy_after_start: bool = False):
        excel = FakeExcel(excel_fail)
        ws = mock.MagicMock()
        ws.Cells.return_value.End.return_value.Row = 12
        app, book, _sheet = _fake_workbook(excel, ws)
        base = {se.normalize_arabic(n): i for i, n in enumerate(
            [se.ISSUE_NAMES[0], se.SUBMIT_NAMES[0], se.QTY_NAMES[0], se.TOTAL_NAMES[0], se.SELLER_NAME[0],
             se.SELLER_TAX[0], se.BUYER_NAME[0], se.BUYER_TAX[0]], start=1)}
        calls = {"n": 0}

        def headers(_ws):
            calls["n"] += 1
            if calls["n"] == 1:
                return dict(base)
            return {**base, se.normalize_arabic(se.DATE_ONLY_HEADER): 20, se.normalize_arabic(se.RESULT_COLUMN_HEADER): 21}

        def user_starts_editing(*_args):
            excel.fail["ScreenUpdating"] = 1000      # the user enters cell-edit mode while we are working

        if fail_swap:
            swap = mock.Mock(side_effect=RuntimeError("Excel crashed mid-sort"))
        else:
            swap = mock.Mock(side_effect=user_starts_editing if busy_after_start else None)
        report = se.CleanupReport()
        with mock.patch.object(se, "xw", mock.Mock(apps=[app])), mock.patch.object(se, "_headers", headers), \
                mock.patch.object(se, "_swap", swap), mock.patch.object(se, "RESTORE_RETRY_STEP", 0.01), \
                mock.patch.object(se, "RESTORE_RETRY_SEC", 0.2):
            result = se.process_workbook("C:/x/eInvoices_test.xlsx", report=report)
        return result, excel, ws, report

    def test_normal_run_restores_every_flag(self):
        (ok, code, _msg), excel, _ws, report = self._run(fail_swap=False)
        self.assertEqual((ok, code), (True, "SUCCESS"))
        self.assertTrue(excel.ScreenUpdating and excel.DisplayAlerts and excel.EnableEvents)
        self.assertTrue(any("cleanup done" in line for line in report.lines))

    def test_forced_error_mid_sort_rolls_back_and_restores_flags(self):
        # CutCopyMode is permanently rejected: neither the rollback nor the flag restore may be skipped
        (ok, code, msg), excel, ws, report = self._run(fail_swap=True, excel_fail={"CutCopyMode": -1})
        self.assertEqual((ok, code), (False, "ERROR"))
        self.assertIn("Excel crashed mid-sort", msg)
        self.assertTrue(excel.ScreenUpdating and excel.DisplayAlerts and excel.EnableEvents)
        deleted = ws.Columns.return_value.Delete.call_count
        self.assertGreaterEqual(deleted, 2)              # both inserted columns were removed again
        self.assertTrue(any("cleanup done" in line for line in report.lines))

    def test_busy_excel_at_cleanup_is_reported_not_swallowed(self):
        (ok, _code, _msg), excel, _ws, report = self._run(fail_swap=False, busy_after_start=True)
        self.assertTrue(ok)
        self.assertTrue(any("incomplete" in line and "ScreenUpdating" in line for line in report.lines))
        self.assertEqual(len(report.pending), 1)         # handed to the monitor for later retries


class ServiceLifecycleTests(unittest.TestCase):
    def test_no_second_monitor_while_the_first_is_blocked_in_a_com_call(self):
        gate = threading.Event()
        service = se.SorterService(lambda *_: None)
        with mock.patch.object(se.SorterService, "_loop", lambda self: gate.wait(10)):
            service.start()
            first = service._thread
            service.stop(wait=False)                     # returns at once
            service.start()                              # blocked loop is reused, not duplicated
            self.assertIs(service._thread, first)
            names = [t.name for t in threading.enumerate() if t.name == "excel-monitor"]
            self.assertEqual(len(names), 1)
            gate.set()
            first.join(2)

    def test_stop_without_wait_does_not_block_the_caller(self):
        gate = threading.Event()
        service = se.SorterService(lambda *_: None)
        with mock.patch.object(se.SorterService, "_loop", lambda self: gate.wait(10)):
            service.start()
            began = time.time()
            service.stop(wait=False)
            self.assertLess(time.time() - began, 0.5)
            gate.set()
            service._thread.join(2)

    def test_interrupted_scan_does_not_forget_open_workbooks(self):
        service = se.SorterService(lambda *_: None)
        service._seen = {"c:/x/einvoices.xlsx"}
        with mock.patch.object(se, "_scan_workbooks", return_value=([], False)):
            service._tick()
        self.assertEqual(service._seen, {"c:/x/einvoices.xlsx"})   # busy Excel is not "closed"
        with mock.patch.object(se, "_scan_workbooks", return_value=([], True)):
            service._tick()
        self.assertEqual(service._seen, set())

    def test_com_wrappers_are_released_before_couninitialize(self):
        order = []
        fake_com = mock.Mock()
        fake_com.CoInitialize.side_effect = lambda: order.append("CoInitialize")
        fake_com.CoUninitialize.side_effect = lambda: order.append("CoUninitialize")
        service = se.SorterService(lambda *_: None)
        service._stop.set()
        with mock.patch.object(se, "pythoncom", fake_com), \
                mock.patch.object(se.gc, "collect", side_effect=lambda: order.append("gc")):
            service._loop()
        self.assertEqual(order, ["CoInitialize", "gc", "CoUninitialize"])


if __name__ == "__main__":
    unittest.main()
