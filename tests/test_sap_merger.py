# -*- coding: utf-8 -*-
"""SAP Excel merger: engine behaviour (pure openpyxl) and the integrated dialog helpers."""

import datetime
import os
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

from tests.helpers import ROOT  # noqa: F401  (sets sys.path / APPDATA)
from modules import sap_excel_merger as sm

HEADERS = ["رقم الفاتورة", "تاريخ الفاتورة", "اسم العميل", "المبلغ الإجمالي", "نوع المستند"]


def make_sap(path: Path, rows, party_header="اسم العميل", sheet="المبيعات", table=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    headers = [party_header if h == "اسم العميل" else h for h in HEADERS]
    ws.append(headers)
    for r in rows:
        ws.append(list(r))
    fill = PatternFill("solid", fgColor="FFC6EFCE")
    side = Side(style="thin")
    for c in range(1, len(headers) + 1):
        h = ws.cell(1, c)
        h.font, h.fill = Font(bold=True, color="FFFFFFFF"), PatternFill("solid", fgColor="FF1F4E78")
        h.border, h.alignment = Border(bottom=side), Alignment(horizontal="center")
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 4).number_format = "#,##0.00"
        ws.cell(r, 4).fill = fill
    last = f"{openpyxl.utils.get_column_letter(len(headers))}{ws.max_row}"
    if table:
        t = Table(displayName="SalesTbl", ref=f"A1:{last}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(t)
    else:
        ws.auto_filter.ref = f"A1:{last}"
    wb.save(path)
    return str(path)


def d(y, m, day):
    return datetime.date(y, m, day)


class SapMergerEngineTests(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp(prefix="sap_"))
        self.out = str(self.dir / "Merged_Output")

    def _three_files(self, **kw):
        mar = make_sap(self.dir / "sap_03.xlsx", [("M1", d(2026, 3, 5), "ج", 300.5, "RV"), ("M2", d(2026, 3, 1), "ب", 10, "RV")], **kw)
        jan = make_sap(self.dir / "sap_01.xlsx", [("J1", d(2026, 1, 9), "أ", 100, "RV")], **kw)
        feb = make_sap(self.dir / "sap_02.xlsx", [("F1", d(2026, 2, 2), "د", 200, "RV")], **kw)
        return [mar, jan, feb]  # deliberately out of order

    def test_merge_sorts_months_keeps_sheet_style_and_month_is_the_only_new_column(self):
        out, n_files, n_rows = sm.merge_sap_excel_files(self._three_files(), self.out)
        self.assertEqual((n_files, n_rows), (3, 4))
        wb = openpyxl.load_workbook(out)
        self.assertEqual(wb.sheetnames, [sm.EXPECTED_SHEET_NAME])           # original sheet name, single sheet
        ws = wb.active
        self.assertEqual([c.value for c in ws[1]], HEADERS + ["Month"])    # Month is the ONLY added column, last
        invoices = [ws.cell(r, 1).value for r in range(2, ws.max_row + 1)]
        self.assertEqual(invoices, ["J1", "F1", "M2", "M1"])                # Jan -> Mar, rows by date
        self.assertEqual([ws.cell(r, 6).value for r in range(2, 6)], ["01-2026", "02-2026", "03-2026", "03-2026"])
        self.assertEqual(ws.cell(2, 4).number_format, "#,##0.00")
        self.assertEqual(ws.cell(2, 4).fill.fgColor.rgb, "FFC6EFCE")
        self.assertTrue(ws.cell(1, 1).font.bold)
        self.assertEqual(ws.auto_filter.ref, "A1:F5")                       # AutoFilter covers Month + all rows

    def test_excel_table_is_extended_not_dropped(self):
        out, _n, _r = sm.merge_sap_excel_files(self._three_files(table=True), self.out)
        ws = openpyxl.load_workbook(out).active
        self.assertIn("SalesTbl", ws.tables)
        self.assertEqual(ws.tables["SalesTbl"].ref, "A1:F5")

    def test_output_is_never_overwritten(self):
        files = self._three_files()
        out_dir = Path(self.out)
        out_dir.mkdir(parents=True)
        now = datetime.datetime.now()
        for ts in (now, now + datetime.timedelta(minutes=1)):      # the base name of this minute (or the next) exists
            (out_dir / f"SAP_Merged_{ts:%Y_%m_%d_%H%M}.xlsx").write_bytes(b"existing")
        first, _a, _b = sm.merge_sap_excel_files(files, self.out)
        second, _a, _b = sm.merge_sap_excel_files(files, self.out)
        self.assertTrue(first.endswith("_v1.xlsx") and second.endswith("_v2.xlsx"), (first, second))
        for ts in (now, now + datetime.timedelta(minutes=1)):
            self.assertEqual((out_dir / f"SAP_Merged_{ts:%Y_%m_%d_%H%M}.xlsx").read_bytes(), b"existing")

    def test_validation_accepts_supplier_and_customer_headers(self):
        sup = make_sap(self.dir / "p.xlsx", [("P1", d(2026, 1, 3), "مورد", 5, "KR")], party_header="اسم المورد")
        cus = make_sap(self.dir / "c.xlsx", [("C1", d(2026, 1, 3), "عميل", 5, "RV")])
        self.assertTrue(sm.inspect_and_validate_sap_file(sup)["valid"])
        self.assertTrue(sm.inspect_and_validate_sap_file(cus)["valid"])

    def test_validation_rejects_wrong_sheet_wrong_columns_and_non_xlsx(self):
        wrong_sheet = make_sap(self.dir / "w.xlsx", [("W", d(2026, 1, 1), "x", 1, "RV")], sheet="Sheet1")
        info = sm.inspect_and_validate_sap_file(wrong_sheet)
        self.assertFalse(info["valid"])
        self.assertIn("مش ملف SAP", info["error"])
        wb = openpyxl.Workbook()
        wb.active.title = "المبيعات"
        wb.active.append(["a", "b", "c"])
        wb.active.append([1, 2, 3])
        other = self.dir / "o.xlsx"
        wb.save(other)
        self.assertFalse(sm.inspect_and_validate_sap_file(str(other))["valid"])
        csv = self.dir / "x.csv"
        csv.write_text("a,b")
        self.assertFalse(sm.inspect_and_validate_sap_file(str(csv))["valid"])


class OpenMergedFileTests(unittest.TestCase):
    def test_missing_file_is_logged_not_raised(self):
        lines = []
        self.assertFalse(sm.open_file_with_default_app("/no/such/merged.xlsx", lines.append))
        self.assertTrue(lines and "غير موجود" in lines[0])

    def test_existing_file_uses_the_os_opener(self):
        path = Path(tempfile.mkdtemp()) / "m.xlsx"
        path.write_bytes(b"x")
        lines = []
        with mock.patch.object(sm.sys, "platform", "win32"), mock.patch.object(sm.os, "startfile", create=True) as start:
            self.assertTrue(sm.open_file_with_default_app(str(path), lines.append))
            start.assert_called_once_with(str(path))
        self.assertEqual(lines, [])

    def test_locked_or_denied_file_is_reported(self):
        path = Path(tempfile.mkdtemp()) / "m.xlsx"
        path.write_bytes(b"x")
        lines = []
        with mock.patch.object(sm.sys, "platform", "win32"), \
                mock.patch.object(sm.os, "startfile", create=True, side_effect=PermissionError()):
            self.assertFalse(sm.open_file_with_default_app(str(path), lines.append))
        self.assertTrue(any("مقفل" in line for line in lines))


class ThemeHookTests(unittest.TestCase):
    def test_tokens_follow_the_app_palette_and_can_be_overridden(self):
        from core import theme
        tokens = sm.get_theme()
        self.assertEqual(tokens["primary"], theme.C_PRIMARY)
        self.assertEqual(tokens["font"], theme.FONT)
        sm.configure_theme(primary=("#111111", "#222222"))
        try:
            self.assertEqual(sm.get_theme()["primary"], ("#111111", "#222222"))
        finally:
            sm._theme_overrides.clear()


if __name__ == "__main__":
    unittest.main()
