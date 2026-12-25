"""v1.9: dashboard model, report naming / no overwrite, renamer party cleaning."""

import os
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path
from unittest import mock

from tests.helpers import LABEL_EINV, LABEL_SAP, TX, eng, inv, write_einv, write_sap

from core import reports
from modules import report_data as data
from modules import renamer_engine


def run(sap, einv):
    folder = Path(tempfile.mkdtemp())
    result = eng.InvoiceComparer(eng.ComparisonOptions()).compare(
        write_sap(folder / "s.xlsx", sap), write_einv(folder / "e.xlsx", einv), LABEL_SAP, LABEL_EINV, TX, TX)
    return result, folder


class Dashboard(unittest.TestCase):
    def test_every_difference_listed_and_net_reconciles(self):
        sap = [inv("1"), inv("2", total=1140), inv("3"), inv("4"), inv("4"), inv("5", total=1140.03)]
        einv = [inv("1"), inv("2", total=1100), inv("5", total=1140), inv("9", total=500)]
        result, _ = run(sap, einv)
        model = data.two_way(result)
        counts = model.counts()
        self.assertEqual(counts[data.DIFF], result.modified_count)
        self.assertEqual(counts[data.MISSING], result.missing_count)
        self.assertEqual(counts[data.DUPLICATE], result.duplicates_count)
        self.assertEqual(counts[data.MATCHED], result.matched_count)
        self.assertEqual(model.net(), model.total(0) - model.total(1))
        self.assertEqual(model.net(), sum(i.delta for i in model.contributors()))
        sap_total = Decimal("1140") * 5 + Decimal("1140.03")
        self.assertEqual(model.net(), sap_total - Decimal("3880"))
        self.assertTrue(all(i.cause for i in model.contributors()))

    def test_month_filter_and_no_mixing_between_runs(self):
        first = data.two_way(run([inv("1", date="2026-01-05")], [inv("1", date="2026-01-05")])[0])
        second = data.two_way(run([inv("2", date="2026-02-05")], [inv("3", date="2026-03-05")])[0])
        self.assertEqual([i.invoice for i in first.items], ["1"])
        self.assertEqual(second.months(), ["2026-02", "2026-03"])
        self.assertEqual([i.invoice for i in second.filtered("2026-03").items], ["3"])

    def test_three_way_views(self):
        _, folder = run([inv("1"), inv("2")], [inv("1")])
        dump = folder / "dump.csv"
        dump.write_text("رقم الفاتورة,التاريخ,الإجمالي\n1,2026-07-01,1140\n", encoding="utf-8-sig")
        paths = {eng.SOURCE_SAP: folder / "s.xlsx", eng.SOURCE_EINV: folder / "e.xlsx", eng.SOURCE_DUMP: dump}
        result = eng.ThreeWayComparer(eng.ComparisonOptions()).compare(paths, {s: TX for s in paths})
        views = data.build_views([eng.ThreeWayOutcome(result=result, report_path=folder, company_name="x")])
        self.assertEqual([len(v.sources) for v in views], [3, 2, 2, 2])
        self.assertEqual(len(views[0].items), len(result.rows))


class Reports(unittest.TestCase):
    def test_name_and_no_overwrite(self):
        name = reports.report_name("مراجعة", ("بيع (Sales)",), ("SAP", "الإلكتروني"))
        self.assertRegex(name, r"^Mizan_مراجعة_المبيعات_ثنائية_SAP-الإلكتروني_\d{4}-\d{2}-\d{2}_\d{4}\.xlsx$")
        folder = Path(tempfile.mkdtemp())
        first = eng.save_workbook(eng.Workbook(), name, [folder])
        second = eng.save_workbook(eng.Workbook(), name, [folder])
        self.assertNotEqual(first, second)
        self.assertTrue(first.exists() and second.exists())

    def test_open_settings_default_off_and_persist(self):
        with mock.patch.dict(os.environ, {"APPDATA": tempfile.mkdtemp()}):
            self.assertEqual(reports.load_settings(), {"open_excel": False, "open_word": False})
            reports.save_settings({"open_excel": True, "open_word": False})
            self.assertTrue(reports.load_settings()["open_excel"])

    def test_renamer_keeps_first_english_word(self):
        self.assertEqual(renamer_engine._clean_party("Al Nour Trading"), "Al Nour Trading")
        self.assertEqual(renamer_engine._clean_party("123456789 Al Nour"), "Al Nour")
        self.assertEqual(renamer_engine._clean_party("EG-55 شركة النور"), "شركة النور")


if __name__ == "__main__":
    unittest.main()
