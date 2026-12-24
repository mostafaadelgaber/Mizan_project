"""v1.8: WHT rule, forced linking, translation, report styling, header aliases, drop detection."""

import tempfile
import unittest
from pathlib import Path

import pandas as pd

from tests.helpers import LABEL_EINV, LABEL_SAP, TX, eng, inv, write_einv, write_sap


def compare(sap, einv, options=None, wht=0, extra=None):
    folder = Path(tempfile.mkdtemp())
    sap_path = write_sap(folder / "sap.xlsx", sap)
    einv_path = write_einv(folder / "einv.xlsx", einv)
    if wht or extra:
        frame = pd.read_excel(einv_path)
        frame["الخصم تحت حساب الضريبة"] = wht
        frame.to_excel(einv_path, index=False)
    comparer = eng.InvoiceComparer(options or eng.ComparisonOptions())
    return comparer, sap_path, einv_path


def run(comparer, sap_path, einv_path):
    return comparer.compare(sap_path, einv_path, LABEL_SAP, LABEL_EINV, TX, TX)


class V18Rules(unittest.TestCase):
    def test_wht_plus_einvoice_total_equals_sap_is_only_logged(self):
        result = run(*compare([inv("5", total=1140)], [inv("5", total=1130)], wht=10))
        self.assertEqual((result.matched_count, result.modified_count), (1, 0))
        self.assertTrue(any("خصم تحت حساب" in e.category for e in result.logs))

    def test_wrong_wht_stays_a_difference(self):
        result = run(*compare([inv("5", total=1140)], [inv("5", total=1100)], wht=10))
        self.assertEqual(result.modified_count, 1)

    def test_name_and_tax_are_compared_even_when_unticked(self):
        options = eng.ComparisonOptions(selected_columns=(eng.COL_INVOICE, eng.COL_TOTAL))
        result = run(*compare([inv("5", tax="111111111")], [inv("5", tax="222222222")], options))
        self.assertIn(eng.COL_TAX_ID, result.compared_columns)
        self.assertEqual(result.modified_count, 1)

    def test_translation_toggle(self):
        class Fake:
            def translate(self, _text):
                return "شركة النور للتجارة"

            def save(self):
                pass

        for enabled, expected in ((False, 0), (True, 1)):
            comparer, sap, einv = compare([inv("5", supplier="شركة النور للتجارة")], [inv("5", supplier="Al Nour Trading Co")],
                                          eng.ComparisonOptions(translate_names=enabled))
            comparer.comparator.translator = Fake()
            result = run(comparer, sap, einv)
            self.assertEqual(result.matched_count, expected)
            self.assertEqual(any(e.category == "ترجمة اسم" for e in result.logs), enabled)

    def test_pair_box_green_total_and_extra_columns(self):
        options = eng.ComparisonOptions(selected_columns=(eng.COL_INVOICE, eng.COL_DATE, eng.COL_TOTAL))
        result = run(*compare([inv("5", date="2026-07-01")], [inv("5", date="2026-07-02")], options))
        sheet = eng.build_report_workbook(result)[eng.SHEET_DETAILS]
        headers = [c.value for c in sheet[1]]
        for column in (eng.COL_WHT_DISCOUNT, eng.COL_INVOICE_DISCOUNT, eng.COL_EXTRA_DISCOUNT, eng.COL_OTHER_FEES):
            self.assertIn(column, headers)
        total = headers.index(eng.COL_TOTAL) + 1
        self.assertTrue(sheet.cell(2, total).fill.start_color.rgb.endswith("C6EFCE"))
        self.assertEqual(sheet.cell(2, 1).border.top.style, "thick")
        self.assertEqual(sheet.cell(3, 1).border.bottom.style, "thick")
        self.assertEqual(sheet.cell(3, len(headers)).border.right.style, "thick")
        self.assertNotEqual(sheet.cell(2, 2).border.bottom.style, "thick")

    def test_new_header_aliases(self):
        for header, expected in (("Customer Tax ID", eng.COL_TAX_ID), ("Supplier Name", eng.COL_PARTY),
                                 ("الإجمالي قبل الضريبة", eng.COL_NET), ("خصم من المنبع", eng.COL_WHT_DISCOUNT),
                                 ("Invoice Number", eng.COL_INVOICE), ("الرقم الضريبي للمورد", eng.COL_TAX_ID)):
            self.assertEqual(eng.map_to_standard_column(header), (expected, True), header)

    def test_legal_form_ignored_only_when_asked(self):
        comparator = eng.CellComparator(eng.ComparisonOptions())
        self.assertFalse(comparator.equal(eng.COL_PARTY, "شركة أمل ش.م.م", "أمل"))
        comparator.ignore_legal_form = True
        self.assertTrue(comparator.equal(eng.COL_PARTY, "شركة أمل ش.م.م", "أمل"))

    def test_drop_detection_and_empty_file(self):
        folder = Path(tempfile.mkdtemp())
        self.assertEqual(eng.guess_source_type(write_sap(folder / "a.xlsx", [inv("1")])), eng.SOURCE_SAP)
        self.assertEqual(eng.guess_source_type(write_einv(folder / "b.xlsx", [inv("1")])), eng.SOURCE_EINV)
        pd.DataFrame().to_excel(folder / "empty.xlsx")
        self.assertIsNone(eng.guess_source_type(folder / "empty.xlsx"))


if __name__ == "__main__":
    unittest.main()
