# -*- coding: utf-8 -*-
"""Purchase-invoice matching tests (SAP supplier invoices vs e-invoice seller invoices).

Run:  python -m unittest discover -s tests -v
"""

import random
import unittest

from tests.helpers import eng, inv, pair_rows, run_purchase

INV_COL, NAME_RES, TAX_RES, INV_RES = (
    eng.PURCHASE_LINK_ID_COL, eng.PURCHASE_NAME_RESULT_COL, eng.PURCHASE_TAX_RESULT_COL, eng.PURCHASE_INVOICE_RESULT_COL,
)
DIFF_TYPE = eng.PURCHASE_DIFF_TYPE_COL


def numbers_in_report(result) -> list[tuple[str, str]]:
    """(SAP number, e-invoice number) for every report row that carries both."""
    out = []
    for row in result.report_rows:
        a, b = row.get("رقم الفاتورة في SAP"), row.get("رقم الفاتورة الإلكترونية")
        if a not in (None, "—") and b not in (None, "—"):  # "—" marks the side where the invoice does not exist
            out.append((str(a), str(b)))
    return out


class PurchaseMatchingTests(unittest.TestCase):
    # 1 --------------------------------------------------------------------------------------
    def test_01_similar_numbers_are_not_cross_linked(self):
        sap = [inv("1234", net=500, vat=70), inv("12345", supplier="شركة الامل", tax="987654321", net=900, vat=126)]
        ein = [inv("INV-12345", supplier="شركة الامل", tax="987654321", net=900, vat=126), inv("INV-1234", net=500, vat=70)]
        r = run_purchase(sap, ein)
        self.assertEqual((r.matched_count, r.modified_count, r.only_1_count, r.only_2_count), (2, 0, 0, 0))

    def test_01b_partial_number_with_different_data_is_not_a_link(self):
        sap = [inv("123456", net=100, vat=14)]
        ein = [inv("INV-9123456", supplier="مورد آخر", tax="555555555", date="2026-09-20", net=7777, vat=1088.78)]
        r = run_purchase(sap, ein)
        self.assertEqual((r.matched_count, r.modified_count), (0, 0))
        self.assertEqual((r.only_1_count, r.only_2_count), (1, 1))  # kept apart, never paired by a number fragment

    # 2 --------------------------------------------------------------------------------------
    def test_02_leading_zeros_are_kept_and_matched(self):
        sap = [inv("000123", net=300, vat=42), inv("0045", supplier="شركة الامل", tax="987654321", net=800, vat=112)]
        ein = [inv("000123", net=300, vat=42), inv("45", supplier="شركة الامل", tax="987654321", net=800, vat=112)]
        r = run_purchase(sap, ein)
        self.assertEqual((r.matched_count, r.only_1_count, r.only_2_count), (2, 0, 0))
        shown = {row.get(eng.COL_INVOICE) for row in r.matched_rows}
        self.assertIn("000123", shown)  # zeros are not lost in the report

    # 3 --------------------------------------------------------------------------------------
    def test_03_only_in_einvoice(self):
        sap = [inv("A1", net=100, vat=14)]
        ein = [inv("A1", net=100, vat=14), inv("B2", supplier="شركة الامل", tax="987654321", net=250, vat=35)]
        r = run_purchase(sap, ein)
        self.assertEqual((r.matched_count, r.only_1_count, r.only_2_count), (1, 0, 1))
        types = [row.get(DIFF_TYPE) for row in r.report_rows]
        self.assertTrue(any("الفاتورة الإلكترونية فقط" in str(t) for t in types), types)

    # 4 --------------------------------------------------------------------------------------
    def test_04_only_in_sap(self):
        sap = [inv("A1", net=100, vat=14), inv("B2", supplier="شركة الامل", tax="987654321", net=250, vat=35)]
        ein = [inv("A1", net=100, vat=14)]
        r = run_purchase(sap, ein)
        self.assertEqual((r.matched_count, r.only_1_count, r.only_2_count), (1, 1, 0))
        self.assertTrue(any("SAP فقط" in str(row.get(DIFF_TYPE)) for row in r.report_rows))

    # 5 --------------------------------------------------------------------------------------
    def test_05_duplicate_in_one_source(self):
        sap = [inv("D1", net=100, vat=14), inv("D1", net=100, vat=14)]
        ein = [inv("D1", net=100, vat=14)]
        r = run_purchase(sap, ein)
        self.assertEqual(r.duplicates_count, 1)
        self.assertEqual(r.matched_count, 1)  # the duplicate must not steal or shift the real pair

    # 6 --------------------------------------------------------------------------------------
    def test_06_seller_name_differs_from_supplier_name(self):
        sap = [inv("N1", supplier="شركة النور للتجارة", net=100, vat=14)]
        ein = [inv("N1", supplier="مؤسسة الفجر للمقاولات", net=100, vat=14)]
        r = run_purchase(sap, ein)
        self.assertEqual(r.modified_count, 1)
        row = next(x for x in r.report_rows if x.get(NAME_RES))
        self.assertTrue(str(row[NAME_RES]).startswith("❌"))
        self.assertTrue(str(row[TAX_RES]).startswith("✅"))  # tax id result is independent of the name result
        self.assertEqual(row["اسم المورد"], "شركة النور للتجارة")
        self.assertEqual(row["اسم البائع"], "مؤسسة الفجر للمقاولات")

    # 7 --------------------------------------------------------------------------------------
    def test_07_tax_id_differs(self):
        sap = [inv("T1", tax="123456789", net=100, vat=14)]
        ein = [inv("T1", tax="123456780", net=100, vat=14)]
        r = run_purchase(sap, ein)
        self.assertEqual(r.modified_count, 1)
        row = next(x for x in r.report_rows if x.get(TAX_RES))
        self.assertTrue(str(row[TAX_RES]).startswith("❌"))
        self.assertTrue(str(row[NAME_RES]).startswith("✅"))  # name result is independent of the tax result
        self.assertEqual((row["رقم التسجيل الضريبي للمورد"], row["الرقم الضريبي للبائع"]), ("123456789", "123456780"))

    # 8 --------------------------------------------------------------------------------------
    def test_08_formatting_differences_are_not_real_differences(self):
        sap = [inv("INV/2026/00367", supplier="  شركة   النور ", tax="123-456-789", net=11850, vat=1659)]
        ein = [inv("INV-2026-00367", supplier="شركة النور", tax="123456789", net=11850, vat=1659)]
        r = run_purchase(sap, ein)
        self.assertEqual((r.matched_count, r.modified_count), (1, 0))

    # 9 --------------------------------------------------------------------------------------
    def test_09_row_order_does_not_matter(self):
        base = [inv(f"SO-1-{40000 + i}", supplier=f"مورد {i}", tax=f"{100000000 + i}", date=f"2026-07-{1 + i % 27:02d}",
                    net=1000 + i * 37.5, vat=round((1000 + i * 37.5) * 0.14, 2)) for i in range(30)]
        sap = [dict(x, number=x["number"].replace("SO-1-", "1")) for x in base]  # SAP stores "144786" for "SO-1-44786"
        first = run_purchase(sap, base)
        shuffled_s, shuffled_e = sap[:], base[:]
        random.Random(7).shuffle(shuffled_s)
        random.Random(11).shuffle(shuffled_e)
        second = run_purchase(shuffled_s, shuffled_e)
        for r in (first, second):
            self.assertEqual((r.matched_count, r.modified_count, r.only_1_count, r.only_2_count), (30, 0, 0, 0))

    # 10 -------------------------------------------------------------------------------------
    def test_10_missing_in_the_middle_does_not_shift_rows(self):
        base = [inv(f"P{i:04d}", supplier=f"مورد {i}", tax=f"{200000000 + i}", date=f"2026-07-{1 + i % 27:02d}",
                    net=100 + i * 11, vat=round((100 + i * 11) * 0.14, 2)) for i in range(20)]
        sap = base[:]
        ein = base[:7] + base[9:]          # two invoices missing in the middle of the e-invoice file
        r = run_purchase(sap, ein)
        self.assertEqual((r.matched_count, r.modified_count, r.only_1_count, r.only_2_count), (18, 0, 2, 0))
        # every row carrying both numbers must carry the same invoice on both sides
        for sap_no, ein_no in numbers_in_report(r):
            self.assertEqual(sap_no, ein_no)
        for row in r.report_rows:
            if row.get(DIFF_TYPE) and "فقط" in str(row[DIFF_TYPE]):
                self.assertIn(row.get(eng.COL_INVOICE), ("P0007", "P0008"))

    # 11 -------------------------------------------------------------------------------------
    def test_11_identical_amounts_never_swap_invoices(self):
        sap = [inv("SO-1-100", net=500, vat=70, date="2026-07-05"), inv("SO-1-200", net=500, vat=70, date="2026-07-05")]
        ein = [inv("SO-1-200", net=500, vat=70, date="2026-07-05"), inv("SO-1-100", net=500, vat=70, date="2026-07-05")]
        r = run_purchase(sap, ein)
        self.assertEqual((r.matched_count, r.modified_count), (2, 0))

    def test_11b_ambiguous_candidates_are_left_for_manual_review(self):
        # numbers share no evidence and two e-invoices have the very same data as the SAP row
        sap = [inv("S-1", net=500, vat=70, date="2026-07-05")]
        ein = [inv("X-77", net=500, vat=70, date="2026-07-05"), inv("Y-88", net=500, vat=70, date="2026-07-05")]
        r = run_purchase(sap, ein)
        self.assertEqual(r.ambiguous_links, 1)
        self.assertEqual(r.matched_count, 0)  # never guesses which one it is

    # 12 -------------------------------------------------------------------------------------
    def test_12_every_report_row_reports_all_requested_columns(self):
        sap = [inv("144786", net=100, vat=14)]
        ein = [inv("SO-1-44786", net=100, vat=14)]
        r = run_purchase(sap, ein, eng.ComparisonOptions())
        wanted = {"رقم الفاتورة الإلكترونية", "رقم الفاتورة في SAP", "اسم البائع", "اسم المورد", "الرقم الضريبي للبائع",
                  "رقم التسجيل الضريبي للمورد", "نتيجة مطابقة رقم الفاتورة", "نتيجة مطابقة اسم البائع والمورد",
                  "نتيجة مطابقة الرقم الضريبي", "نوع الاختلاف", "مصدر كل قيمة"}
        self.assertTrue(wanted.issubset(set(r.extra_columns)), set(r.extra_columns))


if __name__ == "__main__":
    unittest.main()
