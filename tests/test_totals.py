"""Tests: the report numbers must match the totals row in the original export.

Run with:  python -m unittest discover -s tests -v
"""

import os
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from pos_reports import cli, reader, report  # noqa: E402
from pos_reports.numbers import parse_date, parse_number  # noqa: E402

SALES_FILE = os.path.join(ROOT, "data", "sales_export_sample.xls")
PURCHASES_FILE = os.path.join(ROOT, "data", "purchases_sample.xls")
ITEMS_FILE = os.path.join(ROOT, "data", "items_sample.xlsx")

# The numbers printed in the totals row of data/sales_export_sample.xls.
SOURCE_TOTAL = 26871.50
SOURCE_QTY = 429
SOURCE_INVOICES = 18


class NumberParsingTest(unittest.TestCase):
    def test_western_numbers(self):
        self.assertEqual(parse_number("1,234.50"), 1234.50)
        self.assertEqual(parse_number("320"), 320.0)
        self.assertEqual(parse_number(38), 38.0)

    def test_arabic_indic_numbers(self):
        self.assertEqual(parse_number("١٬٢٣٤٫٥٠"), 1234.50)
        self.assertEqual(parse_number("٢٦٬٨٧١٫٥"), 26871.5)

    def test_negative_forms(self):
        self.assertEqual(parse_number("50-"), -50.0)
        self.assertEqual(parse_number("(50)"), -50.0)
        self.assertEqual(parse_number("-50"), -50.0)

    def test_non_numbers(self):
        self.assertIsNone(parse_number("الإجمالي"))
        self.assertIsNone(parse_number(""))
        self.assertIsNone(parse_number(None))

    def test_dates_are_day_first(self):
        self.assertEqual(parse_date("07/12/2026").isoformat(), "2026-12-07")
        self.assertEqual(parse_date("2026-11-01").isoformat(), "2026-11-01")
        self.assertEqual(parse_date("١٥/١١/٢٠٢٦").isoformat(), "2026-11-15")


class CleaningTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.table = reader.read_table(SALES_FILE)
        cls.parsed = reader.parse_sales(cls.table)

    def test_totals_row_is_removed_from_the_lines(self):
        self.assertEqual(len(self.parsed.totals_rows), 1)
        for line in self.parsed.lines:
            self.assertNotEqual(line.item_name, "الإجمالي")
            self.assertNotIn("اجمالي", line.item_name)

    def test_repeated_header_is_removed(self):
        self.assertEqual(self.parsed.repeated_headers, 1)
        for line in self.parsed.lines:
            self.assertNotEqual(line.item_name, "الصنف")

    def test_title_block_is_not_data(self):
        self.assertTrue(self.parsed.title_lines)
        for line in self.parsed.lines:
            self.assertNotIn("شركة الدولية", line.item_name)

    def test_every_line_has_quantity_and_value(self):
        for line in self.parsed.lines:
            self.assertGreater(line.qty, 0, f"row {line.row}")
            self.assertGreater(line.total, 0, f"row {line.row}")

    def test_source_totals_row_is_read(self):
        self.assertAlmostEqual(self.parsed.source_total, SOURCE_TOTAL, places=2)
        self.assertAlmostEqual(self.parsed.source_qty, SOURCE_QTY, places=3)


class TotalsMatchSourceTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        sales = reader.parse_sales(reader.read_table(SALES_FILE))
        purchases = reader.parse_sales(reader.read_table(PURCHASES_FILE), kind="شراء")
        items = reader.parse_items(reader.read_table(ITEMS_FILE))
        cls.sales = sales
        cls.result = report.build_report(
            sales, purchases=purchases, items=items,
            source_name=SALES_FILE, purchases_name=PURCHASES_FILE,
        )

    def test_lines_sum_to_the_totals_row(self):
        computed = round(sum(line.total for line in self.sales.lines), 2)
        self.assertAlmostEqual(computed, SOURCE_TOTAL, places=2)
        self.assertAlmostEqual(computed, self.sales.source_total, places=2)

    def test_items_sum_to_the_totals_row(self):
        self.assertAlmostEqual(
            sum(item["value"] for item in self.result["items"]), SOURCE_TOTAL, places=2
        )
        self.assertAlmostEqual(
            sum(item["qty"] for item in self.result["items"]), SOURCE_QTY, places=3
        )

    def test_customers_sum_to_the_totals_row(self):
        self.assertAlmostEqual(
            sum(customer["value"] for customer in self.result["customers"]),
            SOURCE_TOTAL,
            places=2,
        )

    def test_monthly_summary_sums_to_the_totals_row(self):
        self.assertAlmostEqual(
            sum(month["value"] for month in self.result["months"]), SOURCE_TOTAL, places=2
        )
        self.assertAlmostEqual(
            sum(month["qty"] for month in self.result["months"]), SOURCE_QTY, places=3
        )
        months = [month["key"] for month in self.result["months"]]
        self.assertEqual(months, ["2026-11", "2026-12"])

    def test_invoice_count_matches(self):
        self.assertEqual(self.result["totals"]["invoices"], SOURCE_INVOICES)

    def test_validation_checks_pass(self):
        self.assertTrue(self.result["checks"])
        for check in self.result["checks"]:
            self.assertTrue(check["ok"], check)
            self.assertAlmostEqual(check["diff"], 0.0, places=2)
        self.assertTrue(self.result["ok"])

    def test_purchases_total_matches_its_own_totals_row(self):
        purchases = [
            check for check in self.result["checks"] if check["label"] == "إجمالي المشتريات"
        ]
        self.assertEqual(len(purchases), 1)
        self.assertTrue(purchases[0]["ok"])

    def test_balance_net_movement(self):
        balances = {row["code"]: row for row in self.result["balances"]}
        self.assertIn("1001", balances)
        row = balances["1001"]
        self.assertAlmostEqual(row["net"], row["purchased"] - row["sold"], places=3)
        self.assertAlmostEqual(row["sold"], 18.0, places=3)


class OtherContainersTest(unittest.TestCase):
    """The same export must read the same whether it is HTML, xlsx or TSV."""

    @classmethod
    def setUpClass(cls):
        cls.table = reader.read_table(SALES_FILE)
        cls.tmpdir = tempfile.mkdtemp()

    def test_xlsx_input_gives_the_same_totals(self):
        from openpyxl import Workbook

        path = os.path.join(self.tmpdir, "sales.xlsx")
        workbook = Workbook()
        sheet = workbook.active
        for row in self.table.rows:
            sheet.append(list(row))
        workbook.save(path)

        parsed = reader.parse_sales(reader.read_table(path))
        self.assertAlmostEqual(parsed.total_value, SOURCE_TOTAL, places=2)
        self.assertAlmostEqual(parsed.total_qty, SOURCE_QTY, places=3)

    def test_tsv_input_gives_the_same_totals(self):
        path = os.path.join(self.tmpdir, "sales.tsv")
        with open(path, "w", encoding="utf-8") as handle:
            for row in self.table.rows:
                handle.write("\t".join("" if cell is None else str(cell) for cell in row) + "\n")

        parsed = reader.parse_sales(reader.read_table(path))
        self.assertAlmostEqual(parsed.total_value, SOURCE_TOTAL, places=2)
        self.assertAlmostEqual(parsed.total_qty, SOURCE_QTY, places=3)


class TotalsGuardTest(unittest.TestCase):
    def _write_export(self, totals_value):
        table = reader.read_table(SALES_FILE)
        columns = reader.find_header(table.rows)[1]
        rows = [row for row in table.rows if not reader._is_total_row(row, columns)]
        rows.append(["الإجمالي", "", "", "", "", "", str(SOURCE_QTY), "", str(totals_value)])
        path = os.path.join(tempfile.mkdtemp(), "sales_with_total.tsv")
        with open(path, "w", encoding="utf-8") as handle:
            for row in rows:
                handle.write("\t".join("" if cell is None else str(cell) for cell in row) + "\n")
        return path

    def test_matching_totals_pass_strict_mode(self):
        path = self._write_export(f"{SOURCE_TOTAL:.2f}")
        self.assertEqual(cli.main(["--sales", path, "--items", ITEMS_FILE, "--out",
                                   os.path.join(tempfile.mkdtemp(), "ok.xlsx"),
                                   "--strict", "--quiet"]), 0)

    def test_wrong_totals_row_fails_strict_mode(self):
        path = self._write_export("999.00")
        self.assertEqual(cli.main(["--sales", path, "--items", ITEMS_FILE, "--out",
                                   os.path.join(tempfile.mkdtemp(), "bad.xlsx"),
                                   "--strict", "--quiet"]), 1)

    def test_export_without_totals_row_still_builds(self):
        table = reader.read_table(SALES_FILE)
        columns = reader.find_header(table.rows)[1]
        rows = [row for row in table.rows if not reader._is_total_row(row, columns)]
        path = os.path.join(tempfile.mkdtemp(), "no_total.tsv")
        with open(path, "w", encoding="utf-8") as handle:
            for row in rows:
                handle.write("\t".join("" if cell is None else str(cell) for cell in row) + "\n")
        parsed = reader.parse_sales(reader.read_table(path))
        self.assertIsNone(parsed.source_total)
        result = report.build_report(parsed, source_name=path)
        self.assertEqual(result["checks"], [])
        self.assertTrue(result["ok"])


class WorkbookTest(unittest.TestCase):
    def test_workbook_is_written_with_every_sheet(self):
        output = os.path.join(ROOT, "reports", "_test_report.xlsx")
        os.makedirs(os.path.dirname(output), exist_ok=True)
        exit_code = cli.main(["--out", output, "--quiet"])
        self.assertEqual(exit_code, 0)
        self.assertTrue(os.path.exists(output))

        from openpyxl import load_workbook

        workbook = load_workbook(output)
        self.assertEqual(
            workbook.sheetnames,
            ["ملخص", "مبيعات الأصناف", "مبيعات العملاء", "المشتريات",
             "الأرصدة", "ملخص شهري", "بيانات منظفة"],
        )
        for sheet in workbook.worksheets:
            self.assertTrue(sheet.sheet_view.rightToLeft, sheet.title)

        summary = workbook["ملخص"]
        labels = {summary.cell(row=row, column=2).value: summary.cell(row=row, column=3).value
                  for row in range(1, summary.max_row + 1)}
        self.assertAlmostEqual(labels["إجمالي المبيعات"], SOURCE_TOTAL, places=2)

        statuses = [summary.cell(row=row, column=6).value for row in range(1, summary.max_row + 1)]
        self.assertIn("مطابق ✔", statuses)
        self.assertNotIn("غير مطابق ✖", statuses)
        os.remove(output)


if __name__ == "__main__":
    unittest.main()
