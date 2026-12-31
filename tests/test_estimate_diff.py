import contextlib
import io
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook

from estimate_diff import EstimateError, compare, main, parse_number, read_estimate, summarize, write_report


class EstimateDiffTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def book(self, name, rows, headers=None, prefix_rows=0):
        path = self.root / name
        wb = Workbook()
        ws = wb.active
        ws.title = "Estimate"
        for _ in range(prefix_rows):
            ws.append(["Title"])
        ws.append(headers or ["ID", "Description", "Unit", "Quantity", "Unit price"])
        for row in rows:
            ws.append(row)
        wb.save(path)
        wb.close()
        return path

    def test_all_statuses_and_reorder(self):
        a = self.book("a.xlsx", [
            ("001", "A", "m", 2, 5), ("002", "B", "m", 1, 30),
            ("003", "C", "m", 3, 4), ("004", "D", "m", 1, 10)])
        b = self.book("b.xlsx", [
            ("004", "D", "m", 1, 10), ("001", "A", "m", 3, 6),
            ("002", "B", "m", 1, 30), ("005", "E", "m", 5, 2)])
        ds = compare(read_estimate(a), read_estimate(b))
        self.assertEqual([d.status for d in ds],
                         ["changed", "unchanged", "removed", "unchanged", "added"])
        self.assertEqual(ds[0].changes, ("quantity", "unit_price"))
        self.assertEqual(ds[0].before.source, "Estimate!2")
        self.assertEqual(ds[0].after.source, "Estimate!3")
        t = summarize(ds)
        self.assertEqual((t["before"], t["after"], t["delta"]),
                         (Decimal(62), Decimal(68), Decimal(6)))
        out = self.root / "output.xlsx"
        write_report(ds, out)
        wb = load_workbook(out, data_only=True)
        self.assertEqual(wb.sheetnames, ["Summary", "Differences"])
        self.assertEqual(wb["Differences"]["A2"].value, "001")
        self.assertEqual(wb["Differences"]["N2"].value, 8)
        self.assertEqual(wb["Summary"]["B4"].value, 6)
        wb.close()

    def test_russian_header_offset_and_number_formats(self):
        a = self.book("a.xlsx", [("01", "Бетон", "м³", "1 234,50", "2,5")],
                      ["Код позиции", "Наименование", "Ед. изм.", "Количество",
                       "Цена за единицу"], 2)
        item = read_estimate(a, "Estimate", 3)["01"]
        self.assertEqual(item.amount, Decimal("3086.25"))

    def test_duplicate_id(self):
        a = self.book("a.xlsx", [("01", "A", "m", 1, 2), (" 01 ", "B", "m", 3, 4)])
        with self.assertRaisesRegex(EstimateError, "duplicate ID"):
            read_estimate(a)

    def test_formula_rejected(self):
        a = self.book("a.xlsx", [("01", "A", "m", "=1+2", 5)])
        with self.assertRaisesRegex(EstimateError, "formulas"):
            read_estimate(a)

    def test_ambiguous_header(self):
        a = self.book("a.xlsx", [], ["ID", "Description", "Unit", "Quantity", "Unit price", "Qty"])
        with self.assertRaisesRegex(EstimateError, "ambiguous columns"):
            read_estimate(a)

    def test_missing_header(self):
        a = self.book("a.xlsx", [], ["ID", "Description", "Unit", "Quantity"])
        with self.assertRaisesRegex(EstimateError, "missing columns"):
            read_estimate(a)

    def test_blank_row_ignored_and_partial_row_fails(self):
        a = self.book("a.xlsx", [(None, None, None, None, None), ("1", "B", "m", 1, 2)])
        self.assertEqual(list(read_estimate(a)), ["1"])
        b = self.book("b.xlsx", [("2", "B", "m", None, 3)])
        with self.assertRaises(EstimateError):
            read_estimate(b)

    def test_invalid_numbers(self):
        for bad in [True, None, "12 34", "1,234.50", "NaN", float("inf"),
                    "0.000000001", "10000000000000"]:
            with self.subTest(value=bad), self.assertRaises(EstimateError):
                parse_number(bad, "x")

    def test_rounding_negative_adjustment(self):
        a = self.book("a.xlsx", [("01", "A", "m", "1.005", 1),
                                  ("02", "Credit", "m", "-1.005", 1)])
        items = read_estimate(a)
        self.assertEqual(items["01"].amount, Decimal("1.01"))
        self.assertEqual(items["02"].amount, Decimal("-1.01"))

    def test_unit_change_is_flagged(self):
        a = self.book("a.xlsx", [("01", "A", "m", 1, 2)])
        b = self.book("b.xlsx", [("01", "A", "kg", 1, 2)])
        ds = compare(read_estimate(a), read_estimate(b))
        self.assertEqual(ds[0].status, "changed")
        out = self.root / "output.xlsx"
        write_report(ds, out)
        wb = load_workbook(out)
        self.assertEqual(wb["Differences"]["Q2"].value, "UNIT CHANGED")
        wb.close()

    def test_output_formula_like_text_literal(self):
        a = self.book("a.xlsx", [("01", "A", "m", 1, 2)])
        wb = load_workbook(a)
        ws = wb.active
        ws["B2"] = "=not_a_formula"
        ws["B2"].data_type = "s"
        wb.save(a)
        wb.close()
        out = self.root / "output.xlsx"
        write_report(compare(read_estimate(a), {}), out)
        wb = load_workbook(out)
        self.assertEqual(wb["Differences"]["D2"].data_type, "s")
        self.assertEqual(wb["Differences"]["D2"].value, "=not_a_formula")
        wb.close()

    def test_no_overwrite_input_or_output(self):
        a = self.book("a.xlsx", [("01", "A", "m", 1, 2)])
        original = a.read_bytes()
        b = self.book("b.xlsx", [("01", "A", "m", 2, 2)])
        output = self.root / "out.xlsx"
        output.write_bytes(b"existing")
        with contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(main([str(a), str(b), "-o", str(a)]), 2)
            self.assertEqual(main([str(a), str(b), "-o", str(output)]), 2)
        self.assertEqual(a.read_bytes(), original)
        self.assertEqual(output.read_bytes(), b"existing")

    def test_empty_estimates(self):
        a = self.book("a.xlsx", [])
        out = self.root / "empty.xlsx"
        self.assertEqual(write_report(compare(read_estimate(a), read_estimate(a)), out)["delta"], 0)
        wb = load_workbook(out)
        self.assertEqual(wb["Differences"].max_row, 1)
        wb.close()

    def test_bad_workbook_fails_without_output(self):
        a = self.root / "corrupt.xlsx"
        a.write_bytes(b"not a workbook")
        b = self.book("b.xlsx", [])
        out = self.root / "out.xlsx"
        with contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(main([str(a), str(b), "-o", str(out)]), 2)
        self.assertFalse(out.exists())

    def test_cli_large_input(self):
        a = self.book("a.xlsx", [(str(i), "A", "m", 1, 2) for i in range(1500)])
        b = self.book("b.xlsx", [(str(i), "A", "m", 2, 2) for i in range(1500)])
        out = self.root / "large.xlsx"
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(main([str(a), str(b), "-o", str(out)]), 0)
        wb = load_workbook(out, read_only=True)
        self.assertEqual(wb["Differences"].max_row, 1501)
        self.assertEqual(wb["Summary"]["B4"].value, 3000)
        wb.close()

if __name__ == "__main__":
    unittest.main()
