import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import report


SAMPLE = """Date,Product,Region,Units,Unit Price,Revenue
2026-01-05,Starter,North,10,5.00,50.00
2026-01-06,Pro,South,4,15.00,60.00
2026-01-07,Starter,East,8,5.00,40.00
2026-01-08,Enterprise,North,2,40.00,80.00
"""

SEMICOLON = SAMPLE.replace(",", ";")


class ReportTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.csv = self.dir / "sales.csv"
        self.csv.write_text(SAMPLE, encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def test_numeric_columns_detected(self):
        fields, rows = report.read_csv(self.csv)
        self.assertEqual(
            report.numeric_columns(fields, rows),
            ["Units", "Unit Price", "Revenue"],
        )

    def test_build_creates_workbook_and_sheets(self):
        out = self.dir / "out.xlsx"
        result = report.build_report(self.csv, out)

        self.assertTrue(out.exists())
        self.assertEqual(result["rows"], 4)
        self.assertEqual(result["columns"], 6)
        self.assertEqual(result["chart"], ("Product", "Revenue"))

        wb = load_workbook(out)
        self.assertEqual(wb.sheetnames, ["Summary", "Data", "Chart"])
        self.assertEqual(wb["Summary"]["B4"].value, 4)

    def test_semicolon_delimiter_is_detected(self):
        path = self.dir / "semicolon.csv"
        path.write_text(SEMICOLON, encoding="utf-8")
        fields, rows = report.read_csv(path)
        self.assertEqual(fields[0], "Date")
        self.assertEqual(len(rows), 4)

    def test_unknown_value_column_raises(self):
        with self.assertRaises(ValueError):
            report.build_report(self.csv, self.dir / "out.xlsx", value="Nope")

    def test_non_numeric_value_column_raises(self):
        with self.assertRaises(ValueError):
            report.build_report(self.csv, self.dir / "out.xlsx", value="Product")

    def test_default_output_name(self):
        result = report.build_report(self.csv)
        self.assertTrue(result["output"].endswith("sales-report.xlsx"))


if __name__ == "__main__":
    unittest.main()
