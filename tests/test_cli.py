import csv
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook


EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


class ToolkitTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)

    def cli(self, *args):
        return subprocess.run(
            [sys.executable, "-m", "opencommerce.cli", *map(str, args)],
            capture_output=True,
            text=True,
            check=False,
        )

    def test_sales_sample(self):
        result = self.cli("sales", EXAMPLES / "sales.csv")
        self.assertEqual(result.returncode, 0, result.stderr)
        report = json.loads(result.stdout)
        self.assertEqual(report["order_count"], 2)
        self.assertEqual(report["net_units"], 2)
        self.assertEqual(report["line_revenue"], "27.45")
        self.assertEqual(report["by_month"], {"2026-01": "47.40", "2026-02": "-19.95"})

    def test_catalog_sample(self):
        result = self.cli("audit", EXAMPLES / "catalog.csv", "--fail-on-issues")
        self.assertEqual(result.returncode, 2, result.stderr)
        report = json.loads(result.stdout)
        self.assertEqual(report["rows_checked"], 3)
        self.assertEqual(
            {issue["code"] for issue in report["issues"]},
            {"below_cost", "reference_deviation", "duplicate_sku", "missing_name", "invalid_price"},
        )

    def test_xlsx_conversion_and_audit(self):
        path = self.directory / "catalog.xlsx"
        output = self.directory / "catalog.csv"
        workbook = Workbook()
        table = workbook.create_sheet("Export")
        table.append(["SKU", "Name", "Price", "Reference_Price"])
        table.append(["0002", "+Sample", 75, 100])
        workbook.save(path)
        result = self.cli("audit", path, "--sheet", "Export")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(json.loads(result.stdout)["issues"], [])
        result = self.cli("convert", path, output, "--sheet", "Export")
        self.assertEqual(result.returncode, 0, result.stderr)
        with output.open(newline="") as stream:
            self.assertEqual(list(csv.reader(stream))[1], ["0002", "'+Sample", "75", "100"])
        self.assertEqual(self.cli("convert", path, output, "--sheet", "Export").returncode, 1)

    def test_decimal_comma_and_bom(self):
        path = self.directory / "sales.csv"
        path.write_text(
            "date;order_id;sku;quantity;unit_price\n2026-01-03;A;0001;3;0,10\n",
            encoding="utf-8-sig",
        )
        result = self.cli("sales", path, "--delimiter", ";")
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(json.loads(result.stdout)["line_revenue"], "0.30")

    def test_invalid_sales_reports_line_number(self):
        path = self.directory / "sales.csv"
        path.write_text("date,order_id,sku,quantity,unit_price\n2026-01-01,A,B,1,NaN\n")
        result = self.cli("sales", path)
        self.assertEqual(result.returncode, 1)
        self.assertIn("Row 2", result.stderr)

    def test_missing_columns(self):
        path = self.directory / "catalog.csv"
        path.write_text("sku,price\nA,10\n")
        result = self.cli("audit", path)
        self.assertEqual(result.returncode, 1)
        self.assertIn("Missing columns: name", result.stderr)
