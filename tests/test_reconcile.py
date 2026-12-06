import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

from reconcile import source_rows
from pathlib import Path

from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]


class ReconcileTests(unittest.TestCase):
    def run_cli(self, paths, out, *flags):
        return subprocess.run([sys.executable, str(ROOT / "reconcile.py"),
                               *(str(p) for p in paths), "--out", str(out), *flags],
                              capture_output=True, text=True)

    def test_demo_counts_and_provenance(self):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "report.xlsx"
            proc = self.run_cli(sorted((ROOT / "examples").glob("*.csv")), out)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            wb = load_workbook(out)
            self.assertEqual(dict(list(wb["Summary"].values)[1:]),
                             {"Source files": 2, "Source records": 6, "Duplicate records": 2,
                              "Records with issues": 3})
            self.assertEqual(wb["Source"]["A2"].value, "warehouse_a.csv")
            self.assertEqual(wb["Source"]["B2"].value, 2)
            self.assertEqual(wb["Normalized"]["E2"].value, 28.5)
            self.assertEqual(wb["Normalized"]["D2"].value.strftime("%Y-%m-%d"), "2026-11-01")
            self.assertEqual(wb["Duplicates"].max_row, 3)
            wb.close()

    def test_excel_input_and_csv_formula_as_text(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            csv_path = base / "one.csv"
            csv_path.write_text("Order ID,Order Date,Total,Note\n001,2026-10-01,10,=1+2\n", encoding="utf-8")
            xlsx = base / "two.xlsx"
            wb = Workbook()
            wb.active.append(["Order ID", "Order Date", "Total", "Note"])
            wb.active.append(["001", "2026-10-01", 10, "second source"])
            wb.save(xlsx)
            out = base / "out.xlsx"
            proc = self.run_cli([csv_path, xlsx], out)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            result = load_workbook(out)
            self.assertEqual(result["Source"]["F2"].value, "=1+2")
            self.assertEqual(result["Source"]["F2"].data_type, "s")
            self.assertEqual(result["Duplicates"].max_row, 3)
            result.close()

    def test_legacy_conversion_is_passed_to_csv_reader(self):
        with patch("reconcile.shutil.which", return_value="in2csv"), patch("reconcile.subprocess.run") as proc:
            proc.return_value = subprocess.CompletedProcess([], 0, b'Order ID,Note\nA-1,"line 1\nline 2"\n', b"")
            rows = list(source_rows(Path("legacy.xls")))
            self.assertEqual(rows, [["Order ID", "Note"], ["A-1", "line 1\nline 2"]])
            self.assertEqual(proc.call_args.args[0][0:3], ["in2csv", "-f", "xls"])

    def test_invalid_header_and_no_overwrite(self):
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            csv_path = base / "one.csv"
            csv_path.write_text("Order ID,Order Number\n1,1\n", encoding="utf-8")
            out = base / "out.xlsx"
            proc = self.run_cli([csv_path], out)
            self.assertEqual(proc.returncode, 2)
            self.assertIn("duplicate normalized column", proc.stderr)
            self.assertFalse(out.exists())
            out.write_bytes(b"keep this file")
            proc = self.run_cli([csv_path], out)
            self.assertEqual(proc.returncode, 2)
            self.assertEqual(out.read_bytes(), b"keep this file")


if __name__ == "__main__":
    unittest.main()
