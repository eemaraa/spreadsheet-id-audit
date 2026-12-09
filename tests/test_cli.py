"""End-to-end tests of the public module entry point with synthetic files."""
import csv
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import Workbook


class AuditCLI(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.csv = Path(folder.name) / "input.csv"
        self.xlsx = Path(folder.name) / "export.xlsx"

    def create(self, source, target, mask=None):
        with self.csv.open("w", encoding="utf-8-sig", newline="") as stream:
            csv.writer(stream).writerows([("key", "id"), *source])
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Orders"
        sheet.append(("id", "key"))
        for key, value in target:
            sheet.append((value, key))
        if mask:
            sheet["A2"].number_format = mask
        workbook.save(self.xlsx)

    def command(self, *args, sheet="Orders"):
        return subprocess.run(
            [sys.executable, "-m", "spreadsheet_id_audit", str(self.csv), str(self.xlsx),
             "--sheet", sheet, "--key", "key", "--column", "id", *args],
            text=True, capture_output=True, check=False,
        )

    def result(self, status=1):
        response = self.command("--json")
        self.assertEqual(response.returncode, status, response.stderr)
        return json.loads(response.stdout)

    def test_identical_with_reordered_rows_and_columns(self):
        self.create([("a", "00012"), ("b", "12345678901234569")],
                    [("b", "12345678901234569"), ("a", "00012")])
        before = self.csv.read_bytes(), self.xlsx.read_bytes()
        self.assertEqual(self.result(0)["matched_rows"], 2)
        self.assertEqual(before, (self.csv.read_bytes(), self.xlsx.read_bytes()))

    def test_zero_mask_is_risk_not_value_change(self):
        self.create([("a", "000123")], [("a", 123)], "000000")
        finding, = self.result()["findings"]
        self.assertEqual((finding["code"], finding["cell"], finding["stored"], finding["display_candidate"]),
                         ("numeric_identifier", "A2", "123", "000123"))

    def test_unpadded_numeric_reports_value_change_too(self):
        self.create([("a", "000123")], [("a", 123)])
        self.assertEqual([f["code"] for f in self.result()["findings"]],
                         ["numeric_identifier", "changed_identifier"])

    def test_large_integer_altered(self):
        self.create([("a", "1234567890123456")], [("a", 1234567890123450)])
        self.assertEqual([f["code"] for f in self.result()["findings"]],
                         ["numeric_identifier", "changed_identifier", "numeric_precision_loss"])

    def test_large_integer_unchanged_still_risky(self):
        self.create([("a", "1234567890123450")], [("a", 1234567890123450)])
        self.assertEqual([f["code"] for f in self.result()["findings"]],
                         ["numeric_identifier", "numeric_precision_risk"])

    def test_formula_ignores_a_nonempty_cache(self):
        self.create([("a", "123")], [("a", "=123")])
        with ZipFile(self.xlsx) as workbook:
            entries = {name: workbook.read(name) for name in workbook.namelist()}
        entry = "xl/worksheets/sheet1.xml"
        ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        xml = ET.fromstring(entries[entry])
        formula_cell = xml.find(".//x:c[@r='A2']", ns)
        self.assertIsNotNone(formula_cell.find("x:f", ns))
        cached_value = formula_cell.find("x:v", ns)
        self.assertIsNotNone(cached_value)
        cached_value.text = "123"
        entries[entry] = ET.tostring(xml, encoding="utf-8")
        with ZipFile(self.xlsx, "w") as workbook:
            for name, data in entries.items():
                workbook.writestr(name, data)
        self.assertEqual([f["code"] for f in self.result()["findings"]], ["formula_identifier"])

    def test_key_problems_never_pair(self):
        self.create([("dup", "v"), ("dup", "w"), ("missing", "y"), ("", "z")],
                    [("dup", "x"), ("dup", "y"), ("extra", "z"), (None, "w"),
                     (42, "x"), ("=1", "y")])
        result = self.result()
        self.assertEqual(result["matched_rows"], 0)
        self.assertCountEqual([f["code"] for f in result["findings"]],
                              ["duplicate_csv_key"] * 2 + ["duplicate_xlsx_key"] * 2 +
                              ["blank_csv_key", "blank_xlsx_key", "missing_xlsx_key", "unmatched_xlsx_key"]
                              + ["non_text_xlsx_key"] * 2)

    def test_blank_and_nonliteral_values(self):
        self.create([("a", "x"), ("b", "y"), ("c", "")], [("a", None), ("b", True), ("c", None)])
        self.assertEqual([f["code"] for f in self.result()["findings"]],
                         ["missing_identifier", "nonliteral_identifier"])

    def test_literal_formula_like_csv_and_xlsx_text(self):
        self.create([("a", "a=b")], [("a", "a=b")])
        self.assertEqual(self.result(0)["finding_count"], 0)

    def test_human_readable_location(self):
        self.create([("a", "old")], [("a", "new")])
        response = self.command()
        self.assertEqual(response.returncode, 1)
        self.assertIn("CSV line 2 / XLSX A2: changed_identifier", response.stdout)

    def test_wrong_sheet(self):
        self.create([], [])
        response = self.command("--json", sheet="Other")
        self.assertEqual(response.returncode, 2)
        self.assertFalse(response.stdout)
        self.assertIn("Data worksheet not found", response.stderr)

    def test_absent_or_duplicate_header_is_invalid_input(self):
        self.create([], [])
        for headers, message in (("key,other\n", "missing header"), ("key,id,id\n", "duplicated header")):
            with self.subTest(headers=headers):
                self.csv.write_text(headers, encoding="utf-8")
                response = self.command()
                self.assertEqual(response.returncode, 2)
                self.assertIn(message, response.stderr)

    def test_report_quotes_untrusted_text(self):
        self.create([("a", "\x1b[2J")], [("a", "other")])
        response = self.command()
        self.assertEqual(response.returncode, 1)
        self.assertNotIn("\x1b", response.stdout)
