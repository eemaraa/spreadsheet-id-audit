"""Command-line interface."""
import argparse
import csv
import json
from pathlib import Path
import sys
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl.utils.exceptions import InvalidFileException

from .audit import audit

try:
    from defusedxml.common import DefusedXmlException
except ImportError:
    # The installed distribution depends on defusedxml. This fallback permits
    # source-only runs in restricted environments with preinstalled openpyxl.
    XML_GUARD_ERRORS = ()
else:
    XML_GUARD_ERRORS = (DefusedXmlException,)

INPUT_ERRORS = (OSError, ValueError, KeyError, csv.Error, BadZipFile,
                InvalidFileException, ParseError) + XML_GUARD_ERRORS


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="spreadsheet-id-audit", description="Compare selected identifier columns in a CSV and XLSX."
    )
    parser.add_argument("csv", type=Path, help="original UTF-8 comma-delimited CSV")
    parser.add_argument("xlsx", type=Path, help="Excel workbook to inspect")
    parser.add_argument("--sheet", required=True, help="exact worksheet name")
    parser.add_argument("--key", required=True, help="header of the stable text key")
    parser.add_argument("--column", required=True, action="append", help="identifier header; repeat for more columns")
    parser.add_argument("--json", action="store_true", help="emit a JSON report on stdout")
    args = parser.parse_args(argv)
    try:
        if args.xlsx.suffix.lower() != ".xlsx":
            raise ValueError("Target workbook must have an .xlsx extension.")
        result = audit(args.csv, args.xlsx, args.sheet, args.key, args.column)
    except INPUT_ERRORS as exc:
        print(f"spreadsheet-id-audit: {exc}", file=sys.stderr)
        return 2

    if args.json:
        print(json.dumps(result, indent=2))
    else:
        print(f"Worksheet {result['sheet']!r}: {result['matched_rows']} matched row(s), "
              f"{result['finding_count']} finding(s).")
        for finding in result["findings"]:
            location = " / ".join(
                prefix + str(finding[field]) for prefix, field in (("CSV line ", "csv_line"), ("XLSX ", "cell"))
                if field in finding
            )
            fields = ", ".join(f"{field}={finding[field]!r}" for field in
                               ("key", "column", "expected", "stored", "display_candidate") if field in finding)
            print(f"{location}: {finding['code']}: {finding['reason']} ({fields})")
    return 1 if result["finding_count"] else 0


if __name__ == "__main__":
    sys.exit(main())
