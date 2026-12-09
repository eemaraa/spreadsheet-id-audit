"""Read CSV text and XLSX cell types without writing either input."""
from collections import defaultdict
import csv
from decimal import Decimal
import re

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


def positions(headers, names, location):
    result = []
    for name in names:
        indices = [i for i, header in enumerate(headers) if header == name]
        if len(indices) != 1:
            status = "duplicated" if indices else "missing"
            raise ValueError(f"{location}: {status} header {name!r}")
        result.append(indices[0])
    return result


def audit(csv_path, xlsx_path, sheet_name, key, columns):
    """Return findings and count of rows paired by exact, unique text keys."""
    names = (key, *columns)
    if not columns or any(not name.strip() for name in names) or len(set(names)) != len(names):
        raise ValueError("The key and at least one identifier column must have distinct nonblank names.")
    findings = []

    def report(code, reason, **context):
        findings.append({"code": code, "reason": reason, **context})

    source = defaultdict(list)
    with csv_path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.reader(stream, strict=True)
        headers = next(reader, [])
        key_index, *indexes = positions(headers, names, "CSV")
        while True:
            line = reader.line_num + 1
            row = next(reader, None)
            if row is None:
                break
            if not row:
                continue
            if len(row) != len(headers):
                raise ValueError(f"CSV line {line}: expected {len(headers)} fields, found {len(row)}")
            if not any(row):
                continue
            if not row[key_index].strip():
                report("blank_csv_key", "CSV row has no key.", csv_line=line, column=key)
                continue
            source[row[key_index]].append((line, tuple(row[i] for i in indexes)))

    target = defaultdict(list)
    workbook = load_workbook(xlsx_path, read_only=True, data_only=False, keep_links=False)
    try:
        if sheet_name not in workbook.sheetnames or not hasattr(workbook[sheet_name], "iter_rows"):
            raise ValueError(f"Data worksheet not found: {sheet_name!r}")
        sheet = workbook[sheet_name]
        sheet.reset_dimensions()  # Do not assume a third-party export wrote accurate dimensions.
        rows = iter(sheet.iter_rows())
        key_index, *indexes = positions([cell.value for cell in next(rows, ())], names, "XLSX")
        for number, row in enumerate(rows, 2):
            if all(cell.value is None for cell in row):
                continue

            def read(index):
                cell = row[index] if index < len(row) else None
                return (f"{get_column_letter(index + 1)}{number}", getattr(cell, "value", None),
                        getattr(cell, "data_type", None), getattr(cell, "number_format", None))

            address, value, kind, _ = read(key_index)
            if value is None or isinstance(value, str) and not value.strip():
                report("blank_xlsx_key", "Worksheet row has no key.", cell=address, column=key)
            elif kind != "s":
                report("non_text_xlsx_key", "Worksheet key is not literal text; row cannot be matched.",
                       cell=address, column=key)
            else:
                target[value].append((address, tuple(read(i) for i in indexes)))
    finally:
        workbook.close()

    matched = 0
    for row_key in dict.fromkeys((*source, *target)):
        left, right = source.get(row_key, []), target.get(row_key, [])
        for rows, other, side, locator, orphan in (
            (left, right, "csv", "csv_line", "missing_xlsx_key"),
            (right, left, "xlsx", "cell", "unmatched_xlsx_key"),
        ):
            for point, _ in rows:
                context = {locator: point, "key": row_key, "column": key}
                if len(rows) > 1:
                    report(f"duplicate_{side}_key", "Key is ambiguous; no IDs compared.", **context)
                if not other:
                    report(orphan, "Key has no exact literal match in the other input.", **context)
        if len(left) != 1 or len(right) != 1:
            continue
        matched += 1
        (line, values), (_, cells) = left[0], right[0]
        for column, expected, (cell, value, kind, mask) in zip(columns, values, cells):
            context = dict(key=row_key, column=column, csv_line=line, cell=cell, expected=expected)
            inspect(report, expected, value, kind, mask, context)
    return {"sheet": sheet_name, "matched_rows": matched, "finding_count": len(findings), "findings": findings}


def inspect(report, expected, value, kind, mask, context):
    if kind == "f":
        report("formula_identifier", "Formula; neither the formula nor its cached result is used.", **context)
    elif value is None:
        if expected:
            report("missing_identifier", "Worksheet identifier is blank.", **context)
    elif kind == "s":
        if value != expected:
            report("changed_identifier", "Literal text differs from CSV.", stored=value, **context)
    elif kind != "n" or not isinstance(value, (float, int)):
        report("nonliteral_identifier", "Worksheet value is not literal text.", stored=str(value), **context)
    else:
        number = Decimal(str(value))
        if not number.is_finite():
            report("nonliteral_identifier", "Worksheet contains a non-finite number.", **context)
            return
        whole = number == number.to_integral_value()
        if whole:
            number = number.to_integral_value()
        stored = format(number, "f")
        context = dict(context, stored=stored)
        if whole and number >= 0 and re.fullmatch(r"0+", mask or ""):
            context["display_candidate"] = stored.zfill(len(mask))
        report("numeric_identifier", "Identifier is stored as a number rather than text.", **context)
        if expected != context.get("display_candidate", stored):
            reason = ("Simple zero-padded display differs from CSV." if "display_candidate" in context
                      else "Backing number differs from CSV; Excel display was not evaluated.")
            report("changed_identifier", reason, **context)
        integer_source = re.fullmatch(r"[+-]?[0-9]+", expected)
        digits = len(expected.lstrip("+-").lstrip("0")) if integer_source else 0
        if whole and (abs(number) >= 10**15 or digits > 15):
            if integer_source and Decimal(expected) != number:
                report("numeric_precision_loss", "Long integer differs from CSV; consistent with precision loss.",
                       **context)
            else:
                report("numeric_precision_risk", "Long numeric ID is at risk of Excel's 15-digit precision limit.",
                       **context)
