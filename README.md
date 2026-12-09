# Spreadsheet ID Audit

Catch identifiers that Excel changed between a source CSV and an XLSX worksheet. A cell can display `000123` but store the number `123`. The audit reports it even when the visible digits match.

## Install and run

Requires Python 3.10 or newer. From this checkout:

```sh
python -m pip install .
spreadsheet-id-audit source.csv export.xlsx --sheet Orders --key row_ref --column order_id
```

Use a **separate unique text key** such as `row_ref` to match rows. Do not use the identifier you are auditing as the key. Rows and columns may be reordered. Both inputs need exact header names on row 1. The CSV must be comma-delimited UTF-8 (with or without BOM). Repeat `--column` for each identifier, and add `--json` for structured output.

## Try it with synthetic data

```sh
python examples/make_demo.py
spreadsheet-id-audit examples/demo/source.csv examples/demo/export.xlsx \
  --sheet Orders --key row_ref --column order_id
```

The demo finds:

| Cell | What the audit reports |
| --- | --- |
| B2 | Backing value 123 is numeric, even though a simple zero mask produces 000123. |
| B3 | Long numeric ID differs from the source; consistent with precision loss. |
| B4 | A formula rather than literal text, regardless of the cached value. |
| B5 | Text 000123 is preserved; no finding. |

## Read the report

- **Changed:** literal identifier text differs, or a comparable numeric representation differs. Simple all-zero masks on nonnegative whole numbers are recognized; arbitrary Excel formats are not rendered.
- **Risky storage:** a numeric cell is reported even if the reconstructed display matches. Long numeric integers get an additional risk or likely precision-loss finding. The CSV establishes the difference, not the cause.
- **Not comparable:** formulas are not evaluated and caches are not used. Non-text values such as dates, booleans and Excel errors are flagged. A blank identifier is reported if the source is nonempty.
- **Key problems:** blank keys, non-text worksheet keys, duplicate keys and unmatched keys are separate findings. Ambiguous rows are not paired. Matching is literal and case-sensitive; no whitespace is trimmed from nonblank keys.

Exit codes: **0** clean, **1** findings, **2** invalid inputs or command. Reports include XLSX cell references when there is a cell to point to, and source CSV line numbers when there is a matching source row. Finding counts are not counts of affected rows; a cell may have multiple findings.

The tool reads inputs locally, never modifies them, and does not upload data. Reports can include original IDs and keys; treat them as you would the input files. Use the original CSV, not a CSV already saved after the identifiers were converted. Fully empty rows are ignored.

Run the test suite with `python -m unittest discover -s tests -v`.

MIT licensed.
