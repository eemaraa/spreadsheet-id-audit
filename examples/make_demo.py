"""Generate an example from synthetic identifiers; no real data required."""
from pathlib import Path
from openpyxl import Workbook

folder = Path(__file__).resolve().parent / "demo"
folder.mkdir(exist_ok=True)
(folder / "source.csv").write_text(
    "row_ref,order_id\noriginal,000123\nlong,1234567890123456\npad,000123\nformula,000123\n",
    encoding="utf-8",
)
book = Workbook()
sheet = book.active
sheet.title = "Orders"
for row in [
    ("row_ref", "order_id"), ("pad", 123), ("long", 1234567890123450),
    ("formula", '=TEXT(123,"000000")'), ("original", "000123"),
]:
    sheet.append(row)
sheet["B2"].number_format = "000000"
book.save(folder / "export.xlsx")
print(f"Created {folder / 'source.csv'} and {folder / 'export.xlsx'}")
