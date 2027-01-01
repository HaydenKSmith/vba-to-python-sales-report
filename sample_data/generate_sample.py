"""Generate the raw sales export used by the sample run and the tests.

The workbook is intentionally messy in the same ways a monthly extract often is:
padded text, blank rows, duplicate lines, mixed date formats, and a few
incomplete records. After cleaning, fifteen valid sales remain.

Run from the repository root:

    python sample_data/generate_sample.py
"""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

OUTPUT_PATH = Path(__file__).resolve().parent / "raw_sales_export.xlsx"
SHEET_NAME = "SalesExport"
HEADERS = ["Date", "Region", "Rep", "Product", "Units", "Unit Price"]

# Excel's day-zero is 1899-12-30 when the 1900 leap-year bug is taken into account.
EXCEL_EPOCH = date(1899, 12, 30)


def excel_serial(value: date) -> int:
    """Return the Excel serial number for a calendar date."""
    return (value - EXCEL_EPOCH).days


# Valid sales after cleaning. Dates are stored in mixed formats in the sheet
# so the cleaner has to normalise them.
CLEAN_SALES = [
    # date, region, rep, product, units, unit_price, date_storage
    (date(2026, 1, 5), "East", "A. Chen", "Widget A", 10, 12.50, "datetime"),
    (date(2026, 1, 6), "East", "A. Chen", "Widget B", 4, 20.00, "datetime"),
    (date(2026, 1, 7), "North", "B. Okonkwo", "Widget A", 8, 12.50, "datetime"),
    (date(2026, 1, 8), "North", "B. Okonkwo", "Gadget", 3, 45.00, "datetime"),
    (date(2026, 1, 9), "South", "C. Patel", "Widget B", 6, 20.00, "datetime"),
    (date(2026, 1, 10), "South", "C. Patel", "Gadget", 2, 45.00, "datetime"),
    (date(2026, 1, 12), "West", "D. Nguyen", "Widget A", 5, 12.50, "datetime"),
    (date(2026, 1, 13), "West", "D. Nguyen", "Widget B", 7, 20.00, "datetime"),
    (date(2026, 1, 14), "East", "A. Chen", "Gadget", 1, 45.00, "datetime"),
    (date(2026, 1, 15), "North", "B. Okonkwo", "Widget B", 9, 20.00, "datetime"),
    (date(2026, 1, 16), "South", "C. Patel", "Widget A", 11, 12.50, "datetime"),
    (date(2026, 1, 17), "West", "D. Nguyen", "Gadget", 4, 45.00, "datetime"),
    (date(2026, 1, 18), "East", "A. Chen", "Widget A", 2, 12.50, "mdy"),
    (date(2026, 1, 19), "North", "B. Okonkwo", "Gadget", 1, 45.00, "padded"),
    (date(2026, 1, 20), "West", "D. Nguyen", "Widget A", 3, 12.50, "serial"),
]


def _write_date(cell, sale_date: date, storage: str) -> None:
    """Write a date using one of the formats that appear in the raw export."""
    if storage == "datetime":
        cell.value = datetime(sale_date.year, sale_date.month, sale_date.day)
        cell.number_format = "YYYY-MM-DD"
    elif storage == "mdy":
        cell.value = sale_date.strftime("%m/%d/%Y")
    elif storage == "serial":
        cell.value = excel_serial(sale_date)
    elif storage == "padded":
        cell.value = sale_date.isoformat()
    else:
        raise ValueError(f"Unknown date storage: {storage}")


def build_workbook() -> Workbook:
    """Build the messy SalesExport workbook."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET_NAME

    for column, header in enumerate(HEADERS, start=1):
        cell = sheet.cell(1, column, header)
        cell.font = Font(bold=True)

    row_number = 2
    for sale_date, region, rep, product, units, price, storage in CLEAN_SALES:
        _write_date(sheet.cell(row_number, 1), sale_date, storage)
        # One valid row arrives with padded region text.
        sheet.cell(row_number, 2, f"  {region}  " if storage == "padded" else region)
        sheet.cell(row_number, 3, rep)
        sheet.cell(row_number, 4, product)
        sheet.cell(row_number, 5, units)
        sheet.cell(row_number, 6, price)
        row_number += 1

    # Exact duplicate of the first sale.
    first = CLEAN_SALES[0]
    _write_date(sheet.cell(row_number, 1), first[0], "datetime")
    sheet.cell(row_number, 2, first[1])
    sheet.cell(row_number, 3, first[2])
    sheet.cell(row_number, 4, first[3])
    sheet.cell(row_number, 5, first[4])
    sheet.cell(row_number, 6, first[5])
    row_number += 1

    # Duplicate that only matches after text is trimmed.
    _write_date(sheet.cell(row_number, 1), first[0], "datetime")
    sheet.cell(row_number, 2, " East ")
    sheet.cell(row_number, 3, " A. Chen ")
    sheet.cell(row_number, 4, " Widget A ")
    sheet.cell(row_number, 5, first[4])
    sheet.cell(row_number, 6, first[5])
    row_number += 1

    # Fully blank row.
    row_number += 1

    # Missing product.
    sheet.cell(row_number, 1, datetime(2026, 1, 21))
    sheet.cell(row_number, 2, "East")
    sheet.cell(row_number, 3, "A. Chen")
    sheet.cell(row_number, 4, None)
    sheet.cell(row_number, 5, 5)
    sheet.cell(row_number, 6, 12.50)
    row_number += 1

    # Unparseable date.
    sheet.cell(row_number, 1, "not-a-date")
    sheet.cell(row_number, 2, "South")
    sheet.cell(row_number, 3, "C. Patel")
    sheet.cell(row_number, 4, "Widget A")
    sheet.cell(row_number, 5, 2)
    sheet.cell(row_number, 6, 12.50)
    row_number += 1

    # Missing units.
    sheet.cell(row_number, 1, datetime(2026, 1, 22))
    sheet.cell(row_number, 2, "West")
    sheet.cell(row_number, 3, "D. Nguyen")
    sheet.cell(row_number, 4, "Widget B")
    sheet.cell(row_number, 5, None)
    sheet.cell(row_number, 6, 20.00)

    for column in range(1, 7):
        sheet.column_dimensions[get_column_letter(column)].width = 14

    return workbook


def main() -> None:
    """Write sample_data/raw_sales_export.xlsx."""
    workbook = build_workbook()
    workbook.save(OUTPUT_PATH)
    print(f"Wrote {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
