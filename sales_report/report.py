"""Summary, formatting, and workbook writing migrated from the VBA macro."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from sales_report.clean import clean_sales_export, load_sales_export

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=16, color="1F4E79")
TOTAL_FONT = Font(bold=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)
UNITS_FORMAT = "#,##0"
MONEY_FORMAT = "$#,##0.00"
DATE_FORMAT = "YYYY-MM-DD"

SUMMARY_COLUMNS = ["Region", "Product", "Units", "Revenue"]
CLEANED_COLUMNS = [
    "Date",
    "Region",
    "Rep",
    "Product",
    "Units",
    "Unit Price",
    "Revenue",
]


def build_summary(cleaned: pd.DataFrame) -> pd.DataFrame:
    """Aggregate units and revenue by region and product.

    Migrated from VBA: a ``Scripting.Dictionary`` keyed by ``Region|Product``
    that accumulated units and line totals, then wrote the keys out sorted.
    """
    summary = (
        cleaned.groupby(["Region", "Product"], as_index=False)[["Units", "Revenue"]]
        .sum()
        .sort_values(["Region", "Product"], kind="mergesort")
        .reset_index(drop=True)
    )
    summary["Units"] = summary["Units"].astype(int)
    summary["Revenue"] = summary["Revenue"].astype(float)
    return summary.loc[:, SUMMARY_COLUMNS]


def report_filename(report_date: date) -> str:
    """Return the dated workbook name used by the original SaveAs step."""
    return f"monthly_sales_report_{report_date.strftime('%Y%m%d')}.xlsx"


def write_report_workbook(
    cleaned: pd.DataFrame,
    summary: pd.DataFrame,
    output_path: str | Path,
    report_date: date,
) -> Path:
    """Write the Summary and Cleaned Data sheets with the VBA formatting.

    Migrated from VBA: creating a new workbook, writing the summary table,
    adding a totals row, applying number formats and column widths, then
    saving a dated ``.xlsx`` file.
    """
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "Summary"
    _write_summary_sheet(summary_sheet, summary, report_date)

    cleaned_sheet = workbook.create_sheet("Cleaned Data")
    _write_cleaned_sheet(cleaned_sheet, cleaned)

    workbook.save(path)
    return path


def generate_monthly_report(
    input_path: str | Path,
    output_dir: str | Path,
    report_date: date | None = None,
) -> Path:
    """Run the full migration path: load, clean, summarise, format, and save.

    This is the Python equivalent of ``GenerateMonthlySalesReport``.
    """
    run_date = report_date or date.today()
    raw = load_sales_export(input_path)
    cleaned = clean_sales_export(raw)
    summary = build_summary(cleaned)
    output_path = Path(output_dir) / report_filename(run_date)
    return write_report_workbook(cleaned, summary, output_path, run_date)


def _write_summary_sheet(
    sheet: Worksheet, summary: pd.DataFrame, report_date: date
) -> None:
    """Lay out the Summary sheet: title, headers, detail rows, and totals."""
    sheet["A1"] = "Monthly Sales Report"
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = f"Report date: {report_date.isoformat()}"
    sheet["A2"].font = Font(italic=True, color="595959")

    header_row = 4
    for column, name in enumerate(SUMMARY_COLUMNS, start=1):
        cell = sheet.cell(header_row, column, name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
        cell.border = THIN_BORDER

    for offset, row in enumerate(summary.itertuples(index=False), start=1):
        excel_row = header_row + offset
        values = [row.Region, row.Product, int(row.Units), float(row.Revenue)]
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(excel_row, column, value)
            cell.border = THIN_BORDER
            if column == 3:
                cell.number_format = UNITS_FORMAT
            elif column == 4:
                cell.number_format = MONEY_FORMAT

    totals_row = header_row + len(summary) + 1
    sheet.cell(totals_row, 1, "Total").font = TOTAL_FONT
    sheet.cell(totals_row, 2, "").font = TOTAL_FONT
    units_cell = sheet.cell(totals_row, 3, int(summary["Units"].sum()))
    revenue_cell = sheet.cell(totals_row, 4, float(summary["Revenue"].sum()))
    units_cell.font = TOTAL_FONT
    revenue_cell.font = TOTAL_FONT
    units_cell.number_format = UNITS_FORMAT
    revenue_cell.number_format = MONEY_FORMAT
    for column in range(1, 5):
        sheet.cell(totals_row, column).border = THIN_BORDER
        sheet.cell(totals_row, column).fill = PatternFill("solid", fgColor="D6DCE4")

    widths = {"A": 16, "B": 14, "C": 12, "D": 14}
    for letter, width in widths.items():
        sheet.column_dimensions[letter].width = width

    sheet.freeze_panes = "A5"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.oddHeader.left.text = "Monthly Sales Report"
    sheet.print_title_rows = "1:4"


def _write_cleaned_sheet(sheet: Worksheet, cleaned: pd.DataFrame) -> None:
    """Write the cleaned transaction list used as the summary source."""
    for column, name in enumerate(CLEANED_COLUMNS, start=1):
        cell = sheet.cell(1, column, name)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
        cell.border = THIN_BORDER

    records = cleaned.loc[:, CLEANED_COLUMNS].to_dict(orient="records")
    for offset, row in enumerate(records, start=2):
        sale_date = row["Date"]
        if isinstance(sale_date, datetime):
            sale_date = sale_date.date()
        values = [
            sale_date,
            row["Region"],
            row["Rep"],
            row["Product"],
            int(row["Units"]),
            float(row["Unit Price"]),
            float(row["Revenue"]),
        ]
        for column, value in enumerate(values, start=1):
            cell = sheet.cell(offset, column, value)
            cell.border = THIN_BORDER
            if column == 1:
                cell.number_format = DATE_FORMAT
            elif column == 5:
                cell.number_format = UNITS_FORMAT
            elif column in (6, 7):
                cell.number_format = MONEY_FORMAT

    widths = {
        "A": 14,
        "B": 12,
        "C": 14,
        "D": 12,
        "E": 10,
        "F": 12,
        "G": 12,
    }
    for letter, width in widths.items():
        sheet.column_dimensions[letter].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(CLEANED_COLUMNS))}{len(cleaned) + 1}"
