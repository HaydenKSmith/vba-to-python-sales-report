"""Parity tests: Python report figures and formatting match the expected result."""

from datetime import date
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from sales_report.clean import clean_sales_export, load_sales_export
from sales_report.report import build_summary, generate_monthly_report

SAMPLE_INPUT = Path(__file__).resolve().parents[1] / "sample_data" / "raw_sales_export.xlsx"
EXPECTED_REPORT = (
    Path(__file__).resolve().parents[1]
    / "sample_data"
    / "expected"
    / "monthly_sales_report_20260131.xlsx"
)
REPORT_DATE = date(2026, 1, 31)

# Independently calculated from the fifteen valid sales in the sample export.
EXPECTED_SUMMARY = [
    ("East", "Gadget", 1, 45.00),
    ("East", "Widget A", 12, 150.00),
    ("East", "Widget B", 4, 80.00),
    ("North", "Gadget", 4, 180.00),
    ("North", "Widget A", 8, 100.00),
    ("North", "Widget B", 9, 180.00),
    ("South", "Gadget", 2, 90.00),
    ("South", "Widget A", 11, 137.50),
    ("South", "Widget B", 6, 120.00),
    ("West", "Gadget", 4, 180.00),
    ("West", "Widget A", 8, 100.00),
    ("West", "Widget B", 7, 140.00),
]
EXPECTED_TOTAL_UNITS = 76
EXPECTED_TOTAL_REVENUE = 1502.50
EXPECTED_CLEAN_ROWS = 15


def test_sample_export_cleans_to_fifteen_rows():
    cleaned = clean_sales_export(load_sales_export(SAMPLE_INPUT))

    assert len(cleaned) == EXPECTED_CLEAN_ROWS
    assert cleaned["Revenue"].sum() == pytest.approx(EXPECTED_TOTAL_REVENUE)
    assert cleaned["Units"].sum() == EXPECTED_TOTAL_UNITS


def test_summary_matches_expected_region_and_product_figures():
    cleaned = clean_sales_export(load_sales_export(SAMPLE_INPUT))
    summary = build_summary(cleaned)

    actual = [
        (row.Region, row.Product, int(row.Units), round(float(row.Revenue), 2))
        for row in summary.itertuples(index=False)
    ]
    assert actual == EXPECTED_SUMMARY


def test_generated_report_matches_expected_figures(tmp_path: Path):
    output_path = generate_monthly_report(
        SAMPLE_INPUT, tmp_path, report_date=REPORT_DATE
    )

    workbook = load_workbook(output_path, data_only=True)
    summary = workbook["Summary"]

    assert summary["A1"].value == "Monthly Sales Report"
    assert summary["A2"].value == "Report date: 2026-01-31"

    headers = [summary.cell(4, column).value for column in range(1, 5)]
    assert headers == ["Region", "Product", "Units", "Revenue"]

    for offset, (region, product, units, revenue) in enumerate(EXPECTED_SUMMARY):
        row = 5 + offset
        assert summary.cell(row, 1).value == region
        assert summary.cell(row, 2).value == product
        assert summary.cell(row, 3).value == units
        assert summary.cell(row, 4).value == pytest.approx(revenue)

    totals_row = 5 + len(EXPECTED_SUMMARY)
    assert summary.cell(totals_row, 1).value == "Total"
    assert summary.cell(totals_row, 3).value == EXPECTED_TOTAL_UNITS
    assert summary.cell(totals_row, 4).value == pytest.approx(EXPECTED_TOTAL_REVENUE)

    cleaned_sheet = workbook["Cleaned Data"]
    assert cleaned_sheet.max_row == EXPECTED_CLEAN_ROWS + 1  # header + rows


def test_generated_report_applies_number_formats_and_header_styling(tmp_path: Path):
    output_path = generate_monthly_report(
        SAMPLE_INPUT, tmp_path, report_date=REPORT_DATE
    )
    workbook = load_workbook(output_path)
    summary = workbook["Summary"]

    header = summary["A4"]
    assert header.font.bold is True
    assert header.font.color.rgb in {"00FFFFFF", "FFFFFFFF"}
    assert header.fill.fgColor.rgb in {"001F4E79", "FF1F4E79"}

    assert summary["C5"].number_format == "#,##0"
    assert summary["D5"].number_format == "$#,##0.00"
    assert summary.column_dimensions["A"].width >= 12
    assert summary.column_dimensions["D"].width >= 12

    totals_row = 5 + len(EXPECTED_SUMMARY)
    assert summary.cell(totals_row, 1).font.bold is True
    assert summary.cell(totals_row, 4).number_format == "$#,##0.00"


def test_generated_report_matches_committed_expected_workbook(tmp_path: Path):
    output_path = generate_monthly_report(
        SAMPLE_INPUT, tmp_path, report_date=REPORT_DATE
    )
    actual = load_workbook(output_path, data_only=True)
    expected = load_workbook(EXPECTED_REPORT, data_only=True)

    for sheet_name in ("Summary", "Cleaned Data"):
        actual_sheet = actual[sheet_name]
        expected_sheet = expected[sheet_name]
        assert actual_sheet.max_row == expected_sheet.max_row
        assert actual_sheet.max_column == expected_sheet.max_column
        for row in expected_sheet.iter_rows(
            min_row=1,
            max_row=expected_sheet.max_row,
            max_col=expected_sheet.max_column,
        ):
            for cell in row:
                actual_value = actual_sheet.cell(cell.row, cell.column).value
                expected_value = cell.value
                if isinstance(expected_value, float):
                    assert actual_value == pytest.approx(expected_value)
                else:
                    assert actual_value == expected_value


def test_cleaned_data_sheet_lists_normalised_sales(tmp_path: Path):
    output_path = generate_monthly_report(
        SAMPLE_INPUT, tmp_path, report_date=REPORT_DATE
    )
    cleaned = pd.read_excel(output_path, sheet_name="Cleaned Data")

    assert list(cleaned.columns) == [
        "Date",
        "Region",
        "Rep",
        "Product",
        "Units",
        "Unit Price",
        "Revenue",
    ]
    assert set(cleaned["Region"]) == {"East", "North", "South", "West"}
    assert cleaned["Region"].str.strip().equals(cleaned["Region"])
