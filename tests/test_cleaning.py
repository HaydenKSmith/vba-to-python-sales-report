"""Tests for the sales-export cleaning rules migrated from VBA."""

from datetime import date, datetime

import pandas as pd
import pytest

from sales_report.clean import (
    add_line_revenue,
    clean_sales_export,
    coerce_numeric_fields,
    drop_blank_rows,
    drop_duplicate_sales,
    parse_sale_dates,
    trim_text_fields,
)


def _frame(rows: list[dict]) -> pd.DataFrame:
    return pd.DataFrame(rows)


def test_trim_text_fields_strips_region_rep_and_product():
    raw = _frame(
        [
            {
                "Date": date(2026, 1, 5),
                "Region": "  East  ",
                "Rep": " A. Chen ",
                "Product": " Widget A ",
                "Units": 10,
                "Unit Price": 12.50,
            }
        ]
    )

    cleaned = trim_text_fields(raw)

    assert cleaned.loc[0, "Region"] == "East"
    assert cleaned.loc[0, "Rep"] == "A. Chen"
    assert cleaned.loc[0, "Product"] == "Widget A"


def test_drop_blank_rows_removes_missing_required_fields():
    raw = _frame(
        [
            {
                "Date": date(2026, 1, 5),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget A",
                "Units": 10,
                "Unit Price": 12.50,
            },
            {
                "Date": None,
                "Region": None,
                "Rep": None,
                "Product": None,
                "Units": None,
                "Unit Price": None,
            },
            {
                "Date": date(2026, 1, 21),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "",
                "Units": 5,
                "Unit Price": 12.50,
            },
            {
                "Date": date(2026, 1, 22),
                "Region": "West",
                "Rep": "D. Nguyen",
                "Product": "Widget B",
                "Units": None,
                "Unit Price": 20.00,
            },
        ]
    )

    cleaned = drop_blank_rows(raw)

    assert len(cleaned) == 1
    assert cleaned.iloc[0]["Product"] == "Widget A"


def test_parse_sale_dates_accepts_mixed_formats_and_drops_invalid():
    raw = _frame(
        [
            {
                "Date": datetime(2026, 1, 5),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget A",
                "Units": 10,
                "Unit Price": 12.50,
            },
            {
                "Date": "01/18/2026",
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget A",
                "Units": 2,
                "Unit Price": 12.50,
            },
            {
                "Date": "2026-01-19",
                "Region": "North",
                "Rep": "B. Okonkwo",
                "Product": "Gadget",
                "Units": 1,
                "Unit Price": 45.00,
            },
            {
                "Date": 46042,  # Excel serial for 2026-01-20
                "Region": "West",
                "Rep": "D. Nguyen",
                "Product": "Widget A",
                "Units": 3,
                "Unit Price": 12.50,
            },
            {
                "Date": "not-a-date",
                "Region": "South",
                "Rep": "C. Patel",
                "Product": "Widget A",
                "Units": 2,
                "Unit Price": 12.50,
            },
        ]
    )

    cleaned = parse_sale_dates(raw)

    assert list(cleaned["Date"]) == [
        date(2026, 1, 5),
        date(2026, 1, 18),
        date(2026, 1, 19),
        date(2026, 1, 20),
    ]


def test_coerce_numeric_fields_drops_non_numeric_values():
    raw = _frame(
        [
            {
                "Date": date(2026, 1, 5),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget A",
                "Units": "10",
                "Unit Price": "12.50",
            },
            {
                "Date": date(2026, 1, 6),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget B",
                "Units": "n/a",
                "Unit Price": 20.00,
            },
        ]
    )

    cleaned = coerce_numeric_fields(raw)

    assert len(cleaned) == 1
    assert cleaned.iloc[0]["Units"] == 10
    assert cleaned.iloc[0]["Unit Price"] == pytest.approx(12.50)


def test_drop_duplicate_sales_keeps_first_occurrence():
    raw = _frame(
        [
            {
                "Date": date(2026, 1, 5),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget A",
                "Units": 10,
                "Unit Price": 12.50,
            },
            {
                "Date": date(2026, 1, 5),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget A",
                "Units": 10,
                "Unit Price": 12.50,
            },
            {
                "Date": date(2026, 1, 6),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget B",
                "Units": 4,
                "Unit Price": 20.00,
            },
        ]
    )

    cleaned = drop_duplicate_sales(raw)

    assert len(cleaned) == 2
    assert list(cleaned["Product"]) == ["Widget A", "Widget B"]


def test_add_line_revenue_multiplies_units_by_price():
    raw = _frame(
        [
            {
                "Date": date(2026, 1, 5),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget A",
                "Units": 10,
                "Unit Price": 12.50,
            }
        ]
    )

    cleaned = add_line_revenue(raw)

    assert cleaned.loc[0, "Revenue"] == pytest.approx(125.00)


def test_clean_sales_export_applies_every_rule_in_order():
    raw = _frame(
        [
            {
                "Date": datetime(2026, 1, 5),
                "Region": " East ",
                "Rep": " A. Chen ",
                "Product": " Widget A ",
                "Units": 10,
                "Unit Price": 12.50,
            },
            {
                "Date": datetime(2026, 1, 5),
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget A",
                "Units": 10,
                "Unit Price": 12.50,
            },
            {
                "Date": None,
                "Region": None,
                "Rep": None,
                "Product": None,
                "Units": None,
                "Unit Price": None,
            },
            {
                "Date": "not-a-date",
                "Region": "South",
                "Rep": "C. Patel",
                "Product": "Widget A",
                "Units": 2,
                "Unit Price": 12.50,
            },
            {
                "Date": "01/18/2026",
                "Region": "East",
                "Rep": "A. Chen",
                "Product": "Widget A",
                "Units": 2,
                "Unit Price": 12.50,
            },
        ]
    )

    cleaned = clean_sales_export(raw)

    assert len(cleaned) == 2
    assert list(cleaned["Date"]) == [date(2026, 1, 5), date(2026, 1, 18)]
    assert list(cleaned["Region"]) == ["East", "East"]
    assert cleaned["Revenue"].tolist() == pytest.approx([125.00, 25.00])
