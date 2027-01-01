"""Cleaning steps migrated from the VBA module ``MonthlySalesReport``.

Each public function corresponds to one pass the original macro made over the
SalesExport sheet: trim text, drop incomplete rows, normalise dates, coerce
numbers, remove duplicates, and calculate line revenue.
"""

from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

REQUIRED_COLUMNS = ["Date", "Region", "Rep", "Product", "Units", "Unit Price"]
TEXT_COLUMNS = ["Region", "Rep", "Product"]
SOURCE_SHEET = "SalesExport"

# Excel stores dates as day counts from 1899-12-30 (the 1900 leap-year bug).
EXCEL_EPOCH = datetime(1899, 12, 30)

# Formats accepted in addition to real Excel dates and serial numbers.
DATE_FORMATS = ("%Y-%m-%d", "%m/%d/%Y", "%d-%b-%Y", "%d-%B-%Y")


def load_sales_export(path: str | Path, sheet_name: str = SOURCE_SHEET) -> pd.DataFrame:
    """Read the raw sales export sheet into a DataFrame.

    Migrated from VBA: opening the source workbook and locating the
    ``SalesExport`` sheet before the row loop starts.
    """
    workbook_path = Path(path)
    if not workbook_path.is_file():
        raise FileNotFoundError(f"Input file not found: {workbook_path}")

    frame = pd.read_excel(workbook_path, sheet_name=sheet_name, engine="openpyxl")
    missing = [column for column in REQUIRED_COLUMNS if column not in frame.columns]
    if missing:
        raise ValueError(
            "Sales export is missing required columns: " + ", ".join(missing)
        )
    return frame.loc[:, REQUIRED_COLUMNS].copy()


def trim_text_fields(frame: pd.DataFrame) -> pd.DataFrame:
    """Strip leading and trailing whitespace from Region, Rep, and Product.

    Migrated from VBA: ``Trim()`` applied to columns B, C, and D on each row.
    """
    cleaned = frame.copy()
    for column in TEXT_COLUMNS:
        cleaned[column] = cleaned[column].map(_trim_value)
    return cleaned


def drop_blank_rows(frame: pd.DataFrame) -> pd.DataFrame:
    """Remove rows that are empty or missing a required field.

    Migrated from VBA: the ``If`` guard that skipped a row when Date, Region,
    Product, Units, or Unit Price was blank. Rep is required here as well so
    every kept sale can be attributed.
    """
    cleaned = frame.copy()
    required = cleaned[REQUIRED_COLUMNS]
    blank_mask = required.isna().any(axis=1)
    for column in TEXT_COLUMNS:
        blank_mask = blank_mask | (cleaned[column].astype(str).str.strip() == "")
        blank_mask = blank_mask | (cleaned[column].astype(str).str.lower() == "nan")
    return cleaned.loc[~blank_mask].reset_index(drop=True)


def parse_sale_date(value: object) -> date | None:
    """Return a calendar date, or ``None`` if the value cannot be parsed.

    Migrated from VBA: ``IsDate`` plus ``CDate``, extended to accept ISO
    strings, US month/day strings, and Excel serial numbers that arrive as
    plain numbers after export.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    if isinstance(value, pd.Timestamp):
        return value.date()
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        serial = int(value)
        if serial <= 0:
            return None
        return (EXCEL_EPOCH + timedelta(days=serial)).date()

    text = str(value).strip()
    if not text or text.lower() == "nan":
        return None
    for date_format in DATE_FORMATS:
        try:
            return datetime.strptime(text, date_format).date()
        except ValueError:
            continue
    return None


def parse_sale_dates(frame: pd.DataFrame) -> pd.DataFrame:
    """Normalise the Date column and drop rows whose date cannot be read.

    Migrated from VBA: converting column A with ``CDate`` and skipping the
    row when conversion failed.
    """
    cleaned = frame.copy()
    cleaned["Date"] = cleaned["Date"].map(parse_sale_date)
    return cleaned.loc[cleaned["Date"].notna()].reset_index(drop=True)


def coerce_numeric_fields(frame: pd.DataFrame) -> pd.DataFrame:
    """Convert Units and Unit Price to numbers and drop rows that fail.

    Migrated from VBA: ``IsNumeric`` checks on columns E and F before the
    line total was calculated.
    """
    cleaned = frame.copy()
    cleaned["Units"] = pd.to_numeric(cleaned["Units"], errors="coerce")
    cleaned["Unit Price"] = pd.to_numeric(cleaned["Unit Price"], errors="coerce")
    valid = cleaned["Units"].notna() & cleaned["Unit Price"].notna()
    valid = valid & (cleaned["Units"] > 0) & (cleaned["Unit Price"] >= 0)
    cleaned = cleaned.loc[valid].reset_index(drop=True)
    cleaned["Units"] = cleaned["Units"].astype(int)
    cleaned["Unit Price"] = cleaned["Unit Price"].astype(float)
    return cleaned


def drop_duplicate_sales(frame: pd.DataFrame) -> pd.DataFrame:
    """Keep the first copy of each identical sale.

    Migrated from VBA: a nested loop that compared each cleaned row with the
    rows already written and skipped a match on every field.
    """
    return frame.drop_duplicates(subset=REQUIRED_COLUMNS, keep="first").reset_index(
        drop=True
    )


def add_line_revenue(frame: pd.DataFrame) -> pd.DataFrame:
    """Add a Revenue column equal to Units times Unit Price.

    Migrated from VBA: ``lineTotal = units * unitPrice`` inside the clean loop.
    """
    cleaned = frame.copy()
    cleaned["Revenue"] = cleaned["Units"] * cleaned["Unit Price"]
    return cleaned


def clean_sales_export(frame: pd.DataFrame) -> pd.DataFrame:
    """Run the full cleaning sequence used by the original macro.

    Order matches the VBA loop: trim, drop blanks, parse dates, coerce
    numbers, drop duplicates, then calculate revenue.
    """
    cleaned = trim_text_fields(frame)
    cleaned = drop_blank_rows(cleaned)
    cleaned = parse_sale_dates(cleaned)
    cleaned = coerce_numeric_fields(cleaned)
    cleaned = drop_duplicate_sales(cleaned)
    cleaned = add_line_revenue(cleaned)
    return cleaned.reset_index(drop=True)


def _trim_value(value: object) -> object:
    """Trim a cell if it is text; leave missing values unchanged."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return value
    if pd.isna(value):
        return value
    return str(value).strip()
