"""Parse command-line arguments and generate the monthly sales report."""

from __future__ import annotations

import argparse
import sys
from datetime import date, datetime
from pathlib import Path

from sales_report.report import generate_monthly_report


def build_parser() -> argparse.ArgumentParser:
    """Return the CLI parser for the sales-report command."""
    parser = argparse.ArgumentParser(
        prog="python -m sales_report",
        description=(
            "Clean a raw sales export and write a dated monthly sales report."
        ),
    )
    parser.add_argument(
        "input",
        type=Path,
        help="Path to the raw sales export workbook (.xlsx).",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=Path("reports"),
        help="Directory for the dated report workbook (default: reports/).",
    )
    parser.add_argument(
        "--report-date",
        type=_parse_report_date,
        default=None,
        help="Report date as YYYY-MM-DD (default: today). Used in the filename.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    """Run the CLI and return a process exit code."""
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        output_path = generate_monthly_report(
            args.input, args.out, report_date=args.report_date
        )
    except FileNotFoundError as error:
        print(str(error), file=sys.stderr)
        return 1
    except ValueError as error:
        print(str(error), file=sys.stderr)
        return 1

    print(f"Wrote {output_path}")
    return 0


def _parse_report_date(value: str) -> date:
    """Parse a YYYY-MM-DD report date from the command line."""
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError as error:
        raise argparse.ArgumentTypeError(
            f"Invalid report date {value!r}; use YYYY-MM-DD."
        ) from error
