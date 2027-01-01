"""CLI tests for `python -m sales_report`."""

from datetime import date
from pathlib import Path
import subprocess
import sys

from openpyxl import load_workbook

SAMPLE_INPUT = Path(__file__).resolve().parents[1] / "sample_data" / "raw_sales_export.xlsx"


def test_cli_writes_dated_report(tmp_path: Path):
    result = subprocess.run(
        [
            sys.executable,
            "-m",
            "sales_report",
            str(SAMPLE_INPUT),
            "--out",
            str(tmp_path),
            "--report-date",
            "2026-01-31",
        ],
        check=False,
        capture_output=True,
        text=True,
    )

    assert result.returncode == 0, result.stderr
    output_path = tmp_path / "monthly_sales_report_20260131.xlsx"
    assert output_path.exists()
    assert "monthly_sales_report_20260131.xlsx" in result.stdout

    workbook = load_workbook(output_path, data_only=True)
    assert workbook["Summary"]["A2"].value == "Report date: 2026-01-31"
    assert workbook["Summary"]["D17"].value == 1502.50


def test_cli_rejects_missing_input(tmp_path: Path):
    result = subprocess.run(
        [
            sys.executable,
            "-m",
            "sales_report",
            str(tmp_path / "missing.xlsx"),
            "--out",
            str(tmp_path),
        ],
        check=False,
        capture_output=True,
        text=True,
    )

    assert result.returncode != 0
    assert "not found" in result.stderr.lower() or "not found" in result.stdout.lower()
