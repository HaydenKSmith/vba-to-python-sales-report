# Monthly sales report: VBA to Python

Many small teams run a monthly sales report through a VBA macro like this: open last month’s export, click a button, and hope the cleaned totals still match the source sheet. This repository keeps that original macro and replaces it with a tested Python script that produces the same workbook.

![Before and after: the raw sales export and the monthly sales report produced from it](docs/images/before-after.png)

## Quick start on Windows

Python 3.10 or later is required ([python.org](https://www.python.org/downloads/)).

Double-click `run.bat` in the repository folder. It creates a virtual environment in `.venv`, installs the requirements, and builds the report from the sample export with a fixed report date.

When it finishes, open `reports\monthly_sales_report_20260131.xlsx`.

The rest of this README describes the project in detail, including manual setup for Windows, Linux and macOS.

The input is a raw sales export with six columns: date, region, rep, product, units, and unit price. The output is a dated Excel file with a region-and-product summary, a totals row, and a cleaned transaction sheet.

## The problem

The monthly extract is rarely clean. Region names arrive with extra spaces, dates show up as real Excel dates, text, or serial numbers, and the same sale is sometimes pasted twice. A desktop macro can paper over that, but the logic lives inside one workbook:

- The sheet must be named `SalesExport`, and the columns must stay in a fixed order.
- Date conversion follows the workstation locale, so `01/18/2026` is not equally safe on every machine.
- Cleaning, aggregation, formatting, and `SaveAs` all run in one procedure tied to `ActiveWorkbook`.
- There is no automated check that the saved totals still match the source rows.

The Python version keeps the same business rules and the same report layout, and it can be run from a terminal or a scheduler without opening Excel.

## Before and after

| | VBA macro | Python script |
| --- | --- | --- |
| Where it runs | Desktop Excel, macros enabled | Any machine with Python 3.10+ |
| How it starts | Open the export, run `GenerateMonthlySalesReport` | `python -m sales_report input.xlsx --out reports/` |
| Input | Active workbook, sheet `SalesExport` | Explicit path to an `.xlsx` file |
| Cleaning | Row loop with `Trim`, `IsDate`, `IsNumeric` | Named functions in `sales_report.clean` |
| Summary | Dictionary keyed by `Region\|Product` | `pandas` group-by, sorted by region then product |
| Output | Dated workbook beside the source file | Dated workbook in the chosen output folder |
| Checks | Manual review of the saved file | `pytest` coverage of cleaning rules and report figures |
| Repeat runs | Depends on the open workbook and Excel settings | Same command, same input, same figures |

## Project layout

```
.
├── README.md
├── LICENSE
├── requirements.txt
├── pyproject.toml
├── .github/workflows/tests.yml
├── legacy_vba/
│   └── MonthlySalesReport.bas      # Original macro this script replaces
├── sales_report/
│   ├── __init__.py
│   ├── __main__.py                 # python -m sales_report
│   ├── cli.py                      # Command-line arguments
│   ├── clean.py                    # Trim, blanks, dates, numbers, duplicates
│   └── report.py                   # Summary, formatting, workbook writing
├── sample_data/
│   ├── generate_sample.py          # Builds the messy input workbook
│   ├── raw_sales_export.xlsx
│   └── expected/
│       └── monthly_sales_report_20260131.xlsx
└── tests/
    ├── test_cleaning.py            # Cleaning rules
    ├── test_parity.py              # Figures, formats, expected workbook
    └── test_cli.py                 # Command-line success and error paths
```

## VBA steps mapped to Python

| VBA step | What the macro does | Python |
| --- | --- | --- |
| Locate source | Find `SalesExport` on `ActiveWorkbook` | `load_sales_export()` |
| Trim text | `Trim()` on Region, Rep, Product | `trim_text_fields()` |
| Skip blanks | Ignore rows missing a required field | `drop_blank_rows()` |
| Fix dates | `IsDate` / `CDate`, plus numeric serials | `parse_sale_dates()` |
| Check numbers | `IsNumeric` on Units and Unit Price | `coerce_numeric_fields()` |
| Drop duplicates | Skip a row already written | `drop_duplicate_sales()` |
| Line total | `Units * Unit Price` | `add_line_revenue()` |
| Full clean pass | The row loop in `CleanSalesRows` | `clean_sales_export()` |
| Summarise | Dictionary totals by region and product | `build_summary()` |
| Format and save | Header style, number formats, widths, `SaveAs` | `write_report_workbook()` |
| Run everything | `GenerateMonthlySalesReport` | `generate_monthly_report()` |

## Cleaning rules

A source row is kept only when all of the following are true:

1. Region, Rep, and Product are non-empty after trimming.
2. Date, Units, and Unit Price are present.
3. The date can be read as an Excel date, an Excel serial number, `YYYY-MM-DD`, `MM/DD/YYYY`, or `DD-MMM-YYYY`.
4. Units is a number greater than zero, and Unit Price is a number greater than or equal to zero.
5. The cleaned row is not an exact duplicate of an earlier kept row.

Revenue on each kept row is `Units × Unit Price`. The summary sheet groups those rows by region and product, sorts by region then product, and adds a totals row.

## Install

Python 3.10 or newer is required.

```bash
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

`requirements.txt` includes pandas, openpyxl, and pytest.

## Run

From the repository root:

```bash
python -m sales_report sample_data/raw_sales_export.xlsx --out reports/
```

That writes `reports/monthly_sales_report_YYYYMMDD.xlsx`, using today’s date in the filename. To pin the date, which is useful when comparing against the committed expected workbook:

```bash
python -m sales_report sample_data/raw_sales_export.xlsx --out reports/ --report-date 2026-01-31
```

The report workbook contains:

- **Summary** — title, report date, units and revenue by region and product, totals, header styling, currency formats, and set column widths.
- **Cleaned Data** — the rows that survived cleaning, with revenue on each line.

To rebuild the messy input workbook:

```bash
python sample_data/generate_sample.py
```

## Test

```bash
pytest
```

The tests cover each cleaning rule, the command-line entry point, and parity with the expected sample figures: 15 cleaned sales, 76 units, and 1,502.50 in revenue. They also check header styling, number formats, column widths, and cell values against `sample_data/expected/monthly_sales_report_20260131.xlsx`.

GitHub Actions runs the same `pytest` command on Python 3.10 and 3.12.

## How I approach migrations

A VBA-to-Python migration is finished when the new script can replace the macro without changing the numbers people already trust. The sequence that keeps that true is:

1. **Write down the current behaviour.** Read the macro as a specification: inputs, cleaning rules, grouping, formatting, and the saved filename. Note the fragile parts separately from the business rules.
2. **Keep the rules, drop the workbook coupling.** Locale-sensitive dates, `ActiveWorkbook`, and hard-coded column positions become explicit parsing, file paths, and named columns.
3. **Prove parity with fixtures.** A small messy export, an independently calculated expected total, and tests for each cleaning rule catch drift before the script is scheduled.
4. **Leave a readable map.** Someone who knows the old macro should be able to find each step in the new code without reverse-engineering either side.

The original `.bas` file stays in the repository so that mapping remains checkable.

## Related projects

- [excel-report-automation](https://github.com/HaydenKSmith/excel-report-automation): Consolidate weekly site timesheets from several Excel workbooks into one validated master workbook.
- [excel-to-sql-pipeline](https://github.com/HaydenKSmith/excel-to-sql-pipeline): Load messy Excel workbooks into a validated SQLite or PostgreSQL database.
- [excel-to-powerbi](https://github.com/HaydenKSmith/excel-to-powerbi): Clean a messy Excel operations workbook with Power Query and build a star-schema Power BI dashboard.

## License

MIT. See [LICENSE](LICENSE).
