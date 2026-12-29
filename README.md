# Excel Report Automation

Turn a folder of messy monthly sales and expense spreadsheets into a formatted management report. This demo reads mixed `.xlsx` and `.csv` exports, maps inconsistent column names from a YAML file, cleans dates and currency strings, logs every rejection, and writes an Excel workbook plus a two-page PDF summary.

The sample company, **Harbor & Pine Supply Co.**, and every figure in this repository are fictional.

## Before and after

The source files use extra title rows, blank lines, mixed date formats, duplicate invoices, and amounts stored as text such as `$1,234.50`.

![Messy sample spreadsheets](examples/preview_before.png)

The cleaner writes a Summary sheet with KPIs and a native Excel chart, a cleaned Data sheet, an Expenses sheet, and a Data Quality log.

![Excel summary sheet](examples/preview_excel_summary.png)

![PDF summary, page 1](examples/preview_pdf_page1.png)

| | Before | After |
| --- | --- | --- |
| Files | 6 exports with different headers | One workbook and one PDF |
| Dates | `01/15/2026`, `15-Jan-2026`, `Jan 15, 2026`, `3/4/26` | ISO dates |
| Amounts | `$85.00`, `USD 85.00`, plain numbers | Numeric currency |
| Regions | `WEST`, `W`, `MW`, `Southeast` | Northeast, Midwest, South, West |
| Problems | Hidden in the raw files | Listed on the Data Quality sheet |

Committed outputs, so you can review the result without running the tool:

- [examples/management_report.xlsx](examples/management_report.xlsx)
- [examples/management_report.pdf](examples/management_report.pdf)
- [examples/preview_excel_data.png](examples/preview_excel_data.png) — cleaned transactions
- [examples/preview_excel_quality.png](examples/preview_excel_quality.png) — data-quality log
- [examples/preview_pdf_page2.png](examples/preview_pdf_page2.png) — PDF page 2

On the sample quarter the report shows **$98,457** revenue, **$51,415** expenses, and **284** orders after skipping blank rows, removing 5 duplicates, and rejecting 5 rows that could not be trusted.

## Quick start

Python 3.11 or newer.

```bash
python -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"

report build --input samples/ --out out/
```

That writes `out/management_report.xlsx` and `out/management_report.pdf`.

```bash
ruff check .
pytest
```

## Adapt the column mapping

Client files rarely share one header row. Add their names to [`config/mapping.yaml`](config/mapping.yaml). The tool scans the first rows of each file, finds the header, and maps those aliases onto a canonical schema.

```yaml
sales:
  date:
    - Order Date
    - Sale Date
    - Transaction Date
  order_id:
    - "Invoice #"
    - Order ID
  revenue:
    - Line Total
    - Sales Amount
```

Quote any alias that contains `#`. In YAML, an unquoted `#` starts a comment.

Region nicknames live in the same file:

```yaml
region_aliases:
  west: West
  w: West
  mw: Midwest
```

Point the CLI at another mapping when a client has their own layout:

```bash
report build --input client_exports/ --out out/ --config config/mapping.yaml
```

Rows that are missing a required field, or that have a date or amount the parser cannot read, are left out of the totals and recorded with the source file and row number.

## What the report contains

**Excel workbook**

- **Summary** — revenue, expenses, net result, margin, order count, average order value, monthly / regional / category / product tables, and a clustered column chart
- **Data** — cleaned sales rows with filters and frozen headers
- **Expenses** — cleaned operating expenses
- **Data Quality** — cleaning counts plus every rejected or duplicate row

**PDF**

- Page 1: KPIs, monthly chart, monthly table, revenue by region
- Page 2: category and product tables, data-quality summary

## Project structure

```
config/mapping.yaml          Column aliases and region names
samples/                     Fictional messy .xlsx and .csv inputs
examples/                    Generated workbook, PDF, and PNG previews
src/excel_report/
  cli.py                     `report build` command
  ingest.py                  File discovery, header detection, column mapping
  parsers.py                 Dates, currency strings, quantities
  clean.py                   Validation, normalization, dedupe
  aggregate.py               KPIs and rollups
  excel_writer.py            Formatted workbook and Excel chart
  pdf_writer.py              PDF summary and matplotlib chart
  pipeline.py                End-to-end run
tests/                       Parsing, cleaning, aggregation, and a full sample run
scripts/make_samples.py      Rebuilds the fictional source files
```

## About the author

**Rodrigo Hernandez**  
Redglare Consulting  
[https://redglareconsulting.com](https://redglareconsulting.com)  
[LinkedIn](https://www.linkedin.com/in/rodrigohz/)

I build practical automation for finance and operations teams: cleaning spreadsheet exports, reconciling monthly files, and producing reports people can actually use. This repository is a small, inspectable example of that work.

## License

MIT. See [LICENSE](LICENSE).
