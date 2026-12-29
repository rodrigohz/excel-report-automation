"""Write a formatted Excel workbook with KPIs, tables, and a native chart."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from excel_report.aggregate import ReportTables
from excel_report.config import ReportConfig
from excel_report.quality import QualityLog

NAVY = "1B365D"
TEAL = "2A6F7F"
SLATE = "334155"
GOLD = "B45309"
PALE = "F4F7FA"
WHITE = "FFFFFF"
RED_SOFT = "FDECEC"
LINE = "D6DEE8"

thin = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)


def write_excel_report(
    path: Path,
    *,
    config: ReportConfig,
    tables: ReportTables,
    sales: pd.DataFrame,
    expenses: pd.DataFrame,
    quality: QualityLog,
) -> None:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Summary"
    _write_summary(summary, config, tables)

    sales_sheet = workbook.create_sheet("Data")
    _write_data_sheet(
        sales_sheet,
        sales,
        title="Cleaned sales transactions",
        currency_columns={"unit_price", "revenue"},
        date_columns={"date"},
    )

    expense_sheet = workbook.create_sheet("Expenses")
    _write_data_sheet(
        expense_sheet,
        expenses,
        title="Cleaned operating expenses",
        currency_columns={"amount"},
        date_columns={"date"},
    )

    quality_sheet = workbook.create_sheet("Data Quality")
    _write_quality_sheet(quality_sheet, quality)

    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)


def _write_summary(sheet: Worksheet, config: ReportConfig, tables: ReportTables) -> None:
    sheet.sheet_view.showGridLines = False
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1
    sheet.page_setup.paperSize = sheet.PAPERSIZE_TABLOID
    sheet.print_title_rows = "1:3"
    sheet.oddHeader.left.text = config.company_name.replace("&", "&&")
    sheet.oddFooter.right.text = "Fictional sample data  |  Page &P of &N"
    sheet.freeze_panes = "A5"
    sheet.sheet_properties.tabColor = NAVY

    sheet.merge_cells("A1:L1")
    sheet["A1"] = config.company_name
    sheet["A1"].font = Font(name="Calibri", size=22, bold=True, color=NAVY)
    sheet.merge_cells("A2:L2")
    sheet["A2"] = f"{config.report_title}  ·  {tables.period_label}"
    sheet["A2"].font = Font(name="Calibri", size=13, color=TEAL)
    sheet.merge_cells("A3:L3")
    generated = datetime.now().strftime("%d %b %Y %H:%M")
    sheet["A3"] = f"Generated {generated}  ·  All figures in USD  ·  Sample data is fictional"
    sheet["A3"].font = Font(name="Calibri", size=10, italic=True, color=SLATE)
    sheet.row_dimensions[1].height = 28
    sheet.row_dimensions[2].height = 20

    kpis = [
        (5, "A", "Total revenue", tables.kpis["total_revenue"], "currency"),
        (5, "C", "Total expenses", tables.kpis["total_expenses"], "currency"),
        (5, "E", "Net result", tables.kpis["net_result"], "currency"),
        (5, "G", "Margin", tables.kpis["margin"], "percent"),
        (5, "I", "Orders", tables.kpis["orders"], "integer"),
        (5, "K", "Avg order value", tables.kpis["avg_order_value"], "currency"),
    ]
    for row, col, label, value, kind in kpis:
        _kpi_box(sheet, row, col, label, value, kind)

    sheet["A8"] = (
        f"Top region: {tables.kpis['top_region']}    ·    "
        f"Top category: {tables.kpis['top_category']}    ·    "
        f"Units sold: {tables.kpis['units']:,.0f}"
    )
    sheet["A8"].font = Font(name="Calibri", size=11, color=SLATE)
    sheet.merge_cells("A8:L8")

    month_header_row = 10
    sheet["A10"] = "Performance by month"
    sheet["A10"].font = Font(name="Calibri", size=13, bold=True, color=NAVY)
    month_headers = ["Month", "Revenue", "Expenses", "Profit", "Margin", "Orders", "Units"]
    _write_header_row(sheet, month_header_row + 1, month_headers)
    for offset, record in enumerate(tables.by_month.to_dict(orient="records"), start=1):
        excel_row = month_header_row + 1 + offset
        values = [
            record["month"],
            record["revenue"],
            record["expenses"],
            record["profit"],
            record["margin"],
            record["orders"],
            record["units"],
        ]
        _write_values(sheet, excel_row, values, currency_idx={2, 3, 4}, percent_idx={5})

    last_month_row = month_header_row + 1 + len(tables.by_month)
    _add_month_chart(sheet, header_row=month_header_row + 1, last_row=last_month_row)

    region_start = last_month_row + 3
    sheet.cell(region_start, 1, "Revenue by region").font = Font(
        name="Calibri", size=13, bold=True, color=NAVY
    )
    _write_header_row(sheet, region_start + 1, ["Region", "Revenue", "Orders", "Units"])
    for offset, record in enumerate(tables.by_region.to_dict(orient="records"), start=1):
        _write_values(
            sheet,
            region_start + 1 + offset,
            [record["region"], record["revenue"], record["orders"], record["units"]],
            currency_idx={2},
        )

    sheet.cell(region_start, 6, "Revenue by category").font = Font(
        name="Calibri", size=13, bold=True, color=NAVY
    )
    _write_header_row(sheet, region_start + 1, ["Category", "Revenue", "Units"], start_col=6)
    for offset, record in enumerate(tables.by_category.to_dict(orient="records"), start=1):
        _write_values(
            sheet,
            region_start + 1 + offset,
            [record["category"], record["revenue"], record["units"]],
            currency_idx={2},
            start_col=6,
        )

    product_start = region_start + max(len(tables.by_region), len(tables.by_category)) + 4
    sheet.cell(product_start, 1, "Top products").font = Font(
        name="Calibri", size=13, bold=True, color=NAVY
    )
    _write_header_row(sheet, product_start + 1, ["Category", "Product", "Revenue", "Units"])
    top_products = tables.by_product.head(10)
    for offset, record in enumerate(top_products.to_dict(orient="records"), start=1):
        _write_values(
            sheet,
            product_start + 1 + offset,
            [record["category"], record["product"], record["revenue"], record["units"]],
            currency_idx={3},
        )

    widths = {
        "A": 16,
        "B": 14,
        "C": 14,
        "D": 14,
        "E": 12,
        "F": 16,
        "G": 14,
        "H": 12,
        "I": 14,
        "J": 12,
        "K": 16,
        "L": 14,
    }
    for col, width in widths.items():
        sheet.column_dimensions[col].width = width
    sheet.row_dimensions[5].height = 18
    sheet.row_dimensions[6].height = 24
    sheet.print_options.horizontalCentered = True
    sheet.page_setup.horizontalCentered = True
    sheet.sheet_view.zoomScale = 110
    sheet.auto_filter.ref = None


def _kpi_box(sheet: Worksheet, row: int, col: str, label: str, value: object, kind: str) -> None:
    start = col
    end = chr(ord(col) + 1)
    sheet.merge_cells(f"{start}{row}:{end}{row}")
    sheet.merge_cells(f"{start}{row + 1}:{end}{row + 1}")
    label_cell = sheet[f"{start}{row}"]
    value_cell = sheet[f"{start}{row + 1}"]
    label_cell.value = label.upper()
    label_cell.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
    label_cell.fill = PatternFill("solid", fgColor=NAVY)
    label_cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet[f"{end}{row}"].fill = PatternFill("solid", fgColor=NAVY)
    value_cell.value = value
    value_cell.font = Font(name="Calibri", size=16, bold=True, color=NAVY)
    value_cell.fill = PatternFill("solid", fgColor=PALE)
    value_cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet[f"{end}{row + 1}"].fill = PatternFill("solid", fgColor=PALE)
    if kind == "currency":
        value_cell.number_format = '"$"#,##0'
    elif kind == "percent":
        value_cell.number_format = "0.0%"
    elif kind == "integer":
        value_cell.number_format = "#,##0"


def _write_header_row(
    sheet: Worksheet, row: int, headers: list[str], start_col: int = 1
) -> None:
    for offset, header in enumerate(headers):
        cell = sheet.cell(row, start_col + offset, header)
        cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=TEAL)
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin


def _write_values(
    sheet: Worksheet,
    row: int,
    values: list[object],
    *,
    currency_idx: set[int] | None = None,
    percent_idx: set[int] | None = None,
    start_col: int = 1,
) -> None:
    currency_idx = currency_idx or set()
    percent_idx = percent_idx or set()
    fill = PatternFill("solid", fgColor=PALE if row % 2 == 0 else WHITE)
    for offset, value in enumerate(values, start=1):
        cell = sheet.cell(row, start_col + offset - 1, value)
        cell.font = Font(name="Calibri", size=10, color=SLATE)
        cell.border = thin
        cell.fill = fill
        if offset in currency_idx:
            cell.number_format = '"$"#,##0.00'
            cell.alignment = Alignment(horizontal="right")
        elif offset in percent_idx:
            cell.number_format = "0.0%"
            cell.alignment = Alignment(horizontal="right")
        elif isinstance(value, (int, float)):
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right")


def _add_month_chart(sheet: Worksheet, header_row: int, last_row: int) -> None:
    if last_row <= header_row:
        return
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = "Revenue vs expenses by month"
    chart.y_axis.title = "USD"
    chart.x_axis.title = None
    chart.style = 10
    chart.y_axis.numFmt = "$#,##0"
    chart.legend.position = "b"
    data = Reference(sheet, min_col=2, max_col=3, min_row=header_row, max_row=last_row)
    cats = Reference(sheet, min_col=1, min_row=header_row + 1, max_row=last_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.shape = 4
    chart.overlap = -8
    chart.y_axis.majorGridlines = chart.y_axis.majorGridlines
    chart.width = 15
    chart.height = 8
    sheet.add_chart(chart, "I10")


def _write_data_sheet(
    sheet: Worksheet,
    frame: pd.DataFrame,
    *,
    title: str,
    currency_columns: set[str],
    date_columns: set[str],
) -> None:
    sheet.sheet_properties.tabColor = TEAL
    sheet["A1"] = title
    sheet["A1"].font = Font(name="Calibri", size=14, bold=True, color=NAVY)
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(frame.columns), 1))
    sheet.freeze_panes = "A3"
    sheet.auto_filter.ref = None
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.oddFooter.right.text = "Page &P of &N"
    sheet.sheet_view.showGridLines = False

    display = frame.copy()
    headers = list(display.columns)
    _write_header_row(sheet, 2, headers)
    for row_idx, record in enumerate(display.itertuples(index=False), start=3):
        fill = PatternFill("solid", fgColor=PALE if row_idx % 2 == 0 else WHITE)
        for col_idx, (header, value) in enumerate(zip(headers, record, strict=True), start=1):
            cell_value = _excel_value(value)
            if header in date_columns and cell_value is not None:
                cell_value = str(cell_value)[:10]
            cell = sheet.cell(row_idx, col_idx, cell_value)
            cell.font = Font(name="Calibri", size=10, color=SLATE)
            cell.border = thin
            cell.fill = fill
            if header in currency_columns:
                cell.number_format = '"$"#,##0.00'
            elif header in {"quantity", "source_row"}:
                cell.number_format = "#,##0.##"

    last_row = max(2, 2 + len(display))
    last_col = get_column_letter(max(len(headers), 1))
    if headers:
        sheet.auto_filter.ref = f"A2:{last_col}{last_row}"
    for index, header in enumerate(headers, start=1):
        width = 14
        if header in {"product", "description", "source_file"}:
            width = 28
        elif header in {"category", "order_id", "expense_id"}:
            width = 18
        elif header == "date":
            width = 13
        elif header == "month":
            width = 12
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.auto_filter.ref = f"A2:{last_col}{last_row}" if headers else None
    sheet.print_title_rows = "1:2"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_TABLOID


def _write_quality_sheet(sheet: Worksheet, quality: QualityLog) -> None:
    sheet.sheet_properties.tabColor = GOLD
    sheet.sheet_view.showGridLines = False
    sheet["A1"] = "Data quality log"
    sheet["A1"].font = Font(name="Calibri", size=16, bold=True, color=NAVY)
    sheet.merge_cells("A1:E1")
    sheet["A2"] = (
        "Counts below summarize cleaning. The issues table lists rejected rows, "
        "duplicates, and values that needed a judgment call."
    )
    sheet["A2"].font = Font(name="Calibri", size=10, italic=True, color=SLATE)
    sheet.merge_cells("A2:E2")

    sheet["A4"] = "Cleaning summary"
    sheet["A4"].font = Font(name="Calibri", size=13, bold=True, color=NAVY)
    _write_header_row(sheet, 5, ["Check", "Count"])
    summary = quality.summary_frame()
    for offset, record in enumerate(summary.to_dict(orient="records"), start=1):
        _write_values(sheet, 5 + offset, [record["Check"], record["Count"]])

    issues_start = 8 + len(summary)
    sheet.cell(issues_start, 1, "Issues and exceptions").font = Font(
        name="Calibri", size=13, bold=True, color=NAVY
    )
    headers = ["File", "Row", "Severity", "Action", "Detail"]
    _write_header_row(sheet, issues_start + 1, headers)
    issues = quality.issues_frame()
    if issues.empty:
        sheet.cell(issues_start + 2, 1, "No issues recorded.")
    else:
        for offset, record in enumerate(issues.to_dict(orient="records"), start=1):
            excel_row = issues_start + 1 + offset
            values = [record[column] for column in headers]
            _write_values(sheet, excel_row, values)
            severity_cell = sheet.cell(excel_row, 3)
            if record["Severity"] == "error":
                severity_cell.fill = PatternFill("solid", fgColor=RED_SOFT)
                severity_cell.font = Font(name="Calibri", size=10, bold=True, color="9B1C1C")
        last_row = issues_start + 1 + len(issues)
        sheet.auto_filter.ref = f"A{issues_start + 1}:E{last_row}"
        sheet.freeze_panes = f"A{issues_start + 2}"

    sheet.column_dimensions["A"].width = 36
    sheet.column_dimensions["B"].width = 12
    sheet.column_dimensions["C"].width = 12
    sheet.column_dimensions["D"].width = 22
    sheet.column_dimensions["E"].width = 78
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.oddFooter.right.text = "Page &P of &N"
    sheet.print_title_rows = "1:2"


def _excel_value(value: object) -> object:
    if pd.isna(value):
        return None
    return value
