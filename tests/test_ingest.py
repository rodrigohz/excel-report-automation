from pathlib import Path

from openpyxl import Workbook

from excel_report.config import load_config
from excel_report.ingest import classify_table, find_header_row, load_table, map_columns
from excel_report.quality import QualityLog


def test_find_header_row_skips_title_rows(mapping_path: Path) -> None:
    config = load_config(mapping_path)
    rows = [
        ["Harbor & Pine Supply Co."],
        ["January export"],
        [],
        ["Order Date", "Invoice #", "Region", "Product Name", "Qty"],
        ["2026-01-02", "NE-0001", "Northeast", "Clamp Set", 2],
    ]
    assert find_header_row(rows, config.all_header_aliases()) == 3


def test_invoice_hash_alias_survives_yaml(mapping_path: Path) -> None:
    config = load_config(mapping_path)
    assert "Invoice #" in config.sales_columns["order_id"]


def test_map_columns_uses_aliases(mapping_path: Path) -> None:
    config = load_config(mapping_path)
    headers = ["date", "order_id", "territory", "item", "cat", "units", "price", "amount"]
    mapping = map_columns(headers, config.sales_alias_lookup())
    assert mapping["region"] == 2
    assert mapping["product"] == 3
    assert mapping["revenue"] == 7


def test_classify_sales_and_expenses(mapping_path: Path) -> None:
    config = load_config(mapping_path)
    sales_headers = ["Order Date", "Invoice #", "Region", "Product Name", "Qty", "Line Total"]
    expense_headers = ["Expense Date", "Ref", "Type", "Memo", "Cost", "Office"]
    assert classify_table(sales_headers, config) == "sales"
    assert classify_table(expense_headers, config) == "expenses"


def test_load_table_reads_csv_with_preamble(tmp_path: Path, mapping_path: Path) -> None:
    csv_path = tmp_path / "midwest.csv"
    csv_path.write_text(
        "Midwest warehouse extract\n"
        "notes\n"
        "\n"
        "Transaction Date,Inv No,Territory,SKU Description,Category,Units Sold,Unit Cost,Total\n"
        "03/04/26,MW-0001,MW,Clamp Set,Tools,2,USD 42.50,USD 85.00\n"
        ",,,,,,,\n"
        "03/05/26,MW-0002,Midwest,Work Gloves,Safety,4,USD 11.50,USD 46.00\n",
        encoding="utf-8",
    )
    quality = QualityLog()
    loaded = load_table(csv_path, load_config(mapping_path), quality)
    assert loaded is not None
    kind, frame = loaded
    assert kind == "sales"
    assert len(frame) == 2
    assert quality.stats["blank_rows_skipped"] == 1
    assert frame.iloc[0]["order_id"] == "MW-0001"


def test_load_table_reads_xlsx(tmp_path: Path, mapping_path: Path) -> None:
    path = tmp_path / "office.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet["A1"] = "Office expenses"
    headers = ["Expense Date", "Ref", "Type", "Memo", "Cost", "Office"]
    for col, header in enumerate(headers, start=1):
        sheet.cell(3, col, header)
    sheet["A4"] = "08-Jan-2026"
    sheet["B4"] = "OFF-1"
    sheet["C4"] = "Supplies"
    sheet["D4"] = "Tape"
    sheet["E4"] = "$12.00"
    sheet["F4"] = "NE"
    workbook.save(path)

    loaded = load_table(path, load_config(mapping_path), QualityLog())
    assert loaded is not None
    kind, frame = loaded
    assert kind == "expenses"
    assert frame.iloc[0]["expense_id"] == "OFF-1"
