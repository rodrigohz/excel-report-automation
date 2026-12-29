"""Generate fictional, deliberately messy sales and expense files."""

from __future__ import annotations

import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
SAMPLES = ROOT / "samples"
RNG = random.Random(2026)

PRODUCTS = {
    "Hardware": [
        ("Hex Bolt Kit", 18.50),
        ("Steel Bracket", 12.75),
        ("Copper Fitting", 9.40),
    ],
    "Consumables": [
        ("Shop Towels", 22.00),
        ("Cutting Fluid", 31.25),
        ("Abrasive Discs", 16.80),
    ],
    "Safety": [
        ("Safety Glasses", 14.20),
        ("Work Gloves", 11.50),
        ("Hi-Vis Vest", 19.90),
    ],
    "Tools": [
        ("Torque Wrench", 86.00),
        ("Cordless Drill", 129.00),
        ("Clamp Set", 42.50),
    ],
}

REGIONS = ["Northeast", "Midwest", "South", "West"]


def main() -> None:
    SAMPLES.mkdir(parents=True, exist_ok=True)
    _write_northeast_january()
    _write_west_february()
    _write_south_q1()
    _write_midwest_march()
    _write_expenses_csv()
    _write_expenses_xlsx()
    print(f"Wrote sample files to {SAMPLES}")


def _order_rows(region: str, start: date, end: date, prefix: str, count: int) -> list[dict]:
    rows = []
    span = (end - start).days
    for index in range(1, count + 1):
        category = RNG.choice(list(PRODUCTS))
        product, price = RNG.choice(PRODUCTS[category])
        qty = RNG.randint(1, 18)
        day = start + timedelta(days=RNG.randint(0, span))
        rows.append(
            {
                "date": day,
                "order_id": f"{prefix}-{index:04d}",
                "region": region,
                "product": product,
                "category": category,
                "quantity": qty,
                "unit_price": price,
                "revenue": round(qty * price, 2),
            }
        )
    rows.sort(key=lambda row: (row["date"], row["order_id"]))
    return rows


def _write_northeast_january() -> None:
    rows = _order_rows("Northeast", date(2026, 1, 2), date(2026, 1, 30), "NE", 72)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Export"
    sheet["A1"] = "Harbor & Pine Supply Co."
    sheet["A2"] = "Northeast Region — January 2026 Sales Export"
    sheet["A3"] = "Internal use only"
    headers = [
        "Order Date",
        "Invoice #",
        "Region",
        "Product Name",
        "Category",
        "Qty",
        "Unit Price",
        "Line Total",
    ]
    for col, header in enumerate(headers, start=1):
        sheet.cell(5, col, header)

    excel_row = 6
    for index, row in enumerate(rows):
        if index in {11, 28, 49}:
            excel_row += 1  # blank row
        values = [
            row["date"],
            row["order_id"],
            row["region"],
            row["product"],
            row["category"],
            row["quantity"],
            row["unit_price"],
            row["revenue"],
        ]
        for col, value in enumerate(values, start=1):
            sheet.cell(excel_row, col, value)
        excel_row += 1
        if index in {7, 40}:
            for col, value in enumerate(values, start=1):
                sheet.cell(excel_row, col, value)
            excel_row += 1

    workbook.save(SAMPLES / "2026-01_northeast_sales.xlsx")


def _write_west_february() -> None:
    rows = _order_rows("West", date(2026, 2, 2), date(2026, 2, 27), "WE", 68)
    path = SAMPLES / "west_sales_feb.csv"
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(
            ["date", "order_id", "territory", "item", "cat", "units", "price", "amount"]
        )
        for index, row in enumerate(rows):
            territory = RNG.choice(["West", "WEST", "W", " west "])
            writer.writerow(
                [
                    row["date"].strftime("%m/%d/%Y"),
                    row["order_id"],
                    territory,
                    f" {row['product']} ",
                    row["category"].lower(),
                    row["quantity"],
                    f"${row['unit_price']:,.2f}",
                    f"${row['revenue']:,.2f}",
                ]
            )
            if index == 20:
                writer.writerow([])
            if index == 33:
                writer.writerow(
                    [
                        row["date"].strftime("%m/%d/%Y"),
                        row["order_id"],
                        territory,
                        row["product"],
                        row["category"],
                        row["quantity"],
                        f"${row['unit_price']:,.2f}",
                        f"${row['revenue']:,.2f}",
                    ]
                )


def _write_south_q1() -> None:
    rows = _order_rows("South", date(2026, 1, 5), date(2026, 3, 28), "SO", 80)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "POS Export"
    sheet["A1"] = "CONFIDENTIAL"
    sheet["A2"] = "Generated by legacy POS — do not edit"
    headers = [
        "Sale Date",
        "Order ID",
        "Sales Region",
        "Product",
        "Product Category",
        "Quantity",
        "Price",
        "Sales Amount",
    ]
    for col, header in enumerate(headers, start=1):
        sheet.cell(4, col, header)

    date_styles = ["iso", "dmy_text", "us", "long"]
    excel_row = 5
    for index, row in enumerate(rows):
        style = date_styles[index % len(date_styles)]
        if style == "iso":
            date_value: object = row["date"].isoformat()
        elif style == "dmy_text":
            date_value = row["date"].strftime("%d-%b-%Y")
        elif style == "us":
            date_value = row["date"].strftime("%m/%d/%Y")
        else:
            date_value = row["date"].strftime("%b %d, %Y")

        region = RNG.choice(["South", "SOUTH", "Southeast"])
        values = [
            date_value,
            row["order_id"],
            region,
            row["product"],
            row["category"],
            row["quantity"],
            row["unit_price"],
            f"${row['revenue']:,.2f}" if index % 3 == 0 else row["revenue"],
        ]
        for col, value in enumerate(values, start=1):
            sheet.cell(excel_row, col, value)
        excel_row += 1

        if index == 14:
            for col, value in enumerate(values, start=1):
                sheet.cell(excel_row, col, value)
            excel_row += 1
        if index == 25:
            sheet.cell(excel_row, 1, "n/a")
            sheet.cell(excel_row, 2, "SO-BAD1")
            sheet.cell(excel_row, 3, "South")
            sheet.cell(excel_row, 4, "Clamp Set")
            sheet.cell(excel_row, 5, "Tools")
            sheet.cell(excel_row, 6, 2)
            sheet.cell(excel_row, 7, 42.50)
            sheet.cell(excel_row, 8, 85.00)
            excel_row += 1
        if index == 51:
            sheet.cell(excel_row, 1, row["date"].isoformat())
            sheet.cell(excel_row, 2, "SO-BAD2")
            sheet.cell(excel_row, 3, "South")
            sheet.cell(excel_row, 4, "Work Gloves")
            sheet.cell(excel_row, 5, "Safety")
            sheet.cell(excel_row, 6, 3)
            sheet.cell(excel_row, 7, 11.50)
            sheet.cell(excel_row, 8, "not a number")
            excel_row += 1

    workbook.save(SAMPLES / "south_sales_q1_export.xlsx")


def _write_midwest_march() -> None:
    rows = _order_rows("Midwest", date(2026, 3, 2), date(2026, 3, 30), "MW", 64)
    path = SAMPLES / "midwest_march_sales.csv"
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Midwest warehouse extract — March 2026"])
        writer.writerow(["Please send questions to accounting"])
        writer.writerow([])
        writer.writerow(
            [
                "Transaction Date",
                "Inv No",
                "Territory",
                "SKU Description",
                "Category",
                "Units Sold",
                "Unit Cost",
                "Total",
            ]
        )
        for index, row in enumerate(rows):
            writer.writerow(
                [
                    row["date"].strftime("%m/%d/%y"),
                    row["order_id"],
                    RNG.choice(["Midwest", "MW", "Mid West"]),
                    row["product"],
                    row["category"],
                    row["quantity"],
                    f"USD {row['unit_price']:,.2f}",
                    f"USD {row['revenue']:,.2f}",
                ]
            )
            if index == 9:
                writer.writerow(["", "", "", "", "", "", "", ""])
            if index == 18:
                writer.writerow(
                    [
                        row["date"].strftime("%m/%d/%y"),
                        "MW-BAD3",
                        "Midwest",
                        "Hex Bolt Kit",
                        "Hardware",
                        "",
                        "USD 18.50",
                        "USD 37.00",
                    ]
                )


def _write_expenses_csv() -> None:
    path = SAMPLES / "operating_expenses_q1.csv"
    categories = [
        ("Payroll", "Warehouse and counter staff"),
        ("Rent", "Regional warehouse lease"),
        ("Shipping", "Outbound freight"),
        ("Utilities", "Power and water"),
        ("Marketing", "Trade show and catalog"),
        ("Insurance", "Liability policy installment"),
    ]
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Date", "Expense ID", "Category", "Description", "Amount", "Region"])
        expense_id = 1
        first_row: list[object] | None = None
        for month, day in ((1, 28), (2, 26), (3, 27)):
            for category, description in categories:
                region = RNG.choice(REGIONS)
                base = {
                    "Payroll": 9200,
                    "Rent": 3100,
                    "Shipping": 1680,
                    "Utilities": 740,
                    "Marketing": 890,
                    "Insurance": 1150,
                }[category]
                amount = round(base * RNG.uniform(0.92, 1.08), 2)
                row = [
                    date(2026, month, day).strftime("%m/%d/%Y"),
                    f"EXP-{expense_id:04d}",
                    category,
                    description,
                    f"${amount:,.2f}",
                    region,
                ]
                writer.writerow(row)
                if first_row is None:
                    first_row = row
                expense_id += 1
            if month == 2:
                writer.writerow([])
        if first_row is not None:
            writer.writerow(first_row)
        writer.writerow(["02/30/2026", "EXP-BAD", "Utilities", "Bad date", "$100.00", "West"])
        writer.writerow(["03/12/2026", "EXP-BAD2", "Shipping", "Missing amount", "", "South"])


def _write_expenses_xlsx() -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Office"
    sheet["A1"] = "Harbor & Pine — office expenses (January)"
    headers = ["Expense Date", "Ref", "Type", "Memo", "Cost", "Office"]
    for col, header in enumerate(headers, start=1):
        sheet.cell(3, col, header)

    rows = [
        (date(2026, 1, 8), "OFF-1001", "Supplies", "Packing tape and labels", 186.40, "NE"),
        (date(2026, 1, 12), "OFF-1002", "Software", "Inventory add-on seats", 420.00, "Northeast"),
        (date(2026, 1, 18), "OFF-1003", "Travel", "Customer visit mileage", 97.15, "N. East"),
        (date(2026, 1, 22), "OFF-1004", "Supplies", "Printer toner", 128.90, "Northeast"),
        (date(2026, 1, 29), "OFF-1005", "Meals", "Buyer lunch meeting", 64.20, "Northeast"),
    ]
    for index, row in enumerate(rows, start=4):
        sheet.cell(index, 1, row[0].strftime("%d-%b-%Y"))
        sheet.cell(index, 2, row[1])
        sheet.cell(index, 3, row[2])
        sheet.cell(index, 4, row[3])
        sheet.cell(index, 5, f"${row[4]:,.2f}")
        sheet.cell(index, 6, row[5])
    workbook.save(SAMPLES / "jan_office_expenses.xlsx")


if __name__ == "__main__":
    main()
