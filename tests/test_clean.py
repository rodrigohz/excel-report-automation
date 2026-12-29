from datetime import date
from pathlib import Path

import pandas as pd

from excel_report.clean import clean_expenses, clean_sales
from excel_report.config import load_config
from excel_report.quality import QualityLog


def _sales_frame(rows: list[dict]) -> pd.DataFrame:
    records = []
    for index, row in enumerate(rows, start=2):
        record = dict(row)
        record["_source_file"] = "sales.csv"
        record["_source_row"] = index
        records.append(record)
    return pd.DataFrame(records)


def test_clean_sales_parses_currency_and_dates(mapping_path: Path) -> None:
    config = load_config(mapping_path)
    quality = QualityLog()
    frame = _sales_frame(
        [
            {
                "date": "01/15/2026",
                "order_id": "WE-1",
                "region": "WEST",
                "product": " Clamp Set ",
                "category": "tools",
                "quantity": "2",
                "unit_price": "$42.50",
                "revenue": "$85.00",
            }
        ]
    )
    cleaned = clean_sales(frame, config, quality)
    assert len(cleaned) == 1
    row = cleaned.iloc[0]
    assert row["date"] == date(2026, 1, 15)
    assert row["region"] == "West"
    assert row["product"] == "Clamp Set"
    assert row["category"] == "Tools"
    assert row["revenue"] == 85.00
    assert quality.stats["currency_parsed"] == 1
    assert quality.stats["regions_normalized"] == 1


def test_clean_sales_computes_missing_revenue(mapping_path: Path) -> None:
    config = load_config(mapping_path)
    quality = QualityLog()
    frame = _sales_frame(
        [
            {
                "date": "2026-02-01",
                "order_id": "SO-1",
                "region": "South",
                "product": "Work Gloves",
                "category": "Safety",
                "quantity": 3,
                "unit_price": 11.50,
                "revenue": None,
            }
        ]
    )
    cleaned = clean_sales(frame, config, quality)
    assert cleaned.iloc[0]["revenue"] == 34.50
    assert quality.stats["revenue_computed"] == 1


def test_clean_sales_rejects_bad_rows(mapping_path: Path) -> None:
    config = load_config(mapping_path)
    quality = QualityLog()
    frame = _sales_frame(
        [
            {
                "date": "n/a",
                "order_id": "BAD-1",
                "region": "South",
                "product": "Clamp Set",
                "category": "Tools",
                "quantity": 2,
                "unit_price": 42.50,
                "revenue": 85.00,
            },
            {
                "date": "2026-02-01",
                "order_id": "BAD-2",
                "region": "South",
                "product": "Work Gloves",
                "category": "Safety",
                "quantity": 3,
                "unit_price": 11.50,
                "revenue": "not a number",
            },
            {
                "date": "2026-02-02",
                "order_id": "OK-1",
                "region": "South",
                "product": "Work Gloves",
                "category": "Safety",
                "quantity": 1,
                "unit_price": 11.50,
                "revenue": 11.50,
            },
        ]
    )
    cleaned = clean_sales(frame, config, quality)
    assert list(cleaned["order_id"]) == ["OK-1"]
    assert quality.stats["rows_rejected"] == 2


def test_clean_sales_drops_duplicates(mapping_path: Path) -> None:
    config = load_config(mapping_path)
    quality = QualityLog()
    row = {
        "date": "2026-01-08",
        "order_id": "NE-1",
        "region": "Northeast",
        "product": "Hex Bolt Kit",
        "category": "Hardware",
        "quantity": 4,
        "unit_price": 18.50,
        "revenue": 74.00,
    }
    cleaned = clean_sales(_sales_frame([row, row]), config, quality)
    assert len(cleaned) == 1
    assert quality.stats["duplicates_removed"] == 1


def test_clean_expenses_rejects_invalid_amount(mapping_path: Path) -> None:
    config = load_config(mapping_path)
    quality = QualityLog()
    frame = pd.DataFrame(
        [
            {
                "date": "03/12/2026",
                "expense_id": "EXP-1",
                "category": "Shipping",
                "description": "Freight",
                "amount": "",
                "region": "South",
                "_source_file": "expenses.csv",
                "_source_row": 4,
            },
            {
                "date": "03/12/2026",
                "expense_id": "EXP-2",
                "category": "Shipping",
                "description": "Freight",
                "amount": "$275.00",
                "region": "South",
                "_source_file": "expenses.csv",
                "_source_row": 5,
            },
        ]
    )
    cleaned = clean_expenses(frame, config, quality)
    assert list(cleaned["expense_id"]) == ["EXP-2"]
    assert cleaned.iloc[0]["amount"] == 275.00
