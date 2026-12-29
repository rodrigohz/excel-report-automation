from datetime import date

import pandas as pd

from excel_report.aggregate import build_tables


def test_aggregation_by_month_region_and_category() -> None:
    sales = pd.DataFrame(
        [
            {
                "date": date(2026, 1, 5),
                "month": "2026-01",
                "order_id": "A-1",
                "region": "West",
                "product": "Clamp Set",
                "category": "Tools",
                "quantity": 2,
                "unit_price": 40.0,
                "revenue": 80.0,
            },
            {
                "date": date(2026, 1, 20),
                "month": "2026-01",
                "order_id": "A-2",
                "region": "West",
                "product": "Work Gloves",
                "category": "Safety",
                "quantity": 4,
                "unit_price": 10.0,
                "revenue": 40.0,
            },
            {
                "date": date(2026, 2, 3),
                "month": "2026-02",
                "order_id": "B-1",
                "region": "South",
                "product": "Clamp Set",
                "category": "Tools",
                "quantity": 1,
                "unit_price": 40.0,
                "revenue": 40.0,
            },
        ]
    )
    expenses = pd.DataFrame(
        [
            {"month": "2026-01", "amount": 50.0, "category": "Rent"},
            {"month": "2026-02", "amount": 30.0, "category": "Rent"},
        ]
    )
    tables = build_tables(sales, expenses)
    assert tables.kpis["total_revenue"] == 160.0
    assert tables.kpis["total_expenses"] == 80.0
    assert tables.kpis["net_result"] == 80.0
    assert tables.kpis["orders"] == 3
    assert tables.kpis["top_region"] == "West"
    assert tables.kpis["top_category"] == "Tools"

    january = tables.by_month.loc[tables.by_month["month"] == "2026-01"].iloc[0]
    assert january["revenue"] == 120.0
    assert january["expenses"] == 50.0
    assert january["profit"] == 70.0

    west = tables.by_region.loc[tables.by_region["region"] == "West"].iloc[0]
    assert west["revenue"] == 120.0
    tools = tables.by_category.loc[tables.by_category["category"] == "Tools"].iloc[0]
    assert tools["revenue"] == 120.0
    assert tables.period_label == "2026-01 to 2026-02"
