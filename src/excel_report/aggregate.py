"""Build the KPI block and the month / region / product rollups."""

from __future__ import annotations

from dataclasses import dataclass

import pandas as pd


@dataclass
class ReportTables:
    kpis: dict[str, float | int | str]
    by_month: pd.DataFrame
    by_region: pd.DataFrame
    by_category: pd.DataFrame
    by_product: pd.DataFrame
    expenses_by_category: pd.DataFrame
    period_label: str


def build_tables(sales: pd.DataFrame, expenses: pd.DataFrame) -> ReportTables:
    sales = sales.copy()
    expenses = expenses.copy()

    by_month_sales = (
        sales.groupby("month", as_index=False)
        .agg(revenue=("revenue", "sum"), orders=("order_id", "nunique"), units=("quantity", "sum"))
        .sort_values("month")
    )
    if expenses.empty:
        by_month_expenses = pd.DataFrame(columns=["month", "expenses"])
    else:
        by_month_expenses = (
            expenses.groupby("month", as_index=False)
            .agg(expenses=("amount", "sum"))
            .sort_values("month")
        )

    by_month = by_month_sales.merge(by_month_expenses, on="month", how="outer").fillna(0)
    by_month = by_month.sort_values("month").reset_index(drop=True)
    by_month["profit"] = by_month["revenue"] - by_month["expenses"]
    by_month["margin"] = by_month.apply(
        lambda row: (row["profit"] / row["revenue"]) if row["revenue"] else 0.0,
        axis=1,
    )

    by_region = (
        sales.groupby("region", as_index=False)
        .agg(revenue=("revenue", "sum"), orders=("order_id", "nunique"), units=("quantity", "sum"))
        .sort_values("revenue", ascending=False)
        .reset_index(drop=True)
    )
    by_category = (
        sales.groupby("category", as_index=False)
        .agg(revenue=("revenue", "sum"), units=("quantity", "sum"))
        .sort_values("revenue", ascending=False)
        .reset_index(drop=True)
    )
    by_product = (
        sales.groupby(["category", "product"], as_index=False)
        .agg(revenue=("revenue", "sum"), units=("quantity", "sum"))
        .sort_values("revenue", ascending=False)
        .reset_index(drop=True)
    )
    if expenses.empty:
        expenses_by_category = pd.DataFrame(columns=["category", "amount"])
    else:
        expenses_by_category = (
            expenses.groupby("category", as_index=False)
            .agg(amount=("amount", "sum"))
            .sort_values("amount", ascending=False)
            .reset_index(drop=True)
        )

    total_revenue = float(sales["revenue"].sum()) if not sales.empty else 0.0
    total_expenses = float(expenses["amount"].sum()) if not expenses.empty else 0.0
    orders = int(sales["order_id"].nunique()) if not sales.empty else 0
    profit = total_revenue - total_expenses
    kpis: dict[str, float | int | str] = {
        "total_revenue": total_revenue,
        "total_expenses": total_expenses,
        "net_result": profit,
        "margin": (profit / total_revenue) if total_revenue else 0.0,
        "orders": orders,
        "units": float(sales["quantity"].sum()) if not sales.empty else 0.0,
        "avg_order_value": (total_revenue / orders) if orders else 0.0,
        "top_region": str(by_region.iloc[0]["region"]) if not by_region.empty else "—",
        "top_category": str(by_category.iloc[0]["category"]) if not by_category.empty else "—",
        "sales_rows": int(len(sales)),
        "expense_rows": int(len(expenses)),
    }

    months = sorted(set(sales["month"]).union(set(expenses["month"]) if not expenses.empty else []))
    if months:
        period_label = months[0] if months[0] == months[-1] else f"{months[0]} to {months[-1]}"
    else:
        period_label = "No dated rows"

    return ReportTables(
        kpis=kpis,
        by_month=by_month,
        by_region=by_region,
        by_category=by_category,
        by_product=by_product,
        expenses_by_category=expenses_by_category,
        period_label=period_label,
    )
