"""Load the YAML column-mapping file."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import yaml

SALES_FIELDS = (
    "date",
    "order_id",
    "region",
    "product",
    "category",
    "quantity",
    "unit_price",
    "revenue",
)
EXPENSE_FIELDS = ("date", "expense_id", "category", "description", "amount", "region")
REQUIRED_SALES = ("date", "order_id", "region", "product", "category", "quantity")
REQUIRED_EXPENSES = ("date", "category", "amount")


@dataclass(frozen=True)
class ReportConfig:
    company_name: str
    report_title: str
    currency_symbol: str
    region_aliases: dict[str, str]
    sales_columns: dict[str, list[str]]
    expense_columns: dict[str, list[str]]

    def sales_alias_lookup(self) -> dict[str, str]:
        return _alias_lookup(self.sales_columns)

    def expense_alias_lookup(self) -> dict[str, str]:
        return _alias_lookup(self.expense_columns)

    def all_header_aliases(self) -> set[str]:
        aliases: set[str] = set()
        for mapping in (self.sales_columns, self.expense_columns):
            for names in mapping.values():
                aliases.update(normalize_header(name) for name in names)
        return aliases


def load_config(path: Path) -> ReportConfig:
    raw = yaml.safe_load(path.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError(f"Config file {path} must contain a YAML mapping.")

    sales_columns = _column_map(raw.get("sales"), SALES_FIELDS, "sales")
    expense_columns = _column_map(raw.get("expenses"), EXPENSE_FIELDS, "expenses")
    region_aliases = {
        normalize_header(key): str(value).strip()
        for key, value in (raw.get("region_aliases") or {}).items()
    }

    return ReportConfig(
        company_name=str(raw.get("company_name") or "Management Report"),
        report_title=str(raw.get("report_title") or "Monthly Management Report"),
        currency_symbol=str(raw.get("currency_symbol") or "$"),
        region_aliases=region_aliases,
        sales_columns=sales_columns,
        expense_columns=expense_columns,
    )


def _column_map(section: Any, fields: tuple[str, ...], label: str) -> dict[str, list[str]]:
    if not isinstance(section, dict):
        raise ValueError(f"Config is missing a '{label}' column mapping.")
    mapping: dict[str, list[str]] = {}
    for field in fields:
        aliases = section.get(field)
        if not aliases:
            raise ValueError(f"Config '{label}.{field}' needs at least one column alias.")
        if isinstance(aliases, str):
            aliases = [aliases]
        mapping[field] = [str(alias) for alias in aliases]
    return mapping


def _alias_lookup(columns: dict[str, list[str]]) -> dict[str, str]:
    lookup: dict[str, str] = {}
    for canonical, aliases in columns.items():
        lookup[normalize_header(canonical)] = canonical
        for alias in aliases:
            lookup[normalize_header(alias)] = canonical
    return lookup


def normalize_header(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).strip().lower().split())
