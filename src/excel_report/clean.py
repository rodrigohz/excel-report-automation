"""Validate, normalize, and deduplicate sales and expense rows."""

from __future__ import annotations

import logging
from datetime import date

import pandas as pd

from excel_report.config import REQUIRED_EXPENSES, REQUIRED_SALES, ReportConfig, normalize_header
from excel_report.parsers import (
    is_blank,
    normalize_text,
    parse_currency,
    parse_date,
    parse_quantity,
)
from excel_report.quality import QualityLog

logger = logging.getLogger(__name__)

SALES_OUTPUT_COLUMNS = [
    "date",
    "month",
    "order_id",
    "region",
    "product",
    "category",
    "quantity",
    "unit_price",
    "revenue",
    "source_file",
    "source_row",
]
EXPENSE_OUTPUT_COLUMNS = [
    "date",
    "month",
    "expense_id",
    "category",
    "description",
    "region",
    "amount",
    "source_file",
    "source_row",
]


def clean_sales(frame: pd.DataFrame, config: ReportConfig, quality: QualityLog) -> pd.DataFrame:
    if frame.empty:
        return pd.DataFrame(columns=SALES_OUTPUT_COLUMNS)

    cleaned: list[dict] = []
    for record in frame.to_dict(orient="records"):
        source_file = str(record.get("_source_file", ""))
        source_row = int(record.get("_source_row") or 0)
        row = _clean_sales_row(record, config, quality, source_file, source_row)
        if row is not None:
            cleaned.append(row)

    result = pd.DataFrame(cleaned, columns=SALES_OUTPUT_COLUMNS)
    result = _dedupe(
        result,
        subset=["order_id", "product", "date", "quantity", "revenue"],
        quality=quality,
        label="sales",
    )
    quality.bump("sales_rows_kept", len(result))
    logger.info("Kept %s sales rows after cleaning", len(result))
    return result.reset_index(drop=True)


def clean_expenses(frame: pd.DataFrame, config: ReportConfig, quality: QualityLog) -> pd.DataFrame:
    if frame.empty:
        return pd.DataFrame(columns=EXPENSE_OUTPUT_COLUMNS)

    cleaned: list[dict] = []
    for record in frame.to_dict(orient="records"):
        source_file = str(record.get("_source_file", ""))
        source_row = int(record.get("_source_row") or 0)
        row = _clean_expense_row(record, config, quality, source_file, source_row)
        if row is not None:
            cleaned.append(row)

    result = pd.DataFrame(cleaned, columns=EXPENSE_OUTPUT_COLUMNS)
    result = _dedupe(
        result,
        subset=["expense_id", "date", "category", "amount", "description"],
        quality=quality,
        label="expense",
    )
    quality.bump("expense_rows_kept", len(result))
    logger.info("Kept %s expense rows after cleaning", len(result))
    return result.reset_index(drop=True)


def _clean_sales_row(
    record: dict,
    config: ReportConfig,
    quality: QualityLog,
    source_file: str,
    source_row: int,
) -> dict | None:
    missing = [field for field in REQUIRED_SALES if is_blank(record.get(field))]
    if missing:
        fields = ", ".join(missing)
        _reject(quality, source_file, source_row, f"Missing required field(s): {fields}")
        return None

    parsed_date = parse_date(record.get("date"))
    if parsed_date is None:
        _reject(quality, source_file, source_row, f"Unparseable date: {record.get('date')!r}")
        return None
    if _was_rewritten(record.get("date"), parsed_date.isoformat()):
        quality.bump("dates_normalized")

    quantity = parse_quantity(record.get("quantity"))
    if quantity is None or quantity <= 0:
        _reject(quality, source_file, source_row, f"Invalid quantity: {record.get('quantity')!r}")
        return None

    unit_price = parse_currency(record.get("unit_price"))
    raw_revenue = record.get("revenue")
    revenue = parse_currency(raw_revenue)
    if revenue is None and is_blank(raw_revenue) and unit_price is not None:
        revenue = round(quantity * unit_price, 2)
        quality.bump("revenue_computed")
        quality.add(
            source_file,
            "revenue_computed",
            f"Computed revenue {revenue:.2f} from quantity × unit price.",
            source_row=source_row,
            severity="warning",
        )
    if revenue is None:
        _reject(quality, source_file, source_row, f"Unparseable revenue: {raw_revenue!r}")
        return None
    if revenue < 0:
        _reject(quality, source_file, source_row, f"Negative revenue is not allowed: {revenue}")
        return None
    if _looks_like_currency_text(record.get("revenue")) or _looks_like_currency_text(
        record.get("unit_price")
    ):
        quality.bump("currency_parsed")

    region = _normalize_region(record.get("region"), config, quality, source_file, source_row)
    if not region:
        _reject(quality, source_file, source_row, "Missing region")
        return None

    return {
        "date": parsed_date,
        "month": parsed_date.strftime("%Y-%m"),
        "order_id": normalize_text(record.get("order_id")),
        "region": region,
        "product": normalize_text(record.get("product")),
        "category": normalize_text(record.get("category")).title(),
        "quantity": quantity,
        "unit_price": unit_price if unit_price is not None else round(revenue / quantity, 2),
        "revenue": round(revenue, 2),
        "source_file": source_file,
        "source_row": source_row,
    }


def _clean_expense_row(
    record: dict,
    config: ReportConfig,
    quality: QualityLog,
    source_file: str,
    source_row: int,
) -> dict | None:
    missing = [field for field in REQUIRED_EXPENSES if is_blank(record.get(field))]
    if missing:
        fields = ", ".join(missing)
        _reject(quality, source_file, source_row, f"Missing required field(s): {fields}")
        return None

    parsed_date = parse_date(record.get("date"))
    if parsed_date is None:
        _reject(quality, source_file, source_row, f"Unparseable date: {record.get('date')!r}")
        return None
    if _was_rewritten(record.get("date"), parsed_date.isoformat()):
        quality.bump("dates_normalized")

    amount = parse_currency(record.get("amount"))
    if amount is None:
        _reject(quality, source_file, source_row, f"Unparseable amount: {record.get('amount')!r}")
        return None
    if _looks_like_currency_text(record.get("amount")):
        quality.bump("currency_parsed")

    region_value = record.get("region")
    region = ""
    if not is_blank(region_value):
        region = _normalize_region(region_value, config, quality, source_file, source_row)

    expense_id = normalize_text(record.get("expense_id")) or f"{source_file}:{source_row}"
    return {
        "date": parsed_date,
        "month": parsed_date.strftime("%Y-%m"),
        "expense_id": expense_id,
        "category": normalize_text(record.get("category")).title(),
        "description": normalize_text(record.get("description")),
        "region": region or "Unassigned",
        "amount": round(amount, 2),
        "source_file": source_file,
        "source_row": source_row,
    }


def _normalize_region(
    value: object,
    config: ReportConfig,
    quality: QualityLog,
    source_file: str,
    source_row: int,
) -> str:
    text = normalize_text(value)
    if not text:
        return ""
    mapped = config.region_aliases.get(normalize_header(text))
    if mapped:
        if mapped != text:
            quality.bump("regions_normalized")
        return mapped
    quality.add(
        source_file,
        "unknown_region",
        f"Region {text!r} is not in the alias list; kept as title case.",
        source_row=source_row,
        severity="warning",
    )
    return text.title()


def _dedupe(
    frame: pd.DataFrame, subset: list[str], quality: QualityLog, label: str
) -> pd.DataFrame:
    if frame.empty:
        return frame
    duplicated = frame.duplicated(subset=subset, keep="first")
    for record in frame.loc[duplicated].to_dict(orient="records"):
        quality.bump("duplicates_removed")
        quality.add(
            str(record["source_file"]),
            "duplicate_removed",
            f"Removed duplicate {label} row.",
            source_row=int(record["source_row"]),
            severity="warning",
        )
    return frame.loc[~duplicated]


def _reject(quality: QualityLog, source_file: str, source_row: int, detail: str) -> None:
    quality.bump("rows_rejected")
    quality.add(source_file, "rejected", detail, source_row=source_row, severity="error")
    logger.debug("Rejected %s row %s: %s", source_file, source_row, detail)


def _was_rewritten(original: object, iso_date: str) -> bool:
    if isinstance(original, date):
        return False
    return str(original).strip() != iso_date


def _looks_like_currency_text(value: object) -> bool:
    if not isinstance(value, str):
        return False
    text = value.strip()
    return any(token in text for token in ("$", ",", "USD", "usd", "("))
