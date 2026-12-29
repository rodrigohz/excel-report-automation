"""Read CSV/XLSX files, find the header row, and map columns."""

from __future__ import annotations

import csv
import logging
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook

from excel_report.config import ReportConfig, normalize_header
from excel_report.parsers import is_blank
from excel_report.quality import QualityLog

logger = logging.getLogger(__name__)

SUPPORTED_SUFFIXES = {".csv", ".xlsx", ".xlsm"}
HEADER_SCAN_ROWS = 25
MIN_HEADER_MATCHES = 3


def discover_files(input_dir: Path) -> list[Path]:
    files = [
        path
        for path in sorted(input_dir.iterdir())
        if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES
    ]
    if not files:
        raise FileNotFoundError(f"No .csv or .xlsx files found in {input_dir}")
    return files


def read_raw_rows(path: Path) -> list[list[Any]]:
    suffix = path.suffix.lower()
    if suffix == ".csv":
        with path.open(newline="", encoding="utf-8-sig") as handle:
            return [list(row) for row in csv.reader(handle)]

    workbook = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = workbook.active
        return [list(row) for row in sheet.iter_rows(values_only=True)]
    finally:
        workbook.close()


def find_header_row(rows: list[list[Any]], aliases: set[str]) -> int | None:
    best_index: int | None = None
    best_score = 0
    for index, row in enumerate(rows[:HEADER_SCAN_ROWS]):
        score = sum(1 for cell in row if normalize_header(cell) in aliases and not is_blank(cell))
        if score > best_score:
            best_score = score
            best_index = index
    if best_index is None or best_score < MIN_HEADER_MATCHES:
        return None
    return best_index


def classify_table(headers: list[Any], config: ReportConfig) -> str:
    sales_lookup = config.sales_alias_lookup()
    expense_lookup = config.expense_alias_lookup()
    sales_hits = {sales_lookup[key] for key in _header_keys(headers) if key in sales_lookup}
    expense_hits = {expense_lookup[key] for key in _header_keys(headers) if key in expense_lookup}

    sales_markers = sales_hits & {"order_id", "product", "quantity", "revenue", "unit_price"}
    expense_markers = expense_hits & {"expense_id", "description", "amount"}
    if len(expense_markers) > len(sales_markers):
        return "expenses"
    return "sales"


def map_columns(headers: list[Any], lookup: dict[str, str]) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for index, header in enumerate(headers):
        key = normalize_header(header)
        canonical = lookup.get(key)
        if canonical and canonical not in mapping:
            mapping[canonical] = index
    return mapping


def load_table(
    path: Path, config: ReportConfig, quality: QualityLog
) -> tuple[str, pd.DataFrame] | None:
    rows = read_raw_rows(path)
    quality.bump("files_read")
    header_index = find_header_row(rows, config.all_header_aliases())
    if header_index is None:
        quality.add(
            path.name,
            "header_not_found",
            "Could not find a header row that matches the column mapping.",
            severity="error",
        )
        logger.error("Skipping %s: header row not found", path.name)
        return None

    if header_index > 0:
        quality.add(
            path.name,
            "skipped_preamble",
            f"Skipped {header_index} row(s) above the header.",
            source_row=1,
        )

    headers = rows[header_index]
    kind = classify_table(headers, config)
    lookup = config.sales_alias_lookup() if kind == "sales" else config.expense_alias_lookup()
    columns = map_columns(headers, lookup)
    logger.info(
        "Reading %s as %s (header on row %s, mapped %s)",
        path.name,
        kind,
        header_index + 1,
        ", ".join(columns),
    )

    records: list[dict[str, Any]] = []
    for offset, row in enumerate(rows[header_index + 1 :], start=header_index + 2):
        quality.bump("rows_read")
        if _row_is_blank(row):
            quality.bump("blank_rows_skipped")
            quality.add(
                path.name,
                "blank_row_skipped",
                "Skipped a blank row.",
                source_row=offset,
            )
            continue
        record = {field: _cell(row, index) for field, index in columns.items()}
        record["_source_file"] = path.name
        record["_source_row"] = offset
        records.append(record)

    frame = pd.DataFrame.from_records(records)
    return kind, frame


def _header_keys(headers: list[Any]) -> list[str]:
    return [normalize_header(header) for header in headers if not is_blank(header)]


def _row_is_blank(row: list[Any]) -> bool:
    return all(is_blank(cell) for cell in row)


def _cell(row: list[Any], index: int) -> Any:
    if index >= len(row):
        return None
    return row[index]
