"""End-to-end: read messy files, clean them, and write the reports."""

from __future__ import annotations

import logging
from dataclasses import dataclass
from pathlib import Path

import pandas as pd

from excel_report.aggregate import ReportTables, build_tables
from excel_report.clean import clean_expenses, clean_sales
from excel_report.config import load_config
from excel_report.excel_writer import write_excel_report
from excel_report.ingest import discover_files, load_table
from excel_report.pdf_writer import write_pdf_report
from excel_report.quality import QualityLog

logger = logging.getLogger(__name__)

DEFAULT_CONFIG = Path("config/mapping.yaml")


@dataclass
class PipelineResult:
    sales: pd.DataFrame
    expenses: pd.DataFrame
    tables: ReportTables
    quality: QualityLog
    excel_path: Path
    pdf_path: Path


def run_report(
    input_dir: Path,
    output_dir: Path,
    config_path: Path | None = None,
) -> PipelineResult:
    config_file = config_path or DEFAULT_CONFIG
    if not config_file.exists():
        raise FileNotFoundError(f"Config file not found: {config_file}")
    if not input_dir.exists():
        raise FileNotFoundError(f"Input folder not found: {input_dir}")

    config = load_config(config_file)
    quality = QualityLog()
    sales_frames: list[pd.DataFrame] = []
    expense_frames: list[pd.DataFrame] = []

    for path in discover_files(input_dir):
        loaded = load_table(path, config, quality)
        if loaded is None:
            continue
        kind, frame = loaded
        if kind == "sales":
            sales_frames.append(frame)
        else:
            expense_frames.append(frame)

    sales_raw = pd.concat(sales_frames, ignore_index=True) if sales_frames else pd.DataFrame()
    expenses_raw = (
        pd.concat(expense_frames, ignore_index=True) if expense_frames else pd.DataFrame()
    )
    sales = clean_sales(sales_raw, config, quality)
    expenses = clean_expenses(expenses_raw, config, quality)
    if sales.empty:
        raise ValueError("No usable sales rows remained after cleaning.")

    tables = build_tables(sales, expenses)
    output_dir.mkdir(parents=True, exist_ok=True)
    excel_path = output_dir / "management_report.xlsx"
    pdf_path = output_dir / "management_report.pdf"
    write_excel_report(
        excel_path,
        config=config,
        tables=tables,
        sales=sales,
        expenses=expenses,
        quality=quality,
    )
    write_pdf_report(pdf_path, config=config, tables=tables, quality=quality)
    logger.info("Wrote %s", excel_path)
    logger.info("Wrote %s", pdf_path)
    logger.info(
        "Sales rows kept: %s  |  Expense rows kept: %s  |  Rejected: %s  |  Duplicates removed: %s",
        quality.stats.get("sales_rows_kept", 0),
        quality.stats.get("expense_rows_kept", 0),
        quality.stats.get("rows_rejected", 0),
        quality.stats.get("duplicates_removed", 0),
    )
    return PipelineResult(
        sales=sales,
        expenses=expenses,
        tables=tables,
        quality=quality,
        excel_path=excel_path,
        pdf_path=pdf_path,
    )
