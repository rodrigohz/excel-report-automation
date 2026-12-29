"""Command-line interface: report build --input samples/ --out out/."""

from __future__ import annotations

import logging
from pathlib import Path

import typer

from excel_report.pipeline import run_report

app = typer.Typer(
    add_completion=False,
    no_args_is_help=True,
    help="Turn messy sales and expense spreadsheets into a management report.",
)


def _configure_logging(verbose: bool) -> None:
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(levelname)s  %(message)s",
        force=True,
    )


@app.callback()
def _root() -> None:
    """Harbor & Pine sample report builder."""


@app.command()
def build(
    input_dir: Path = typer.Option(
        Path("samples"),
        "--input",
        "-i",
        exists=False,
        file_okay=False,
        help="Folder of .csv and .xlsx source files.",
    ),
    output_dir: Path = typer.Option(
        Path("out"),
        "--out",
        "-o",
        file_okay=False,
        help="Folder for the Excel workbook and PDF summary.",
    ),
    config: Path = typer.Option(
        Path("config/mapping.yaml"),
        "--config",
        "-c",
        help="YAML file that maps client column names to the canonical fields.",
    ),
    verbose: bool = typer.Option(False, "--verbose", "-v", help="Show debug logging."),
) -> None:
    """Build the Excel workbook and PDF summary."""
    _configure_logging(verbose)
    try:
        result = run_report(input_dir=input_dir, output_dir=output_dir, config_path=config)
    except (FileNotFoundError, ValueError) as exc:
        logging.error("%s", exc)
        raise typer.Exit(code=1) from exc

    typer.echo(f"Excel  {result.excel_path}")
    typer.echo(f"PDF    {result.pdf_path}")
    typer.echo(
        "Kept "
        f"{result.quality.stats.get('sales_rows_kept', 0)} sales rows and "
        f"{result.quality.stats.get('expense_rows_kept', 0)} expense rows."
    )
