from pathlib import Path

from openpyxl import load_workbook

from excel_report.pipeline import run_report


def test_pipeline_builds_reports_from_samples(
    samples_dir: Path, mapping_path: Path, tmp_path: Path
) -> None:
    result = run_report(samples_dir, tmp_path, mapping_path)
    assert result.excel_path.exists()
    assert result.pdf_path.exists()
    assert result.pdf_path.stat().st_size > 1000
    assert len(result.sales) > 200
    assert result.quality.stats["rows_rejected"] >= 3
    assert result.quality.stats["duplicates_removed"] >= 3
    assert result.tables.kpis["total_revenue"] > 0
    assert set(result.sales["region"]) <= {"Northeast", "Midwest", "South", "West"}

    workbook = load_workbook(result.excel_path)
    assert workbook.sheetnames == ["Summary", "Data", "Expenses", "Data Quality"]
    summary = workbook["Summary"]
    assert summary["A1"].value == "Harbor & Pine Supply Co."
    assert summary._charts, "Summary sheet should include a native Excel chart"
    data = workbook["Data"]
    assert data["A2"].value == "date"
    quality = workbook["Data Quality"]
    assert quality["A1"].value == "Data quality log"
