"""Tests for office_tools.cli and office_tools.demo."""

from __future__ import annotations

from pathlib import Path

from office_tools.cli import main as cli_main
from office_tools.demo import run_demo


def test_cli_full_pipeline(
    messy_spreadsheets: list[Path],
    sample_table_pdf: Path,
    tmp_path: Path,
) -> None:
    merged_out = tmp_path / "merged.xlsx"
    cleaned_out = tmp_path / "cleaned.xlsx"
    invalid_out = tmp_path / "invalid.xlsx"
    report_out = tmp_path / "report.xlsx"
    split_dir = tmp_path / "statements"
    pdf_out = tmp_path / "pdf_tables.xlsx"

    assert cli_main(["merge", *[str(p) for p in messy_spreadsheets], "-o", str(merged_out)]) == 0
    assert merged_out.exists()

    assert cli_main(["clean", str(merged_out), "-o", str(cleaned_out), "--invalid-out", str(invalid_out)]) == 0
    assert cleaned_out.exists()
    assert invalid_out.exists()

    assert cli_main(["report", str(cleaned_out), "-o", str(report_out)]) == 0
    assert report_out.exists()

    assert cli_main(["split", str(cleaned_out), "-o", str(split_dir)]) == 0
    assert len(list(split_dir.glob("statement_*.xlsx"))) >= 3

    assert cli_main(["pdf", str(sample_table_pdf), "-o", str(pdf_out)]) == 0
    assert pdf_out.exists()


def test_offline_demo_runs_and_prints_summary(tmp_path: Path, capsys) -> None:
    summary = run_demo(output_dir=tmp_path / "demo_run")
    captured = capsys.readouterr().out

    assert "=== office-automation Offline Demo (100% Fictional Data) ===" in captured
    assert "=== Demo complete (0 external network requests made) ===" in captured
    assert summary["merged_rows"] == 8
    assert summary["duplicates_removed"] == 1
    assert summary["cleaned_rows"] == 7
    assert summary["statement_count"] == 4
    assert summary["pdf_extracted_rows"] == 3


def test_cli_demo_subcommand(tmp_path: Path) -> None:
    rc = cli_main(["demo", "-o", str(tmp_path / "cli_demo")])
    assert rc == 0
    assert (tmp_path / "cli_demo" / "outputs" / "sales_report.xlsx").exists()
    assert (tmp_path / "cli_demo" / "outputs" / "pdf_tables.xlsx").exists()

