"""Tests for office_tools.reporter."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from office_tools.cleaner import clean_dataframe
from office_tools.merger import merge_files
from office_tools.reporter import build_report


def test_build_multi_sheet_report_with_formulas_cf_and_chart(
    messy_spreadsheets: list[Path], tmp_path: Path
) -> None:
    merged = merge_files(messy_spreadsheets)
    clean_res = clean_dataframe(merged)
    report_path = tmp_path / "sales_report.xlsx"

    out = build_report(
        clean_res.cleaned_df,
        report_path,
        invalid_df=clean_res.invalid_df,
        high_amount_threshold=50_000.0,
    )
    assert out.exists()

    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["摘要總覽", "清理後明細", "異常資料"]

    # Sheet 1: Pivot Summary
    ws_summary = wb["摘要總覽"]
    assert ws_summary.freeze_panes == "A5"
    # Verify totals row contains Excel SUM formula
    total_row = None
    for row in range(5, ws_summary.max_row + 1):
        if ws_summary.cell(row=row, column=1).value == "合計":
            total_row = row
            break
    assert total_row is not None
    assert str(ws_summary.cell(row=total_row, column=2).value).startswith("=SUM(")
    assert str(ws_summary.cell(row=total_row, column=3).value).startswith("=SUM(")
    assert str(ws_summary.cell(row=total_row, column=4).value).startswith("=AVERAGE(")

    # Conditional formatting & BarChart present
    assert len(ws_summary.conditional_formatting) >= 1
    assert len(ws_summary._charts) == 1

    # Sheet 2: Detail sheet has frozen header, auto_filter, and totals row
    ws_detail = wb["清理後明細"]
    assert ws_detail.freeze_panes == "A2"
    assert ws_detail.auto_filter.ref is not None
    assert ws_detail.cell(row=ws_detail.max_row, column=1).value == "合計"

    # Sheet 3: Invalid rows sheet
    ws_invalid = wb["異常資料"]
    assert ws_invalid.max_row == len(clean_res.invalid_df) + 1
