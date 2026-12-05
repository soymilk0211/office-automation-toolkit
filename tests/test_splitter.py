"""Tests for office_tools.splitter."""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from office_tools.cleaner import clean_dataframe
from office_tools.merger import merge_files
from office_tools.splitter import (
    create_statement_template,
    sanitize_filename,
    split_by_template,
)


def test_sanitize_filename() -> None:
    assert sanitize_filename("星海貿易 / 台北:部*") == "星海貿易 _ 台北_部_"
    assert sanitize_filename("   ", fallback="empty") == "empty"


def test_split_by_template_generates_one_file_per_customer(
    messy_spreadsheets: list[Path], tmp_path: Path
) -> None:
    merged = merge_files(messy_spreadsheets)
    clean_res = clean_dataframe(merged)

    tpl_path = create_statement_template(tmp_path / "template.xlsx")
    out_dir = tmp_path / "statements"

    files = split_by_template(
        clean_res.cleaned_df,
        tpl_path,
        out_dir,
        statement_date="2026-02-28",
    )

    unique_customers = clean_res.cleaned_df["customer"].nunique()
    assert len(files) == unique_customers
    assert all(f.exists() for f in files)

    # Inspect one generated statement workbook
    wb = openpyxl.load_workbook(files[0])
    ws = wb.active
    # Placeholders must be replaced
    assert "{{" not in str(ws["B3"].value)
    assert ws["E3"].value == "2026-02-28"
    assert isinstance(ws["B5"].value, int) and ws["B5"].value >= 1
    assert isinstance(ws["E5"].value, (int, float))

    # Totals row below expanded items table has =SUM(...) formula
    last_row = ws.max_row
    assert ws.cell(row=last_row, column=1).value == "合計"
    assert str(ws.cell(row=last_row, column=5).value).startswith("=SUM(")


def test_split_missing_template_raises(messy_spreadsheets: list[Path], tmp_path: Path) -> None:
    merged = merge_files(messy_spreadsheets)
    with pytest.raises(FileNotFoundError):
        split_by_template(merged, tmp_path / "missing.xlsx", tmp_path / "out")
