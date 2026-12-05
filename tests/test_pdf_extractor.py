"""Tests for office_tools.pdf_extractor."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from office_tools.pdf_extractor import extract_pdf_tables


def test_extract_tables_from_text_pdf_to_excel(sample_table_pdf: Path, tmp_path: Path) -> None:
    out_xlsx = tmp_path / "extracted.xlsx"
    res = extract_pdf_tables(sample_table_pdf, output_excel=out_xlsx, merge_same_headers=True)

    assert res.has_text is True
    assert res.page_count == 2
    assert res.warnings == []
    # Two pages share identical headers -> merged into 1 DataFrame with 3 rows
    assert len(res.tables) == 1
    df = res.tables[0]
    assert len(df) == 3
    assert list(df["InvoiceNo"]) == ["INV-001", "INV-002", "INV-003"]
    assert list(df["_pdf_page"]) == [1, 1, 2]

    assert out_xlsx.exists()
    wb = openpyxl.load_workbook(out_xlsx)
    assert wb.sheetnames == ["Table_1"]
    ws = wb["Table_1"]
    assert ws.max_row == 4  # 1 header + 3 data rows


def test_extract_tables_without_header_merging(sample_table_pdf: Path) -> None:
    res = extract_pdf_tables(sample_table_pdf, merge_same_headers=False)
    assert len(res.tables) == 2
    assert len(res.tables[0]) == 2
    assert len(res.tables[1]) == 1


def test_blank_pdf_returns_ocr_warning(blank_pdf: Path, tmp_path: Path) -> None:
    out_xlsx = tmp_path / "blank_out.xlsx"
    res = extract_pdf_tables(blank_pdf, output_excel=out_xlsx)

    assert res.has_text is False
    assert res.tables == []
    assert len(res.warnings) == 1
    assert "OCR" in res.warnings[0]
    assert "colab-batch" in res.warnings[0]
    assert out_xlsx.exists()
