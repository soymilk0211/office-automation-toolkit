"""Tests for office_tools.merger."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest

from office_tools.merger import load_column_map, load_table, merge_files


def test_merge_heterogeneous_excel_and_csv(messy_spreadsheets: list[Path], tmp_path: Path) -> None:
    out_file = tmp_path / "merged.xlsx"
    merged = merge_files(messy_spreadsheets, output_path=out_file)

    assert out_file.exists()
    # 2 + 2 + 6 = 10 rows
    assert len(merged) == 10
    for expected_col in ("date", "customer", "item", "amount", "phone", "tax_id", "_source_file"):
        assert expected_col in merged.columns

    sources = set(merged["_source_file"])
    assert sources == {"sales_a.xlsx", "sales_b.xlsx", "messy_sales_c.csv"}


def test_merge_with_custom_json_column_map(fixtures_dir: Path, tmp_path: Path) -> None:
    custom_file = tmp_path / "vendor_custom.csv"
    pd.DataFrame(
        [
            {
                "交易日": "2026-03-01",
                "買方名稱": "星海貿易（虛構）",
                "含稅總額": "50,000",
                "手機號碼": "0912345678",
                "買方統編": "04595257",
            }
        ]
    ).to_csv(custom_file, index=False, encoding="utf-8-sig")

    cmap = load_column_map(fixtures_dir / "custom_column_map.json")
    merged = merge_files([custom_file], column_map=cmap, add_source=False)

    assert list(merged.columns) == ["date", "customer", "amount", "phone", "tax_id"]
    assert merged.loc[0, "customer"] == "星海貿易（虛構）"


def test_merge_empty_inputs_raises() -> None:
    with pytest.raises(ValueError, match="At least one"):
        merge_files([])


def test_load_table_unsupported_extension_raises(tmp_path: Path) -> None:
    bad = tmp_path / "data.txt"
    bad.write_text("hello", encoding="utf-8")
    with pytest.raises(ValueError, match="Unsupported file format"):
        load_table(bad)
