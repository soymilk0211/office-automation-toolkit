"""Tests for office_tools.cleaner."""

from __future__ import annotations

from pathlib import Path

import pytest

from office_tools.cleaner import (
    clean_amount,
    clean_dataframe,
    clean_whitespace,
    normalize_phone,
    parse_date,
    to_halfwidth,
    validate_phone,
    validate_taiwan_tax_id,
)
from office_tools.merger import merge_files


def test_fullwidth_and_whitespace() -> None:
    assert to_halfwidth("ＡＢＣ　１２３") == "ABC 123"
    assert clean_whitespace("　 星海貿易  （虛構）　") == "星海貿易 (虛構)"


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("2026/1/5", "2026-01-05"),
        ("2026-01-18", "2026-01-18"),
        ("2026.01.25", "2026-01-25"),
        ("115/01/12", "2026-01-12"),
        ("民國115年2月3日", "2026-02-03"),
        ("20260105", "2026-01-05"),
        ("1150112", "2026-01-12"),
        ("2026/02/30", None),
        ("not-a-date", None),
    ],
)
def test_parse_date_formats(raw: str, expected: str | None) -> None:
    assert parse_date(raw) == expected


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("NT$ １２,５００.00", 12500.0),
        (" 85,000 ", 85000.0),
        ("４５,０００", 45000.0),
        (1234.567, 1234.57),
        ("invalid", None),
    ],
)
def test_clean_amount(raw: object, expected: float | None) -> None:
    assert clean_amount(raw) == expected


@pytest.mark.parametrize(
    ("raw", "is_valid", "normalized"),
    [
        ("0912-345-678", True, "0912-345-678"),
        ("0912345678", True, "0912-345-678"),
        ("+886-922-111-222", True, "0922-111-222"),
        ("(02)2345-6789", True, "02-2345-6789"),
        ("0223456789", True, "02-2345-6789"),
        ("0912-34", False, "091234"),
        ("", False, ""),
    ],
)
def test_phone_validation_and_normalization(raw: str, is_valid: bool, normalized: str) -> None:
    assert validate_phone(raw) is is_valid
    assert normalize_phone(raw) == normalized


@pytest.mark.parametrize(
    ("tax_id", "expected"),
    [
        ("04595257", True),   # Standard valid Taiwan Tax ID
        ("24536806", True),   # Standard valid Taiwan Tax ID
        ("53212539", True),   # Standard valid Taiwan Tax ID
        ("10458575", True),   # 7th digit == 7 special rule case
        ("1234567", False),   # Too short (7 digits)
        ("123456789", False), # Too long (9 digits)
        ("9988776A", False),  # Non-numeric
        ("11111111", False),  # Fails checksum
    ],
)
def test_taiwan_tax_id_validation(tax_id: str, expected: bool) -> None:
    assert validate_taiwan_tax_id(tax_id) is expected


def test_clean_dataframe_dedup_and_validation(messy_spreadsheets: list[Path]) -> None:
    merged = merge_files(messy_spreadsheets)
    result = clean_dataframe(merged)

    # Exact duplicate rows across sales_a.xlsx, sales_b.xlsx, and messy_sales_c.csv are removed
    assert result.stats["input_rows"] == 10
    assert result.stats["duplicates_removed"] >= 4
    assert result.stats["output_rows"] == result.stats["input_rows"] - result.stats["duplicates_removed"]

    # Invalid date, phone, and tax_id rows are flagged in invalid_df
    assert result.stats["invalid_dates"] >= 1
    assert result.stats["invalid_phones"] >= 1
    assert result.stats["invalid_tax_ids"] >= 2
    assert len(result.invalid_df) >= 2
    assert all(result.invalid_df["validation_issues"] != "")
