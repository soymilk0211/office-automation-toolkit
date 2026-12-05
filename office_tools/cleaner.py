"""Data cleaning and validation utilities for messy Taiwanese office spreadsheets."""

from __future__ import annotations

import datetime as dt
import re
import unicodedata
from dataclasses import dataclass
from typing import Any, Sequence

import pandas as pd

_ROC_SLASH_RE = re.compile(r"^(?:民國)?\s*(\d{2,3})\s*[/\-年.]\s*(\d{1,2})\s*[/\-月.]\s*(\d{1,2})\s*日?$")
_ISO_DATE_RE = re.compile(r"^(\d{4})\s*[/\-年.]\s*(\d{1,2})\s*[/\-月.]\s*(\d{1,2})\s*日?$")
_COMPACT_8_RE = re.compile(r"^(\d{4})(\d{2})(\d{2})$")
_COMPACT_7_ROC_RE = re.compile(r"^(\d{3})(\d{2})(\d{2})$")

# Taiwan phone patterns after stripping non-digits (and converting +886 to 0).
_TW_MOBILE_RE = re.compile(r"^09\d{8}$")
# Landlines: 02 (8 digits after 02 = 10 total), 03/037/04/049/05/06/07/08/082/0826/0836/089 (9-10 total).
_TW_LANDLINE_RE = re.compile(r"^0[2-8]\d{7,8}$")

# Ministry of Finance (財政部) Tax ID weights (effective 2023-04: divisor 5).
_TAX_ID_WEIGHTS = (1, 2, 1, 2, 1, 2, 4, 1)


@dataclass
class CleanResult:
    """Output bundle from clean_dataframe."""

    cleaned_df: pd.DataFrame
    duplicates_df: pd.DataFrame
    invalid_df: pd.DataFrame
    stats: dict[str, int]


def _is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and pd.isna(value):
        return True
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return str(value).strip() == ""


def to_halfwidth(value: Any) -> str:
    """Convert full-width ASCII characters and ideographic spaces to half-width."""
    if _is_missing(value):
        return ""
    text = str(value).replace("\u3000", " ")
    return unicodedata.normalize("NFKC", text)


def clean_whitespace(value: Any) -> str:
    """Normalize full-width chars, strip leading/trailing spaces, collapse internal runs."""
    text = to_halfwidth(value)
    return " ".join(text.strip().split())


def parse_date(value: Any) -> str | None:
    """Parse multiple date formats (ISO, slash, ROC 民國年, Timestamp) into 'YYYY-MM-DD'."""
    if _is_missing(value):
        return None
    if isinstance(value, (dt.datetime, pd.Timestamp)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, dt.date):
        return value.strftime("%Y-%m-%d")

    text = clean_whitespace(value)
    # Strip trailing time component if present (e.g. '2026-01-05 00:00:00').
    if " " in text and re.match(r"^\d{2,4}[/\-.]\d{1,2}[/\-.]\d{1,2}\s+\d{1,2}:\d{2}", text):
        text = text.split(" ", 1)[0]

    for pattern, is_roc in (
        (_ISO_DATE_RE, False),
        (_ROC_SLASH_RE, True),
        (_COMPACT_8_RE, False),
        (_COMPACT_7_ROC_RE, True),
    ):
        match = pattern.match(text)
        if match:
            year, month, day = (int(match.group(1)), int(match.group(2)), int(match.group(3)))
            if is_roc:
                year += 1911
            try:
                return dt.date(year, month, day).strftime("%Y-%m-%d")
            except ValueError:
                return None

    return None


def clean_amount(value: Any) -> float | None:
    """Clean formatted currency strings (commas, full-width digits, NT$/$) into float."""
    if _is_missing(value):
        return None
    if isinstance(value, (int, float)) and not pd.isna(value):
        return round(float(value), 2)

    text = clean_whitespace(value)
    text = re.sub(r"^(?:NT\$|NTD|TWD|\$)\s*", "", text, flags=re.IGNORECASE)
    text = text.replace(",", "").replace(" ", "")
    try:
        return round(float(text), 2)
    except ValueError:
        return None


def normalize_phone(value: Any) -> str:
    """Normalize Taiwan mobile/landline numbers into a standard hyphenated format."""
    if _is_missing(value):
        return ""
    text = clean_whitespace(value)
    # Convert +886 or 886- prefix to leading 0.
    text = re.sub(r"^\+?886[-\s]*", "0", text)
    digits = re.sub(r"\D", "", text)

    if _TW_MOBILE_RE.match(digits):
        return f"{digits[:4]}-{digits[4:7]}-{digits[7:]}"
    if _TW_LANDLINE_RE.match(digits):
        if digits.startswith("02"):
            return f"02-{digits[2:6]}-{digits[6:]}"
        return f"{digits[:2]}-{digits[2:]}"
    return digits


def validate_phone(value: Any) -> bool:
    """Return True if value is a valid Taiwan mobile (09xx) or landline (02~08) number."""
    if _is_missing(value):
        return False
    text = clean_whitespace(value)
    text = re.sub(r"^\+?886[-\s]*", "0", text)
    digits = re.sub(r"\D", "", text)
    return bool(_TW_MOBILE_RE.match(digits) or _TW_LANDLINE_RE.match(digits))


def validate_taiwan_tax_id(value: Any) -> bool:
    """Validate an 8-digit Taiwan Business Registration Number (統一編號).

    Implements the divisor-5 checksum logic (secondary source; official notice not verified)
    (divisor = 5, with the 7th-digit == '7' special case).
    """
    if _is_missing(value):
        return False
    text = clean_whitespace(value)
    if not re.fullmatch(r"\d{8}", text):
        return False

    digits = [int(ch) for ch in text]
    total = 0
    for d, w in zip(digits, _TAX_ID_WEIGHTS):
        prod = d * w
        total += (prod // 10) + (prod % 10)

    if total % 5 == 0:
        return True
    # Special rule: when 7th digit (index 6) is 7, 7*4=28 -> 2+8=10 -> 1+0=1 (difference of 9 or 1).
    if digits[6] == 7 and (total + 1) % 5 == 0:
        return True
    return False


def clean_dataframe(
    df: pd.DataFrame,
    *,
    date_col: str = "date",
    customer_col: str = "customer",
    amount_col: str = "amount",
    phone_col: str = "phone",
    tax_id_col: str = "tax_id",
    dedup_subset: Sequence[str] | None = None,
    keep_duplicate: str = "first",
) -> CleanResult:
    """Clean text, dates, amounts, phones, tax IDs, and deduplicate rows.

    Returns a CleanResult containing:
    - cleaned_df: deduplicated DataFrame with normalized fields and validation flags
    - duplicates_df: dropped duplicate rows
    - invalid_df: subset of cleaned_df rows with any validation issue
    - stats: summary counts of operations performed
    """
    work = df.copy()
    input_rows = len(work)

    # 1. General text normalization (full-width -> half-width, trim & collapse spaces)
    for col in work.columns:
        if work[col].dtype == object or pd.api.types.is_string_dtype(work[col]):
            work[col] = work[col].apply(clean_whitespace)

    # 2. Dates
    invalid_date_count = 0
    if date_col in work.columns:
        parsed_dates = work[date_col].apply(parse_date)
        work["date_valid"] = parsed_dates.notna()
        invalid_date_count = int((~work["date_valid"]).sum())
        work[date_col] = parsed_dates.fillna(work[date_col])

    # 3. Amounts
    invalid_amount_count = 0
    if amount_col in work.columns:
        parsed_amounts = work[amount_col].apply(clean_amount)
        work["amount_valid"] = parsed_amounts.notna()
        invalid_amount_count = int((~work["amount_valid"]).sum())
        work[amount_col] = parsed_amounts

    # 4. Phones
    invalid_phone_count = 0
    if phone_col in work.columns:
        work["phone_valid"] = work[phone_col].apply(validate_phone)
        invalid_phone_count = int((~work["phone_valid"]).sum())
        work[phone_col] = work[phone_col].apply(normalize_phone)

    # 5. Taiwan Tax IDs
    invalid_tax_id_count = 0
    if tax_id_col in work.columns:
        work["tax_id_valid"] = work[tax_id_col].apply(validate_taiwan_tax_id)
        invalid_tax_id_count = int((~work["tax_id_valid"]).sum())

    # 6. Deduplication (exclude metadata column _source_file by default)
    if dedup_subset is not None:
        subset_cols = [c for c in dedup_subset if c in work.columns]
    else:
        flag_cols = {"date_valid", "amount_valid", "phone_valid", "tax_id_valid", "_source_file"}
        subset_cols = [c for c in work.columns if c not in flag_cols]

    if subset_cols:
        dup_mask = work.duplicated(subset=subset_cols, keep=keep_duplicate)
    else:
        dup_mask = pd.Series(False, index=work.index)

    duplicates_df = work[dup_mask].reset_index(drop=True)
    cleaned_df = work[~dup_mask].reset_index(drop=True)

    # 7. Collect validation issues on deduplicated rows
    issue_reasons: list[str] = []
    for _, row in cleaned_df.iterrows():
        reasons: list[str] = []
        if "date_valid" in cleaned_df.columns and not row["date_valid"]:
            reasons.append("日期格式無效")
        if "amount_valid" in cleaned_df.columns and not row["amount_valid"]:
            reasons.append("金額無效")
        if "phone_valid" in cleaned_df.columns and not row["phone_valid"]:
            reasons.append("電話格式無效")
        if "tax_id_valid" in cleaned_df.columns and not row["tax_id_valid"]:
            reasons.append("統編檢核失敗")
        issue_reasons.append("；".join(reasons))

    cleaned_df["validation_issues"] = issue_reasons
    invalid_df = cleaned_df[cleaned_df["validation_issues"] != ""].reset_index(drop=True)

    stats = {
        "input_rows": input_rows,
        "output_rows": len(cleaned_df),
        "duplicates_removed": len(duplicates_df),
        "invalid_rows": len(invalid_df),
        "invalid_dates": int((~cleaned_df["date_valid"]).sum()) if "date_valid" in cleaned_df.columns else 0,
        "invalid_amounts": int((~cleaned_df["amount_valid"]).sum()) if "amount_valid" in cleaned_df.columns else 0,
        "invalid_phones": int((~cleaned_df["phone_valid"]).sum()) if "phone_valid" in cleaned_df.columns else 0,
        "invalid_tax_ids": int((~cleaned_df["tax_id_valid"]).sum()) if "tax_id_valid" in cleaned_df.columns else 0,
        "raw_invalid_dates": invalid_date_count,
        "raw_invalid_amounts": invalid_amount_count,
        "raw_invalid_phones": invalid_phone_count,
        "raw_invalid_tax_ids": invalid_tax_id_count,
    }

    return CleanResult(
        cleaned_df=cleaned_df,
        duplicates_df=duplicates_df,
        invalid_df=invalid_df,
        stats=stats,
    )
