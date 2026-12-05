"""Merge multiple Excel (.xlsx/.xls) and CSV files with inconsistent headers."""

from __future__ import annotations

import json
import unicodedata
from pathlib import Path
from typing import Mapping, Sequence

import pandas as pd

# Canonical column name -> known header aliases across departments/vendors.
DEFAULT_COLUMN_MAP: dict[str, list[str]] = {
    "date": ["日期", "訂單日期", "交易日期", "出貨日期", "Date", "date", "order_date"],
    "customer": ["客戶名稱", "客戶", "公司名稱", "往來對象", "Customer", "customer", "client"],
    "amount": ["金額", "總金額", "未稅金額", "含稅金額", "小計", "Amount", "amount", "total"],
    "phone": ["電話", "聯絡電話", "手機", "市話", "Phone", "phone", "tel"],
    "tax_id": ["統一編號", "統編", "稅號", "Tax ID", "tax_id", "vat_id"],
    "item": ["品項", "商品名稱", "摘要", "項目", "Item", "item", "description"],
}


def _normalize_header_key(name: str) -> str:
    """Normalize a column header for lookup (NFKC, strip, collapse spaces, lowercase)."""
    text = unicodedata.normalize("NFKC", str(name))
    text = " ".join(text.strip().split())
    return text.lower()


def build_alias_lookup(
    column_map: Mapping[str, Sequence[str]] | None = None,
) -> dict[str, str]:
    """Invert a canonical -> aliases mapping into normalized_alias -> canonical."""
    mapping = column_map if column_map is not None else DEFAULT_COLUMN_MAP
    lookup: dict[str, str] = {}
    for canonical, aliases in mapping.items():
        lookup[_normalize_header_key(canonical)] = canonical
        for alias in aliases:
            lookup[_normalize_header_key(alias)] = canonical
    return lookup


def load_column_map(path: str | Path) -> dict[str, list[str]]:
    """Load a column mapping dictionary from a JSON file."""
    with Path(path).open("r", encoding="utf-8") as fh:
        data = json.load(fh)
    if not isinstance(data, dict):
        raise ValueError("Column map JSON must be an object mapping canonical names to alias lists.")
    result: dict[str, list[str]] = {}
    for key, val in data.items():
        if isinstance(val, str):
            result[str(key)] = [val]
        elif isinstance(val, list):
            result[str(key)] = [str(v) for v in val]
        else:
            raise ValueError(f"Invalid alias list for column '{key}'.")
    return result


def load_table(path: str | Path, sheet_name: str | int = 0) -> pd.DataFrame:
    """Read a single Excel or CSV file as strings to preserve leading zeros (e.g. phone/tax_id)."""
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"Input file not found: {file_path}")

    suffix = file_path.suffix.lower()
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(file_path, sheet_name=sheet_name, dtype=str)
    if suffix == ".csv":
        last_err: Exception | None = None
        for enc in ("utf-8-sig", "utf-8", "cp950", "big5"):
            try:
                return pd.read_csv(file_path, dtype=str, encoding=enc)
            except UnicodeDecodeError as exc:
                last_err = exc
        raise ValueError(f"Unable to decode CSV file {file_path}: {last_err}") from last_err

    raise ValueError(f"Unsupported file format '{suffix}' for {file_path}. Expected .xlsx or .csv.")


def normalize_columns(
    df: pd.DataFrame,
    column_map: Mapping[str, Sequence[str]] | None = None,
) -> pd.DataFrame:
    """Rename columns according to column_map and collapse duplicate mapped headers if any."""
    lookup = build_alias_lookup(column_map)
    renamed_cols: list[str] = []
    for col in df.columns:
        key = _normalize_header_key(col)
        renamed_cols.append(lookup.get(key, unicodedata.normalize("NFKC", str(col)).strip()))

    out = df.copy()
    out.columns = renamed_cols

    # If two columns mapped to the same canonical name, coalesce left-to-right.
    if out.columns.duplicated().any():
        deduped = pd.DataFrame(index=out.index)
        for col in dict.fromkeys(out.columns):
            matches = out.loc[:, out.columns == col]
            if isinstance(matches, pd.DataFrame) and matches.shape[1] > 1:
                series = matches.iloc[:, 0]
                for idx in range(1, matches.shape[1]):
                    series = series.combine_first(matches.iloc[:, idx])
                deduped[col] = series
            else:
                deduped[col] = matches.iloc[:, 0] if isinstance(matches, pd.DataFrame) else matches
        out = deduped

    return out


def merge_files(
    paths: Sequence[str | Path],
    column_map: Mapping[str, Sequence[str]] | None = None,
    add_source: bool = True,
    output_path: str | Path | None = None,
) -> pd.DataFrame:
    """Merge multiple Excel/CSV files into a single DataFrame using a column mapping table."""
    if not paths:
        raise ValueError("At least one input file path is required.")

    frames: list[pd.DataFrame] = []
    for raw_path in paths:
        file_path = Path(raw_path)
        df = load_table(file_path)
        df = normalize_columns(df, column_map=column_map)
        if add_source:
            df["_source_file"] = file_path.name
        frames.append(df)

    merged = pd.concat(frames, ignore_index=True, sort=False)

    if output_path is not None:
        save_table(merged, output_path)

    return merged


def save_table(df: pd.DataFrame, output_path: str | Path) -> Path:
    """Save DataFrame to CSV (utf-8-sig) or Excel (.xlsx)."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    suffix = out.suffix.lower()
    if suffix == ".csv":
        df.to_csv(out, index=False, encoding="utf-8-sig")
    elif suffix == ".xlsx":
        df.to_excel(out, index=False, engine="openpyxl")
    else:
        raise ValueError(f"Unsupported output extension '{suffix}'. Use .csv or .xlsx.")
    return out
