"""Split a DataFrame into multiple Excel files rendered from an .xlsx template (e.g. per-customer statements)."""

from __future__ import annotations

import datetime as dt
import re
from copy import copy
from pathlib import Path
from typing import Any, Sequence

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from office_tools.reporter import auto_fit_columns

_PLACEHOLDER_RE = re.compile(r"\{\{\s*([a-zA-Z0-9_]+)\s*\}\}")
_UNSAFE_FILENAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


def sanitize_filename(name: str, fallback: str = "unnamed") -> str:
    """Sanitize a group key into a safe cross-platform filename stem."""
    cleaned = _UNSAFE_FILENAME_RE.sub("_", str(name).strip()).strip(". ")
    return cleaned or fallback


def create_statement_template(output_path: str | Path) -> Path:
    """Create a styled customer statement Excel template with {{placeholders}} and {{items_table}}."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "對帳單"

    title_font = Font(name="Calibri", size=16, bold=True, color="1F4E78")
    label_font = Font(name="Calibri", size=11, bold=True, color="333333")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = "客戶對帳單（範本）"
    ws["A1"].font = title_font
    ws.merge_cells("A1:E1")

    ws["A3"] = "客戶名稱："
    ws["A3"].font = label_font
    ws["B3"] = "{{customer}}"

    ws["D3"] = "製表日期："
    ws["D3"].font = label_font
    ws["E3"] = "{{statement_date}}"

    ws["A4"] = "統一編號："
    ws["A4"].font = label_font
    ws["B4"] = "{{tax_id}}"

    ws["D4"] = "聯絡電話："
    ws["D4"].font = label_font
    ws["E4"] = "{{phone}}"

    ws["A5"] = "交易筆數："
    ws["A5"].font = label_font
    ws["B5"] = "{{row_count}}"

    ws["D5"] = "應收總計："
    ws["D5"].font = label_font
    ws["E5"] = "{{total_amount}}"
    ws["E5"].number_format = "#,##0.00"

    headers = ["日期", "品項 / 來源", "電話", "統一編號", "金額 (TWD)"]
    for idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=7, column=idx, value=text)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    # Anchor row where line items will be expanded
    ws["A8"] = "{{items_table}}"
    for idx in range(1, 6):
        cell = ws.cell(row=8, column=idx)
        cell.border = border
        if idx == 5:
            cell.number_format = "#,##0.00"
            cell.alignment = Alignment(horizontal="right")

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 18

    wb.save(out)
    return out


def _copy_cell_style(src: openpyxl.cell.cell.Cell, dst: openpyxl.cell.cell.Cell) -> None:
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


def split_by_template(
    df: pd.DataFrame,
    template_path: str | Path,
    output_dir: str | Path,
    *,
    group_col: str = "customer",
    amount_col: str = "amount",
    item_columns: Sequence[str] | None = None,
    statement_date: str | None = None,
    filename_prefix: str = "statement_",
) -> list[Path]:
    """Generate one Excel file per unique value in group_col using an .xlsx template.

    Template syntax:
    - Any cell containing `{{key}}` is replaced from the group's context dictionary
      (`customer`, `statement_date`, `row_count`, `total_amount`, plus first-row values
      of every column in `df`).
    - A cell containing `{{items_table}}` acts as the starting row/column for expanding
      the group's detail rows, followed by an Excel `=SUM(...)` totals row.
    """
    tpl_path = Path(template_path)
    if not tpl_path.exists():
        raise FileNotFoundError(f"Template file not found: {tpl_path}")
    if group_col not in df.columns:
        raise KeyError(f"Group column '{group_col}' not found in DataFrame.")

    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stmt_date = statement_date or dt.date.today().isoformat()

    if item_columns is None:
        default_cols = ["date", "item", "phone", "tax_id", amount_col]
        if "item" not in df.columns and "_source_file" in df.columns:
            default_cols = ["date", "_source_file", "phone", "tax_id", amount_col]
        selected_cols = [c for c in default_cols if c in df.columns]
        if not selected_cols:
            selected_cols = list(df.columns)
    else:
        selected_cols = [c for c in item_columns if c in df.columns]

    generated_files: list[Path] = []

    for group_value, group_df in df.groupby(group_col, dropna=False, sort=True):
        group_name = str(group_value) if not pd.isna(group_value) else "未命名"
        wb = openpyxl.load_workbook(tpl_path)
        ws = wb.active

        amounts = pd.to_numeric(group_df[amount_col], errors="coerce").fillna(0.0) if amount_col in group_df.columns else pd.Series([0.0])
        total_amount = round(float(amounts.sum()), 2)

        first_row = group_df.iloc[0]
        context: dict[str, Any] = {
            "customer": group_name,
            group_col: group_name,
            "statement_date": stmt_date,
            "row_count": len(group_df),
            "total_amount": total_amount,
        }
        for col in group_df.columns:
            val = first_row[col]
            context.setdefault(col, "" if pd.isna(val) else val)

        table_anchor: tuple[int, int] | None = None

        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                if cell.value.strip() == "{{items_table}}":
                    table_anchor = (cell.row, cell.column)
                    cell.value = None
                    continue

                matches = _PLACEHOLDER_RE.findall(cell.value)
                if not matches:
                    continue

                # Preserve numeric type when the entire cell is a single numeric placeholder.
                if len(matches) == 1 and cell.value.strip() == f"{{{{{matches[0]}}}}}":
                    key = matches[0]
                    if key in context:
                        cell.value = context[key]
                else:
                    def _replace(m: re.Match[str]) -> str:
                        k = m.group(1)
                        return str(context.get(k, m.group(0)))

                    cell.value = _PLACEHOLDER_RE.sub(_replace, cell.value)

        # Expand detail rows at {{items_table}} anchor
        if table_anchor is not None:
            start_row, start_col = table_anchor
            template_style_cells = [
                ws.cell(row=start_row, column=start_col + offset)
                for offset in range(len(selected_cols))
            ]

            for idx, (_, record) in enumerate(group_df.iterrows()):
                target_row = start_row + idx
                for offset, col_name in enumerate(selected_cols):
                    dst = ws.cell(row=target_row, column=start_col + offset)
                    val = record[col_name]
                    if pd.isna(val):
                        val = None
                    elif col_name == amount_col and val is not None:
                        try:
                            val = round(float(val), 2)
                        except (TypeError, ValueError):
                            pass
                    dst.value = val
                    if idx > 0:
                        _copy_cell_style(template_style_cells[offset], dst)

            # Append totals row below items
            total_row = start_row + len(group_df)
            total_label_cell = ws.cell(row=total_row, column=start_col, value="合計")
            total_label_cell.font = Font(name="Calibri", size=11, bold=True)
            if amount_col in selected_cols:
                amt_offset = selected_cols.index(amount_col)
                amt_col_idx = start_col + amt_offset
                amt_letter = get_column_letter(amt_col_idx)
                sum_cell = ws.cell(
                    row=total_row,
                    column=amt_col_idx,
                    value=f"=SUM({amt_letter}{start_row}:{amt_letter}{total_row - 1})",
                )
                sum_cell.font = Font(name="Calibri", size=11, bold=True)
                sum_cell.number_format = "#,##0.00"
                sum_cell.alignment = Alignment(horizontal="right")

        auto_fit_columns(ws)
        safe_name = sanitize_filename(group_name)
        out_file = out_dir / f"{filename_prefix}{safe_name}.xlsx"
        wb.save(out_file)
        generated_files.append(out_file)

    return generated_files
