"""Generate multi-sheet formatted Excel reports with pivot summary, formulas, conditional formatting, and charts."""

from __future__ import annotations

import datetime as dt
import unicodedata
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

_HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1F4E78")
_TOTAL_FILL = PatternFill(start_color="E9EDF4", end_color="E9EDF4", fill_type="solid")
_TOTAL_FONT = Font(name="Calibri", size=11, bold=True, color="000000")
_ZEBRA_FILL = PatternFill(start_color="F7F9FC", end_color="F7F9FC", fill_type="solid")
_WARN_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
_WARN_FONT = Font(name="Calibri", size=11, bold=True, color="9C0006")
_HIGH_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
_HIGH_FONT = Font(name="Calibri", size=11, bold=True, color="375623")

_THIN_SIDE = Side(style="thin", color="D9D9D9")
_TOP_THIN = Side(style="thin", color="1F4E78")
_DOUBLE_BOTTOM = Side(style="double", color="1F4E78")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_TOTAL_BORDER = Border(top=_TOP_THIN, bottom=_DOUBLE_BOTTOM, left=_THIN_SIDE, right=_THIN_SIDE)


def _display_width(value: Any) -> int:
    """Estimate column display width accounting for CJK full-width characters."""
    if value is None:
        return 0
    text = str(value)
    width = 0
    for ch in text:
        width += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
    return width


def auto_fit_columns(ws: openpyxl.worksheet.worksheet.Worksheet, min_width: int = 10, max_width: int = 42) -> None:
    """Auto-fit column widths on a worksheet based on CJK-aware cell lengths."""
    col_widths: dict[int, int] = {}
    for row in ws.iter_rows(values_only=False):
        for cell in row:
            if cell.value is None:
                continue
            val = cell.value
            if isinstance(val, str) and val.startswith("="):
                # Approximate displayed width for formula cells
                length = 14
            else:
                length = _display_width(val)
            col_widths[cell.column] = max(col_widths.get(cell.column, min_width), length)

    for col_idx, width in col_widths.items():
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = min(max_width, max(min_width, width + 4))


def _style_header_row(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int, col_count: int) -> None:
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = _CELL_BORDER
    ws.row_dimensions[row_idx].height = 24


def _parse_iso_date_or_str(val: Any) -> Any:
    if isinstance(val, (dt.date, dt.datetime)):
        return val
    if isinstance(val, str) and len(val) == 10 and val[4] == "-" and val[7] == "-":
        try:
            return dt.date.fromisoformat(val)
        except ValueError:
            return val
    return val


def build_report(
    df: pd.DataFrame,
    output_path: str | Path,
    *,
    group_col: str = "customer",
    amount_col: str = "amount",
    date_col: str = "date",
    invalid_df: pd.DataFrame | None = None,
    high_amount_threshold: float = 100_000.0,
    report_title: str = "銷售樞紐彙總報表",
) -> Path:
    """Create a multi-sheet formatted Excel report with pivot summary, totals, conditional formatting, and chart.

    Sheets created:
    1. 摘要總覽 (Summary KPIs + Customer Pivot Table + Formulas + Conditional Formatting + BarChart)
    2. 清理後明細 (Detailed rows with frozen header, auto-filter, formatting, totals row)
    3. 異常資料 (Validation issues if any)
    """
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()

    # ------------------------------------------------------------------
    # Sheet 1: 摘要總覽 (Pivot Summary + Formulas + Conditional Formatting + Chart)
    # ------------------------------------------------------------------
    ws_summary = wb.active
    ws_summary.title = "摘要總覽"
    ws_summary.views.sheetView[0].showGridLines = True

    ws_summary["A1"] = report_title
    ws_summary["A1"].font = _TITLE_FONT
    ws_summary["A2"] = f"產生日期：{dt.date.today().isoformat()}（總筆數：{len(df)}）"
    ws_summary["A2"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    # Prepare numeric copy for pivot aggregation
    work = df.copy()
    if amount_col in work.columns:
        work[amount_col] = pd.to_numeric(work[amount_col], errors="coerce").fillna(0.0)
    else:
        work[amount_col] = 0.0

    if group_col in work.columns and len(work) > 0:
        pivot = (
            work.groupby(group_col, dropna=False)[amount_col]
            .agg(筆數="count", 總金額="sum", 平均金額="mean", 最高單筆="max")
            .reset_index()
            .sort_values(by="總金額", ascending=False)
            .reset_index(drop=True)
        )
    else:
        pivot = pd.DataFrame(columns=[group_col, "筆數", "總金額", "平均金額", "最高單筆"])

    pivot_header_row = 4
    pivot_headers = [f"群組 ({group_col})", "交易筆數", "總金額 (TWD)", "平均金額 (TWD)", "最高單筆 (TWD)"]
    for col_idx, header in enumerate(pivot_headers, start=1):
        ws_summary.cell(row=pivot_header_row, column=col_idx, value=header)
    _style_header_row(ws_summary, pivot_header_row, len(pivot_headers))

    data_start_row = pivot_header_row + 1
    for i, row in pivot.iterrows():
        r = data_start_row + int(i)
        ws_summary.cell(row=r, column=1, value=str(row[group_col]))
        ws_summary.cell(row=r, column=2, value=int(row["筆數"]))
        ws_summary.cell(row=r, column=3, value=round(float(row["總金額"]), 2))
        ws_summary.cell(row=r, column=4, value=round(float(row["平均金額"]), 2))
        ws_summary.cell(row=r, column=5, value=round(float(row["最高單筆"]), 2))

        for c in range(1, 6):
            cell = ws_summary.cell(row=r, column=c)
            cell.border = _CELL_BORDER
            if i % 2 == 1:
                cell.fill = _ZEBRA_FILL
            if c == 2:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            elif c in (3, 4, 5):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")

    data_end_row = data_start_row + len(pivot) - 1
    total_row = max(data_start_row, data_end_row + 1)

    ws_summary.cell(row=total_row, column=1, value="合計")
    if len(pivot) > 0:
        ws_summary.cell(row=total_row, column=2, value=f"=SUM(B{data_start_row}:B{data_end_row})")
        ws_summary.cell(row=total_row, column=3, value=f"=SUM(C{data_start_row}:C{data_end_row})")
        ws_summary.cell(row=total_row, column=4, value=f"=AVERAGE(D{data_start_row}:D{data_end_row})")
        ws_summary.cell(row=total_row, column=5, value=f"=MAX(E{data_start_row}:E{data_end_row})")
    else:
        for c in range(2, 6):
            ws_summary.cell(row=total_row, column=c, value=0)

    for c in range(1, 6):
        cell = ws_summary.cell(row=total_row, column=c)
        cell.font = _TOTAL_FONT
        cell.fill = _TOTAL_FILL
        cell.border = _TOTAL_BORDER
        if c == 2:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right")
        elif c in (3, 4, 5):
            cell.number_format = "#,##0.00"
            cell.alignment = Alignment(horizontal="right")

    # Conditional formatting & BarChart on Pivot Table
    if len(pivot) > 0:
        amount_range = f"C{data_start_row}:C{data_end_row}"
        ws_summary.conditional_formatting.add(
            amount_range,
            ColorScaleRule(
                start_type="min",
                start_color="FFF2CC",
                mid_type="percentile",
                mid_value=50,
                mid_color="FFE699",
                end_type="max",
                end_color="A9D08E",
            ),
        )
        ws_summary.conditional_formatting.add(
            amount_range,
            CellIsRule(
                operator="greaterThanOrEqual",
                formula=[str(high_amount_threshold)],
                fill=_HIGH_FILL,
                font=_HIGH_FONT,
            ),
        )

        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = f"各{group_col}總金額比較"
        chart.y_axis.title = "金額 (TWD)"
        chart.x_axis.title = group_col
        chart.legend = None
        chart.width = 16
        chart.height = 10

        data_ref = Reference(ws_summary, min_col=3, min_row=pivot_header_row, max_row=data_end_row)
        cats_ref = Reference(ws_summary, min_col=1, min_row=data_start_row, max_row=data_end_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        ws_summary.add_chart(chart, f"G{pivot_header_row}")

    ws_summary.freeze_panes = f"A{data_start_row}"
    auto_fit_columns(ws_summary)

    # ------------------------------------------------------------------
    # Sheet 2: 清理後明細 (Detail Table + Frozen Header + AutoFilter + Totals Row)
    # ------------------------------------------------------------------
    ws_detail = wb.create_sheet(title="清理後明細")
    detail_cols = list(df.columns)
    for col_idx, col_name in enumerate(detail_cols, start=1):
        ws_detail.cell(row=1, column=col_idx, value=str(col_name))
    if detail_cols:
        _style_header_row(ws_detail, 1, len(detail_cols))

    amount_col_idx = detail_cols.index(amount_col) + 1 if amount_col in detail_cols else None
    date_col_idx = detail_cols.index(date_col) + 1 if date_col in detail_cols else None

    for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
        for col_idx, col_name in enumerate(detail_cols, start=1):
            val = row[col_name]
            if pd.isna(val):
                val = None
            elif col_idx == date_col_idx:
                val = _parse_iso_date_or_str(val)
            elif col_idx == amount_col_idx and val is not None:
                try:
                    val = round(float(val), 2)
                except (TypeError, ValueError):
                    pass

            cell = ws_detail.cell(row=row_idx, column=col_idx, value=val)
            cell.border = _CELL_BORDER
            if row_idx % 2 == 1:
                cell.fill = _ZEBRA_FILL
            if col_idx == date_col_idx and isinstance(val, (dt.date, dt.datetime)):
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = Alignment(horizontal="center")
            elif col_idx == amount_col_idx and isinstance(val, (int, float)):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")

    if len(df) > 0 and detail_cols:
        detail_total_row = len(df) + 2
        ws_detail.cell(row=detail_total_row, column=1, value="合計")
        if amount_col_idx is not None:
            col_letter = get_column_letter(amount_col_idx)
            ws_detail.cell(
                row=detail_total_row,
                column=amount_col_idx,
                value=f"=SUM({col_letter}2:{col_letter}{len(df) + 1})",
            )
            # Conditional formatting for high single transactions
            ws_detail.conditional_formatting.add(
                f"{col_letter}2:{col_letter}{len(df) + 1}",
                CellIsRule(
                    operator="greaterThanOrEqual",
                    formula=[str(high_amount_threshold)],
                    fill=_HIGH_FILL,
                    font=_HIGH_FONT,
                ),
            )

        for c in range(1, len(detail_cols) + 1):
            cell = ws_detail.cell(row=detail_total_row, column=c)
            cell.font = _TOTAL_FONT
            cell.fill = _TOTAL_FILL
            cell.border = _TOTAL_BORDER
            if c == amount_col_idx:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")

        last_col_letter = get_column_letter(len(detail_cols))
        ws_detail.auto_filter.ref = f"A1:{last_col_letter}{len(df) + 1}"

    ws_detail.freeze_panes = "A2"
    auto_fit_columns(ws_detail)

    # ------------------------------------------------------------------
    # Sheet 3: 異常資料 (Validation Issues)
    # ------------------------------------------------------------------
    ws_invalid = wb.create_sheet(title="異常資料")
    issues_df = invalid_df if invalid_df is not None else pd.DataFrame(columns=detail_cols)
    issue_cols = list(issues_df.columns) if len(issues_df.columns) > 0 else detail_cols
    for col_idx, col_name in enumerate(issue_cols, start=1):
        ws_invalid.cell(row=1, column=col_idx, value=str(col_name))
    if issue_cols:
        _style_header_row(ws_invalid, 1, len(issue_cols))

    for row_idx, (_, row) in enumerate(issues_df.iterrows(), start=2):
        for col_idx, col_name in enumerate(issue_cols, start=1):
            val = row[col_name]
            if pd.isna(val):
                val = None
            cell = ws_invalid.cell(row=row_idx, column=col_idx, value=val)
            cell.border = _CELL_BORDER
            if col_name == "validation_issues" and val:
                cell.fill = _WARN_FILL
                cell.font = _WARN_FONT

    ws_invalid.freeze_panes = "A2"
    auto_fit_columns(ws_invalid)

    wb.save(out)
    return out
