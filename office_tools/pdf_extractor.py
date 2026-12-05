"""Extract tables from text-based PDFs into Excel using pdfplumber."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
import pandas as pd
import pdfplumber
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from office_tools.reporter import auto_fit_columns

_HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_THIN = Side(style="thin", color="D9D9D9")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


@dataclass
class PdfExtractionResult:
    """Result returned by extract_pdf_tables."""

    tables: list[pd.DataFrame]
    page_count: int
    has_text: bool
    output_excel: Path | None = None
    warnings: list[str] = field(default_factory=list)


def _clean_cell(val: str | None) -> str:
    if val is None:
        return ""
    return " ".join(str(val).replace("\n", " ").split())


def extract_pdf_tables(
    pdf_path: str | Path,
    output_excel: str | Path | None = None,
    *,
    merge_same_headers: bool = True,
) -> PdfExtractionResult:
    """Extract tables from a text-based PDF and optionally save to a formatted Excel workbook.

    Note: Scanned (image-only) PDFs contain no embedded text layer and require OCR first
    (for example, using the `colab-batch` OCR workflow).
    """
    src = Path(pdf_path)
    if not src.exists():
        raise FileNotFoundError(f"PDF file not found: {src}")

    raw_tables: list[pd.DataFrame] = []
    warnings: list[str] = []
    has_text = False

    with pdfplumber.open(src) as pdf:
        page_count = len(pdf.pages)
        for page_idx, page in enumerate(pdf.pages, start=1):
            text = (page.extract_text() or "").strip()
            if text:
                has_text = True
            page_tables = page.extract_tables() or []
            for raw in page_tables:
                cleaned_rows = [[_clean_cell(c) for c in row] for row in raw if row and any(c for c in row)]
                if len(cleaned_rows) < 2:
                    continue
                headers = cleaned_rows[0]
                body = cleaned_rows[1:]
                df = pd.DataFrame(body, columns=headers)
                df["_pdf_page"] = page_idx
                raw_tables.append(df)

    if not has_text:
        warnings.append(
            "PDF 中未偵測到可擷取文字，可能為掃描圖檔 PDF，請先進行 OCR（可銜接 colab-batch 範本）。"
        )
    elif not raw_tables:
        warnings.append("PDF 含有文字但未偵測到格線表格，請檢查 PDF 版面或調整 pdfplumber table_settings。")

    if merge_same_headers and raw_tables:
        merged_tables: list[pd.DataFrame] = []
        header_groups: dict[tuple[str, ...], list[pd.DataFrame]] = {}
        order: list[tuple[str, ...]] = []
        for df in raw_tables:
            key = tuple(c for c in df.columns if c != "_pdf_page")
            if key not in header_groups:
                header_groups[key] = []
                order.append(key)
            header_groups[key].append(df)
        for key in order:
            merged_tables.append(pd.concat(header_groups[key], ignore_index=True))
        tables = merged_tables
    else:
        tables = raw_tables

    out_path: Path | None = None
    if output_excel is not None:
        out_path = _write_tables_to_excel(tables, output_excel, warnings)

    return PdfExtractionResult(
        tables=tables,
        page_count=page_count,
        has_text=has_text,
        output_excel=out_path,
        warnings=warnings,
    )


def _write_tables_to_excel(
    tables: list[pd.DataFrame],
    output_excel: str | Path,
    warnings: list[str],
) -> Path:
    out = Path(output_excel)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    if not tables:
        ws = wb.active
        ws.title = "擷取結果"
        ws["A1"] = warnings[0] if warnings else "未擷取到任何表格。"
        wb.save(out)
        return out

    for idx, df in enumerate(tables, start=1):
        ws = wb.active if idx == 1 else wb.create_sheet()
        ws.title = f"Table_{idx}"

        for col_idx, col_name in enumerate(df.columns, start=1):
            cell = ws.cell(row=1, column=col_idx, value=str(col_name))
            cell.fill = _HEADER_FILL
            cell.font = _HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = _BORDER

        for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
            for col_idx, col_name in enumerate(df.columns, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=row[col_name])
                cell.border = _BORDER

        ws.freeze_panes = "A2"
        auto_fit_columns(ws)

    wb.save(out)
    return out
