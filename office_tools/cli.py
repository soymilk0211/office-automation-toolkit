"""Command-line interface for office_tools.

Usage:
    python -m office_tools merge file1.xlsx file2.csv -o merged.xlsx
    python -m office_tools clean merged.xlsx -o cleaned.xlsx
    python -m office_tools report cleaned.xlsx -o report.xlsx
    python -m office_tools split cleaned.xlsx --template template.xlsx -o statements/
    python -m office_tools pdf invoice.pdf -o tables.xlsx
    python -m office_tools demo
"""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Sequence

from office_tools.cleaner import clean_dataframe
from office_tools.demo import run_demo
from office_tools.merger import load_column_map, load_table, merge_files, save_table
from office_tools.pdf_extractor import extract_pdf_tables
from office_tools.reporter import build_report
from office_tools.splitter import create_statement_template, split_by_template


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="python -m office_tools",
        description="辦公自動化工具組 CLI：合併、清理、樞紐報表、範本分拆與 PDF 表格擷取。",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # merge
    p_merge = sub.add_parser("merge", help="合併多個欄位名稱不一致的 Excel/CSV 檔案")
    p_merge.add_argument("inputs", nargs="+", help="輸入檔案路徑（.xlsx / .csv）")
    p_merge.add_argument("-o", "--output", required=True, help="輸出檔案路徑（.xlsx / .csv）")
    p_merge.add_argument("--map", dest="column_map", help="自訂欄位對應表 JSON 路徑")
    p_merge.add_argument("--no-source", action="store_true", help="不附加 _source_file 來源欄")

    # clean
    p_clean = sub.add_parser("clean", help="清理全形半形、空白、日期、金額、電話、統編並去重")
    p_clean.add_argument("input", help="輸入檔案路徑（.xlsx / .csv）")
    p_clean.add_argument("-o", "--output", required=True, help="清理後輸出檔案路徑（.xlsx / .csv）")
    p_clean.add_argument("--invalid-out", help="選填：將異常資料另存成檔案")

    # report
    p_report = sub.add_parser("report", help="產生多工作表樞紐彙總報表（含合計公式、條件格式與圖表）")
    p_report.add_argument("input", help="輸入資料檔（.xlsx / .csv）")
    p_report.add_argument("-o", "--output", required=True, help="輸出報表路徑（.xlsx）")
    p_report.add_argument("--group-col", default="customer", help="樞紐分組欄位（預設：customer）")
    p_report.add_argument("--amount-col", default="amount", help="金額欄位（預設：amount）")
    p_report.add_argument("--title", default="銷售樞紐彙總報表", help="報表標題")

    # split
    p_split = sub.add_parser("split", help="依群組欄位套用 Excel 範本批次產生多份檔案（如客戶對帳單）")
    p_split.add_argument("input", help="輸入資料檔（.xlsx / .csv）")
    p_split.add_argument("-o", "--output-dir", required=True, help="輸出資料夾")
    p_split.add_argument("--template", help="範本 .xlsx 路徑（未指定時自動產生預設對帳單範本）")
    p_split.add_argument("--group-col", default="customer", help="分組欄位（預設：customer）")
    p_split.add_argument("--prefix", default="statement_", help="輸出檔名前綴（預設：statement_）")

    # pdf
    p_pdf = sub.add_parser("pdf", help="以 pdfplumber 擷取文字型 PDF 表格輸出 Excel")
    p_pdf.add_argument("input", help="輸入 PDF 檔案路徑")
    p_pdf.add_argument("-o", "--output", required=True, help="輸出 Excel 路徑（.xlsx）")
    p_pdf.add_argument("--no-merge-headers", action="store_true", help="不要合併相同表頭的跨頁表格")

    # demo
    p_demo = sub.add_parser("demo", help="執行全虛構假資料一鍵離線示範")
    p_demo.add_argument("-o", "--output-dir", help="示範輸出資料夾（預設使用暫存目錄）")

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.command == "merge":
        cmap = load_column_map(args.column_map) if args.column_map else None
        df = merge_files(
            args.inputs,
            column_map=cmap,
            add_source=not args.no_source,
            output_path=args.output,
        )
        print(f"Merged {len(args.inputs)} files -> {args.output} ({len(df)} rows)")
        return 0

    if args.command == "clean":
        df = load_table(args.input)
        res = clean_dataframe(df)
        save_table(res.cleaned_df, args.output)
        if args.invalid_out:
            save_table(res.invalid_df, args.invalid_out)
        print(
            f"Cleaned {res.stats['input_rows']} -> {res.stats['output_rows']} rows "
            f"(duplicates removed={res.stats['duplicates_removed']}, "
            f"invalid rows={res.stats['invalid_rows']}) -> {args.output}"
        )
        return 0

    if args.command == "report":
        df = load_table(args.input)
        res = clean_dataframe(df)
        out = build_report(
            res.cleaned_df,
            args.output,
            group_col=args.group_col,
            amount_col=args.amount_col,
            invalid_df=res.invalid_df,
            report_title=args.title,
        )
        print(f"Report generated -> {out} ({len(res.cleaned_df)} rows, {len(res.invalid_df)} invalid)")
        return 0

    if args.command == "split":
        df = load_table(args.input)
        res = clean_dataframe(df)
        out_dir = Path(args.output_dir)
        out_dir.mkdir(parents=True, exist_ok=True)
        tpl = Path(args.template) if args.template else create_statement_template(out_dir / "_default_template.xlsx")
        files = split_by_template(
            res.cleaned_df,
            tpl,
            out_dir,
            group_col=args.group_col,
            filename_prefix=args.prefix,
        )
        print(f"Generated {len(files)} files in {out_dir}")
        return 0

    if args.command == "pdf":
        pdf_res = extract_pdf_tables(
            args.input,
            output_excel=args.output,
            merge_same_headers=not args.no_merge_headers,
        )
        for w in pdf_res.warnings:
            print(f"[WARNING] {w}")
        total_rows = sum(len(t) for t in pdf_res.tables)
        print(
            f"Extracted {len(pdf_res.tables)} table(s) ({total_rows} rows) "
            f"from {pdf_res.page_count} page(s) -> {args.output}"
        )
        return 0

    if args.command == "demo":
        run_demo(output_dir=args.output_dir)
        return 0

    parser.error(f"Unknown command: {args.command}")
    return 2
