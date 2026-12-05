"""One-command offline demo using 100% fictional business data.

Run:
    python -m office_tools.demo
"""

from __future__ import annotations

import tempfile
from pathlib import Path

import pandas as pd

from office_tools.cleaner import clean_dataframe
from office_tools.merger import merge_files
from office_tools.pdf_extractor import extract_pdf_tables
from office_tools.reporter import build_report
from office_tools.splitter import create_statement_template, split_by_template


def _build_fictional_inputs(work_dir: Path) -> list[Path]:
    """Create three intentionally messy fictional sales files (2 xlsx + 1 csv)."""
    # All company names, phones, amounts, and tax IDs below are 100% fictional.
    # Valid checksum tax IDs (divisor 5 rule): 04595257, 24536806, 53212539
    # Invalid tax IDs: 1234567 (7 digits), 9988776A (contains letter)
    file_a = work_dir / "sales_north.xlsx"
    pd.DataFrame(
        [
            {
                "日期": "2026/1/5",
                "客戶名稱": "　星海貿易（虛構） ",
                "品項": "雲端帳務月費",
                "金額": "NT$ １２,５００.00",
                "電話": "0912-345-678",
                "統一編號": "04595257",
            },
            {
                "日期": "115/01/12",
                "客戶名稱": "青林文創（虛構）",
                "品項": "報表自動化建置",
                "金額": " 85,000 ",
                "電話": "(02)2345-6789",
                "統一編號": "24536806",
            },
            {
                "日期": "115/01/12",
                "客戶名稱": "  青林文創（虛構）",
                "品項": "報表自動化建置",
                "金額": "85,000.00",
                "電話": "02-23456789",
                "統一編號": "24536806",
            },
        ]
    ).to_excel(file_a, index=False, engine="openpyxl")

    file_b = work_dir / "sales_central.xlsx"
    pd.DataFrame(
        [
            {
                "訂單日期": "2026-01-18",
                "客戶": "海灣物流（虛構）",
                "商品名稱": "資料清理顧問費",
                "總金額": "120,000",
                "聯絡電話": "+886-922-111-222",
                "稅號": "53212539",
            },
            {
                "訂單日期": "2026.01.25",
                "客戶": "星海貿易（虛構）",
                "商品名稱": "PDF 轉檔腳本",
                "總金額": "36,500",
                "聯絡電話": "0912345678",
                "稅號": "04595257",
            },
            {
                "訂單日期": "2026/02/30",  # invalid calendar date
                "客戶": "晨風工作室（虛構）",
                "商品名稱": "臨時維護",
                "總金額": "15,000",
                "聯絡電話": "0912-34",  # invalid short phone
                "稅號": "1234567",  # invalid 7-digit tax id
            },
        ]
    ).to_excel(file_b, index=False, engine="openpyxl")

    file_c = work_dir / "sales_south.csv"
    pd.DataFrame(
        [
            {
                "date": "民國115年2月3日",
                "customer": "海灣物流（虛構）",
                "item": "對帳單批次工具",
                "amount": "４５,０００",
                "phone": "0922-111-222",
                "tax_id": "53212539",
            },
            {
                "date": "2026-02-10",
                "customer": "青林文創（虛構）",
                "item": "年度維護費",
                "amount": "24,000",
                "phone": "0223456789",
                "tax_id": "9988776A",  # invalid non-numeric tax id
            },
        ]
    ).to_csv(file_c, index=False, encoding="utf-8-sig")

    return [file_a, file_b, file_c]


def _maybe_create_sample_pdf(pdf_path: Path) -> bool:
    """Create a text-based PDF with a fictional invoice table if reportlab is installed."""
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
    except ImportError:
        return False

    doc = SimpleDocTemplate(str(pdf_path), pagesize=A4)
    data = [
        ["InvoiceNo", "Date", "Customer", "Item", "Amount"],
        ["INV-2026-001", "2026-01-05", "StarSea Trading (Fictional)", "Monthly Retainer", "12,500"],
        ["INV-2026-002", "2026-01-12", "GreenWood Studio (Fictional)", "Report Setup", "85,000"],
        ["INV-2026-003", "2026-01-18", "Bay Logistics (Fictional)", "Data Cleanup", "120,000"],
    ]
    table = Table(data, colWidths=[95, 75, 165, 105, 65])
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("ALIGN", (4, 1), (4, -1), "RIGHT"),
            ]
        )
    )
    doc.build([table])
    return True


def run_demo(output_dir: str | Path | None = None) -> dict[str, object]:
    """Run the full offline demo pipeline and print human-readable progress."""
    if output_dir is None:
        tmp_obj = tempfile.TemporaryDirectory(prefix="office_tools_demo_")
        base_dir = Path(tmp_obj.name)
    else:
        tmp_obj = None
        base_dir = Path(output_dir)
        base_dir.mkdir(parents=True, exist_ok=True)

    try:
        inputs_dir = base_dir / "inputs"
        inputs_dir.mkdir(parents=True, exist_ok=True)
        out_dir = base_dir / "outputs"
        out_dir.mkdir(parents=True, exist_ok=True)

        print("=== office-automation Offline Demo (100% Fictional Data) ===")

        # 1. Merge heterogeneous spreadsheets
        input_files = _build_fictional_inputs(inputs_dir)
        merged_df = merge_files(input_files, output_path=out_dir / "merged.xlsx")
        print(
            f"[1] Merge: combined {len(input_files)} files "
            f"({', '.join(p.name for p in input_files)}) -> {len(merged_df)} rows"
        )

        # 2. Clean & validate
        clean_res = clean_dataframe(merged_df)
        stats = clean_res.stats
        print(
            f"[2] Clean & Validate: {stats['input_rows']} -> {stats['output_rows']} unique rows "
            f"(duplicates removed={stats['duplicates_removed']}, "
            f"invalid_dates={stats['invalid_dates']}, "
            f"invalid_phones={stats['invalid_phones']}, "
            f"invalid_tax_ids={stats['invalid_tax_ids']})"
        )
        for _, row in clean_res.invalid_df.iterrows():
            print(f"    - Issue flagged: {row['customer']} | {row['date']} | {row['validation_issues']}")

        # 3. Pivot summary report with formulas, conditional formatting & chart
        report_path = build_report(
            clean_res.cleaned_df,
            out_dir / "sales_report.xlsx",
            invalid_df=clean_res.invalid_df,
            report_title="虛構銷售樞紐彙總報表（Demo）",
        )
        pivot = (
            clean_res.cleaned_df.groupby("customer")["amount"]
            .agg(["count", "sum"])
            .sort_values("sum", ascending=False)
        )
        print(
            f"[3] Excel Report: generated {report_path.name} "
            "(sheets: 摘要總覽, 清理後明細, 異常資料; includes SUM formulas, conditional formatting, BarChart)"
        )
        for cust, row in pivot.iterrows():
            print(f"    - {cust}: {int(row['count'])} txns, total={row['sum']:,.2f} TWD")

        # 4. Template-based split (per-customer statements)
        tpl_path = create_statement_template(out_dir / "statement_template.xlsx")
        stmt_files = split_by_template(
            clean_res.cleaned_df,
            tpl_path,
            out_dir / "statements",
            statement_date="2026-02-28",
        )
        print(
            f"[4] Template Split: generated {len(stmt_files)} customer statements -> "
            f"{', '.join(p.name for p in stmt_files)}"
        )

        # 5. Text PDF table extraction
        pdf_path = inputs_dir / "fictional_invoices.pdf"
        pdf_extracted_rows = 0
        if _maybe_create_sample_pdf(pdf_path):
            pdf_res = extract_pdf_tables(pdf_path, output_excel=out_dir / "pdf_tables.xlsx")
            pdf_extracted_rows = sum(len(t) for t in pdf_res.tables)
            print(
                f"[5] PDF Table Extraction: extracted {len(pdf_res.tables)} table(s), "
                f"{pdf_extracted_rows} rows from {pdf_path.name} -> pdf_tables.xlsx"
            )
            for _, row in pdf_res.tables[0].iterrows():
                print(
                    f"    - {row['InvoiceNo']} | {row['Date']} | {row['Customer']} | Amount={row['Amount']}"
                )
        else:
            print("[5] PDF Table Extraction: skipped live PDF generation (install reportlab to generate sample PDF)")

        print("=== Demo complete (0 external network requests made) ===")

        return {
            "merged_rows": len(merged_df),
            "cleaned_rows": len(clean_res.cleaned_df),
            "duplicates_removed": stats["duplicates_removed"],
            "invalid_rows": stats["invalid_rows"],
            "statement_count": len(stmt_files),
            "pdf_extracted_rows": pdf_extracted_rows,
        }
    finally:
        if tmp_obj is not None:
            tmp_obj.cleanup()


if __name__ == "__main__":
    run_demo()
