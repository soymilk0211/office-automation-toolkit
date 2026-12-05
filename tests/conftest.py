"""Shared pytest fixtures for office-automation tests."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
import pytest
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.platypus import PageBreak, SimpleDocTemplate, Table, TableStyle

FIXTURES_DIR = Path(__file__).parent / "fixtures"


@pytest.fixture(scope="session")
def fixtures_dir() -> Path:
    return FIXTURES_DIR


@pytest.fixture()
def messy_spreadsheets(tmp_path: Path) -> list[Path]:
    """Build two dirty Excel files + copy of dirty CSV fixture with inconsistent column names."""
    file_a = tmp_path / "sales_a.xlsx"
    pd.DataFrame(
        [
            {
                "日期": "2026/1/5",
                "客戶名稱": "　星海貿易（虛構） ",
                "品項": "雲端月費",
                "金額": "NT$ １２,５００.00",
                "電話": "0912-345-678",
                "統一編號": "04595257",
            },
            {
                "日期": "115/01/12",
                "客戶名稱": "青林文創（虛構）",
                "品項": "報表建置",
                "金額": " 85,000 ",
                "電話": "(02)2345-6789",
                "統一編號": "24536806",
            },
        ]
    ).to_excel(file_a, index=False, engine="openpyxl")

    file_b = tmp_path / "sales_b.xlsx"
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
                "訂單日期": "2026/02/30",
                "客戶": "晨風工作室（虛構）",
                "商品名稱": "臨時維護",
                "總金額": "15,000",
                "聯絡電話": "0912-34",
                "稅號": "1234567",
            },
        ]
    ).to_excel(file_b, index=False, engine="openpyxl")

    file_c = FIXTURES_DIR / "messy_sales_c.csv"
    return [file_a, file_b, file_c]


@pytest.fixture()
def sample_table_pdf(tmp_path: Path) -> Path:
    """Generate a 2-page text-based PDF containing invoice tables using reportlab."""
    pdf_path = tmp_path / "sample_invoices.pdf"
    doc = SimpleDocTemplate(str(pdf_path), pagesize=A4)

    table_style = TableStyle(
        [
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("ALIGN", (3, 1), (3, -1), "RIGHT"),
        ]
    )

    page1_data = [
        ["InvoiceNo", "Date", "Customer", "Amount"],
        ["INV-001", "2026-01-05", "StarSea (Fictional)", "12,500"],
        ["INV-002", "2026-01-12", "GreenWood (Fictional)", "85,000"],
    ]
    page2_data = [
        ["InvoiceNo", "Date", "Customer", "Amount"],
        ["INV-003", "2026-01-18", "BayLogistics (Fictional)", "120,000"],
    ]

    t1 = Table(page1_data, colWidths=[90, 80, 180, 80])
    t1.setStyle(table_style)
    t2 = Table(page2_data, colWidths=[90, 80, 180, 80])
    t2.setStyle(table_style)

    doc.build([t1, PageBreak(), t2])
    return pdf_path


@pytest.fixture()
def blank_pdf(tmp_path: Path) -> Path:
    """Generate a text-less PDF to simulate a scanned PDF needing OCR."""
    from reportlab.pdfgen import canvas

    pdf_path = tmp_path / "scanned_like_blank.pdf"
    c = canvas.Canvas(str(pdf_path), pagesize=A4)
    c.rect(50, 700, 200, 50)
    c.showPage()
    c.save()
    return pdf_path
