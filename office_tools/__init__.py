"""Office Automation Toolkit (office_tools).

Reusable Python utilities for merging heterogeneous spreadsheets, cleaning
messy business data, generating formatted Excel pivot reports with charts,
splitting template-based statements, and extracting tables from text PDFs.
"""

from office_tools.cleaner import (
    CleanResult,
    clean_amount,
    clean_dataframe,
    clean_whitespace,
    normalize_phone,
    parse_date,
    to_halfwidth,
    validate_phone,
    validate_taiwan_tax_id,
)
from office_tools.merger import DEFAULT_COLUMN_MAP, load_table, merge_files
from office_tools.pdf_extractor import PdfExtractionResult, extract_pdf_tables
from office_tools.reporter import build_report
from office_tools.splitter import create_statement_template, split_by_template

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "DEFAULT_COLUMN_MAP",
    "CleanResult",
    "PdfExtractionResult",
    "build_report",
    "clean_amount",
    "clean_dataframe",
    "clean_whitespace",
    "create_statement_template",
    "extract_pdf_tables",
    "load_table",
    "merge_files",
    "normalize_phone",
    "parse_date",
    "split_by_template",
    "to_halfwidth",
    "validate_phone",
    "validate_taiwan_tax_id",
]
