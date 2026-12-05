"""Static syntax and documentation checks for Google Apps Script (.gs) files."""

from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

import pytest

GAS_DIR = Path(__file__).resolve().parent.parent / "gas"
EXPECTED_GS_FILES = [
    "form_confirmation_email.gs",
    "daily_sheet_report.gs",
    "batch_docs_pdf.gs",
    "on_edit_timestamp.gs",
    "custom_menu.gs",
]


@pytest.mark.parametrize("filename", EXPECTED_GS_FILES)
def test_gas_script_exists_and_has_zh_docs(filename: str) -> None:
    gs_path = GAS_DIR / filename
    assert gs_path.exists(), f"Missing GAS script: {gs_path}"
    content = gs_path.read_text(encoding="utf-8")

    # Verify required Traditional Chinese guidance sections & official quota URL
    assert "【如何貼上】" in content
    assert "【觸發器設定" in content
    assert "【權限授權】" in content
    assert "【配額限制" in content
    assert "https://developers.google.com/apps-script/guides/services/quotas" in content


@pytest.mark.parametrize("filename", EXPECTED_GS_FILES)
def test_gas_script_node_syntax_check(filename: str, tmp_path: Path) -> None:
    node_bin = shutil.which("node")
    if not node_bin:
        pytest.skip("Node.js not installed; skipping `node --check` on GAS scripts.")

    gs_path = GAS_DIR / filename
    js_copy = tmp_path / gs_path.with_suffix(".js").name
    js_copy.write_text(gs_path.read_text(encoding="utf-8"), encoding="utf-8")

    proc = subprocess.run(
        [node_bin, "--check", str(js_copy)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, f"Syntax error in {filename}: {proc.stderr}"
