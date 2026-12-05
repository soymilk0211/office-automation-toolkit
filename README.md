# office-automation · 辦公自動化工具組（Python + PDF + Google Apps Script）

**繁體中文** · [English](#english)

專為中小企業行政、財務與營運團隊設計的辦公自動化工具組，解決「跨部門 Excel/CSV 欄位對不起來、全形日期電話統編雜亂、每週重做樞紐報表與客戶對帳單、文字型 PDF 表格手動抄錄」等重複性作業痛點。

> **沿用與分工說明**：本專案為獨立新開發模組；若實務上遇到「掃描圖檔型 PDF」需先進行 OCR 文字辨識，可銜接獨立專案 `colab-batch` 的批次 OCR 流程後，再交由本工具進行資料清理與報表輸出。

---

## 一鍵離線示範（全虛構資料）

不需要任何 API 金鑰、也不會發送外部網路請求，直接以 100% 虛構的公司名稱、電話、金額與統編跑完整條流程（多檔合併 → 清理驗證 → 多工作表樞紐報表與圖表 → 套範本分拆對帳單 → 文字型 PDF 表格擷取）：

```bash
python3 -m office_tools.demo
```

實際終端機輸出（完整紀錄見 [docs/demo-output.txt](docs/demo-output.txt)，示範中所有公司、電話、日期與統編皆為虛構）：

```text
=== office-automation Offline Demo (100% Fictional Data) ===
[1] Merge: combined 3 files (sales_north.xlsx, sales_central.xlsx, sales_south.csv) -> 8 rows
[2] Clean & Validate: 8 -> 7 unique rows (duplicates removed=1, invalid_dates=1, invalid_phones=1, invalid_tax_ids=2)
    - Issue flagged: 晨風工作室(虛構) | 2026/02/30 | 日期格式無效；電話格式無效；統編檢核失敗
    - Issue flagged: 青林文創(虛構) | 2026-02-10 | 統編檢核失敗
[3] Excel Report: generated sales_report.xlsx (sheets: 摘要總覽, 清理後明細, 異常資料; includes SUM formulas, conditional formatting, BarChart)
    - 海灣物流(虛構): 2 txns, total=165,000.00 TWD
    - 青林文創(虛構): 2 txns, total=109,000.00 TWD
    - 星海貿易(虛構): 2 txns, total=49,000.00 TWD
    - 晨風工作室(虛構): 1 txns, total=15,000.00 TWD
[4] Template Split: generated 4 customer statements -> statement_星海貿易(虛構).xlsx, statement_晨風工作室(虛構).xlsx, statement_海灣物流(虛構).xlsx, statement_青林文創(虛構).xlsx
[5] PDF Table Extraction: extracted 1 table(s), 3 rows from fictional_invoices.pdf -> pdf_tables.xlsx
    - INV-2026-001 | 2026-01-05 | StarSea Trading (Fictional) | Amount=12,500
    - INV-2026-002 | 2026-01-12 | GreenWood Studio (Fictional) | Amount=85,000
    - INV-2026-003 | 2026-01-18 | Bay Logistics (Fictional) | Amount=120,000
=== Demo complete (0 external network requests made) ===
```

---

## 功能

- **多檔合併與欄位對齊（`office_tools.merger`）**
  - 支援同時讀取多個 `.xlsx` 與 `.csv`（自動嘗試 `utf-8-sig`、`utf-8`、`cp950`、`big5`），讀取時強制字串型別以保留電話與統編前導零。
  - 內建常見中文/英文欄位別名對照表（如 `日期 / 訂單日期 / date`、`統一編號 / 稅號 / tax_id`），並支援透過 `--map custom.json` 載入自訂對應表。
  - 可選擇附加 `_source_file` 來源檔名欄位以便稽核追蹤。
- **資料清理與驗證（`office_tools.cleaner`）**
  - 全形轉半形（`NFKC` + 全形空白 `\u3000`）與前後／多餘空白清理。
  - 多格式日期解析：支援 `YYYY/M/D`、`YYYY-MM-DD`、`YYYY.MM.DD`、`YYYYMMDD`、民國年（`115/01/12`、`民國115年2月3日`、`1150112`）統一轉為 ISO `YYYY-MM-DD`，並標記無效曆法日期（如 `2026/02/30`）。
  - 金額字串清理（移除 `NT$`、逗點、全形數字與空白）轉為數值。
  - 台灣電話格式驗證與標準化（手機 `09xx-xxx-xxx`、`+886` 轉換、市話 `02-xxxx-xxxx`）。
  - 台灣統一編號（8 碼）檢核：實作財政部 2023 年 4 月更新之新制檢查邏輯（權數 `[1, 2, 1, 2, 1, 2, 4, 1]`、除以 5 整除規則，並處理第 7 碼為 `7` 的特例）。
  - 重複列偵測與移除，輸出清理後資料、重複列、異常清單與統計摘要。
- **樞紐彙總與格式化 Excel 報表（`office_tools.reporter`）**
  - 產生三工作表 `.xlsx` 報表：`摘要總覽`、`清理後明細`、`異常資料`。
  - 包含 Excel 原生公式合計列（`=SUM(...)`、`=AVERAGE(...)`、`=MAX(...)`）、凍結窗格、自動篩選、中英文感知欄寬自動調整、千分位與日期格式。
  - 內建條件格式（金額色階與高金額標示）與 `openpyxl` 長條圖（`BarChart`）。
- **套用 Excel 範本批次產生多份檔案（`office_tools.splitter`）**
  - 讀取含 `{{customer}}`、`{{statement_date}}`、`{{total_amount}}` 與 `{{items_table}}` 標記的 `.xlsx` 範本，依分組欄位批次產出每位客戶專屬對帳單（保留原範本樣式並附加 `=SUM(...)` 合計列）。
- **文字型 PDF 表格擷取（`office_tools.pdf_extractor`）**
  - 使用 `pdfplumber` 擷取文字型 PDF 的表格並輸出成格式化 Excel，支援自動合併跨頁相同表頭。
  - 偵測到無文字層（掃描檔 PDF）時回傳明確警告，提示需先進行 OCR（可銜接 `colab-batch`）。
- **Google Apps Script 辦公腳本集（`gas/`）**
  - 5 支獨立 `.gs` 範本：表單送出自動寄確認信（`MailApp`）、Sheets 每日彙總寄報表、依清單批次產 Google Docs/PDF、`onEdit` 自動加時間戳、試算表自訂選單。
  - 每支腳本皆附完整繁中說明（貼上步驟、觸發器設定、權限授權與官方配額文件來源），詳見 [gas/README.md](gas/README.md)。

---

## 專案結構

```text
office-automation/
├── office_tools/
│   ├── __init__.py
│   ├── __main__.py        # 支援 python -m office_tools
│   ├── merger.py          # 多檔 Excel/CSV 合併與欄位對應表
│   ├── cleaner.py         # 全形半形、空白、日期、金額、電話、統編驗證與去重
│   ├── reporter.py        # 多工作表樞紐報表、合計公式、條件格式與圖表
│   ├── splitter.py        # Excel 範本套表分拆（如客戶對帳單）
│   ├── pdf_extractor.py   # pdfplumber 文字型 PDF 表格擷取
│   ├── cli.py             # argparse 命令列介面
│   └── demo.py            # 一鍵離線全虛構資料示範
├── gas/                   # 5 支 Google Apps Script (.gs) 與中文使用指南
├── tests/
│   ├── fixtures/          # 虛構髒資料 CSV 與自訂欄位對應表 JSON
│   ├── conftest.py        # 測試用 Excel 與 reportlab PDF fixture
│   └── test_*.py          # pytest 單元與整合測試（含 GAS node --check）
├── docs/demo-output.txt   # 實際 demo 終端機輸出
├── pytest.ini
├── requirements.txt
├── requirements-dev.txt
├── .env.example
└── LICENSE
```

---

## 安裝、執行與測試

### 1. 本機安裝與測試（零外部網路依賴）

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements-dev.txt
.venv/bin/pytest -q
```

### 2. CLI 使用範例

```bash
# 1) 合併多個欄位名稱不一致的 Excel / CSV
.venv/bin/python -m office_tools merge sales_a.xlsx sales_b.xlsx sales_c.csv -o out/merged.xlsx

# 2) 資料清理、格式驗證與去重（異常列另存）
.venv/bin/python -m office_tools clean out/merged.xlsx -o out/cleaned.xlsx --invalid-out out/invalid.xlsx

# 3) 產生多工作表樞紐報表（含合計公式、條件格式、圖表）
.venv/bin/python -m office_tools report out/cleaned.xlsx -o out/report.xlsx

# 4) 依客戶分組套用 Excel 範本產生對帳單（未指定 --template 會自動產生預設範本）
.venv/bin/python -m office_tools split out/cleaned.xlsx -o out/statements/

# 5) 擷取文字型 PDF 表格輸出 Excel
.venv/bin/python -m office_tools pdf invoice.pdf -o out/pdf_tables.xlsx

# 6) 一鍵離線假資料示範
.venv/bin/python -m office_tools demo
```

---

## 部署與使用注意

- **Python 批次排程**：本工具為純本機 CLI／Python 套件，不需要資料庫或常駐伺服器，可直接以 `cron`（Linux/macOS）或 Windows 工作排程器定期執行。
- **Google Apps Script 部署**：開啟目標 Google 試算表 →「擴充功能」→「Apps Script」，將 `gas/*.gs` 貼入並修改 `*_CONFIG` 參數，再依各檔案頂部註解設定觸發器與完成 Google 權限授權。請勿將真實信箱或檔案 ID 直接提交至公開版本庫。
- **成本與配額**：
  - Python 工具於本機執行，零 API 費用。
  - Google Apps Script 免費使用但受每日寄信次數、單次 6 分鐘執行時間與觸發器每日總時數限制（詳見下方官方文件）。

---

## 限制與未驗證項目

- **測試資料為自建虛構樣本**：所有 `pytest` 測試皆為本專案自行撰寫並使用合成髒資料（含 `reportlab` 產生的標準格線 PDF），面對實務上複雜的合併儲存格或無格線 PDF，可能需要針對個案調整 `pdfplumber` 的 `table_settings`。
- **掃描檔 PDF 無法直接擷取**：`pdfplumber` 僅適用於內含文字層的文字型 PDF；掃描影像型 PDF 必須先經過 OCR（可銜接 `colab-batch` 專案）才能擷取表格。
- **Google Apps Script 未實機驗證**：`gas/` 內 5 支 `.gs` 腳本僅於本機複製為 `.js` 並通過 `node --check` 靜態語法檢查，**尚未在真實 Google Workspace / Gmail 帳號實測**，正式上線前請務必以測試表單與測試試算表驗證（標記：**未查證，上線前請核對**）。
- **統編與電話規則**：統一編號檢核採「除以 5 整除」新制（依二手資料實作，未取得官方公告原文）；市話與手機驗證為台灣常見格式，不含國際電話或分機號碼，若有特殊格式需求請於上線前依實際資料調整（標記：**未查證，上線前請核對**）。

---

## 第三方文件來源

- pandas 官方文件：https://pandas.pydata.org/docs/
- openpyxl 官方文件：https://openpyxl.readthedocs.io/
- pdfplumber GitHub 與文件：https://github.com/jsvine/pdfplumber
- Google Apps Script 配額限制：https://developers.google.com/apps-script/guides/services/quotas
- Google Apps Script 觸發器指南：https://developers.google.com/apps-script/guides/triggers
- Google Apps Script MailApp 文件：https://developers.google.com/apps-script/reference/mail/mail-app
- 統編檢查邏輯（除數 10 改 5，二手技術文章，查詢日期 2026-12-06；未找到財政部原始公告，**正式文號與生效日請上線前核對**）：https://hackmd.io/@CynthiaChuang/Check-Tax-ID-Number

---

## 授權

MIT License — 見 [LICENSE](LICENSE)。

---

## English

**office-automation** is a practical toolkit for small-business operations, finance, and admin teams that eliminates repetitive manual work—merging spreadsheets with mismatched headers, cleaning messy full-width/ROC-date/phone/tax-ID data, generating formatted Excel pivot reports with charts, splitting per-customer statements from templates, and extracting tables from text-based PDFs.

> **Modularity Note**: Built as a standalone repository. If you need to process **scanned (image-only) PDFs**, run OCR first using the companion `colab-batch` workflow before feeding the extracted data into this toolkit.

### One-Command Offline Demo (100% Fictional Data)

Zero API keys, zero external network requests. Run the full end-to-end pipeline on 100% fictional business data:

```bash
python3 -m office_tools.demo
```

Full recorded output is available in [docs/demo-output.txt](docs/demo-output.txt).

### Features

- **Heterogeneous Spreadsheet Merger (`office_tools.merger`)**: Combines multiple `.xlsx` and `.csv` files (`utf-8-sig` / `utf-8` / `cp950` / `big5`) using a configurable column-alias mapping table while preserving leading zeros.
- **Data Cleaner & Validator (`office_tools.cleaner`)**: Full-width to half-width normalization, whitespace cleanup, multi-format date parsing (ISO, slash, dot, compact, and Taiwan ROC calendar years), currency string parsing, Taiwan mobile/landline validation & formatting, Taiwan 8-digit Business Tax ID checksum validation (divisor-5 rule, based on secondary sources), and duplicate removal.
- **Formatted Multi-Sheet Excel Report (`office_tools.reporter`)**: Outputs a 3-sheet workbook (`摘要總覽`, `清理後明細`, `異常資料`) featuring a customer pivot summary, native Excel `=SUM()`/`=AVERAGE()`/`=MAX()` formulas, CJK-aware auto column widths, frozen headers, auto-filter, conditional formatting, and an embedded `BarChart`.
- **Template-Based Statement Splitter (`office_tools.splitter`)**: Populates an `.xlsx` template (`{{customer}}`, `{{statement_date}}`, `{{total_amount}}`, `{{items_table}}`) to generate one formatted statement file per group with preserved styling and totals formulas.
- **Text PDF Table Extractor (`office_tools.pdf_extractor`)**: Extracts tables from text-based PDFs into formatted Excel via `pdfplumber`, merges matching headers across pages, and warns when a PDF has no text layer (scanned PDF).
- **Google Apps Script Templates (`gas/`)**: 5 ready-to-paste `.gs` scripts (form submission confirmation email, daily Sheet summary email, batch Docs/PDF generator, `onEdit` auto-timestamp, custom Sheets menu), each documented with setup steps, triggers, OAuth scopes, and official quota links.

### Installation & Running Tests

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements-dev.txt
.venv/bin/pytest -q
```

### CLI Usage

```bash
.venv/bin/python -m office_tools merge file1.xlsx file2.csv -o out/merged.xlsx
.venv/bin/python -m office_tools clean out/merged.xlsx -o out/cleaned.xlsx --invalid-out out/invalid.xlsx
.venv/bin/python -m office_tools report out/cleaned.xlsx -o out/report.xlsx
.venv/bin/python -m office_tools split out/cleaned.xlsx -o out/statements/
.venv/bin/python -m office_tools pdf invoice.pdf -o out/pdf_tables.xlsx
.venv/bin/python -m office_tools demo
```

### Deployment Notes

- **Python CLI**: Runs locally with no database or server required; schedule via `cron` or Windows Task Scheduler.
- **Google Apps Script**: Open your target Google Sheet → **Extensions → Apps Script**, paste the desired `gas/*.gs` file(s), update the `*_CONFIG` constants, and configure triggers per the header comments.

### Limitations & Unverified Areas

- **Synthetic test fixtures**: All pytest tests are self-written using fictional dirty spreadsheets and `reportlab`-generated gridded PDFs; borderless or complex merged-cell real-world PDFs may require tuning `pdfplumber` `table_settings`.
- **Scanned PDFs**: `pdfplumber` requires embedded text; scanned PDFs need OCR first (e.g., via `colab-batch`).
- **Google Apps Script not live-tested**: All 5 `.gs` files were syntax-checked locally via `node --check` (copied to `.js`), but have **not** been executed inside a live Google Workspace account. Verify triggers, permissions, and current Google Apps Script quotas before production use.
- **Taiwan-specific validation rules**: Tax ID validation uses the divisor-5 rule, implemented from a secondary source (no official notice was found; verify before production); phone validation targets standard Taiwan mobile/landline formats (excluding extensions).

### License

MIT License — see [LICENSE](LICENSE).
