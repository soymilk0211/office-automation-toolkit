# Google Apps Script（GAS）辦公自動化腳本集

本資料夾提供 5 支實務常用的 Google Apps Script（`.gs`）範本，皆為 V8 執行環境語法。

> **重要提醒**：Google Apps Script 依賴 Google Workspace 雲端環境（`SpreadsheetApp`、`MailApp`、`DocumentApp`、`DriveApp`），**無法於本機實際執行**。本專案已使用 `node --check` 進行靜態語法檢查，但**尚未於真實 Google 帳號進行端對端實測**，正式上線前請務必先以測試試算表驗證。

## 腳本清單

| 檔案 | 功能 | 觸發器類型 | 主要權限 |
| :--- | :--- | :--- | :--- |
| [form_confirmation_email.gs](form_confirmation_email.gs) | 表單送出自動寄確認信（`MailApp`） | 可安裝觸發器（提交表單時） | Sheets、MailApp |
| [daily_sheet_report.gs](daily_sheet_report.gs) | Google Sheets 每日彙總寄 HTML 報表 | 時間驅動觸發器（日計時器） | Sheets、MailApp |
| [batch_docs_pdf.gs](batch_docs_pdf.gs) | 依清單套 Google Docs 範本批次產 PDF 並回寫連結 | 手動 / 自訂選單 | Sheets、Docs、Drive |
| [on_edit_timestamp.gs](on_edit_timestamp.gs) | 編輯指定欄位自動加時間戳 | 簡易觸發器 `onEdit(e)`（免設定） | 目前試算表 |
| [custom_menu.gs](custom_menu.gs) | 開啟試算表建立「辦公自動化」自訂選單 | 簡易觸發器 `onOpen()`（免設定） | 目前試算表（執行項目時授權） |

## 貼上與設定步驟（通用）

1. 開啟目標 Google 試算表 → 上方選單點選「**擴充功能**」→「**Apps Script**」。
2. 在編輯器左側「檔案」旁按 `+` 新增指令碼，將對應 `.gs` 檔案內容完整貼上。
3. 依各檔案開頭的 `*_CONFIG` 區段修改工作表名稱、欄位名稱、收件人或檔案 ID。
4. 按 `Ctrl+S`（或 `Cmd+S`）儲存；若需要觸發器，點左側「**觸發條件（鬧鐘圖示）**」依各檔案頂部註解新增。
5. 首次執行會彈出 Google 授權視窗，確認權限範圍後允許即可。

## 配額限制與官方文件來源

上線前請依帳號類型（個人免費 Gmail vs. Google Workspace 付費方案）核對最新配額：

- **Apps Script 服務配額（寄信次數、單次執行 6 分鐘上限、觸發器每日總執行時間等）**：
  https://developers.google.com/apps-script/guides/services/quotas
- **簡易與可安裝觸發器（Triggers）**：
  https://developers.google.com/apps-script/guides/triggers
- **自訂選單（Custom Menus）**：
  https://developers.google.com/apps-script/guides/menus
- **MailApp 參考文件**：
  https://developers.google.com/apps-script/reference/mail/mail-app
- **SpreadsheetApp 參考文件**：
  https://developers.google.com/apps-script/reference/spreadsheet/spreadsheet-app
- **DocumentApp 參考文件**：
  https://developers.google.com/apps-script/reference/document/document-app
- **DriveApp 參考文件**：
  https://developers.google.com/apps-script/reference/drive/drive-app
