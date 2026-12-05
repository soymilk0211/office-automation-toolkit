/**
 * ============================================================================
 * 5. Google Sheets 自訂選單 (onOpen + SpreadsheetApp.getUi)
 * ============================================================================
 *
 * 【功能說明】
 * 開啟 Google 試算表時，於上方工具列自動新增「辦公自動化」選單，
 * 讓非技術人員一鍵執行報表寄送、批次產出 PDF、清除空白列等常用動作。
 *
 * 【如何貼上】
 * 1. 開啟 Google 試算表 →「擴充功能」→「Apps Script」。
 * 2. 貼入本腳本，儲存後**重新整理試算表分頁**，約 3~5 秒後上方工具列會出現「辦公自動化」。
 * 3. 若需串接本資料夾其他腳本（如 `sendDailySummaryReport`、`batchGenerateDocsAndPdf`），
 *    請將對應 `.gs` 檔一併加入同一個 Apps Script 專案中。
 *
 * 【觸發器設定】
 * 本腳本使用內建簡易觸發器 `onOpen(e)`，**不需要**手動設定觸發器。
 *
 * 【權限授權】
 * `onOpen` 建立選單本身不需額外授權；當使用者實際點擊選單項目執行功能時，
 * 系統才會跳出對應的權限授權視窗。
 *
 * 【配額限制與官方來源】
 * - 簡易觸發器 `onOpen` 執行上限 30 秒。
 * - Custom Menus 官方文件：
 *   https://developers.google.com/apps-script/guides/menus
 * - 配額官方文件：
 *   https://developers.google.com/apps-script/guides/services/quotas
 *
 * 【注意】本腳本無法於本機實跑，僅通過 Node.js 語法檢查，上線前請於試算表實測。
 */

/**
 * 開啟試算表時自動建立自訂選單。
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('辦公自動化')
    .addItem('立即寄送今日彙總報表', 'menuRunDailyReport_')
    .addItem('依清單批次產生 PDF', 'menuRunBatchPdf_')
    .addSeparator()
    .addItem('整理目前工作表（去前後空白）', 'trimActiveSheetWhitespace')
    .addItem('查詢今日剩餘寄信配額', 'showRemainingMailQuota')
    .addToUi();
}

/**
 * 選單動作：呼叫每日報表函式（需同時載入 daily_sheet_report.gs）。
 */
function menuRunDailyReport_() {
  const ui = SpreadsheetApp.getUi();
  if (typeof sendDailySummaryReport !== 'function') {
    ui.alert('尚未載入 daily_sheet_report.gs，請先將該腳本加入本專案。');
    return;
  }
  sendDailySummaryReport();
  ui.alert('彙總報表已寄出。');
}

/**
 * 選單動作：呼叫批次產 PDF 函式（需同時載入 batch_docs_pdf.gs）。
 */
function menuRunBatchPdf_() {
  const ui = SpreadsheetApp.getUi();
  if (typeof batchGenerateDocsAndPdf !== 'function') {
    ui.alert('尚未載入 batch_docs_pdf.gs，請先將該腳本加入本專案。');
    return;
  }
  const resp = ui.alert(
    '批次產生 PDF',
    '確定要依清單產生尚未建立的 PDF 嗎？',
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) {
    return;
  }
  batchGenerateDocsAndPdf();
  ui.alert('批次產生完成（請檢查試算表中的 PDF 連結欄）。');
}

/**
 * 選單動作：去除目前工作表所有文字儲存格的前後空白（不動公式）。
 */
function trimActiveSheetWhitespace() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const range = sheet.getDataRange();
  const formulas = range.getFormulas();
  const values = range.getValues();
  let changed = 0;

  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      if (formulas[r][c]) {
        continue; // 保留公式不覆寫
      }
      if (typeof values[r][c] === 'string') {
        const trimmed = values[r][c].trim();
        if (trimmed !== values[r][c]) {
          values[r][c] = trimmed;
          changed += 1;
        }
      }
    }
  }

  if (changed > 0) {
    range.setValues(values);
  }
  SpreadsheetApp.getUi().alert('整理完成，共清理 ' + changed + ' 個儲存格的前後空白。');
}

/**
 * 選單動作：顯示目前帳號今日剩餘的 MailApp 寄信額度。
 */
function showRemainingMailQuota() {
  const quota = MailApp.getRemainingDailyQuota();
  SpreadsheetApp.getUi().alert('今日剩餘 MailApp 寄信額度：' + quota + ' 封');
}
