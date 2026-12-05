/**
 * ============================================================================
 * 4. onEdit 自動加時間戳 (Simple Trigger)
 * ============================================================================
 *
 * 【功能說明】
 * 當使用者在指定工作表的監控欄位輸入或修改內容時，自動於同一列的指定欄位
 * 填入更新時間戳記；若該儲存格被清空，可選擇一併清除時間戳。
 *
 * 【如何貼上】
 * 1. 開啟目標 Google 試算表 →「擴充功能」→「Apps Script」。
 * 2. 貼入本腳本並依需求調整 TIMESTAMP_CONFIG，按下儲存即可生效。
 *
 * 【觸發器設定】
 * 本腳本使用內建簡易觸發器 `onEdit(e)`，**不需要**額外手動新增觸發器。
 * 只要函式名稱維持 `onEdit`，編輯試算表時就會自動觸發。
 *
 * 【權限授權】
 * 簡易觸發器僅存取目前試算表且不需額外授權畫面；
 * 但也因此**無法**在 `onEdit` 內呼叫需要授權的服務（例如寄信 MailApp）。
 * 若需寄信，請改為設定「可安裝觸發器（編輯時）」。
 *
 * 【配額限制與官方來源】
 * - 簡易觸發器單次執行上限為 30 秒，建議避免在 onEdit 內掃描整張大表。
 * - 簡易觸發器官方文件：
 *   https://developers.google.com/apps-script/guides/triggers
 * - 配額官方文件：
 *   https://developers.google.com/apps-script/guides/services/quotas
 *
 * 【注意】本腳本無法於本機實跑，僅通過 Node.js 語法檢查，上線前請於試算表實測。
 */

const TIMESTAMP_CONFIG = {
  // 要啟用自動時間戳的工作表名稱（留空陣列 [] 代表所有工作表皆啟用）
  targetSheets: ['訂單明細', '任務追蹤'],
  // 監控的欄位編號（1=A欄, 2=B欄, 3=C欄...）
  watchColumns: [2, 3],
  // 寫入時間戳的目標欄位編號（例如 6=F欄）
  timestampColumn: 6,
  // 標題列數（不觸發時間戳）
  headerRows: 1,
  // 是否覆蓋已存在的時間戳（false = 僅記錄首次建立時間；true = 每次修改都更新）
  overwriteExisting: true,
  // 時間顯示格式
  dateFormat: 'yyyy-MM-dd HH:mm:ss',
  timezone: 'Asia/Taipei',
};

/**
 * 簡易觸發器：儲存格被編輯時自動執行。
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
 */
function onEdit(e) {
  if (!e || !e.range) {
    return;
  }

  const range = e.range;
  const sheet = range.getSheet();
  const sheetName = sheet.getName();

  if (
    TIMESTAMP_CONFIG.targetSheets.length > 0 &&
    TIMESTAMP_CONFIG.targetSheets.indexOf(sheetName) === -1
  ) {
    return;
  }

  const startRow = range.getRow();
  const numRows = range.getNumRows();
  const editedCol = range.getColumn();

  // 忽略標題列與非監控欄位
  if (startRow <= TIMESTAMP_CONFIG.headerRows) {
    return;
  }
  if (TIMESTAMP_CONFIG.watchColumns.indexOf(editedCol) === -1) {
    return;
  }

  const nowStr = Utilities.formatDate(
    new Date(),
    TIMESTAMP_CONFIG.timezone,
    TIMESTAMP_CONFIG.dateFormat
  );

  // 支援單格編輯與多列貼上
  for (let offset = 0; offset < numRows; offset++) {
    const rowIdx = startRow + offset;
    const watchedValue = sheet.getRange(rowIdx, editedCol).getValue();
    const tsCell = sheet.getRange(rowIdx, TIMESTAMP_CONFIG.timestampColumn);

    if (watchedValue === '' || watchedValue === null) {
      if (TIMESTAMP_CONFIG.overwriteExisting) {
        tsCell.clearContent();
      }
      continue;
    }

    if (TIMESTAMP_CONFIG.overwriteExisting || tsCell.getValue() === '') {
      tsCell.setValue(nowStr);
    }
  }
}
