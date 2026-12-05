/**
 * ============================================================================
 * 2. Google Sheets 每日彙總寄報表 (SpreadsheetApp + MailApp)
 * ============================================================================
 *
 * 【功能說明】
 * 定時讀取指定工作表中的交易明細，依客戶（或分類）彙總筆數與金額，
 * 組成 HTML 摘要報表並寄送給主管或營運群組。
 *
 * 【如何貼上】
 * 1. 開啟目標 Google 試算表 →「擴充功能」→「Apps Script」。
 * 2. 新增腳本檔案或貼入 Code.gs，調整下方 DAILY_REPORT_CONFIG 設定。
 * 3. 可先於編輯器上方選取 `sendDailySummaryReport` 按「執行」手動測試。
 *
 * 【觸發器設定（時間驅動）】
 * 1. 左側點選「觸發條件」→「新增觸發條件」。
 * 2. 選擇函式：`sendDailySummaryReport`
 * 3. 活動來源：`時間驅動`
 * 4. 時間型觸發條件類型：`日計時器`
 * 5. 時段：例如「上午 8 點到 9 點」
 *
 * 【權限授權】
 * - 讀取試算表內容（spreadsheets.currentonly 或 spreadsheets）
 * - 透過 MailApp 寄送電子郵件（script.send_mail）
 *
 * 【配額限制與官方來源】
 * - 單次執行時間上限：一般帳號 / Workspace 通常為 6 分鐘/次。
 * - 每日寄信上限：免費 Gmail 通常為 100 封/天；Workspace 通常為 1,500 封/天。
 * - 官方配額文件（上線前請核對最新數字）：
 *   https://developers.google.com/apps-script/guides/services/quotas
 * - 時間驅動觸發器文件：
 *   https://developers.google.com/apps-script/guides/triggers/installable#time-driven_triggers
 *
 * 【注意】本腳本無法於本機實跑，僅通過 Node.js 語法檢查，上線前請於測試試算表實測。
 */

const DAILY_REPORT_CONFIG = {
  sheetName: '訂單明細',
  // 欄位索引（從 0 開始）：例如 A=0(日期), B=1(客戶), C=2(金額)
  dateColIndex: 0,
  groupColIndex: 1,
  amountColIndex: 2,
  // 收件人清單（逗號分隔，請替換成實際信箱）
  recipients: 'manager@example.com',
  // 篩選模式：'ALL'（全部）或 'YESTERDAY'（僅彙總昨日資料）
  filterMode: 'YESTERDAY',
  timezone: 'Asia/Taipei',
};

/**
 * 彙總指定工作表並寄出 HTML 報表。
 */
function sendDailySummaryReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(DAILY_REPORT_CONFIG.sheetName);
  if (!sheet) {
    throw new Error('找不到工作表：' + DAILY_REPORT_CONFIG.sheetName);
  }

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    Logger.log('工作表無明細資料，略過寄信。');
    return;
  }

  const today = new Date();
  const yesterday = new Date(today.getTime() - 24 * 60 * 60 * 1000);
  const targetDateStr = Utilities.formatDate(yesterday, DAILY_REPORT_CONFIG.timezone, 'yyyy-MM-dd');

  /** @type {Object<string, {count: number, total: number}>} */
  const summaryMap = {};
  let grandCount = 0;
  let grandTotal = 0;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rawDate = row[DAILY_REPORT_CONFIG.dateColIndex];
    const groupName = String(row[DAILY_REPORT_CONFIG.groupColIndex] || '未分類').trim();
    const amount = Number(String(row[DAILY_REPORT_CONFIG.amountColIndex] || '0').replace(/,/g, ''));

    if (DAILY_REPORT_CONFIG.filterMode === 'YESTERDAY') {
      const rowDateStr = formatCellDate_(rawDate, DAILY_REPORT_CONFIG.timezone);
      if (rowDateStr !== targetDateStr) {
        continue;
      }
    }

    const safeAmount = isNaN(amount) ? 0 : amount;
    if (!summaryMap[groupName]) {
      summaryMap[groupName] = { count: 0, total: 0 };
    }
    summaryMap[groupName].count += 1;
    summaryMap[groupName].total += safeAmount;
    grandCount += 1;
    grandTotal += safeAmount;
  }

  const reportLabel =
    DAILY_REPORT_CONFIG.filterMode === 'YESTERDAY' ? targetDateStr : '全部期間';
  const subject = '【每日業績彙總】' + reportLabel + '（共 ' + grandCount + ' 筆）';
  const htmlBody = buildSummaryHtml_(reportLabel, summaryMap, grandCount, grandTotal);

  MailApp.sendEmail({
    to: DAILY_REPORT_CONFIG.recipients,
    subject: subject,
    body: '請使用支援 HTML 的郵件程式檢視每日彙總報表。',
    htmlBody: htmlBody,
  });

  Logger.log('已寄出每日報表至：' + DAILY_REPORT_CONFIG.recipients);
}

/**
 * 將儲存格日期轉為 yyyy-MM-dd 字串。
 * @param {*} value
 * @param {string} tz
 * @return {string}
 */
function formatCellDate_(value, tz) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  }
  const text = String(value || '').trim().replace(/\//g, '-');
  return text.slice(0, 10);
}

/**
 * 建立 HTML 摘要表格。
 * @param {string} label
 * @param {Object<string, {count: number, total: number}>} summaryMap
 * @param {number} grandCount
 * @param {number} grandTotal
 * @return {string}
 */
function buildSummaryHtml_(label, summaryMap, grandCount, grandTotal) {
  const groups = Object.keys(summaryMap).sort(function (a, b) {
    return summaryMap[b].total - summaryMap[a].total;
  });

  const rowsHtml = groups.length
    ? groups
        .map(function (name) {
          const item = summaryMap[name];
          return (
            '<tr>' +
            '<td style="border:1px solid #ddd;padding:6px 10px;">' + escapeHtml_(name) + '</td>' +
            '<td style="border:1px solid #ddd;padding:6px 10px;text-align:right;">' + item.count + '</td>' +
            '<td style="border:1px solid #ddd;padding:6px 10px;text-align:right;">' +
            item.total.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) +
            '</td>' +
            '</tr>'
          );
        })
        .join('')
    : '<tr><td colspan="3" style="border:1px solid #ddd;padding:8px;text-align:center;">本期無符合資料</td></tr>';

  return (
    '<h3>每日業績彙總報表（' + escapeHtml_(label) + '）</h3>' +
    '<table style="border-collapse:collapse;font-family:sans-serif;font-size:14px;">' +
    '<thead><tr style="background:#1F4E78;color:#fff;">' +
    '<th style="border:1px solid #ddd;padding:6px 10px;">客戶 / 分組</th>' +
    '<th style="border:1px solid #ddd;padding:6px 10px;">筆數</th>' +
    '<th style="border:1px solid #ddd;padding:6px 10px;">總金額 (TWD)</th>' +
    '</tr></thead>' +
    '<tbody>' + rowsHtml + '</tbody>' +
    '<tfoot><tr style="background:#E9EDF4;font-weight:bold;">' +
    '<td style="border:1px solid #ddd;padding:6px 10px;">合計</td>' +
    '<td style="border:1px solid #ddd;padding:6px 10px;text-align:right;">' + grandCount + '</td>' +
    '<td style="border:1px solid #ddd;padding:6px 10px;text-align:right;">' +
    grandTotal.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) +
    '</td></tr></tfoot></table>'
  );
}

/**
 * 簡易 HTML 跳脫，避免試算表內容破壞郵件版面。
 * @param {string} text
 * @return {string}
 */
function escapeHtml_(text) {
  return String(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
