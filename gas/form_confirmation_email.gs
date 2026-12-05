/**
 * ============================================================================
 * 1. 表單送出自動寄確認信 (Google Forms / Sheets + MailApp)
 * ============================================================================
 *
 * 【功能說明】
 * 當使用者送出 Google 表單並寫入綁定的 Google 試算表時，自動寄出確認信給填表人，
 * 並可選擇副知內部承辦信箱。
 *
 * 【如何貼上】
 * 1. 開啟綁定 Google 表單的「Google 試算表」。
 * 2. 點選上方選單「擴充功能」→「Apps Script」。
 * 3. 將本檔案全部程式碼貼入編輯器（例如 Code.gs），修改下方 CONFIG 欄位名稱後按儲存。
 *
 * 【觸發器設定（必須使用「可安裝觸發條件」）】
 * 1. 在 Apps Script 左側點選「觸發條件（鬧鐘圖示）」→「新增觸發條件」。
 * 2. 選擇要執行的函式：`onFormSubmitSendConfirmation`
 * 3. 活動來源：`試算表`
 * 4. 活動類型：`提交表單時`
 * 5. 儲存並完成權限授權。
 *
 * 【權限授權】
 * 首次設定觸發器時，Google 會要求授權：
 * - `https://www.googleapis.com/auth/script.send_mail`（代表帳號寄送電子郵件）
 * - `https://www.googleapis.com/auth/spreadsheets.currentonly`（讀取目前試算表）
 * 若出現「Google 尚未驗證這個應用程式」，點選「進階」→「前往（專案名稱）（不安全）」即可（僅限自己或內部使用）。
 *
 * 【配額限制與官方來源】
 * - 每日寄信上限（MailApp）：一般免費 Gmail 帳號通常為 100 封/天；Google Workspace 付費帳號通常為 1,500 封/天。
 *   實際數值以 Google 官方配額文件為準：
 *   https://developers.google.com/apps-script/guides/services/quotas
 * - MailApp API 文件：
 *   https://developers.google.com/apps-script/reference/mail/mail-app
 * - 可安裝觸發器文件：
 *   https://developers.google.com/apps-script/guides/triggers/installable
 *
 * 【注意】本腳本無法於本機實跑，僅通過 Node.js 語法檢查，上線前請於測試表單實測。
 */

const FORM_EMAIL_CONFIG = {
  // 表單欄位標題（需與試算表第一列完全一致）
  emailField: '電子郵件',
  nameField: '姓名',
  itemField: '詢問項目',
  // 寄件設定（請換成實際單位名稱與信箱）
  senderName: '營運團隊（範例）',
  replyTo: 'ops-team@example.com',
  ccAdmin: '', // 若需副知內部承辦可填 'admin@example.com'
  subjectPrefix: '【收到您的申請】',
};

/**
 * 綁定至試算表「提交表單時」觸發器。
 * @param {GoogleAppsScript.Events.SheetsOnFormSubmit} e
 */
function onFormSubmitSendConfirmation(e) {
  if (!e || !e.namedValues) {
    throw new Error('請勿直接手動執行此函式，需由「提交表單時」觸發器自動呼叫。');
  }

  const values = e.namedValues;
  const recipient = getFirstFieldValue_(values, FORM_EMAIL_CONFIG.emailField);
  if (!recipient || recipient.indexOf('@') === -1) {
    Logger.log('略過寄信：找不到有效的收件人 Email。');
    return;
  }

  // 檢查剩餘寄信配額，避免超額拋錯
  const remaining = MailApp.getRemainingDailyQuota();
  if (remaining <= 0) {
    Logger.log('今日 MailApp 寄信配額已用盡（remaining = 0），無法寄出確認信。');
    return;
  }

  const applicantName = getFirstFieldValue_(values, FORM_EMAIL_CONFIG.nameField) || '您好';
  const item = getFirstFieldValue_(values, FORM_EMAIL_CONFIG.itemField) || '（未填寫）';
  const submittedAt = getFirstFieldValue_(values, '時間戳記') || new Date().toLocaleString('zh-TW');

  const subject = FORM_EMAIL_CONFIG.subjectPrefix + item;
  const plainBody = [
    applicantName + ' 您好：',
    '',
    '我們已收到您的表單提交，以下為您的填寫摘要：',
    '----------------------------------------',
    '提交時間：' + submittedAt,
    '詢問項目：' + item,
    '----------------------------------------',
    '承辦人員將於 1~2 個工作天內與您聯繫。',
    '',
    FORM_EMAIL_CONFIG.senderName,
  ].join('\n');

  const options = {
    name: FORM_EMAIL_CONFIG.senderName,
    replyTo: FORM_EMAIL_CONFIG.replyTo,
  };
  if (FORM_EMAIL_CONFIG.ccAdmin) {
    options.cc = FORM_EMAIL_CONFIG.ccAdmin;
  }

  MailApp.sendEmail(recipient, subject, plainBody, options);
  Logger.log('已寄出確認信給：' + recipient + '（剩餘配額：' + (remaining - 1) + '）');
}

/**
 * 從 e.namedValues 安全取得第一個欄位值。
 * @param {Object<string, string[]>} namedValues
 * @param {string} key
 * @return {string}
 */
function getFirstFieldValue_(namedValues, key) {
  const arr = namedValues[key];
  if (!arr || arr.length === 0) {
    return '';
  }
  return String(arr[0]).trim();
}
