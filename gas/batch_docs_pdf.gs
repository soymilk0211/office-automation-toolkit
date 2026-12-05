/**
 * ============================================================================
 * 3. 依清單批次產生 Google Docs 與 PDF (Sheets + DocumentApp + DriveApp)
 * ============================================================================
 *
 * 【功能說明】
 * 讀取試算表清單（每列一筆客戶或合約資料），複製指定的 Google Docs 範本，
 * 將內文中的 `{{欄位名稱}}` 取代為實際資料，匯出 PDF 存進指定雲端硬碟資料夾，
 * 並把產生的 PDF 連結寫回試算表的「PDF連結」欄（已產生過會自動略過，支援續跑）。
 *
 * 【如何貼上】
 * 1. 先在 Google Drive 準備一份 Google Docs 範本，內文放入佔位符如 `{{客戶名稱}}`、`{{金額}}`、`{{日期}}`。
 * 2. 取得範本檔案 ID（網址 `/d/` 與 `/edit` 中間那段）及輸出資料夾 ID（網址 `/folders/` 後面那段）。
 * 3. 開啟名單 Google 試算表 →「擴充功能」→「Apps Script」，貼入本腳本並填入下方 ID。
 * 4. 建議搭配 `custom_menu.gs` 掛載到試算表自訂選單執行。
 *
 * 【觸發器設定】
 * 通常為手動觸發（由自訂選單呼叫 `batchGenerateDocsAndPdf`），不需設定自動觸發器。
 * 若清單超過 50 筆，建議分批執行（已產生者會自動跳過，避免超過單次 6 分鐘執行上限）。
 *
 * 【權限授權】
 * - Google Sheets（讀取清單、寫回 PDF 連結）
 * - Google Docs（開啟與替換文件文字）
 * - Google Drive（複製範本、建立 PDF、移動檔案至目標資料夾）
 *
 * 【配額限制與官方來源】
 * - 單次執行時間上限：6 分鐘/次（大量批次需分批或搭配續跑旗標）。
 * - Drive 檔案建立與 Docs 操作受 Google Apps Script 服務配額規範，詳見官方文件：
 *   https://developers.google.com/apps-script/guides/services/quotas
 * - DocumentApp 文件：
 *   https://developers.google.com/apps-script/reference/document/document-app
 * - DriveApp 文件：
 *   https://developers.google.com/apps-script/reference/drive/drive-app
 *
 * 【注意】本腳本無法於本機實跑，僅通過 Node.js 語法檢查，上線前請先用 2~3 筆測試資料驗證。
 */

const BATCH_PDF_CONFIG = {
  sheetName: '客戶清單',
  templateDocId: 'YOUR_GOOGLE_DOC_TEMPLATE_ID',
  outputFolderId: 'YOUR_OUTPUT_FOLDER_ID',
  // 寫回連結的欄位名稱（試算表第一列需有此欄）
  pdfUrlHeader: 'PDF連結',
  // 檔名格式使用的欄位名稱
  filenameField: '客戶名稱',
  filenamePrefix: '對帳單_',
  // 是否保留中間產生的 Google Doc（false 則匯出 PDF 後移到垃圾桶）
  keepIntermediateDoc: false,
  // 單次最多處理筆數（避免超過 6 分鐘執行上限）
  maxPerRun: 30,
};

/**
 * 批次套表產生 Google Docs / PDF 並回寫連結。
 */
function batchGenerateDocsAndPdf() {
  if (
    BATCH_PDF_CONFIG.templateDocId === 'YOUR_GOOGLE_DOC_TEMPLATE_ID' ||
    BATCH_PDF_CONFIG.outputFolderId === 'YOUR_OUTPUT_FOLDER_ID'
  ) {
    throw new Error('請先設定 BATCH_PDF_CONFIG.templateDocId 與 outputFolderId。');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(BATCH_PDF_CONFIG.sheetName);
  if (!sheet) {
    throw new Error('找不到工作表：' + BATCH_PDF_CONFIG.sheetName);
  }

  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) {
    Logger.log('清單無資料可處理。');
    return;
  }

  const headers = values[0].map(function (h) {
    return String(h).trim();
  });
  const pdfColIdx = headers.indexOf(BATCH_PDF_CONFIG.pdfUrlHeader);
  if (pdfColIdx === -1) {
    throw new Error('試算表第一列缺少欄位：' + BATCH_PDF_CONFIG.pdfUrlHeader);
  }

  const templateFile = DriveApp.getFileById(BATCH_PDF_CONFIG.templateDocId);
  const outputFolder = DriveApp.getFolderById(BATCH_PDF_CONFIG.outputFolderId);

  let processed = 0;
  for (let r = 1; r < values.length; r++) {
    if (processed >= BATCH_PDF_CONFIG.maxPerRun) {
      Logger.log('已達單次上限 ' + BATCH_PDF_CONFIG.maxPerRun + ' 筆，請再次執行以繼續剩餘項目。');
      break;
    }

    const row = values[r];
    // 已有連結則跳過，方便中斷後續跑
    if (String(row[pdfColIdx] || '').trim() !== '') {
      continue;
    }

    /** @type {Object<string, string>} */
    const record = {};
    for (let c = 0; c < headers.length; c++) {
      const cellVal = row[c];
      if (cellVal instanceof Date) {
        record[headers[c]] = Utilities.formatDate(cellVal, 'Asia/Taipei', 'yyyy-MM-dd');
      } else {
        record[headers[c]] = String(cellVal === null || cellVal === undefined ? '' : cellVal).trim();
      }
    }

    const baseName =
      BATCH_PDF_CONFIG.filenamePrefix +
      (record[BATCH_PDF_CONFIG.filenameField] || 'row_' + (r + 1));

    const copiedFile = templateFile.makeCopy(baseName, outputFolder);
    const doc = DocumentApp.openById(copiedFile.getId());
    const body = doc.getBody();

    headers.forEach(function (header) {
      if (!header || header === BATCH_PDF_CONFIG.pdfUrlHeader) {
        return;
      }
      // replaceText 使用正規表達式，需跳脫特殊字元
      const pattern = '\\{\\{\\s*' + escapeRegex_(header) + '\\s*\\}\\}';
      body.replaceText(pattern, record[header]);
    });

    doc.saveAndClose();

    const pdfBlob = copiedFile.getAs(MimeType.PDF).setName(baseName + '.pdf');
    const pdfFile = outputFolder.createFile(pdfBlob);

    if (!BATCH_PDF_CONFIG.keepIntermediateDoc) {
      copiedFile.setTrashed(true);
    }

    // 寫回 PDF 連結至試算表
    sheet.getRange(r + 1, pdfColIdx + 1).setValue(pdfFile.getUrl());
    processed += 1;
  }

  Logger.log('本次共產生 ' + processed + ' 份 PDF。');
}

/**
 * 跳脫正則表達式特殊字元。
 * @param {string} str
 * @return {string}
 */
function escapeRegex_(str) {
  return String(str).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
