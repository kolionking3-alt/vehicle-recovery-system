/*******************************************************
 * 自動シート.gs（完全版 v2）
 * - 毎月21日 08:00 に「翌月」のシートを自動作成
 *   ① 月次シート（TEMPLATEをコピー）
 *   ② 領収書シート（TEMPLATE_領収書をコピー）
 *   ③ フォームの回答シート（Form_Responses2をコピー）
 * - タブ順：月次 → 領収書 → フォームの回答
 *******************************************************/

const AUTO_TRIGGER_DAY  = 21;
const AUTO_TRIGGER_HOUR = 8

const FORM_RESPONSE_TEMPLATE_NAME = "Form_Responses2";

function getNextFormSheetName_(target) {
  return `フォームの回答 ${formatYm_(target)}`;
}

/*******************************************************
 * メイン：翌月シートを一括作成
 *******************************************************/
function createNewPeriodSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const target      = getNextMonthFirstDay_(new Date());
  const targetName  = formatYm_(target);
  const receiptName = `${targetName}領収書`;
  const formName    = getNextFormSheetName_(target);

  const mainExists    = !!ss.getSheetByName(targetName);
  const receiptExists = !!ss.getSheetByName(receiptName);
  const formExists    = !!ss.getSheetByName(formName);

  if (mainExists && receiptExists && formExists) return;

  const mainTemplate    = ss.getSheetByName(SETTINGS.MAIN_TEMPLATE_NAME);
  const receiptTemplate = ss.getSheetByName(SETTINGS.RECEIPT_TEMPLATE_NAME);
  const formTemplate    = ss.getSheetByName(FORM_RESPONSE_TEMPLATE_NAME);

  const baseIndex = mainTemplate
    ? mainTemplate.getIndex()
    : ss.getSheets().length;

  // ① 月次シート
  let mainSheet = ss.getSheetByName(targetName);
  if (!mainSheet) {
    mainSheet = copyOrCreate_(ss, mainTemplate, targetName);
    SpreadsheetApp.flush();
    moveSheetToIndexSafe_(ss, mainSheet, baseIndex + 1);
  }

  // ② 領収書シート
  let receiptSheet = ss.getSheetByName(receiptName);
  if (!receiptSheet) {
    receiptSheet = copyOrCreate_(ss, receiptTemplate, receiptName);
    SpreadsheetApp.flush();
    if (!receiptTemplate) {
      ensureReceiptHeaderWithRetry_(receiptSheet);
    }
    moveSheetToIndexSafe_(ss, receiptSheet, baseIndex + 2);
  }

  // ③ フォームの回答シート
  let formSheet = ss.getSheetByName(formName);
  if (!formSheet) {
    formSheet = copyOrCreate_(ss, formTemplate, formName);
    SpreadsheetApp.flush();
    if (formTemplate) {
      clearFormResponseRows_(formSheet);
    }
    moveSheetToIndexSafe_(ss, formSheet, baseIndex + 3);
  }

  console.log(`シート作成完了: ${targetName} / ${receiptName} / ${formName}`);
}

/*******************************************************
 * フォームシートのデータ行をクリア（ヘッダー1行目は残す）
 *******************************************************/
function clearFormResponseRows_(sh) {
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return;
  sh.getRange(2, 1, lastRow - 1, sh.getLastColumn()).clearContent();
}

/*******************************************************
 * トリガー設定（初回に1回だけ手動実行）
 *******************************************************/
function installMonthlyTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "createNewPeriodSheets") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("createNewPeriodSheets")
    .timeBased()
    .onMonthDay(AUTO_TRIGGER_DAY)
    .atHour(AUTO_TRIGGER_HOUR)
    .create();
}

/*******************************************************
 * テスト用：今すぐ手動実行
 *******************************************************/
function test_createNewPeriodSheets() {
  createNewPeriodSheets();
}

// ===== 内部ユーティリティ =====

function copyOrCreate_(ss, templateSheet, newName) {
  if (templateSheet) return templateSheet.copyTo(ss).setName(newName);
  return ss.insertSheet(newName);
}

function moveSheetToIndexSafe_(ss, sheet, oneBasedIndex) {
  const maxIndex = ss.getSheets().length;
  const idx = Math.max(1, Math.min(oneBasedIndex, maxIndex));
  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(idx);
}

function ensureReceiptHeaderWithRetry_(sh) {
  const maxTry = 5;
  for (let i = 0; i < maxTry; i++) {
    try {
      ensureReceiptHeader_(sh);
      SpreadsheetApp.flush();
      return;
    } catch (err) {
      const msg = String(err && err.message ? err.message : err);
      if (msg.includes("timed out") || msg.includes("Service Spreadsheets")) {
        Utilities.sleep(400 * (i + 1));
        continue;
      }
      throw err;
    }
  }
  ensureReceiptHeader_(sh);
}

function ensureReceiptHeader_(sh) {
  const headerRow = SETTINGS.RECEIPT_HEADER_ROW;
  const header    = SETTINGS.RECEIPT_HEADER;
  const v = sh.getRange(headerRow, 1).getValue();
  if (String(v || "").includes("車両番号")) return;
  sh.getRange(headerRow, 1, 1, header[0].length).setValues(header);
}

function formatYm_(d) {
  return `${d.getFullYear()}年${d.getMonth() + 1}月`;
}

function getNextMonthFirstDay_(today) {
  return new Date(today.getFullYear(), today.getMonth() + 1, 1);
}
