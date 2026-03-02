/*******************************************************
 * 自動シート.gs（必要最小限・SETTINGS連動・タイムアウト耐性）
 * - 毎月21日 08:00 に「翌月」の月次＆領収書シートを自動作成
 * - 月次：SETTINGS.MAIN_TEMPLATE_NAME をコピー（無ければ新規）
 * - 領収書：SETTINGS.RECEIPT_TEMPLATE_NAME をコピー（無ければ新規＋ヘッダ）
 * - タブ順：月次テンプレの直後に「月次 → 領収書」を配置
 *******************************************************/

const AUTO_TRIGGER_DAY = 21;
const AUTO_TRIGGER_HOUR = 8;

function createNewPeriodSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const target = getNextMonthFirstDay_(new Date());
  const targetName = formatYm_(target);
  const receiptName = `${targetName}領収書`;

  const mainExists = !!ss.getSheetByName(targetName);
  const receiptExists = !!ss.getSheetByName(receiptName);
  if (mainExists && receiptExists) return;

  const mainTemplate = ss.getSheetByName(SETTINGS.MAIN_TEMPLATE_NAME);
  const receiptTemplate = ss.getSheetByName(SETTINGS.RECEIPT_TEMPLATE_NAME);

  const baseIndex = mainTemplate ? mainTemplate.getIndex() : ss.getSheets().length;

  // --- 月次 ---
  let mainSheet = ss.getSheetByName(targetName);
  if (!mainSheet) {
    mainSheet = copyOrCreate_(ss, mainTemplate, targetName);
    SpreadsheetApp.flush(); // コピー直後の安定化
    moveSheetToIndexSafe_(ss, mainSheet, baseIndex + 1);
  }

  // --- 領収書 ---
  let receiptSheet = ss.getSheetByName(receiptName);
  if (!receiptSheet) {
    receiptSheet = copyOrCreate_(ss, receiptTemplate, receiptName);
    SpreadsheetApp.flush(); // コピー直後の安定化

    // テンプレ無し：ヘッダ保証（タイムアウト耐性つき）
    if (!receiptTemplate) {
      ensureReceiptHeaderWithRetry_(receiptSheet);
    }
    moveSheetToIndexSafe_(ss, receiptSheet, baseIndex + 2);
  }
}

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

/**
 * 領収書ヘッダを保証（テンプレ無し時）
 * - タイムアウトが起きやすいのでリトライする
 */
function ensureReceiptHeaderWithRetry_(sh) {
  const maxTry = 5;
  for (let i = 0; i < maxTry; i++) {
    try {
      ensureReceiptHeader_(sh);
      SpreadsheetApp.flush();
      return;
    } catch (err) {
      const msg = String(err && err.message ? err.message : err);
      // タイムアウト/一時エラーっぽい時だけ待ってリトライ
      if (msg.includes("timed out") || msg.includes("Service Spreadsheets")) {
        Utilities.sleep(400 * (i + 1)); // 0.4s, 0.8s, 1.2s...
        continue;
      }
      throw err; // それ以外は即投げる
    }
  }
  // ここまで来るのは相当レア：最後にもう一回だけ試す
  ensureReceiptHeader_(sh);
}

function ensureReceiptHeader_(sh) {
  const headerRow = SETTINGS.RECEIPT_HEADER_ROW;
  const header = SETTINGS.RECEIPT_HEADER;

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
