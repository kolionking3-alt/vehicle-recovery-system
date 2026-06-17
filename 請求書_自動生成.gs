/*******************************************************
 * 請求書_自動生成.gs（担当者選択・作成者表示対応版）
 *******************************************************/

// ===================================================
// カスタムメニュー（スプレッドシート起動時に自動追加）
// ===================================================

/**
 * スプレッドシートを開いたときに「請求書メニュー」を生成する
 * ボタン割り当て関数名：generateInvoice / generateAdvanceInvoiceFromReceipt
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("請求書メニュー")
    .addItem("請求書作成（月次）",  "generateInvoice")
    .addItem("立替請求書作成",      "generateAdvanceInvoiceFromReceipt")
    .addToUi();
}

/**
 * ボタン・メニュー共通エントリ：月次請求書作成
 * （実装本体は generateInvoiceFromMonthly）
 */
function generateInvoice() {
  Logger.log("請求書処理開始（generateInvoice → generateInvoiceFromMonthly）");
  generateInvoiceFromMonthly();
}

/**
 * ボタン・メニュー共通エントリ：立替金請求書作成
 * （実装本体は createInvoice in 立替金請求書）
 */
function generateAdvanceInvoiceFromReceipt() {
  Logger.log("立替請求書処理開始（generateAdvanceInvoiceFromReceipt → createInvoice）");
  createInvoice();
}

// ===================================================
// ★ ここだけ書き換えてください ★
// ===================================================
const INV2 = {

  // 【請求先】
  CLIENT_POSTAL : "〒 103-0016",
  CLIENT_ADDR1  : "中央区日本橋小網町9-9",
  CLIENT_ADDR2  : "小網町安田ビル3F",
  CLIENT_NAME   : "モーリスコーポレーション株式会社",

  // 【自社情報】
  COMPANY_NAME  : "株式会社 コレカ",
  COMPANY_REG   : "登録番号　T4011102016879",
  COMPANY_ADDR  : "〒114-0015　東京都北区中里3-11-9",
  COMPANY_TEL   : "TEL　03-6630-2624",

  // 【振込先】
  BANK_INFO     : "みずほ銀行　第五集中支店　普通　3938640",

  // 【月次シートの列番号（A=1, B=2 ...）】
  COL_DATE      : 11,  // K列：回収日時
  COL_VEHICLE   : 8,   // H列：車両番号
  COL_ADDRESS   : 10,  // J列：住所
  COL_STATUS    : 16,  // P列：回収状況（キャンセル判定）
  DATA_START_ROW: 7,   // データ開始行

  // 【PDF保存先フォルダID】
  OUTPUT_FOLDER_ID : "1-lw5H-kQWnyd0p9vEZjgkD-5_h-N8DMc",

  // 【角印画像のファイルID】
  STAMP_FILE_ID : "1euM11NW7PxBew9W4AOW7j0Ta3DeYvEOR",

  // 【1ページあたりの明細行数】
  ROWS_PER_PAGE : 30,

  // 【色設定】
  COLOR_NAVY  : "1A3A5C",
  COLOR_LIGHT : "E8F2FA",
  COLOR_ALT   : "F5F8FC",

  // ★【担当者リスト】
  STAFF_LIST: ["松井友廣", "芝真", "江森綾子"],
};
// ===================================================


// 料金表
const FARE_TABLE = {
  STANDARD : 1850,
  AREA1    : 4000,
  YOKOHAMA : 7500,
  AREA2    : 8500,
};

const AREA1_PREFIXES = ["川口市", "川崎市"];
const AREA2_KEYWORDS = ["エリア2"];


/*******************************************************
 * メイン：ボタンに割り当てる関数
 *******************************************************/
function generateInvoiceFromMonthly() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ── ①担当者を選ばせる ──
  const staffName = _selectStaff2_();
  if (!staffName) return;

  // ── ②開始日・終了日を入力（前回値を保持・復元）──
  const props     = PropertiesService.getUserProperties();
  const lastStart = props.getProperty("INV2_START_DATE") || "";
  const lastEnd   = props.getProperty("INV2_END_DATE")   || "";

  const resStart = ui.prompt(
    "📋 請求書作成 (1/2) - 開始日",
    `開始日を入力してください（例: 2026/3/21）\n前回：${lastStart || "なし"}`,
    ui.ButtonSet.OK_CANCEL
  );
  if (resStart.getSelectedButton() !== ui.Button.OK) return;

  const inputStart = resStart.getResponseText().trim() || lastStart;
  const startDate  = _parseDate2_(inputStart);
  if (!startDate) {
    ui.alert("⚠️ 開始日の形式が正しくありません。\n例: 2026/3/21");
    return;
  }

  const resEnd = ui.prompt(
    "📋 請求書作成 (2/2) - 終了日",
    `終了日を入力してください（例: 2026/4/20）\n前回：${lastEnd || "なし"}`,
    ui.ButtonSet.OK_CANCEL
  );
  if (resEnd.getSelectedButton() !== ui.Button.OK) return;

  const inputEnd = resEnd.getResponseText().trim() || lastEnd;
  const endDate  = _parseDate2_(inputEnd);
  if (!endDate) {
    ui.alert("⚠️ 終了日の形式が正しくありません。\n例: 2026/4/20");
    return;
  }

  if (startDate > endDate) {
    ui.alert("⚠️ 開始日が終了日より後になっています。");
    return;
  }

  // 時刻リセット（日付比較のズレを防止）
  startDate.setHours(0, 0, 0, 0);
  endDate.setHours(23, 59, 59, 999);

  // 入力値を保存（次回復元）
  props.setProperty("INV2_START_DATE", inputStart);
  props.setProperty("INV2_END_DATE",   inputEnd);

  // ── データ取得（開始〜終了月のシートを横断）──
  const items = _getItemsInRange_(ss, startDate, endDate);
  if (items.length === 0) {
    ui.alert("対象期間のデータがありませんでした。\n期間・シート名・K列の日付を確認してください。");
    return;
  }

  const totalFare   = items.reduce((s, r) => s + r.fare, 0);
  const totalTax    = items.reduce((s, r) => s + r.tax,  0);
  const totalAll    = totalFare + totalTax;
  const periodLabel = _formatPeriodLabel_(startDate, endDate);

  // ── 確認ダイアログ ──
  const confirm = ui.alert(
    "📊 請求書作成の確認",
    `【${periodLabel}】\n\n` +
    `担当者　　：${staffName}\n` +
    `対象件数　：${items.length} 件\n` +
    `課税対象　：¥${totalFare.toLocaleString()}\n` +
    `消費税(10%)：¥${totalTax.toLocaleString()}\n` +
    `──────────────\n` +
    `合計金額　：¥${totalAll.toLocaleString()}\n\n` +
    "この内容でPDFを作成しますか？",
    ui.ButtonSet.OK_CANCEL
  );
  if (confirm !== ui.Button.OK) return;

  // ── 請求書スプレッドシートを新規作成 ──
  const title     = `請求書_${periodLabel}`;
  const invoiceSS = SpreadsheetApp.create(title);

  // 表紙シートを構築
  const coverSh = invoiceSS.getActiveSheet();
  _buildCoverSheet2_(coverSh, items, startDate, endDate, totalFare, totalTax, totalAll, staffName);

  // 角印を挿入
  _insertStamp_(coverSh);

  // 明細シートを構築
  const pages = _chunk2_(items, INV2.ROWS_PER_PAGE);
  pages.forEach((pageData, i) => {
    _buildDetailSheet2_(
      invoiceSS.insertSheet(`明細${i + 1}`),
      pageData, i, pages.length, startDate, endDate, staffName
    );
  });

  // ── PDF保存 ──
  SpreadsheetApp.flush();
  Utilities.sleep(2000);
  const pdf = _savePdf2_(invoiceSS, title, staffName);

  // 一時ファイルを削除
  DriveApp.getFileById(invoiceSS.getId()).setTrashed(true);

  ui.alert(
    pdf ? "✅ 完了" : "⚠️ 警告",
    pdf
      ? `PDFを保存しました！\n\n担当者：${staffName}\nファイル名:\n${pdf.getName()}`
      : "PDF保存に失敗しました。\nApps Scriptのログを確認してください。",
    ui.ButtonSet.OK
  );
}


/*******************************************************
 * 担当者選択ダイアログ
 *******************************************************/
function _selectStaff2_() {
  const list    = INV2.STAFF_LIST;
  const ui      = SpreadsheetApp.getUi();
  const choices = list.map((name, i) => `${i + 1}. ${name}`).join("\n");

  const res = ui.prompt(
    "担当者を選択してください",
    `番号を入力してください：\n\n${choices}`,
    ui.ButtonSet.OK_CANCEL
  );

  if (res.getSelectedButton() !== ui.Button.OK) return null;

  const num = parseInt(res.getResponseText().trim(), 10);
  if (isNaN(num) || num < 1 || num > list.length) {
    ui.alert(`「${res.getResponseText()}」は無効な番号です。\n1〜${list.length}の数字を入力してください。`);
    return null;
  }

  return list[num - 1];
}


/*******************************************************
 * 角印を社名に重ねて挿入
 *******************************************************/
function _insertStamp_(sh) {
  if (!INV2.STAMP_FILE_ID) return;

  try {
    const blob = DriveApp.getFileById(INV2.STAMP_FILE_ID).getBlob();
    const img  = sh.insertImage(blob, 9, 5);
    img.setWidth(100);
    img.setHeight(100);
    img.setAnchorCellXOffset(10);
    img.setAnchorCellYOffset(0);
  } catch (e) {
    console.log("角印の挿入に失敗しました（処理は継続）: " + e);
  }
}


/*******************************************************
 * 開始〜終了月のシートを横断してデータを収集
 *******************************************************/
function _getItemsInRange_(ss, startDate, endDate) {
  const allItems = [];
  let y = startDate.getFullYear();
  let m = startDate.getMonth() + 1;
  const endY = endDate.getFullYear();
  const endM = endDate.getMonth() + 1;

  while (y < endY || (y === endY && m <= endM)) {
    const sheetName = `${y}年${m}月`;
    const sh = ss.getSheetByName(sheetName);
    if (sh) {
      const items = _getItemsFromMonthly_(sh, startDate, endDate);
      allItems.push(...items);
      Logger.log(`[請求書] ${sheetName}: ${items.length}件`);
    } else {
      Logger.log(`[請求書] シート「${sheetName}」なし（スキップ）`);
    }
    m++;
    if (m > 12) { m = 1; y++; }
  }

  Logger.log(`[請求書] 合計件数=${allItems.length}`);
  return allItems;
}


/*******************************************************
 * 月次シートからデータを取得・日付範囲でフィルタ
 *******************************************************/
function _getItemsFromMonthly_(sh, startDate, endDate) {
  const lastRow = sh.getLastRow();
  Logger.log(`[請求書] シート="${sh.getName()}" 最終行=${lastRow} DATA_START_ROW=${INV2.DATA_START_ROW}`);

  if (lastRow < INV2.DATA_START_ROW) {
    Logger.log("[請求書] データ行なし（最終行がDATA_START_ROW未満）");
    return [];
  }

  const numRows = lastRow - INV2.DATA_START_ROW + 1;
  const lastCol = Math.max(
    INV2.COL_STATUS, INV2.COL_ADDRESS,
    INV2.COL_VEHICLE, INV2.COL_DATE
  );
  const data = sh.getRange(INV2.DATA_START_ROW, 1, numRows, lastCol).getValues();
  Logger.log(`[請求書] 取得行数=${data.length} 取得列数=${lastCol}`);

  const items = [];
  for (const row of data) {
    const status  = _toStr_(row[INV2.COL_STATUS  - 1]);
    const address = _toStr_(row[INV2.COL_ADDRESS  - 1]);
    const vehicle = _toStr_(row[INV2.COL_VEHICLE  - 1]);
    const dateVal =          row[INV2.COL_DATE    - 1];

    // キャンセル判定（全角・半角スペース除去済みで比較）
    if (status.replace(/\s/g, "").includes("キャンセル")) continue;
    if (!vehicle && !address) continue;

    // K列の日付が空または無効な行はスキップ
    if (!dateVal) continue;
    const rowDate = new Date(dateVal);
    if (isNaN(rowDate.getTime())) continue;

    // 時刻を正午に揃えて startDate/endDate と比較
    rowDate.setHours(12, 0, 0, 0);
    if (rowDate < startDate || rowDate > endDate) continue;

    const fare = _getFare_(address);
    const tax  = Math.round(fare * 0.1);

    items.push({
      date   : _formatDateVal2_(dateVal),
      vehicle: vehicle || "番号不明",
      address: _cleanAddress_(address),
      fare,
      tax,
      total  : fare + tax,
    });
  }

  Logger.log(`[請求書] "${sh.getName()}" 対象件数=${items.length}`);
  return items;
}


/*******************************************************
 * 住所から運賃（税別）を判定
 *******************************************************/
function _getFare_(address) {
  if (!address) return FARE_TABLE.STANDARD;
  const a = address.trim();

  if (a.startsWith("横浜市")) return FARE_TABLE.YOKOHAMA;
  for (const prefix of AREA1_PREFIXES) {
    if (a.startsWith(prefix)) return FARE_TABLE.AREA1;
  }
  for (const kw of AREA2_KEYWORDS) {
    if (a.includes(kw)) return FARE_TABLE.AREA2;
  }
  if (a.includes("広域エリア") || a.includes("東京広域")) return FARE_TABLE.AREA1;

  return FARE_TABLE.STANDARD;
}


/*******************************************************
 * 住所を整形
 *******************************************************/
function _cleanAddress_(address) {
  if (!address) return "";
  const m = address.match(/^(.+?\d+[-－]\d+(?:[-－]\d+)*)/);
  if (m) return m[1].trim();
  return address.trim();
}


/*******************************************************
 * 表紙シートを構築
 *******************************************************/
function _buildCoverSheet2_(sh, items, startDate, endDate, totalFare, totalTax, totalAll, staffName) {
  const navy        = `#${INV2.COLOR_NAVY}`;
  const periodLabel = _formatPeriodLabel_(startDate, endDate);

  sh.setName("表紙");
  sh.setHiddenGridlines(true);

  [20, 90, 90, 90, 90, 90, 90, 90, 90, 20].forEach((w, i) =>
    sh.setColumnWidth(i + 1, w)
  );

  // 行高（行9を作成者用に追加、以降1行ずつ下へ）
  sh.setRowHeight(1,  8);
  sh.setRowHeight(2,  50);
  sh.setRowHeight(3,  10);
  sh.setRowHeight(4,  20);
  sh.setRowHeight(5,  20);
  sh.setRowHeight(6,  20);
  sh.setRowHeight(7,  20);
  sh.setRowHeight(8,  30);
  sh.setRowHeight(9,  18);  // ★作成者行
  sh.setRowHeight(10, 8);   // 区切り線
  sh.setRowHeight(11, 65);  // 請求金額
  sh.setRowHeight(12, 10);
  sh.setRowHeight(13, 22);  // 内訳
  sh.setRowHeight(14, 10);
  sh.setRowHeight(15, 22);  // 請求内容
  sh.setRowHeight(16, 22);  // 詳細案内
  sh.setRowHeight(17, 22);  // 件数
  sh.setRowHeight(18, 10);
  sh.setRowHeight(19, 22);  // 振込先

  // タイトルバー
  sh.getRange("B2:I2").merge()
    .setValue("請　求　書")
    .setFontFamily("Arial").setFontSize(20).setFontWeight("bold")
    .setFontColor("#FFFFFF").setBackground(navy)
    .setHorizontalAlignment("center").setVerticalAlignment("middle");

  // 発行日
  const today = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy年M月d日");
  sh.getRange("F3:I3").merge()
    .setValue(`発行日：${today}`)
    .setFontSize(9).setFontColor("#555555").setHorizontalAlignment("right");

  // 宛先（左）
  [
    ["B5:E5", INV2.CLIENT_POSTAL,          9,  false],
    ["B6:F6", INV2.CLIENT_ADDR1,           9,  false],
    ["B7:F7", INV2.CLIENT_ADDR2,           9,  false],
    ["B8:F8", INV2.CLIENT_NAME + "　御中", 14, true ],
  ].forEach(([rng, val, sz, bold]) =>
    sh.getRange(rng).merge().setValue(val)
      .setFontFamily("Arial").setFontSize(sz)
      .setFontWeight(bold ? "bold" : "normal")
  );

  // 発行元（右）
  [
    ["G5:I5", INV2.COMPANY_NAME, 13, true,  navy,      "right"],
    ["G6:I6", INV2.COMPANY_REG,   9, false, "#555555", "right"],
    ["G7:I7", INV2.COMPANY_ADDR,  9, false, "#555555", "right"],
    ["G8:I8", INV2.COMPANY_TEL,   9, false, "#555555", "right"],
  ].forEach(([rng, val, sz, bold, color, align]) =>
    sh.getRange(rng).merge().setValue(val)
      .setFontSize(sz).setFontWeight(bold ? "bold" : "normal")
      .setFontColor(color).setHorizontalAlignment(align)
  );

  // ★作成者（TELの下・行9）
  sh.getRange("G9:I9").merge()
    .setValue(`作成者：${staffName}`)
    .setFontSize(9).setFontColor("#555555").setHorizontalAlignment("right");

  // 区切り線（行10）
  sh.getRange("B10:I10")
    .setBorder(false, false, true, false, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // 請求金額ボックス（行11）
  sh.getRange("B11:D11").merge()
    .setValue("今回御請求金額")
    .setFontSize(11).setFontWeight("bold")
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, true, true, true, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sh.getRange("E11:H11").merge()
    .setValue(`¥ ${totalAll.toLocaleString()}`)
    .setFontSize(22).setFontWeight("bold").setFontColor(navy)
    .setBackground(`#${INV2.COLOR_LIGHT}`)
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, false, true, false, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // I11の不要な罫線をクリア
  sh.getRange("I11").setBorder(false, false, false, false, false, false).setBackground(null);

  // 内訳（行13）
  sh.getRange("B13:I13").merge()
    .setValue(
      `（内訳）　課税対象 ¥${totalFare.toLocaleString()}` +
      `　消費税10% ¥${totalTax.toLocaleString()}`
    )
    .setFontSize(9).setFontColor("#555555").setHorizontalAlignment("center");

  // 備考（行15〜17）
  sh.getRange("B15:I15").merge()
    .setValue(`＜ご請求内容＞　${periodLabel}　自転車回収業務`).setFontSize(10);
  sh.getRange("B16:I16").merge()
    .setValue("詳細は別紙明細をご確認ください。")
    .setFontSize(9).setFontColor("#555555");
  sh.getRange("B17:I17").merge()
    .setValue(`件数：${items.length} 件`)
    .setFontSize(9).setFontColor("#555555");

  // 振込先（行19）
  sh.getRange("B19:I19").merge()
    .setValue(`【振込先】${INV2.BANK_INFO}`)
    .setFontSize(9).setFontColor("#333333");
  // ページ設定はPDF出力URLパラメータ（portrait=false）で制御
}


/*******************************************************
 * 明細シートを構築
 *******************************************************/
function _buildDetailSheet2_(sh, pageData, pageIdx, totalPages, startDate, endDate, staffName) {
  const navy        = `#${INV2.COLOR_NAVY}`;
  const periodLabel = _formatPeriodLabel_(startDate, endDate);
  const FIXED       = INV2.ROWS_PER_PAGE;

  sh.setHiddenGridlines(true);

  [15, 100, 100, 350, 100, 100, 100, 15].forEach((w, i) =>
    sh.setColumnWidth(i + 1, w)
  );
  sh.setRowHeight(1, 8);
  sh.setRowHeight(2, 34);
  sh.setRowHeight(3, 20);

  // タイトル（左）／作成者（右）
  sh.getRange("B2:D2").merge()
    .setValue(`請求書　明細　（${pageIdx + 1}/${totalPages}ページ）　${periodLabel}`)
    .setFontSize(12).setFontWeight("bold")
    .setFontColor("#000000").setBackground(null)
    .setHorizontalAlignment("left").setVerticalAlignment("middle");
  sh.getRange("E2:G2").merge()
    .setValue(`作成者：${staffName}`)
    .setFontSize(10).setFontWeight("bold")
    .setFontColor("#000000").setBackground(null)
    .setHorizontalAlignment("right").setVerticalAlignment("middle");

  // ヘッダー行
  sh.getRange(3, 2, 1, 6)
    .setValues([["年月日", "車両番号", "回収場所（住所）", "課税対象", "消費税10%", "合　計"]])
    .setFontSize(9).setFontWeight("bold")
    .setFontColor("#000000").setBackground(null)
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, true, true, true, true, false,
               "#000000", SpreadsheetApp.BorderStyle.SOLID);

  // データ行
  const dateVals = [], vehicleVals = [], addressVals = [];
  const fareVals = [], taxVals     = [], totalVals   = [];

  for (let i = 0; i < FIXED; i++) {
    const r = pageData[i];
    dateVals.push(   [r ? r.date    : ""]);
    vehicleVals.push([r ? r.vehicle : ""]);
    addressVals.push([r ? r.address : ""]);
    fareVals.push(   [r ? r.fare    : ""]);
    taxVals.push(    [r ? r.tax     : ""]);
    totalVals.push(  [r ? r.total   : ""]);
    sh.setRowHeight(4 + i, 17);
  }

  const dataStart = 4;
  const dataEnd   = 3 + FIXED;
  const brd       = SpreadsheetApp.BorderStyle.SOLID;

  const styleCol = (range, align, numFmt) => {
    range.setFontSize(9).setHorizontalAlignment(align).setVerticalAlignment("middle")
         .setBorder(true, true, true, true, false, true, "#000000", brd);
    if (numFmt) range.setNumberFormat(numFmt);
  };

  styleCol(sh.getRange(dataStart, 2, FIXED, 1).setValues(dateVals),    "center", null);
  styleCol(sh.getRange(dataStart, 3, FIXED, 1).setValues(vehicleVals), "center", null);
  styleCol(sh.getRange(dataStart, 4, FIXED, 1).setValues(addressVals), "left",   null);
  styleCol(sh.getRange(dataStart, 5, FIXED, 1).setValues(fareVals),    "right",  "#,##0");
  styleCol(sh.getRange(dataStart, 6, FIXED, 1).setValues(taxVals),     "right",  "#,##0");
  styleCol(sh.getRange(dataStart, 7, FIXED, 1).setValues(totalVals),   "right",  "#,##0");

  // 背景色を白に統一
  for (let i = 0; i < FIXED; i++) {
    sh.getRange(dataStart + i, 2, 1, 6).setBackground("#FFFFFF").setFontColor("#000000");
  }

  // 小計行
  const sumRow = dataEnd + 1;
  sh.setRowHeight(sumRow, 22);

  sh.getRange(sumRow, 2, 1, 3).merge()
    .setValue("小計（このページ）")
    .setFontSize(10).setFontWeight("bold")
    .setFontColor("#000000").setBackground(null)
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, true, true, true, false, false,
               "#000000", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  [[5, "E"], [6, "F"], [7, "G"]].forEach(([col, letter]) => {
    sh.getRange(sumRow, col)
      .setFormula(`=SUM(${letter}${dataStart}:${letter}${dataEnd})`)
      .setFontSize(10).setFontWeight("bold")
      .setFontColor("#000000").setBackground(null)
      .setHorizontalAlignment("right").setVerticalAlignment("middle")
      .setNumberFormat("#,##0")
      .setBorder(true, true, true, true, false, false,
                 "#000000", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });

  // 外枠
  sh.getRange(2, 2, sumRow - 1, 6)
    .setBorder(true, true, true, true, null, null,
               "#000000", SpreadsheetApp.BorderStyle.SOLID_THICK);
}


/*******************************************************
 * PDFとしてDriveに保存（担当者フォルダ対応）
 *******************************************************/
function _savePdf2_(ss, title, staffName) {
  try {
    // 親フォルダ取得
    const rootFolder  = DriveApp.getFolderById(INV2.OUTPUT_FOLDER_ID);

    // 担当者フォルダを取得 or 作成
    const staffFolder = _getOrCreateFolder2_(rootFolder, staffName);

    const url =
      `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?` +
      "exportFormat=pdf&format=pdf&size=A4&portrait=false" +
      "&fitw=true&sheetnames=false&printtitle=false" +
      "&pagenumbers=false&gridlines=false&fzr=false";

    const res = UrlFetchApp.fetch(url, {
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      muteHttpExceptions: true,
    });

    if (res.getResponseCode() !== 200) {
      console.error(`PDF取得失敗: HTTP ${res.getResponseCode()}`);
      return null;
    }

    const date     = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd");
    const fileName = `${title}_${staffName}_${date}.pdf`;
    return staffFolder.createFile(res.getBlob().setName(fileName));

  } catch (e) {
    console.error(`PDF保存エラー: ${e}`);
    return null;
  }
}


/*******************************************************
 * フォルダを取得（なければ作成）
 *******************************************************/
function _getOrCreateFolder2_(parent, name) {
  const iter = parent.getFoldersByName(name);
  if (iter.hasNext()) return iter.next();
  return parent.createFolder(name);
}


/*******************************************************
 * ユーティリティ
 *******************************************************/

/**
 * "YYYY/M/D" または "YYYY-M-D" 形式の文字列を Date に変換
 * 不正な場合は null を返す
 */
function _parseDate2_(str) {
  if (!str) return null;
  const m = String(str).trim().match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
  if (!m) return null;
  const d = new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
  return isNaN(d.getTime()) ? null : d;
}

/**
 * 開始日・終了日を "YYYY年M月D日～M月D日" 形式でフォーマット
 */
function _formatPeriodLabel_(startDate, endDate) {
  const fmt = d => Utilities.formatDate(d, "Asia/Tokyo", "yyyy年M月d日");
  return `${fmt(startDate)}～${fmt(endDate)}`;
}

function _toStr_(val) {
  if (val === null || val === undefined) return "";
  return String(val).trim();
}

function _chunk2_(arr, size) {
  const out = [];
  for (let i = 0; i < arr.length; i += size) out.push(arr.slice(i, i + size));
  return out;
}

function _toWareki_(year, month) {
  return year >= 2019
    ? `令和${year - 2018}年${month}月`
    : `${year}年${month}月`;
}

function _formatDateVal2_(val) {
  if (!val) return "";
  if (val instanceof Date) {
    const y = val.getFullYear() - 2018;
    return `R${y}.${val.getMonth() + 1}.${val.getDate()}`;
  }
  const m = String(val).match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) {
    const y = parseInt(m[1], 10) - 2018;
    return `R${y}.${parseInt(m[2], 10)}.${parseInt(m[3], 10)}`;
  }
  return String(val).split(" ")[0];
}
