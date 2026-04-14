/*******************************************************
 * 請求書_自動生成.gs（担当者選択・作成者表示対応版）
 *******************************************************/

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

  // ── ②対象期間を入力 ──
  const res = ui.prompt(
    "📋 請求書作成",
    "対象期間を入力してください（例: 2026/3/20〜2026/4/2）",
    ui.ButtonSet.OK_CANCEL
  );
  if (res.getSelectedButton() !== ui.Button.OK) return;

  const period = _parsePeriodInput2_(res.getResponseText().trim());
  if (!period) {
    ui.alert("⚠️ 形式が正しくありません。\n例: 2026/3/20〜2026/4/2");
    return;
  }

  const { startDate, endDate } = period;
  const periodLabel = `${_formatYmd2_(startDate)}〜${_formatYmd2_(endDate)}`;
  const monthSheets = _enumerateMonthSheets2_(ss, startDate, endDate);

  if (monthSheets.length === 0) {
    ui.alert("⚠️ 対象期間に対応する月次シートが見つかりません。");
    return;
  }

  // ── データ取得 ──
  const items = monthSheets.flatMap(sh => _getItemsFromMonthly_(sh, startDate, endDate));
  if (items.length === 0) {
    ui.alert("対象期間の請求対象データがありませんでした。");
    return;
  }

  const totalFare = items.reduce((s, r) => s + r.fare, 0);
  const totalTax  = items.reduce((s, r) => s + r.tax,  0);
  const totalAll  = totalFare + totalTax;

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
  const title     = `請求書_${Utilities.formatDate(startDate, "Asia/Tokyo", "yyyyMMdd")}_${Utilities.formatDate(endDate, "Asia/Tokyo", "yyyyMMdd")}`;
  const invoiceSS = SpreadsheetApp.create(title);

  // 表紙シートを構築
  const coverSh = invoiceSS.getActiveSheet();
  _buildCoverSheet2_(coverSh, items, endDate.getFullYear(), endDate.getMonth() + 1, totalFare, totalTax, totalAll, staffName);

  // 角印を挿入
  _insertStamp_(coverSh);

  // 明細シートを構築
  const pages = _chunk2_(items, INV2.ROWS_PER_PAGE);
  pages.forEach((pageData, i) => {
    _buildDetailSheet2_(
      invoiceSS.insertSheet(`明細${i + 1}`),
      pageData, i, pages.length, endDate.getFullYear(), endDate.getMonth() + 1, staffName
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
 * 月次シートからデータを取得・整形
 *******************************************************/
function _getItemsFromMonthly_(sh, startDate, endDate) {
  const lastRow = sh.getLastRow();
  if (lastRow < INV2.DATA_START_ROW) return [];

  const numRows = lastRow - INV2.DATA_START_ROW + 1;
  const lastCol = Math.max(
    INV2.COL_STATUS, INV2.COL_ADDRESS,
    INV2.COL_VEHICLE, INV2.COL_DATE
  );
  const data = sh.getRange(INV2.DATA_START_ROW, 1, numRows, lastCol).getValues();

  const items = [];
  for (const row of data) {
    const status  = _toStr_(row[INV2.COL_STATUS  - 1]);
    const address = _toStr_(row[INV2.COL_ADDRESS  - 1]);
    const vehicle = _toStr_(row[INV2.COL_VEHICLE  - 1]);
    const dateVal =          row[INV2.COL_DATE    - 1];
    const rowDate = _toDateObj2_(dateVal);

    if (status.includes("キャンセル")) continue;
    if (!vehicle && !address) continue;
    if (!rowDate) continue;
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
function _buildCoverSheet2_(sh, items, year, month, totalFare, totalTax, totalAll, staffName) {
  const navy   = `#${INV2.COLOR_NAVY}`;
  const wareki = _toWareki_(year, month);

  sh.setName("表紙");
  sh.setHiddenGridlines(true);

  [40, 90, 90, 90, 90, 90, 90, 90, 90, 40].forEach((w, i) =>
    sh.setColumnWidth(i + 1, w)
  );

  // 行高（立替金請求書と同バランス）
  sh.setRowHeight(1,  18);
  sh.setRowHeight(2,  52);
  sh.setRowHeight(3,  22);
  sh.setRowHeight(4,  20);
  sh.setRowHeight(5,  20);
  sh.setRowHeight(6,  18);
  sh.setRowHeight(7,  18);
  sh.setRowHeight(8,  30);
  sh.setRowHeight(9,  18);
  sh.setRowHeight(10, 8);
  sh.setRowHeight(11, 52);
  sh.setRowHeight(12, 10);
  sh.setRowHeight(13, 14);
  sh.setRowHeight(14, 26);
  sh.setRowHeight(15, 20);
  sh.setRowHeight(16, 20);
  sh.setRowHeight(17, 14);
  sh.setRowHeight(18, 22);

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
  sh.getRange("B11:C11").merge()
    .setValue("今回御請求金額")
    .setFontSize(11).setFontWeight("bold")
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, true, true, true, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sh.getRange("D11:I11").merge()
    .setValue(`¥ ${totalAll.toLocaleString()}`)
    .setFontSize(22).setFontWeight("bold").setFontColor(navy)
    .setBackground(`#${INV2.COLOR_LIGHT}`)
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, true, true, true, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // 内訳（行13）
  sh.getRange("B13:I13").merge()
    .setValue(
      `（内訳）　課税対象 ¥${totalFare.toLocaleString()}` +
      `　消費税10% ¥${totalTax.toLocaleString()}`
    )
    .setFontSize(9).setFontColor("#555555").setHorizontalAlignment("center");

  // 備考（行14〜16）
  sh.getRange("B14:I14").merge()
    .setValue(`＜ご請求内容＞　${wareki}分　自転車回収業務`).setFontSize(11);
  sh.getRange("B15:I15").merge()
    .setValue("詳細は別紙明細をご確認ください。")
    .setFontSize(10).setFontColor("#555555");
  sh.getRange("B16:I16").merge()
    .setValue(`件数：${items.length} 件`)
    .setFontSize(10).setFontColor("#555555");

  // 振込先（行18）
  sh.getRange("B18:I18").merge()
    .setValue(`【振込先】${INV2.BANK_INFO}`)
    .setFontSize(10).setFontColor("#333333");

  // 左右余白を印刷範囲に含める（中央寄せを安定化）
  sh.getRange("A1").setValue(" ").setFontColor("#FFFFFF");
  sh.getRange("J1").setValue(" ").setFontColor("#FFFFFF");
}


/*******************************************************
 * 明細シートを構築
 *******************************************************/
function _buildDetailSheet2_(sh, pageData, pageIdx, totalPages, year, month, staffName) {
  const navy   = "#000000";
  const wareki = _toWareki_(year, month);
  const FIXED  = INV2.ROWS_PER_PAGE;

  sh.setHiddenGridlines(true);

  [40, 100, 100, 350, 100, 100, 100, 40].forEach((w, i) =>
    sh.setColumnWidth(i + 1, w)
  );
  sh.setRowHeight(1, 8);
  sh.setRowHeight(2, 34);
  sh.setRowHeight(3, 20);

  // タイトル（左）／作成者（右）
  sh.getRange("B2:D2").merge()
    .setValue(`請求書　明細　（${pageIdx + 1}/${totalPages}ページ）　${wareki}分`)
    .setFontSize(12).setFontWeight("bold")
        .setFontColor("#000000").setBackground("#FFFFFF")
    .setHorizontalAlignment("left").setVerticalAlignment("middle");
  sh.getRange("E2:G2").merge()
    .setValue(`作成者：${staffName}`)
    .setFontSize(10).setFontWeight("bold")
        .setFontColor("#000000").setBackground("#FFFFFF")
    .setHorizontalAlignment("right").setVerticalAlignment("middle");

  // ヘッダー行
  sh.getRange(3, 2, 1, 6)
    .setValues([["年月日", "車両番号", "回収場所（住所）", "課税対象", "消費税10%", "合　計"]])
    .setFontSize(9).setFontWeight("bold")
        .setFontColor("#000000").setBackground("#FFFFFF")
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
         .setFontColor("#000000").setBackground("#FFFFFF")
         .setBorder(true, true, true, true, false, true, "#000000", brd);
    if (numFmt) range.setNumberFormat(numFmt);
  };

  styleCol(sh.getRange(dataStart, 2, FIXED, 1).setValues(dateVals),    "center", null);
  styleCol(sh.getRange(dataStart, 3, FIXED, 1).setValues(vehicleVals), "center", null);
  styleCol(sh.getRange(dataStart, 4, FIXED, 1).setValues(addressVals), "left",   null);
  styleCol(sh.getRange(dataStart, 5, FIXED, 1).setValues(fareVals),    "right",  "#,##0");
  styleCol(sh.getRange(dataStart, 6, FIXED, 1).setValues(taxVals),     "right",  "#,##0");
  styleCol(sh.getRange(dataStart, 7, FIXED, 1).setValues(totalVals),   "right",  "#,##0");

  // 小計行
  const sumRow = dataEnd + 1;
  sh.setRowHeight(sumRow, 22);

  sh.getRange(sumRow, 2, 1, 3).merge()
    .setValue("小計（このページ）")
    .setFontSize(10).setFontWeight("bold")
        .setFontColor("#000000").setBackground("#FFFFFF")
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, true, true, true, false, false,
               "#000000", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  [[5, "E"], [6, "F"], [7, "G"]].forEach(([col, letter]) => {
    sh.getRange(sumRow, col)
      .setFormula(`=SUM(${letter}${dataStart}:${letter}${dataEnd})`)
      .setFontSize(10).setFontWeight("bold")
          .setFontColor("#000000").setBackground("#FFFFFF")
      .setHorizontalAlignment("right").setVerticalAlignment("middle")
      .setNumberFormat("#,##0")
      .setBorder(true, true, true, true, false, false,
                 "#000000", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });

  // 外枠（ヘッダー行〜小計行。タイトル行は囲まない）
  sh.getRange(3, 2, sumRow - 2, 6)
    .setBorder(true, true, true, true, null, null,
               navy, SpreadsheetApp.BorderStyle.SOLID_THICK);

  // 左右余白を印刷範囲に含める（中央寄せを安定化）
  sh.getRange("A1").setValue(" ").setFontColor("#FFFFFF");
  sh.getRange("H1").setValue(" ").setFontColor("#FFFFFF");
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
      "&pagenumbers=false&gridlines=false&fzr=false" +
      "&top_margin=0.50&bottom_margin=0.50&left_margin=0.50&right_margin=0.50";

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
function _toStr_(val) {
  if (val === null || val === undefined) return "";
  return String(val).trim();
}

function _parsePeriodInput2_(text) {
  const m = String(text || "").trim()
    .match(/^(\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2})\s*[〜～~\-]\s*(\d{4}[\/\-]\d{1,2}[\/\-]\d{1,2})$/);
  if (!m) return null;

  const startDate = _toDateObj2_(m[1]);
  const endDate   = _toDateObj2_(m[2]);
  if (!startDate || !endDate || startDate > endDate) return null;

  return { startDate, endDate };
}

function _toDateObj2_(val) {
  if (!val && val !== 0) return null;
  let d = null;
  if (val instanceof Date) {
    d = new Date(val);
  } else if (typeof val === "number" && isFinite(val)) {
    d = new Date(Math.round((val - 25569) * 86400 * 1000));
  } else {
    d = new Date(String(val).trim());
  }
  if (!d || isNaN(d)) return null;
  d.setHours(0, 0, 0, 0);
  return d;
}

function _enumerateMonthSheets2_(ss, startDate, endDate) {
  const out = [];
  const d = new Date(startDate.getFullYear(), startDate.getMonth(), 1);
  const end = new Date(endDate.getFullYear(), endDate.getMonth(), 1);

  while (d <= end) {
    const name = `${d.getFullYear()}年${d.getMonth() + 1}月`;
    const sh = ss.getSheetByName(name);
    if (sh) out.push(sh);
    d.setMonth(d.getMonth() + 1);
  }
  return out;
}

function _formatYmd2_(date) {
  return Utilities.formatDate(date, "Asia/Tokyo", "yyyy/M/d");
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
