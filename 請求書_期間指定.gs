/*******************************************************
 * 請求書_期間指定.gs  ── 完全スタンドアロン版
 * K列の日付を基準に期間指定で請求書を生成しPDF保存する
 * ※ このファイル単体で動作します（外部ファイル不要）
 *
 * 【使い方】
 * 1. メニュー「請求書」→「入力シートを準備」で「請求書作成」シートを作成
 * 2. B2に開始日、B3に終了日を入力（例: 2026/04/21）
 * 3. メニュー「請求書」→「期間指定で作成」を実行
 *******************************************************/

// ===================================================
// ★ 設定：ここだけ書き換えてください
// ===================================================
const INV_P = {

  // 【担当者リスト】
  STAFF_LIST    : ["松井友廣", "芝真", "江森綾子"],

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

  // 【PDF保存先フォルダID】
  OUTPUT_FOLDER_ID : "1-lw5H-kQWnyd0p9vEZjgkD-5_h-N8DMc",

  // 【角印画像のファイルID（不要なら空欄 "" にする）】
  STAMP_FILE_ID : "1euM11NW7PxBew9W4AOW7j0Ta3DeYvEOR",

  // 【月次シートの列番号（A=1, B=2 …）】
  COL_DATE      : 11,  // K列：回収日
  COL_VEHICLE   : 8,   // H列：車両番号
  COL_ADDRESS   : 10,  // J列：住所
  COL_STATUS    : 16,  // P列：ステータス（キャンセル判定）
  DATA_START_ROW: 7,   // データ開始行

  // 【1ページあたりの明細行数】
  ROWS_PER_PAGE : 30,

  // 【色設定】
  COLOR_NAVY  : "#1A3A5C",
  COLOR_LIGHT : "#E8F2FA",
  COLOR_ALT   : "#F5F8FC",
};
// ===================================================

// 料金表
const IP_FARE            = { STANDARD: 1850, AREA1: 4000, YOKOHAMA: 7500, AREA2: 8500 };
const IP_AREA1_PREFIXES  = ["川口市", "川崎市"];
const IP_AREA2_KEYWORDS  = ["エリア2"];
const IP_MONTHLY_REGEX   = /^\d{4}年\d{1,2}月$/;


/*******************************************************
 * カスタムメニューを追加
 *******************************************************/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("請求書")
    .addItem("期間指定で作成", "generateInvoiceByPeriod")
    .addSeparator()
    .addItem("入力シートを準備", "createInvoiceInputSheet")
    .addToUi();
}

/*******************************************************
 * 「請求書作成」入力シートを準備する
 *******************************************************/
function createInvoiceInputSheet() {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = "請求書作成";
  let   sh        = ss.getSheetByName(sheetName);

  if (sh) {
    SpreadsheetApp.getUi().alert("「請求書作成」シートはすでに存在します。");
    ss.setActiveSheet(sh);
    return;
  }

  sh = ss.insertSheet(sheetName);
  sh.getRange("A1").setValue("期間指定 請求書作成").setFontSize(14).setFontWeight("bold");
  sh.getRange("A2").setValue("開始日");
  sh.getRange("A3").setValue("終了日");
  sh.getRange("B2:B3").setNumberFormat("yyyy/MM/dd");
  sh.setColumnWidth(1, 80);
  sh.setColumnWidth(2, 130);

  ss.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert(
    "「請求書作成」シートを作成しました。\n" +
    "B2に開始日、B3に終了日を入力してください。\n" +
    "例：2026/04/21"
  );
}


/*******************************************************
 * 担当者選択ダイアログ
 * 戻り値：選択された担当者名、キャンセル時は null
 *******************************************************/
function _ipSelectStaff_() {
  const ui      = SpreadsheetApp.getUi();
  const list    = INV_P.STAFF_LIST;
  const choices = list.map((name, i) => `${i + 1}. ${name}`).join("\n");

  const res = ui.prompt(
    "担当者を選択してください",
    `番号を入力してください：\n\n${choices}`,
    ui.ButtonSet.OK_CANCEL
  );

  if (res.getSelectedButton() !== ui.Button.OK) return null;

  const num = parseInt(res.getResponseText().trim(), 10);
  if (isNaN(num) || num < 1 || num > list.length) {
    ui.alert(`「${res.getResponseText()}」は無効な番号です。\n1〜${list.length} の数字を入力してください。`);
    return null;
  }

  return list[num - 1];
}


/*******************************************************
 * メイン：期間指定で請求書を生成しPDF保存
 *******************************************************/
function generateInvoiceByPeriod() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ── 入力シートから日付取得 ──
  let inputSh = ss.getSheetByName("請求書作成");
  if (!inputSh) {
    const resp = ui.alert(
      "⚠️ 入力シートがありません",
      "「請求書作成」シートが見つかりません。\n今すぐ作成しますか？",
      ui.ButtonSet.YES_NO
    );
    if (resp === ui.Button.YES) createInvoiceInputSheet();
    return;
  }

  const startRaw = inputSh.getRange("B2").getValue();
  const endRaw   = inputSh.getRange("B3").getValue();

  if (!startRaw || !endRaw) {
    ui.alert("⚠️ 開始日または終了日が未入力です。\nB2・B3に日付を入力してください。");
    return;
  }

  const startDate = _ipDateOnly_(startRaw);
  const endDate   = _ipDateOnly_(endRaw);

  if (!startDate || !endDate) {
    ui.alert("⚠️ 日付の形式が正しくありません。\n例：2026/04/21");
    return;
  }
  if (startDate > endDate) {
    ui.alert("⚠️ 開始日は終了日より前の日付を入力してください。");
    return;
  }

  // ── 担当者選択 ──
  const staffName = _ipSelectStaff_();
  if (!staffName) return;

  // ── 全月次シートから期間内データを収集 ──
  const items = [];
  for (const mSh of ss.getSheets()) {
    if (!IP_MONTHLY_REGEX.test(mSh.getName())) continue;
    items.push(..._ipGetItems_(mSh, startDate, endDate));
  }

  if (items.length === 0) {
    const f = d => `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()}`;
    ui.alert(
      "⚠️ 対象データが0件です。\n" +
      `期間：${f(startDate)} 〜 ${f(endDate)}\n` +
      "※ K列の日付・キャンセル状態を確認してください。"
    );
    return;
  }

  const totalFare = items.reduce((s, r) => s + r.fare, 0);
  const totalTax  = items.reduce((s, r) => s + r.tax,  0);
  const totalAll  = totalFare + totalTax;

  // ── 確認ダイアログ ──
  const f = d => `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()}`;
  const ok = ui.alert(
    "📊 請求書作成の確認",
    `【期間：${f(startDate)} 〜 ${f(endDate)}】\n\n` +
    `担当者　　：${staffName}\n` +
    `対象件数　：${items.length} 件\n` +
    `課税対象　：¥${totalFare.toLocaleString()}\n` +
    `消費税(10%)：¥${totalTax.toLocaleString()}\n` +
    `──────────────\n` +
    `合計金額　：¥${totalAll.toLocaleString()}\n\n` +
    "この内容でPDFを作成しますか？",
    ui.ButtonSet.OK_CANCEL
  );
  if (ok !== ui.Button.OK) return;

  // ── スプレッドシートを新規作成 ──
  const startStr  = Utilities.formatDate(startDate, "Asia/Tokyo", "MMdd");
  const endStr    = Utilities.formatDate(endDate,   "Asia/Tokyo", "MMdd");
  const yearMonth = `${startDate.getFullYear()}年${startDate.getMonth() + 1}月`;
  const title     = `請求書_${yearMonth}_${startStr}-${endStr}`;

  const invoiceSS = SpreadsheetApp.create(title);
  const coverSh   = invoiceSS.getActiveSheet();

  _ipBuildCover_(coverSh, items, startDate, endDate, totalFare, totalTax, totalAll, staffName);
  _ipInsertStamp_(coverSh);

  const pages = _ipChunk_(items, INV_P.ROWS_PER_PAGE);
  pages.forEach((pageData, i) => {
    _ipBuildDetail_(
      invoiceSS.insertSheet(`明細${i + 1}`),
      pageData, i, pages.length,
      startDate, endDate, staffName
    );
  });

  SpreadsheetApp.flush();
  Utilities.sleep(2000);

  const pdf = _ipSavePdf_(invoiceSS, title, staffName);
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
 * 後方互換：_selectStaff2_ という名前でも呼べるようにする
 *******************************************************/
function _selectStaff2_() {
  return _ipSelectStaff_();
}


/*******************************************************
 * K列の日付を基準に期間内データを抽出
 *******************************************************/
function _ipGetItems_(sh, startDate, endDate) {
  const lastRow  = sh.getLastRow();
  const startRow = INV_P.DATA_START_ROW;
  if (lastRow < startRow) return [];

  const C_DATE = INV_P.COL_DATE;
  const C_VEH  = INV_P.COL_VEHICLE;
  const C_ADDR = INV_P.COL_ADDRESS;
  const C_STAT = INV_P.COL_STATUS;

  const numRows = lastRow - startRow + 1;
  const lastCol = Math.max(C_STAT, C_ADDR, C_VEH, C_DATE);
  const data    = sh.getRange(startRow, 1, numRows, lastCol).getValues();

  const items = [];
  for (const row of data) {
    const status  = String(row[C_STAT - 1] ?? "").trim();
    const address = String(row[C_ADDR - 1] ?? "").trim();
    const vehicle = String(row[C_VEH  - 1] ?? "").trim();
    const dateVal =        row[C_DATE - 1];

    if (status.includes("キャンセル")) continue;
    if (!vehicle && !address) continue;
    if (!dateVal) continue;

    const rowDate = _ipDateOnly_(dateVal);
    if (!rowDate) continue;
    if (rowDate < startDate || rowDate > endDate) continue;

    const fare = _ipFare_(address);
    const tax  = Math.round(fare * 0.1);

    items.push({
      date   : _ipFormatDate_(dateVal),
      vehicle: vehicle || "番号不明",
      address: _ipCleanAddr_(address),
      fare,
      tax,
      total  : fare + tax,
    });
  }
  return items;
}


/*******************************************************
 * 表紙シートを構築
 *******************************************************/
function _ipBuildCover_(sh, items, startDate, endDate, totalFare, totalTax, totalAll, staffName) {
  const navy        = INV_P.COLOR_NAVY;
  const fmtD        = d => `${d.getFullYear()}年${d.getMonth() + 1}月${d.getDate()}日`;
  const periodLabel = `${fmtD(startDate)}〜${fmtD(endDate)}`;
  const wareki      = _ipWareki_(startDate, endDate);

  sh.setName("表紙");
  sh.setHiddenGridlines(true);

  [20, 90, 90, 90, 90, 90, 90, 90, 90, 20].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  [[1,8],[2,50],[3,10],[4,20],[5,20],[6,20],[7,20],[8,30],
   [9,18],[10,8],[11,65],[12,10],[13,22],[14,10],[15,22],
   [16,22],[17,22],[18,10],[19,22]]
    .forEach(([r, h]) => sh.setRowHeight(r, h));

  sh.getRange("B2:I2").merge()
    .setValue("請　求　書")
    .setFontFamily("Arial").setFontSize(20).setFontWeight("bold")
    .setFontColor("#FFFFFF").setBackground(navy)
    .setHorizontalAlignment("center").setVerticalAlignment("middle");

  const today = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy年M月d日");
  sh.getRange("F3:I3").merge()
    .setValue(`発行日：${today}`)
    .setFontSize(9).setFontColor("#555555").setHorizontalAlignment("right");

  [
    ["B5:E5", INV_P.CLIENT_POSTAL,          9,  false],
    ["B6:F6", INV_P.CLIENT_ADDR1,           9,  false],
    ["B7:F7", INV_P.CLIENT_ADDR2,           9,  false],
    ["B8:F8", INV_P.CLIENT_NAME + "　御中", 14, true ],
  ].forEach(([rng, val, sz, bold]) =>
    sh.getRange(rng).merge().setValue(val)
      .setFontFamily("Arial").setFontSize(sz)
      .setFontWeight(bold ? "bold" : "normal")
  );

  [
    ["G5:I5", INV_P.COMPANY_NAME, 13, true,  navy,      "right"],
    ["G6:I6", INV_P.COMPANY_REG,   9, false, "#555555", "right"],
    ["G7:I7", INV_P.COMPANY_ADDR,  9, false, "#555555", "right"],
    ["G8:I8", INV_P.COMPANY_TEL,   9, false, "#555555", "right"],
  ].forEach(([rng, val, sz, bold, color, align]) =>
    sh.getRange(rng).merge().setValue(val)
      .setFontSize(sz).setFontWeight(bold ? "bold" : "normal")
      .setFontColor(color).setHorizontalAlignment(align)
  );

  sh.getRange("G9:I9").merge()
    .setValue(`作成者：${staffName}`)
    .setFontSize(9).setFontColor("#555555").setHorizontalAlignment("right");

  sh.getRange("B10:I10")
    .setBorder(false, false, true, false, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sh.getRange("B11:D11").merge()
    .setValue("今回御請求金額")
    .setFontSize(11).setFontWeight("bold")
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, true, true, true, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sh.getRange("E11:H11").merge()
    .setValue(`¥ ${totalAll.toLocaleString()}`)
    .setFontSize(22).setFontWeight("bold").setFontColor(navy)
    .setBackground(INV_P.COLOR_LIGHT)
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, false, true, true, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sh.getRange("B13:I13").merge()
    .setValue(
      `（内訳）　課税対象 ¥${totalFare.toLocaleString()}` +
      `　消費税10% ¥${totalTax.toLocaleString()}`
    )
    .setFontSize(9).setFontColor("#555555").setHorizontalAlignment("center");

  sh.getRange("B15:I15").merge()
    .setValue(`＜ご請求内容＞　${wareki}　自転車回収業務`).setFontSize(10);
  sh.getRange("B16:I16").merge()
    .setValue(`対象期間：${periodLabel}`)
    .setFontSize(9).setFontColor("#555555");
  sh.getRange("B17:I17").merge()
    .setValue(`件数：${items.length} 件`)
    .setFontSize(9).setFontColor("#555555");

  sh.getRange("B19:I19").merge()
    .setValue(`【振込先】${INV_P.BANK_INFO}`)
    .setFontSize(9).setFontColor("#333333");
}


/*******************************************************
 * 明細シートを構築
 *******************************************************/
function _ipBuildDetail_(sh, pageData, pageIdx, totalPages, startDate, endDate, staffName) {
  const navy  = INV_P.COLOR_NAVY;
  const label = _ipWareki_(startDate, endDate);
  const FIXED = INV_P.ROWS_PER_PAGE;

  sh.setHiddenGridlines(true);
  [15, 100, 100, 350, 100, 100, 100, 15].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setRowHeight(1, 8);
  sh.setRowHeight(2, 34);
  sh.setRowHeight(3, 20);

  sh.getRange("B2:D2").merge()
    .setValue(`請求書　明細　（${pageIdx + 1}/${totalPages}ページ）　${label}`)
    .setFontSize(12).setFontWeight("bold")
    .setFontColor("#FFFFFF").setBackground(navy)
    .setHorizontalAlignment("left").setVerticalAlignment("middle");
  sh.getRange("E2:G2").merge()
    .setValue(`作成者：${staffName}`)
    .setFontSize(10).setFontWeight("bold")
    .setFontColor("#FFFFFF").setBackground(navy)
    .setHorizontalAlignment("right").setVerticalAlignment("middle");

  sh.getRange(3, 2, 1, 6)
    .setValues([["年月日", "車両番号", "回収場所（住所）", "課税対象", "消費税10%", "合　計"]])
    .setFontSize(9).setFontWeight("bold")
    .setFontColor("#FFFFFF").setBackground(navy)
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, true, true, true, true, false,
               "#999999", SpreadsheetApp.BorderStyle.SOLID);

  const dateVals = [], vehVals = [], addrVals = [];
  const fareVals = [], taxVals = [], totalVals = [];
  for (let i = 0; i < FIXED; i++) {
    const r = pageData[i];
    dateVals.push( [r ? r.date    : ""]);
    vehVals.push(  [r ? r.vehicle : ""]);
    addrVals.push( [r ? r.address : ""]);
    fareVals.push( [r ? r.fare    : ""]);
    taxVals.push(  [r ? r.tax     : ""]);
    totalVals.push([r ? r.total   : ""]);
    sh.setRowHeight(4 + i, 17);
  }

  const DS  = 4;
  const DE  = 3 + FIXED;
  const brd = SpreadsheetApp.BorderStyle.SOLID;
  const sc  = (rng, align, fmt) => {
    rng.setFontSize(9).setHorizontalAlignment(align).setVerticalAlignment("middle")
       .setBorder(true, true, true, true, false, true, "#CCCCCC", brd);
    if (fmt) rng.setNumberFormat(fmt);
  };

  sc(sh.getRange(DS, 2, FIXED, 1).setValues(dateVals),  "center", null);
  sc(sh.getRange(DS, 3, FIXED, 1).setValues(vehVals),   "center", null);
  sc(sh.getRange(DS, 4, FIXED, 1).setValues(addrVals),  "left",   null);
  sc(sh.getRange(DS, 5, FIXED, 1).setValues(fareVals),  "right",  "#,##0");
  sc(sh.getRange(DS, 6, FIXED, 1).setValues(taxVals),   "right",  "#,##0");
  sc(sh.getRange(DS, 7, FIXED, 1).setValues(totalVals), "right",  "#,##0");

  for (let i = 0; i < FIXED; i++) {
    sh.getRange(DS + i, 2, 1, 6)
      .setBackground(i % 2 === 0 ? INV_P.COLOR_ALT : "#FFFFFF");
  }

  const sumRow = DE + 1;
  sh.setRowHeight(sumRow, 22);
  sh.getRange(sumRow, 2, 1, 3).merge()
    .setValue("小計（このページ）")
    .setFontSize(10).setFontWeight("bold")
    .setFontColor("#FFFFFF").setBackground(navy)
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setBorder(true, true, true, true, false, false,
               "#999999", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  [["E", 5], ["F", 6], ["G", 7]].forEach(([letter, col]) => {
    sh.getRange(sumRow, col)
      .setFormula(`=SUM(${letter}${DS}:${letter}${DE})`)
      .setFontSize(10).setFontWeight("bold")
      .setFontColor("#FFFFFF").setBackground(navy)
      .setHorizontalAlignment("right").setVerticalAlignment("middle")
      .setNumberFormat("#,##0")
      .setBorder(true, true, true, true, false, false,
                 "#999999", SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });

  sh.getRange(2, 2, sumRow - 1, 6)
    .setBorder(true, true, true, true, null, null,
               navy, SpreadsheetApp.BorderStyle.SOLID_THICK);
}


/*******************************************************
 * ユーティリティ関数群
 *******************************************************/

/** 値を時刻なし Date 型に変換 */
function _ipDateOnly_(val) {
  if (!val) return null;
  if (val instanceof Date) return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  const m = String(val).trim().match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return null;
}

/** 期間の和暦ラベルを生成 */
function _ipWareki_(startDate, endDate) {
  const toW = (y, m) => y >= 2019 ? `令和${y - 2018}年${m}月` : `${y}年${m}月`;
  const sy = startDate.getFullYear(), sm = startDate.getMonth() + 1;
  const ey = endDate.getFullYear(),   em = endDate.getMonth() + 1;
  return (sy === ey && sm === em) ? toW(sy, sm) : `${toW(sy, sm)}〜${toW(ey, em)}`;
}

/** 住所から料金（税別）を判定 */
function _ipFare_(address) {
  if (!address) return IP_FARE.STANDARD;
  const a = address.trim();
  if (a.startsWith("横浜市")) return IP_FARE.YOKOHAMA;
  for (const p of IP_AREA1_PREFIXES) { if (a.startsWith(p)) return IP_FARE.AREA1; }
  for (const k of IP_AREA2_KEYWORDS) { if (a.includes(k))   return IP_FARE.AREA2; }
  if (a.includes("広域エリア") || a.includes("東京広域")) return IP_FARE.AREA1;
  return IP_FARE.STANDARD;
}

/** 住所を整形（番地まで抽出） */
function _ipCleanAddr_(address) {
  if (!address) return "";
  const m = address.match(/^(.+?\d+[-－]\d+(?:[-－]\d+)*)/);
  return m ? m[1].trim() : address.trim();
}

/** 日付を和暦表記に変換 */
function _ipFormatDate_(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return `R${val.getFullYear() - 2018}.${val.getMonth() + 1}.${val.getDate()}`;
  }
  const m = String(val).match(/(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) return `R${parseInt(m[1]) - 2018}.${parseInt(m[2])}.${parseInt(m[3])}`;
  return String(val).split(" ")[0];
}

/** 配列を n 件ずつ分割 */
function _ipChunk_(arr, size) {
  const out = [];
  for (let i = 0; i < arr.length; i += size) out.push(arr.slice(i, i + size));
  return out;
}


/*******************************************************
 * 角印を挿入（STAMP_FILE_ID が空の場合はスキップ）
 *******************************************************/
function _ipInsertStamp_(sh) {
  if (!INV_P.STAMP_FILE_ID) return;
  try {
    const blob = DriveApp.getFileById(INV_P.STAMP_FILE_ID).getBlob();
    const img  = sh.insertImage(blob, 9, 5);
    img.setWidth(100);
    img.setHeight(100);
    img.setAnchorCellXOffset(10);
    img.setAnchorCellYOffset(0);
  } catch (e) {
    console.log("角印の挿入をスキップしました（処理は継続）: " + e);
  }
}


/*******************************************************
 * PDFとしてDriveに保存
 * 保存先：OUTPUT_FOLDER_ID 内の担当者名フォルダ
 *******************************************************/
function _ipSavePdf_(ss, title, staffName) {
  try {
    const rootFolder  = DriveApp.getFolderById(INV_P.OUTPUT_FOLDER_ID);
    const staffFolder = _ipGetOrCreateFolder_(rootFolder, staffName);

    const url =
      `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?` +
      "exportFormat=pdf&format=pdf&size=A4&portrait=false" +
      "&fitw=true&sheetnames=false&printtitle=false" +
      "&pagenumbers=false&gridlines=false&fzr=false";

    const res = UrlFetchApp.fetch(url, {
      headers           : { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      muteHttpExceptions: true,
    });

    if (res.getResponseCode() !== 200) {
      console.error("PDF取得失敗: HTTP " + res.getResponseCode());
      return null;
    }

    const date     = Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd");
    const fileName = `${title}_${staffName}_${date}.pdf`;
    return staffFolder.createFile(res.getBlob().setName(fileName));

  } catch (e) {
    console.error("PDF保存エラー: " + e);
    return null;
  }
}


/*******************************************************
 * 指定名のフォルダを取得（なければ作成）
 *******************************************************/
function _ipGetOrCreateFolder_(parent, name) {
  const iter = parent.getFoldersByName(name);
  if (iter.hasNext()) return iter.next();
  return parent.createFolder(name);
}
