/*******************************************************
 * 請求書_期間指定.gs
 * K列の日付を基準に期間指定で請求書を生成しPDF保存する
 *
 * 【使い方】
 * 1. メニュー「請求書」→「入力シートを準備」で「請求書作成」シートを作成
 * 2. B2に開始日、B3に終了日を入力（例: 2026/04/21）
 * 3. メニュー「請求書」→「期間指定で作成」を実行
 *******************************************************/

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('請求書')
    .addItem('期間指定で作成', 'generateInvoiceByPeriod')
    .addSeparator()
    .addItem('入力シートを準備', 'createInvoiceInputSheet')
    .addToUi();
}

/**
 * 「請求書作成」入力シートを作成する
 */
function createInvoiceInputSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = '請求書作成';
  let sh = ss.getSheetByName(sheetName);

  if (sh) {
    SpreadsheetApp.getUi().alert('「請求書作成」シートはすでに存在します。');
    ss.setActiveSheet(sh);
    return;
  }

  sh = ss.insertSheet(sheetName);
  sh.getRange('A1').setValue('期間指定 請求書作成').setFontSize(14).setFontWeight('bold');
  sh.getRange('A2').setValue('開始日');
  sh.getRange('A3').setValue('終了日');
  sh.getRange('B2:B3').setNumberFormat('yyyy/MM/dd');
  sh.setColumnWidth(1, 80);
  sh.setColumnWidth(2, 130);

  ss.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert(
    '「請求書作成」シートを作成しました。\n' +
    'B2に開始日、B3に終了日を入力してください。\n' +
    '例：2026/04/21'
  );
}


/*******************************************************
 * メイン：期間指定で請求書を生成しPDF保存
 *******************************************************/
function generateInvoiceByPeriod() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // ── 入力シートから日付取得 ──
  let inputSh = ss.getSheetByName('請求書作成');
  if (!inputSh) {
    const resp = ui.alert(
      '⚠️ 入力シートがありません',
      '「請求書作成」シートが見つかりません。\n今すぐ作成しますか？',
      ui.ButtonSet.YES_NO
    );
    if (resp === ui.Button.YES) createInvoiceInputSheet();
    return;
  }

  const startRaw = inputSh.getRange('B2').getValue();
  const endRaw   = inputSh.getRange('B3').getValue();

  if (!startRaw || !endRaw) {
    ui.alert('⚠️ 開始日または終了日が未入力です。\n「請求書作成」シートのB2・B3に日付を入力してください。');
    return;
  }

  const startDate = _periodToDateOnly_(startRaw);
  const endDate   = _periodToDateOnly_(endRaw);

  if (!startDate || !endDate) {
    ui.alert('⚠️ 日付の形式が正しくありません。\n例：2026/04/21');
    return;
  }

  if (startDate > endDate) {
    ui.alert('⚠️ 開始日は終了日より前の日付を入力してください。');
    return;
  }

  // ── 担当者選択（既存関数を流用） ──
  const staffName = _selectStaff2_();
  if (!staffName) return;

  // ── 全月次シートから期間内データを収集 ──
  const items = [];
  for (const mSh of ss.getSheets()) {
    if (!SETTINGS.MONTHLY_NAME_REGEX.test(mSh.getName())) continue;
    const sheetItems = _getItemsByDateRange_(mSh, startDate, endDate);
    items.push(...sheetItems);
  }

  if (items.length === 0) {
    const fmt = d => `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()}`;
    ui.alert(
      '⚠️ 対象データが0件です。\n' +
      `期間：${fmt(startDate)} 〜 ${fmt(endDate)}\n` +
      '※ K列の日付・キャンセル状態を確認してください。'
    );
    return;
  }

  const totalFare = items.reduce((s, r) => s + r.fare, 0);
  const totalTax  = items.reduce((s, r) => s + r.tax,  0);
  const totalAll  = totalFare + totalTax;

  // ── 確認ダイアログ ──
  const fmtD = d => `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()}`;
  const confirmed = ui.alert(
    '📊 請求書作成の確認',
    `【期間：${fmtD(startDate)} 〜 ${fmtD(endDate)}】\n\n` +
    `担当者　　：${staffName}\n` +
    `対象件数　：${items.length} 件\n` +
    `課税対象　：¥${totalFare.toLocaleString()}\n` +
    `消費税(10%)：¥${totalTax.toLocaleString()}\n` +
    `──────────────\n` +
    `合計金額　：¥${totalAll.toLocaleString()}\n\n` +
    'この内容でPDFを作成しますか？',
    ui.ButtonSet.OK_CANCEL
  );
  if (confirmed !== ui.Button.OK) return;

  // ── スプレッドシートを新規作成 ──
  const startStr  = Utilities.formatDate(startDate, 'Asia/Tokyo', 'MMdd');
  const endStr    = Utilities.formatDate(endDate,   'Asia/Tokyo', 'MMdd');
  const yearMonth = `${startDate.getFullYear()}年${startDate.getMonth() + 1}月`;
  const title     = `請求書_${yearMonth}_${startStr}-${endStr}`;

  const invoiceSS = SpreadsheetApp.create(title);

  // 表紙
  const coverSh = invoiceSS.getActiveSheet();
  _buildPeriodCoverSheet_(coverSh, items, startDate, endDate, totalFare, totalTax, totalAll, staffName);
  _insertStamp_(coverSh); // 既存関数を流用

  // 明細（既存の _chunk2_ を流用）
  const pages = _chunk2_(items, INV2.ROWS_PER_PAGE);
  pages.forEach((pageData, i) => {
    _buildPeriodDetailSheet_(
      invoiceSS.insertSheet(`明細${i + 1}`),
      pageData, i, pages.length,
      startDate, endDate, staffName
    );
  });

  // ── PDF保存（既存の _savePdf2_ を流用） ──
  SpreadsheetApp.flush();
  Utilities.sleep(2000);
  const pdf = _savePdf2_(invoiceSS, title, staffName);

  DriveApp.getFileById(invoiceSS.getId()).setTrashed(true);

  ui.alert(
    pdf ? '✅ 完了' : '⚠️ 警告',
    pdf
      ? `PDFを保存しました！\n\n担当者：${staffName}\nファイル名:\n${pdf.getName()}`
      : 'PDF保存に失敗しました。\nApps Scriptのログを確認してください。',
    ui.ButtonSet.OK
  );
}


/*******************************************************
 * K列の日付を基準に期間内データを抽出
 *******************************************************/
function _getItemsByDateRange_(sh, startDate, endDate) {
  const lastRow  = sh.getLastRow();
  const startRow = SETTINGS.MONTHLY_START_ROW || 7;
  if (lastRow < startRow) return [];

  const COL_DATE    = INV2.COL_DATE;    // K = 11
  const COL_VEHICLE = INV2.COL_VEHICLE; // H = 8
  const COL_ADDRESS = INV2.COL_ADDRESS; // J = 10
  const COL_STATUS  = INV2.COL_STATUS;  // P = 16

  const numRows = lastRow - startRow + 1;
  const lastCol = Math.max(COL_STATUS, COL_ADDRESS, COL_VEHICLE, COL_DATE);
  const data = sh.getRange(startRow, 1, numRows, lastCol).getValues();

  const items = [];
  for (const row of data) {
    const status  = String(row[COL_STATUS  - 1] ?? '').trim();
    const address = String(row[COL_ADDRESS  - 1] ?? '').trim();
    const vehicle = String(row[COL_VEHICLE  - 1] ?? '').trim();
    const dateVal =        row[COL_DATE    - 1];

    if (status.includes('キャンセル')) continue;
    if (!vehicle && !address) continue;
    if (!dateVal) continue;

    // K列の日付を Date 型に変換して期間比較
    const rowDate = _periodToDateOnly_(dateVal);
    if (!rowDate) continue;
    if (rowDate < startDate || rowDate > endDate) continue;

    const fare = _getFare_(address); // 既存関数を流用
    const tax  = Math.round(fare * 0.1);

    items.push({
      date   : _formatDateVal2_(dateVal), // 既存関数を流用
      vehicle: vehicle || '番号不明',
      address: _cleanAddress_(address),   // 既存関数を流用
      fare,
      tax,
      total  : fare + tax,
    });
  }

  return items;
}


/*******************************************************
 * 値を時刻なし Date 型に変換
 *******************************************************/
function _periodToDateOnly_(val) {
  if (!val) return null;
  if (val instanceof Date) {
    return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return null;
}


/*******************************************************
 * 期間の和暦ラベルを生成
 *******************************************************/
function _toPeriodWareki_(startDate, endDate) {
  const toW = (y, m) => y >= 2019 ? `令和${y - 2018}年${m}月` : `${y}年${m}月`;
  const sy = startDate.getFullYear(), sm = startDate.getMonth() + 1;
  const ey = endDate.getFullYear(),   em = endDate.getMonth() + 1;
  return (sy === ey && sm === em)
    ? toW(sy, sm)
    : `${toW(sy, sm)}〜${toW(ey, em)}`;
}


/*******************************************************
 * 期間版：表紙シートを構築
 *******************************************************/
function _buildPeriodCoverSheet_(sh, items, startDate, endDate, totalFare, totalTax, totalAll, staffName) {
  const navy        = `#${INV2.COLOR_NAVY}`;
  const fmtD        = d => `${d.getFullYear()}年${d.getMonth() + 1}月${d.getDate()}日`;
  const periodLabel = `${fmtD(startDate)}〜${fmtD(endDate)}`;
  const wareki      = _toPeriodWareki_(startDate, endDate);

  sh.setName('表紙');
  sh.setHiddenGridlines(true);

  [20, 90, 90, 90, 90, 90, 90, 90, 90, 20].forEach((w, i) =>
    sh.setColumnWidth(i + 1, w)
  );
  sh.setRowHeight(1,  8);
  sh.setRowHeight(2,  50);
  sh.setRowHeight(3,  10);
  sh.setRowHeight(4,  20);
  sh.setRowHeight(5,  20);
  sh.setRowHeight(6,  20);
  sh.setRowHeight(7,  20);
  sh.setRowHeight(8,  30);
  sh.setRowHeight(9,  18);
  sh.setRowHeight(10, 8);
  sh.setRowHeight(11, 65);
  sh.setRowHeight(12, 10);
  sh.setRowHeight(13, 22);
  sh.setRowHeight(14, 10);
  sh.setRowHeight(15, 22);
  sh.setRowHeight(16, 22);
  sh.setRowHeight(17, 22);
  sh.setRowHeight(18, 10);
  sh.setRowHeight(19, 22);

  sh.getRange('B2:I2').merge()
    .setValue('請　求　書')
    .setFontFamily('Arial').setFontSize(20).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground(navy)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy年M月d日');
  sh.getRange('F3:I3').merge()
    .setValue(`発行日：${today}`)
    .setFontSize(9).setFontColor('#555555').setHorizontalAlignment('right');

  [
    ['B5:E5', INV2.CLIENT_POSTAL,          9,  false],
    ['B6:F6', INV2.CLIENT_ADDR1,           9,  false],
    ['B7:F7', INV2.CLIENT_ADDR2,           9,  false],
    ['B8:F8', INV2.CLIENT_NAME + '　御中', 14, true ],
  ].forEach(([rng, val, sz, bold]) =>
    sh.getRange(rng).merge().setValue(val)
      .setFontFamily('Arial').setFontSize(sz)
      .setFontWeight(bold ? 'bold' : 'normal')
  );

  [
    ['G5:I5', INV2.COMPANY_NAME, 13, true,  navy,      'right'],
    ['G6:I6', INV2.COMPANY_REG,   9, false, '#555555', 'right'],
    ['G7:I7', INV2.COMPANY_ADDR,  9, false, '#555555', 'right'],
    ['G8:I8', INV2.COMPANY_TEL,   9, false, '#555555', 'right'],
  ].forEach(([rng, val, sz, bold, color, align]) =>
    sh.getRange(rng).merge().setValue(val)
      .setFontSize(sz).setFontWeight(bold ? 'bold' : 'normal')
      .setFontColor(color).setHorizontalAlignment(align)
  );

  sh.getRange('G9:I9').merge()
    .setValue(`作成者：${staffName}`)
    .setFontSize(9).setFontColor('#555555').setHorizontalAlignment('right');

  sh.getRange('B10:I10')
    .setBorder(false, false, true, false, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sh.getRange('B11:D11').merge()
    .setValue('今回御請求金額')
    .setFontSize(11).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sh.getRange('E11:H11').merge()
    .setValue(`¥ ${totalAll.toLocaleString()}`)
    .setFontSize(22).setFontWeight('bold').setFontColor(navy)
    .setBackground(`#${INV2.COLOR_LIGHT}`)
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, false, true, true, false, false,
               navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  sh.getRange('B13:I13').merge()
    .setValue(
      `（内訳）　課税対象 ¥${totalFare.toLocaleString()}` +
      `　消費税10% ¥${totalTax.toLocaleString()}`
    )
    .setFontSize(9).setFontColor('#555555').setHorizontalAlignment('center');

  sh.getRange('B15:I15').merge()
    .setValue(`＜ご請求内容＞　${wareki}　自転車回収業務`).setFontSize(10);
  sh.getRange('B16:I16').merge()
    .setValue(`対象期間：${periodLabel}`)
    .setFontSize(9).setFontColor('#555555');
  sh.getRange('B17:I17').merge()
    .setValue(`件数：${items.length} 件`)
    .setFontSize(9).setFontColor('#555555');

  sh.getRange('B19:I19').merge()
    .setValue(`【振込先】${INV2.BANK_INFO}`)
    .setFontSize(9).setFontColor('#333333');
}


/*******************************************************
 * 期間版：明細シートを構築
 *******************************************************/
function _buildPeriodDetailSheet_(sh, pageData, pageIdx, totalPages, startDate, endDate, staffName) {
  const navy  = `#${INV2.COLOR_NAVY}`;
  const label = _toPeriodWareki_(startDate, endDate);
  const FIXED = INV2.ROWS_PER_PAGE;

  sh.setHiddenGridlines(true);
  [15, 100, 100, 350, 100, 100, 100, 15].forEach((w, i) =>
    sh.setColumnWidth(i + 1, w)
  );
  sh.setRowHeight(1, 8);
  sh.setRowHeight(2, 34);
  sh.setRowHeight(3, 20);

  sh.getRange('B2:D2').merge()
    .setValue(`請求書　明細　（${pageIdx + 1}/${totalPages}ページ）　${label}`)
    .setFontSize(12).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground(navy)
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  sh.getRange('E2:G2').merge()
    .setValue(`作成者：${staffName}`)
    .setFontSize(10).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground(navy)
    .setHorizontalAlignment('right').setVerticalAlignment('middle');

  sh.getRange(3, 2, 1, 6)
    .setValues([['年月日', '車両番号', '回収場所（住所）', '課税対象', '消費税10%', '合　計']])
    .setFontSize(9).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground(navy)
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, false,
               '#999999', SpreadsheetApp.BorderStyle.SOLID);

  const dateVals = [], vehicleVals = [], addressVals = [];
  const fareVals = [], taxVals     = [], totalVals   = [];

  for (let i = 0; i < FIXED; i++) {
    const r = pageData[i];
    dateVals.push(   [r ? r.date    : '']);
    vehicleVals.push([r ? r.vehicle : '']);
    addressVals.push([r ? r.address : '']);
    fareVals.push(   [r ? r.fare    : '']);
    taxVals.push(    [r ? r.tax     : '']);
    totalVals.push(  [r ? r.total   : '']);
    sh.setRowHeight(4 + i, 17);
  }

  const dataStart = 4;
  const dataEnd   = 3 + FIXED;
  const brd       = SpreadsheetApp.BorderStyle.SOLID;

  const styleCol = (range, align, numFmt) => {
    range.setFontSize(9).setHorizontalAlignment(align).setVerticalAlignment('middle')
         .setBorder(true, true, true, true, false, true, '#CCCCCC', brd);
    if (numFmt) range.setNumberFormat(numFmt);
  };

  styleCol(sh.getRange(dataStart, 2, FIXED, 1).setValues(dateVals),    'center', null);
  styleCol(sh.getRange(dataStart, 3, FIXED, 1).setValues(vehicleVals), 'center', null);
  styleCol(sh.getRange(dataStart, 4, FIXED, 1).setValues(addressVals), 'left',   null);
  styleCol(sh.getRange(dataStart, 5, FIXED, 1).setValues(fareVals),    'right',  '#,##0');
  styleCol(sh.getRange(dataStart, 6, FIXED, 1).setValues(taxVals),     'right',  '#,##0');
  styleCol(sh.getRange(dataStart, 7, FIXED, 1).setValues(totalVals),   'right',  '#,##0');

  for (let i = 0; i < FIXED; i++) {
    const bg = i % 2 === 0 ? `#${INV2.COLOR_ALT}` : '#FFFFFF';
    sh.getRange(dataStart + i, 2, 1, 6).setBackground(bg);
  }

  const sumRow = dataEnd + 1;
  sh.setRowHeight(sumRow, 22);
  sh.getRange(sumRow, 2, 1, 3).merge()
    .setValue('小計（このページ）')
    .setFontSize(10).setFontWeight('bold')
    .setFontColor('#FFFFFF').setBackground(navy)
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setBorder(true, true, true, true, false, false,
               '#999999', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  [[5, 'E'], [6, 'F'], [7, 'G']].forEach(([col, letter]) => {
    sh.getRange(sumRow, col)
      .setFormula(`=SUM(${letter}${dataStart}:${letter}${dataEnd})`)
      .setFontSize(10).setFontWeight('bold')
      .setFontColor('#FFFFFF').setBackground(navy)
      .setHorizontalAlignment('right').setVerticalAlignment('middle')
      .setNumberFormat('#,##0')
      .setBorder(true, true, true, true, false, false,
                 '#999999', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });

  sh.getRange(2, 2, sumRow - 1, 6)
    .setBorder(true, true, true, true, null, null,
               navy, SpreadsheetApp.BorderStyle.SOLID_THICK);
}
