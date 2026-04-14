/*******************************************************
 * C,H,O列.gs（完全版・安定版）
 * - Form(例: Form_Responses2)
 *    C列: "選択なし" → 空欄
 *    H列: 返却ポート整形（英数字＋ハイフン、空白除去、大文字）
 *
 * - 月次(例: 2026年3月)
 *    J列: 住所整形（郵便番号/都道府県削除・丁目ハイフン等）※複数行コピペ対応
 *    O列: 立替精算入力 → 「YYYY年M月領収書」へ追記 + 薄緑 + メモ
 *         重複防止キー： `${sheetName}#${row}`（元行キー）
 *
 * 前提：
 * - SETTINGS は 設定.gs にある
 * - 共通関数（formatPortCode_ / formatAddressForMonthly_ 等）がある
 *******************************************************/

// ====== ここだけ最低限、なければ保険で定義 ======
const _DONE_COLOR_FALLBACK = "#C6EFCE";

/**
 * onEdit（このファイルは onEdit はこれ1本に統一）
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;

    const range = e.range;
    const sh = range.getSheet();
    const sheetName = sh.getName();

    const r0 = range.getRow();
    const nr = range.getNumRows();
    const c0 = range.getColumn();
    const nc = range.getNumColumns();
    const c1 = c0 + nc - 1;

    // 見出し行は無視
    if (r0 < 2) return;

    // 対象列（固定）
    const COL_C = 3;
    const COL_H = 8;
    const COL_J = 10;
    const COL_O = 15;

    const touchedC = (COL_C >= c0 && COL_C <= c1);
    const touchedH = (COL_H >= c0 && COL_H <= c1);
    const touchedJ = (COL_J >= c0 && COL_J <= c1);
    const touchedO = (COL_O >= c0 && COL_O <= c1);

    // どれも触ってないなら終了
    if (!touchedC && !touchedH && !touchedJ && !touchedO) return;

    // 判定
    const isForm = (sheetName === SETTINGS.FORM_SHEET_NAME);
    const isMonthly = SETTINGS.MONTHLY_NAME_REGEX.test(sheetName);

    // =====================================================
    // 1) Form：C/H 整形（複数行コピペ対応）
    // =====================================================
    if (isForm && (touchedC || touchedH)) {
      const vals = range.getValues();

      // C列：選択なし→空白
      if (touchedC) {
        const idx = COL_C - c0;
        for (let i = 0; i < vals.length; i++) {
          if (String(vals[i][idx] ?? "").trim() === "選択なし") vals[i][idx] = "";
        }
      }

      // H列：返却ポート整形
      if (touchedH) {
        const idx = COL_H - c0;
        for (let i = 0; i < vals.length; i++) {
          vals[i][idx] = formatPortCode_(vals[i][idx]);
        }
      }

      range.setValues(vals);
      return;
    }

    // =====================================================
    // 2) 月次：J列 住所整形（複数行コピペ対応）
    // =====================================================
    if (isMonthly && touchedJ) {
      const jVals = sh.getRange(r0, COL_J, nr, 1).getValues();
      for (let i = 0; i < jVals.length; i++) {
        const v = jVals[i][0];
        if (!v) continue;
        jVals[i][0] = formatAddressForMonthly_(v); // 共通関数.gs
      }
      sh.getRange(r0, COL_J, nr, 1).setValues(jVals);
      // J列処理だけで終わり（同時にO列も貼ってたら下で拾う）
    }

    // =====================================================
    // 3) 月次：O列 → 領収書へ追記（複数行コピペ対応）
    // =====================================================
    if (isMonthly && touchedO) {
      // まとめて取る（速度）
      const oVals = sh.getRange(r0, COL_O, nr, 1).getValues();
      const vehCol = SETTINGS.MONTHLY_COL_VEHICLE_NO; // ★C=3 / H=8 を設定で切替
      const vVals = sh.getRange(r0, vehCol, nr, 1).getValues();

      // ドライバー名（任意）：I列(9) を使う運用なら拾う。不要なら空でOK
      const driverVals = sh.getRange(r0, 9, nr, 1).getValues(); // I列

      for (let i = 0; i < nr; i++) {
        const row = r0 + i;

        const expenseVal = oVals[i][0];
        if (expenseVal === "" || expenseVal === null) continue;

        const vehicleNoRaw = vVals[i][0];
        if (!vehicleNoRaw) continue;

        const vehicleNo = normVehicle_(vehicleNoRaw); // 共通関数.gs
        // 車番っぽくなければスキップ（TYO/MNT/CYD/KWS + 数字）
        if (!isVehicleCode_(vehicleNo)) continue;

        const driverName = driverVals[i][0] || "";

        const colDate = SETTINGS.MONTHLY_COL_DATE || 11;
        const colAddress = (SETTINGS.MONTHLY_COL && SETTINGS.MONTHLY_COL.ADDRESS) ? SETTINGS.MONTHLY_COL.ADDRESS : 10;
        const collectionDate = sh.getRange(row, colDate).getValue();
        const addressRaw = sh.getRange(row, colAddress).getValue();
        const address = _isBlank_(addressRaw) ? "" : String(addressRaw).trim();
        const purpose = inferReceiptPurpose_(address, expenseVal);

        appendReceiptIfNeededMonthly_(e.source, sheetName, vehicleNo, driverName, expenseVal, row, collectionDate, address, purpose);

        // 目印（薄緑＋メモ）
        sh.getRange(row, COL_O)
          .setBackground(SETTINGS.RECEIPT_DONE_COLOR || _DONE_COLOR_FALLBACK)
          .setNote(`領収書へ転記済み：${new Date().toLocaleString()}（key:${sheetName}#${row}）`);
          console.log(`onEdit fired sheet=${sheetName} row=${row} O=${expenseVal}`);
      }
    }

  } catch (err) {
    console.error(err);
  }
}


/*******************************************************
 * 月次→領収書 追記（自動作成 + 重複防止）
 * - receiptName: `${targetSheetName}領収書`
 * - ヘッダ: SETTINGS.RECEIPT_HEADER_ROW に 6列
 * - 追記: SETTINGS.RECEIPT_START_ROW 以降
 * - 重複キー: F列 = `${sheetName}#${row}`（元行キー）
 *******************************************************/
function appendReceiptIfNeededMonthly_(ss, targetSheetName, vehicleNo, driverName, expenseVal, sourceRow, collectionDate, address, purpose) {
  if (_isBlank_(expenseVal)) return;

  const receiptName = `${targetSheetName}領収書`;
  let sh = ss.getSheetByName(receiptName);

  if (!sh) {
    sh = ss.insertSheet(receiptName);
    const headerRow = SETTINGS.RECEIPT_HEADER_ROW || 4;
    sh.getRange(headerRow, 1, 1, 6).setValues(
      SETTINGS.RECEIPT_HEADER || [["車両番号", "送信者/ドライバー", "", "", "金額", "元行キー"]]
    );
  }

  const startRow = SETTINGS.RECEIPT_START_ROW || 5;
  const key = `${targetSheetName}#${sourceRow}`;
  const COL_KEY = 6;

  // 重複チェック
  const last = Math.max(sh.getLastRow(), startRow - 1);
  if (last >= startRow) {
    const num = last - startRow + 1;
    const keys = sh.getRange(startRow, COL_KEY, num, 1).getValues().flat();
    if (keys.includes(key)) return;
  }

  // ★ 修正：末尾追記（startRow より上には書かない）
  const writeRow = Math.max(sh.getLastRow() + 1, startRow);

  sh.getRange(writeRow, 1, 1, 6).setValues([[
    vehicleNo,
    collectionDate || "",
    address || "",
    purpose || "",
    expenseVal,
    key
  ]]);
}

function inferReceiptPurpose_(address, amount) {
  const addr = String(address || "");
  const hasParking = /駐輪場|駐車場/.test(addr);
  const hasStorage = /保管所|集積所/.test(addr);
  const numericAmount = Number(String(amount).replace(/[^\d.]/g, "")) || 0;

  if (hasStorage || [2000, 2500, 3000, 4000, 5000].includes(numericAmount)) return "撤去費用";
  if (hasParking || numericAmount > 0) return "駐輪場代";
  return "";
}


/*******************************************************
 * 空行探索（共通化）
 *******************************************************/
function findFirstEmptyRow_(sheet, startRow, col) {
  const last = Math.max(sheet.getLastRow(), startRow);
  const num = last - startRow + 1;
  const vals = sheet.getRange(startRow, col, num, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    const v = vals[i][0];
    if (v === "" || v === null) return startRow + i;
  }
  return last + 1;
}
