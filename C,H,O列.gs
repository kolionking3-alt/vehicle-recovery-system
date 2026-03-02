/*******************************************************
 * C,H,O列.gs（CHO完全版・onEditはこれだけ）
 *******************************************************/
function onEdit(e) {
  try {
    if (!e || !e.range) return;

    const sh = e.range.getSheet();
    const sheetName = sh.getName();

    const r0 = e.range.getRow();
    const nr = e.range.getNumRows();
    const c0 = e.range.getColumn();
    const nc = e.range.getNumColumns();
    const c1 = c0 + nc - 1;

    if (r0 < 2) return;

    const COL_C = 3;
    const COL_H = 8;
    const COL_J = 10;
    const COL_O = 15;

    const touchedC = (COL_C >= c0 && COL_C <= c1);
    const touchedH = (COL_H >= c0 && COL_H <= c1);
    const touchedJ = (COL_J >= c0 && COL_J <= c1);
    const touchedO = (COL_O >= c0 && COL_O <= c1);

    const isForm = (sheetName === SETTINGS.FORM_SHEET_NAME);
    const isMonthly = SETTINGS.MONTHLY_NAME_REGEX.test(sheetName);

    // ---- Form_Responses2：C/H ----
    if (isForm && (touchedC || touchedH)) {
      const vals = e.range.getValues();

      if (touchedC) {
        const idx = COL_C - c0;
        for (let i = 0; i < vals.length; i++) {
          const v = vals[i][idx];
          if (String(v || "").trim() === "選択なし") vals[i][idx] = "";
        }
      }

      if (touchedH) {
        const idx = COL_H - c0;
        for (let i = 0; i < vals.length; i++) {
          vals[i][idx] = formatPortCode_(vals[i][idx]);
        }
      }

      e.range.setValues(vals);
      return;
    }

    // ---- 月次：J（住所整形） ----
    if (isMonthly && touchedJ) {
      const vals = sh.getRange(r0, COL_J, nr, 1).getValues();
      for (let i = 0; i < vals.length; i++) {
        if (!vals[i][0]) continue;
        vals[i][0] = formatTokyoAddressForMonthly_(vals[i][0]);
      }
      sh.getRange(r0, COL_J, nr, 1).setValues(vals);
      // returnしない（同時にOも貼る可能性に備える）
    }

    // ---- 月次：O（領収書へ） ----
    if (isMonthly && touchedO) {
      for (let i = 0; i < nr; i++) {
        const row = r0 + i;
        const expenseVal = sh.getRange(row, COL_O).getValue();
        if (expenseVal === "" || expenseVal === null) continue;

        const vehicleNo = sh.getRange(row, SETTINGS.MONTHLY_COL_VEHICLE_NO).getValue(); // H列
        if (!vehicleNo) continue;

        appendReceiptIfNeeded_(e.source, sheetName, vehicleNo, "", expenseVal, row);

        sh.getRange(row, COL_O).setBackground(SETTINGS.RECEIPT_DONE_COLOR);
        sh.getRange(row, COL_O).setNote(`領収書へ転記済み：${new Date().toLocaleString()}`);
      }
    }

  } catch (err) {
    console.error(err);
  }
}

/** 領収書へ追記（重複防止：元行で判定） */
function appendReceiptIfNeeded_(ss, targetSheetName, vehicleNo, senderName, expenseVal, sourceRow) {
  const receiptName = `${targetSheetName}領収書`;
  let sh = ss.getSheetByName(receiptName);

  if (!sh) {
    sh = ss.insertSheet(receiptName);
    sh.getRange(SETTINGS.RECEIPT_HEADER_ROW, 1, 1, 6).setValues(SETTINGS.RECEIPT_HEADER);
  }

  const COL_SOURCE_ROW = 6;

  if (sourceRow) {
    const last = Math.max(sh.getLastRow(), SETTINGS.RECEIPT_START_ROW);
    const num = last - SETTINGS.RECEIPT_START_ROW + 1;
    const existing = sh.getRange(SETTINGS.RECEIPT_START_ROW, COL_SOURCE_ROW, num, 1).getValues().flat();
    if (existing.includes(sourceRow)) return;
  }

  const writeRow = findFirstEmptyRow_(sh, SETTINGS.RECEIPT_START_ROW, 1);
  sh.getRange(writeRow, 1, 1, 6).setValues([[vehicleNo, senderName, "", "", expenseVal, sourceRow || ""]]);
}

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
