/*******************************************************
 * 自動処理.gs（onEdit はこれ1本に統一）
 * - フォーム側：C列 "選択なし" を空欄、H列 ポート整形
 * - 月次側：J列 住所整形（〒/都道府県削除＋丁目ハイフン＋区補完）
 * - 月次側：O列 立替 → 領収書追記（重複防止）＋薄緑＋メモ
 *******************************************************/

// ====== 対象設定（ここだけ合わせればOK）======

// C/H整形の対象（フォーム回答シート名）
const CH_TARGET_SHEET_NAMES = ["Form_Responses2"]; // 必要なら追加

// 月次シート名（例: 2026年3月）
const MONTHLY_NAME_REGEX = /^\d{4}年\d{1,2}月$/;

// 列番号（1始まり）
const COL_C = 3;   // 優先度/選択など
const COL_H = 8;   // 返却ポート
const COL_J = 10;  // 住所（※月次）
const COL_O = 15;  // 立替（※月次）

// 見た目
const DONE_COLOR = "#C6EFCE";

function onEdit(e) {
  try {
    if (!e || !e.range) return;

    const range = e.range;
    const sh = range.getSheet();
    const sheetName = sh.getName();

    const startRow = range.getRow();
    const numRows = range.getNumRows();
    const startCol = range.getColumn();
    const numCols = range.getNumColumns();
    const endCol = startCol + numCols - 1;

    // 見出し行は無視
    if (startRow < 2) return;

    const isMonthly = MONTHLY_NAME_REGEX.test(sheetName);
    const isCHTarget = CH_TARGET_SHEET_NAMES.includes(sheetName);

    // 対象列に触れてなければ何もしない
    const touchedC = (COL_C >= startCol && COL_C <= endCol);
    const touchedH = (COL_H >= startCol && COL_H <= endCol);
    const touchedJ = (COL_J >= startCol && COL_J <= endCol);
    const touchedO = (COL_O >= startCol && COL_O <= endCol);

    if (!touchedC && !touchedH && !touchedJ && !touchedO) return;

    // =====================================================
    // フォーム側：C/H
    // =====================================================
    if (isCHTarget && (touchedC || touchedH)) {
      const values = range.getValues(); // 編集範囲まとめて

      // C列：選択なし→空欄
      if (touchedC) {
        const idx = COL_C - startCol;
        for (let r = 0; r < values.length; r++) {
          if (String(values[r][idx] || "").trim() === "選択なし") values[r][idx] = "";
        }
      }

      // H列：返却ポート整形（formatPortCode_ は共通関数）
      if (touchedH) {
        const idx = COL_H - startCol;
        for (let r = 0; r < values.length; r++) {
          values[r][idx] = formatPortCode_(values[r][idx]);
        }
      }

      range.setValues(values);
      // フォーム処理はここで終わり（同時に月次処理はしない想定）
      return;
    }

    // =====================================================
    // 月次側：J（住所整形） ※貼り付け複数行対応
    // =====================================================
    if (isMonthly && touchedJ) {
      const vals = sh.getRange(startRow, COL_J, numRows, 1).getValues();

      for (let i = 0; i < vals.length; i++) {
        const v = vals[i][0];
        if (v === "" || v === null) continue;
        vals[i][0] = formatTokyoAddressForMonthly_(v); // 共通関数
      }

      sh.getRange(startRow, COL_J, numRows, 1).setValues(vals);
      // 住所整形した後も、同じ編集でO列も触ってる可能性があるので return しない
    }

    // =====================================================
    // 月次側：O（領収書追記） ※貼り付け複数行対応
    // =====================================================
    if (isMonthly && touchedO) {
      for (let r = 0; r < numRows; r++) {
        // 編集範囲の中で、O列に該当するセルだけ処理
        const absRow = startRow + r;

        // この行のOセルが今回の編集範囲に含まれてるか
        if (!(COL_O >= startCol && COL_O <= endCol)) continue;

        const expenseVal = sh.getRange(absRow, COL_O).getValue();
        if (expenseVal === "" || expenseVal === null) continue;

        const vehicleNo = sh.getRange(absRow, 8).getValue(); // 月次H列
        if (!vehicleNo) continue;

        // 重複防止は appendReceiptIfNeeded_ 内で sourceRow を使う
        appendReceiptIfNeeded_(e.source, sheetName, vehicleNo, "", expenseVal, absRow);

        // 見た目
        sh.getRange(absRow, COL_O).setBackground(DONE_COLOR);
        sh.getRange(absRow, COL_O).setNote(`領収書へ転記済み：${new Date().toLocaleString()}`);
      }
    }

  } catch (err) {
    console.error(err);
  }
}

function installOnFormSubmitTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 既存の同名トリガーを削除（重複防止）
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "onFormSubmit" && t.getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT) {
      ScriptApp.deleteTrigger(t);
    }
  });

  // フォーム送信トリガー作成（インストール型）
  ScriptApp.newTrigger("onFormSubmit")
    .forSpreadsheet(ss)
    .onFormSubmit()
    .create();
}
