/*******************************************************
 * 設定.gs（constはここだけ）
 *******************************************************/
const SETTINGS = {
  // ----- シート名 -----
  FORM_SHEET_NAME: "フォームの回答 3月",     // タブ名どおり（末尾 s じゃない）
  MAIN_TEMPLATE_NAME: "TEMPLATE",
  RECEIPT_TEMPLATE_NAME: "領収書TEMPLATE",

  // ----- 月次判定 -----
  MONTHLY_NAME_REGEX: /^\d{4}年\d{1,2}月$/,

  // ----- Form_Responses2 列定義（スクショ準拠） -----
  COL_TIMESTAMP: 1,        // A
  COL_SENDER: 2,           // B
  COL_STATUS: 3,           // C 車両状態
  COL_VEHICLE_NO: 4,       // D 車両番号
  COL_ADDRESS: 5,          // E 回収住所
  COL_PICKUP_DATE: 6,      // F 回収日
  COL_PICKUP_TIME: 7,      // G 回収時間
  COL_RETURN_PORT: 8,      // H 返却ポート
  COL_EXPENSE: 9,          // I 立替精算
  COL_PHOTO: 10,           // J 写真添付（リンク）
  COL_NOTE: 11,            // K 備考
  COL_TRANSFER_STATUS: 12, // L 転記済み ★ここ！

  // ----- 月次側（あなたの運用） -----
  MONTHLY_COL_VEHICLE_NO: 8, // H が車両番号

  // ----- 領収書 -----
  RECEIPT_HEADER_ROW: 4,
  RECEIPT_START_ROW: 5,
  RECEIPT_HEADER: [["車両番号", "送信者", "", "", "金額", "元行"]],
  RECEIPT_DONE_COLOR: "#C6EFCE",
};
