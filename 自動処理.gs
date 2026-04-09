/*******************************************************
 * 自動処理.gs（完全版 v4）
 *
 * ✅ フォーム→月次：
 *    - 回収報告 → 同一車番行を探してK～O列を更新
 *      ① K/L/Mがすべて空欄
 *      ② P列が空欄（完了・キャンセルなし）
 *      ③ 見つからなければ末尾追記（フォールバック）
 *    - 放置車両・車両を発見できない → 末尾追記
 *
 * ✅ 転記成功の目印：B列を薄緑（Bの値は上書きしない）
 * ✅ 月次C列：選択なし→空欄（コピペ対応）
 * ✅ 月次N列：回収報告は空欄 / 至急(…)は至急 / 選択なし→空欄
 * ✅ 月次J列：住所整形 + 住所辞書補完
 * ✅ 月次M列：返却ポート整形 +（任意）返却ポート辞書で補完
 * ✅ 月次O列：立替 → 領収書へ転記 + 色 + メモ（重複防止）
 * ✅ 写真URL → ドコモ・バイクシェア写真フォルダへ自動移動
 * ✅ フォームG列（日付+時刻）→ 月次K列（日付）+ L列（時刻）に分割転記
 *
 * 【v4変更点】
 * ✅ 毎月21日0時に翌月シート群を自動作成
 *    - TEMPLATEをコピーして翌月の月次シート作成
 *    - 翌月の領収書シートをヘッダー付きで新規作成
 *    - 翌月のフォーム回答シートを新規作成
 *    - 時間トリガーを自動セット
 *******************************************************/

const TRANSFER_DONE_COLOR = "#C6EFCE";
const PORT_MASTER_SHEET_NAME = "返却ポート辞書";
const PHOTO_FOLDER_ID = "1lgjIybuUeZSehmZIFBe2TrgKybeaFu83";

// メールアドレス → 担当者名 マッピング
const EMAIL_TO_NAME = {
  "snjmiki@gmail.com": "酒造"
};

// 月次Q列：請求額（税別）の書き込み先
const MONTHLY_COL_CHARGE = 17; // Q列

function _isBlank_(v) { return v === "" || v === null || v === undefined; }
function _toStr_(v) { return String(v ?? "").trim(); }

/*******************************************************
 * 翌月のシート名を生成するユーティリティ
 * 例：2026年4月21日に実行 → "2026年5月"
 *******************************************************/
function _getNextMonthName_(baseDate) {
  const d = baseDate || new Date();
  const y = d.getFullYear();
  const m = d.getMonth() + 1; // 0始まりなので+1
  if (m === 12) return `${y + 1}年1月`;
  return `${y}年${m + 1}月`;
}

/*******************************************************
 * 毎月21日0時に翌月シート群を自動作成
 * ★時間トリガーに登録する関数
 *******************************************************/
function createNextMonthSheets() {
  const ss         = SpreadsheetApp.getActiveSpreadsheet();
  const nextMonth  = _getNextMonthName_(new Date());
  const log        = [];

  // ── 1. 月次シート（TEMPLATEをコピー） ──────────────────
  const templateSh = ss.getSheetByName("TEMPLATE");
  if (!templateSh) {
    log.push("⚠️ TEMPLATEシートが見つかりません");
  } else {
    const monthlyName = nextMonth;
    if (ss.getSheetByName(monthlyName)) {
      log.push(`ℹ️ 月次シート「${monthlyName}」はすでに存在します`);
    } else {
      const newSh = templateSh.copyTo(ss);
      newSh.setName(monthlyName);
      // TEMPLATEの直後に移動
      const templateIdx = ss.getSheets().findIndex(s => s.getName() === "TEMPLATE");
      ss.moveActiveSheet(templateIdx + 2); // 0始まり+1でTEMPLATE次へ
      log.push(`✅ 月次シート「${monthlyName}」を作成しました`);
    }
  }

  // ── 2. 領収書シート（ヘッダー付きで新規作成） ────────────
  const receiptName = `${nextMonth}領収書`;
  if (ss.getSheetByName(receiptName)) {
    log.push(`ℹ️ 領収書シート「${receiptName}」はすでに存在します`);
  } else {
    const recSh = ss.insertSheet(receiptName);
    _setupReceiptSheet_(recSh, nextMonth);
    log.push(`✅ 領収書シート「${receiptName}」を作成しました`);
  }

  // ── 3. フォーム回答シート（新規作成） ──────────────────
  const formSheetName = `フォームの回答${nextMonth.replace("年", "年").replace("月", "月")}`;
  // シート名例：「フォームの回答2026年5月」
  // ※実際の運用に合わせてフォーム結口先は手動で変更してください
  if (ss.getSheetByName(formSheetName)) {
    log.push(`ℹ️ フォーム回答シート「${formSheetName}」はすでに存在します`);
  } else {
    const frmSh = ss.insertSheet(formSheetName);
    _setupFormAnswerSheet_(frmSh);
    log.push(`✅ フォーム回答シート「${formSheetName}」を作成しました`);
    log.push(`⚠️ Googleフォームの結口先を「${formSheetName}」に手動で変更してください`);
  }

  console.log(log.join("\n"));
}

/*******************************************************
 * 領収書シートのヘッダーをセットアップ
 * 構成：
 *   1行目：タイトル「領収書一覧（〇月分）」
 *   2行目：空行
 *   3行目：空行
 *   4行目：ヘッダー行（号車/完了日/内容/用途/立替金/転記先/ドライブアップ/データ作成/ドライバー/請求先）
 *******************************************************/
function _setupReceiptSheet_(sh, monthName) {
  // タイトル行（1行目）
  const monthLabel = monthName.replace("年", "年").replace("月", "月分");
  sh.getRange(1, 1, 1, 10).merge()
    .setValue(`領収書一覧（${monthLabel.replace("年", "年")}）`)
    // 例：「領収書一覧（4月分）」に合わせて月だけ表示
    ;

  // タイトルのフォント設定
  sh.getRange(1, 1)
    .setFontSize(14)
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  // 列幅設定
  sh.setColumnWidth(1, 100); // A: 号車
  sh.setColumnWidth(2, 60);  // B: 完了日
  sh.setColumnWidth(3, 200); // C: 内容
  sh.setColumnWidth(4, 100); // D: 用途
  sh.setColumnWidth(5, 80);  // E: 立替金
  sh.setColumnWidth(6, 120); // F: 転記先
  sh.setColumnWidth(7, 100); // G: ドライブアップ
  sh.setColumnWidth(8, 100); // H: データ作成 ※H列削除運用の場合は不要
  sh.setColumnWidth(9, 100); // I: ドライバー
  sh.setColumnWidth(10, 100);// J: 請求先

  // ヘッダー行（4行目）
  const headers = ["号車", "完了日", "内容", "用途", "立替金", "転記先", "ドライブアップ", "データ作成", "ドライバー", "請求先"];
  const headerRange = sh.getRange(4, 1, 1, headers.length);
  headerRange.setValues([headers])
    .setBackground("#CCCCCC")
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setBorder(true, true, true, true, true, true);

  // データ開始行（5行目）に枠線を20行分設定
  sh.getRange(5, 1, 20, headers.length)
    .setBorder(true, true, true, true, true, true);

  // E列（立替金）を通貨書式に
  sh.getRange(5, 5, 20, 1).setNumberFormat("¥#,##0");
}

/*******************************************************
 * フォーム回答シートのヘッダーをセットアップ
 * 既存の「フォームの回答4月」シートに合わせた列構成
 *******************************************************/
function _setupFormAnswerSheet_(sh) {
  const headers = [
    "タイムスタンプ", "車両番号", "車両状態", "回収日時",
    "回収住所", "返却ポート", "立替金", "写真URL", "転記済み"
  ];
  sh.getRange(1, 1, 1, headers.length)
    .setValues([headers])
    .setBackground("#CCCCCC")
    .setFontWeight("bold");
}

/*******************************************************
 * 時間トリガーをセット
 * ★Apps Scriptエディタから手動で一度だけ実行してください
 * （毎月21日0時に createNextMonthSheets が自動実行されます）
 *******************************************************/
function setMonthlyTrigger() {
  // 既存の同名トリガーを削除（重複防止）
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) {
    if (t.getHandlerFunction() === "createNextMonthSheets") {
      ScriptApp.deleteTrigger(t);
    }
  }

  // 毎月21日0時のトリガーをセット
  ScriptApp.newTrigger("createNextMonthSheets")
    .timeBased()
    .onMonthDay(21)
    .atHour(0)
    .create();

  console.log("✅ 毎月21日0時のトリガーをセットしました");
}

/** 月次N列（車両状態）整形 */
function normalizeMonthlyStatus_(v) {
  if (_isBlank_(v)) return "";
  const s = _toStr_(v);
  if (!s) return "";
  if (s === "選択なし") return "";
  if (s.includes("至急")) return "至急";
  if (s === "回収報告") return "";
  return s;
}

/** 住所：整形 +（あれば）住所辞書補完 */
function applyAddressMasterIfAvailable_(addr) {
  if (_isBlank_(addr)) return "";
  let s = (typeof formatAddressForMonthly_ === "function")
    ? formatAddressForMonthly_(addr)
    : _toStr_(addr);
  if (typeof fillAddressByMaster_ === "function") {
    s = fillAddressByMaster_(s);
    if (typeof formatAddressForMonthly_ === "function") s = formatAddressForMonthly_(s);
  }
  return s;
}

/** 返却ポート辞書（任意） */
function lookupPortByAddress_(ss, addr) {
  const sh = ss.getSheetByName(PORT_MASTER_SHEET_NAME);
  if (!sh) return "";
  const address = _toStr_(addr);
  if (!address) return "";
  const last = sh.getLastRow();
  if (last < 2) return "";
  const values = sh.getRange(2, 1, last - 1, 5).getValues();
  const norm = address.toLowerCase().replace(/\s+/g, "").replace(/[‐-‒–—―ー−]/g, "-");
  const rank = { exact: 1, starts: 2, contains: 3, regex: 4 };
  const rules = [];
  for (const r of values) {
    const key = r[0], port = r[1], mode = _toStr_(r[2]).toLowerCase(), enabled = !!r[3];
    if (!enabled || !key || !port || !mode) continue;
    rules.push({
      keyRaw: String(key),
      keyNorm: String(key).toLowerCase().replace(/\s+/g, "").replace(/[‐-‒–—―ー−]/g, "-"),
      port: String(port),
      mode
    });
  }
  rules.sort((a, b) => (rank[a.mode] || 99) - (rank[b.mode] || 99));
  for (const r of rules) {
    if (r.mode === "exact" && norm === r.keyNorm) return formatPortCode_(r.port);
    if (r.mode === "starts" && norm.startsWith(r.keyNorm)) return formatPortCode_(r.port);
    if (r.mode === "contains" && norm.includes(r.keyNorm)) return formatPortCode_(r.port);
    if (r.mode === "regex") {
      try {
        if (new RegExp(r.keyRaw, "i").test(address)) return formatPortCode_(r.port);
      } catch (e) {}
    }
  }
  return "";
}

/** 月次の末尾追記行 */
function findAppendRowMonthly_(sh) {
  const startRow = SETTINGS.MONTHLY_START_ROW || 7;
  const colVehicle = (SETTINGS.MONTHLY_COL && SETTINGS.MONTHLY_COL.VEHICLE) ? SETTINGS.MONTHLY_COL.VEHICLE : 8;
  const last = Math.max(sh.getLastRow(), startRow);
  const num = last - startRow + 1;
  if (num <= 0) return startRow;
  const vals = sh.getRange(startRow, colVehicle, num, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (!_isBlank_(vals[i][0])) return startRow + i + 1;
  }
  return startRow;
}

/** 月次シートで同一車番かつK/L/M/P列が空の行を探す */
function findExistingVehicleRow_(sh, vehicleNo) {
  const startRow = SETTINGS.MONTHLY_START_ROW || 7;
  const colH = (SETTINGS.MONTHLY_COL && SETTINGS.MONTHLY_COL.VEHICLE)
    ? SETTINGS.MONTHLY_COL.VEHICLE : 8;
  const last = sh.getLastRow();
  if (last < startRow) return null;

  const num = last - startRow + 1;
  const hVals = sh.getRange(startRow, colH, num, 1).getValues();
  const kVals = sh.getRange(startRow, 11, num, 5).getValues(); // K～O
  const pVals = sh.getRange(startRow, 16, num, 1).getValues(); // P列

  for (let i = 0; i < num; i++) {
    const h = _toStr_(hVals[i][0]);
    if (normVehicle_(h) !== vehicleNo) continue;

    const kEmpty = _isBlank_(kVals[i][0]);
    const lEmpty = _isBlank_(kVals[i][1]);
    const mEmpty = _isBlank_(kVals[i][2]);
    const pEmpty = _isBlank_(pVals[i][0]);

    if (kEmpty && lEmpty && mEmpty && pEmpty) {
      return startRow + i;
    }
  }
  return null;
}

/** 転記成功の目印：B列を薄緑 */
function markTransferredOnMonthly_(monthlySh, row) {
  monthlySh.getRange(row, 2).setBackground(TRANSFER_DONE_COLOR);
}

/*******************************************************
 * フォームG列（日付+時刻）を日付と時刻に分割
 *******************************************************/
function splitDateTimeFromG_(val) {
  if (_isBlank_(val)) return { dateVal: null, timeVal: null };

  if (val instanceof Date) {
    const h = val.getHours();
    const m = val.getMinutes();
    const timeStr = `${h}:${String(m).padStart(2, "0")}`;
    return { dateVal: val, timeVal: timeStr };
  }

  const s = _toStr_(val);
  if (!s) return { dateVal: null, timeVal: null };

  const m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})\s+(\d{1,2}):(\d{2})/);
  if (m) {
    const dateVal = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    const timeVal = `${Number(m[4])}:${m[5]}`;
    return { dateVal, timeVal };
  }

  const d = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
  if (d) {
    const dateVal = new Date(Number(d[1]), Number(d[2]) - 1, Number(d[3]));
    return { dateVal, timeVal: null };
  }

  return { dateVal: null, timeVal: null };
}

/*******************************************************
 * 領収書書き込み行を返す
 *******************************************************/
function findReceiptWriteRow_(sh, startRow) {
  const last = sh.getLastRow();
  if (last < startRow) return startRow;
  const vals = sh.getRange(startRow, 1, last - startRow + 1, 1).getValues();
  let lastDataRow = startRow - 1;
  for (let i = 0; i < vals.length; i++) {
    if (!_isBlank_(vals[i][0])) lastDataRow = startRow + i;
  }
  return lastDataRow + 1;
}

/*******************************************************
 * 領収書：O列 → 領収書シートへ追記（重複防止）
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

  const last = sh.getLastRow();
  if (last >= startRow) {
    const num = last - startRow + 1;
    const keys = sh.getRange(startRow, COL_KEY, num, 1).getValues().flat();
    if (keys.includes(key)) return;
  }

  const writeRow = findReceiptWriteRow_(sh, startRow);
  sh.getRange(writeRow, 1, 1, 6).setValues([[
    vehicleNo,
    collectionDate || "",
    address || "",
    purpose || "",
    expenseVal,
    key
  ]]);
  if (driverName) sh.getRange(writeRow, 8).setValue(driverName);
}

/** O列→領収書転記 + 色 + メモ */
function processReceiptRow_(monthlySh, row, driverName) {
  const ss = monthlySh.getParent();
  const sheetName = monthlySh.getName();
  const colVehicle = (SETTINGS.MONTHLY_COL && SETTINGS.MONTHLY_COL.VEHICLE) ? SETTINGS.MONTHLY_COL.VEHICLE : 8;
  const colAdvance = (SETTINGS.MONTHLY_COL && SETTINGS.MONTHLY_COL.ADVANCE) ? SETTINGS.MONTHLY_COL.ADVANCE : 15;

  const expenseVal = monthlySh.getRange(row, colAdvance).getValue();
  if (_isBlank_(expenseVal)) return;

  const vehicleNoRaw = monthlySh.getRange(row, colVehicle).getValue();
  if (_isBlank_(vehicleNoRaw)) return;

  const vehicleNo = normVehicle_(vehicleNoRaw);
  const colDate = SETTINGS.MONTHLY_COL_DATE || 11;
  const colAddress = (SETTINGS.MONTHLY_COL && SETTINGS.MONTHLY_COL.ADDRESS) ? SETTINGS.MONTHLY_COL.ADDRESS : 10;
  const collectionDate = monthlySh.getRange(row, colDate).getValue();
  const addressRaw = monthlySh.getRange(row, colAddress).getValue();
  const address = _isBlank_(addressRaw) ? "" : String(addressRaw).trim();
  const purpose = inferReceiptPurpose_(address, expenseVal);

  appendReceiptIfNeededMonthly_(ss, sheetName, vehicleNo, driverName || "", expenseVal, row, collectionDate, address, purpose);

  monthlySh.getRange(row, colAdvance)
    .setBackground(SETTINGS.RECEIPT_DONE_COLOR || TRANSFER_DONE_COLOR)
    .setNote(`領収書へ転記済み：${new Date().toLocaleString()}（key:${sheetName}#${row}）`);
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
 * 写真自動移動
 *******************************************************/
function movePhotosToFolder_(photoUrlCell, vehicleNo, dateVal) {
  if (_isBlank_(photoUrlCell)) return;

  const urls = String(photoUrlCell).split(",").map(s => s.trim()).filter(Boolean);

  let targetFolder;
  try {
    targetFolder = DriveApp.getFolderById(PHOTO_FOLDER_ID);
  } catch (err) {
    console.error(`写真フォルダが見つかりません: ${err}`);
    return;
  }

  const dateStr = dateVal instanceof Date
    ? `${dateVal.getFullYear()}.${dateVal.getMonth() + 1}.${dateVal.getDate()}`
    : _toStr_(dateVal);

  for (const url of urls) {
    const m = url.match(/[?&]id=([\w-]+)/) || url.match(/\/d\/([\w-]+)/);
    if (!m) continue;
    const fileId = m[1];
    try {
      const file = DriveApp.getFileById(fileId);
      const newName = `${vehicleNo}.${dateStr}.${file.getName()}`;
      file.setName(newName);
      targetFolder.addFile(file);
      const parents = file.getParents();
      while (parents.hasNext()) {
        const parent = parents.next();
        if (parent.getId() !== PHOTO_FOLDER_ID) parent.removeFile(file);
      }
      console.log(`写真移動完了: ${newName}`);
    } catch (err) {
      console.error(`写真移動エラー fileId=${fileId}: ${err}`);
    }
  }
}

/*******************************************************
 * 23区判定
 * 住所文字列に東京23区の区名が含まれるか判定する
 *******************************************************/
function isTokyo23_(address) {
  const WARDS = [
    "千代田区", "中央区", "港区", "新宿区", "文京区",
    "台東区", "墨田区", "江東区", "品川区", "目黒区",
    "大田区", "世田谷区", "渋谷区", "中野区", "杉並区",
    "豊島区", "北区", "荒川区", "板橋区", "練馬区",
    "足立区", "葛飾区", "江戸川区"
  ];
  const addr = _toStr_(address);
  return WARDS.some(w => addr.includes(w));
}

/*******************************************************
 * 請求額計算（税別）
 *
 * 引数：月次シート1行分のデータ配列（A列=index0、0始まり）
 *   values[7]  = H列：車両番号
 *   values[9]  = J列：住所
 *   values[13] = N列：作業種別（フォーム 車両状態 の転記先）
 *   values[15] = P列：ステータス（完了・キャンセル）
 *
 * 【単価マスタ】将来的にシート化を想定し定数で管理
 * 戻り値：数値（円）。判定不能は 0。
 *******************************************************/
function calculateCharge_(values) {
  // ── 単価マスタ（将来：シート化対応予定） ──
  const PRICE = {
    KWS:         4000,
    LOST:        1850,
    OUT_23:      1850,
    YOKOHAMA:    7500,
    FUJISAWA:    8500,
    NIIZA:       8500,
    KAWASAKI:    4000,
    NISHI_TOKYO: 4000,
    MUSASHINO:   4000,
    KAWAGUCHI:   4000,
    TOKYO_23:    1850,  // 23区内は標準料金
    DEFAULT:     0
  };

  const vehicle = normVehicle_(_toStr_(values[7]));      // H列：車両番号（正規化済み）
  const address = _toStr_(values[9]);                    // J列：住所
  const type    = _toStr_(values[13]);                   // N列：作業種別（フォーム転記）
  const status  = _toStr_(values[15]);                   // P列：ステータス

  // 【最優先①】車両番号が KWS で始まる場合
  if (/^KWS/.test(vehicle)) return PRICE.KWS;

  // 【最優先②】作業種別に「忘れ物」を含む場合
  if (type.includes("忘れ物")) return PRICE.LOST;

  // 【最優先③】P列が「完了」かつ23区外の場合
  if (status === "完了" && !isTokyo23_(address)) return PRICE.OUT_23;

  // 【通常判定：住所ベース】表記ゆれ対応（市あり・なし両対応）
  if (/横浜市?/.test(address))   return PRICE.YOKOHAMA;
  if (/藤沢市?/.test(address))   return PRICE.FUJISAWA;
  if (/新座市?/.test(address))   return PRICE.NIIZA;
  if (/川崎市?/.test(address))   return PRICE.KAWASAKI;
  if (/西東京市?/.test(address)) return PRICE.NISHI_TOKYO;
  if (/武蔵野市?/.test(address)) return PRICE.MUSASHINO;
  if (/川口市?/.test(address))   return PRICE.KAWAGUCHI;

  // 【補完ルール】23区内 → 標準料金
  if (isTokyo23_(address)) return PRICE.TOKYO_23;

  // 【デフォルト】判定不能
  return PRICE.DEFAULT;
}

/*******************************************************
 * onEdit（フォーム/月次）
 *******************************************************/
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const range = e.range;
    const sh = range.getSheet();
    const sheetName = sh.getName();
    const r0 = range.getRow();
    const nr = range.getNumRows();
    const c0 = range.getColumn();
    const c1 = c0 + range.getNumColumns() - 1;

    if (r0 < 2) return;

    const COL_C = 3, COL_H = 8, COL_J = 10, COL_M = 13, COL_N = 14, COL_O = 15;

    const touchedC = (COL_C >= c0 && COL_C <= c1);
    const touchedH = (COL_H >= c0 && COL_H <= c1);
    const touchedJ = (COL_J >= c0 && COL_J <= c1);
    const touchedM = (COL_M >= c0 && COL_M <= c1);
    const touchedN = (COL_N >= c0 && COL_N <= c1);
    const touchedO = (COL_O >= c0 && COL_O <= c1);

    if (!touchedC && !touchedH && !touchedJ && !touchedM && !touchedN && !touchedO) return;

    const isForm =
      (sheetName === SETTINGS.FORM_SHEET_NAME) ||
      (SETTINGS.FORM_SHEET_REGEX && SETTINGS.FORM_SHEET_REGEX.test(sheetName));
    const isMonthly = SETTINGS.MONTHLY_NAME_REGEX.test(sheetName);
    const isReceipt = /領収書/.test(sheetName) && !isMonthly;

    if (isForm && (touchedC || touchedH)) {
      const vals = range.getValues();
      if (touchedC) {
        const idx = COL_C - c0;
        for (let i = 0; i < vals.length; i++) {
          if (_toStr_(vals[i][idx]) === "選択なし") vals[i][idx] = "";
        }
      }
      if (touchedH) {
        const idx = COL_H - c0;
        for (let i = 0; i < vals.length; i++) vals[i][idx] = formatPortCode_(vals[i][idx]);
      }
      range.setValues(vals);
      return;
    }

    if (isMonthly && touchedC) {
      const rg = sh.getRange(r0, COL_C, nr, 1);
      const v = rg.getValues();
      for (let i = 0; i < v.length; i++) {
        if (_toStr_(v[i][0]) === "選択なし") v[i][0] = "";
      }
      rg.setValues(v);
    }

    if (isMonthly && touchedJ) {
      const rg = sh.getRange(r0, COL_J, nr, 1);
      const v = rg.getValues();
      for (let i = 0; i < v.length; i++) {
        const row = r0 + i;
        if (_isBlank_(v[i][0])) continue;
        const addrFixed = applyAddressMasterIfAvailable_(v[i][0]);
        v[i][0] = addrFixed;
        const mCell = sh.getRange(row, COL_M);
        if (_isBlank_(mCell.getValue())) {
          const portGuess = lookupPortByAddress_(sh.getParent(), addrFixed);
          if (portGuess) mCell.setValue(portGuess);
        }
      }
      rg.setValues(v);
    }

    if (isMonthly && touchedM) {
      const rg = sh.getRange(r0, COL_M, nr, 1);
      const v = rg.getValues();
      for (let i = 0; i < v.length; i++) v[i][0] = formatPortCode_(v[i][0]);
      rg.setValues(v);
    }

    if (isMonthly && touchedN) {
      const rg = sh.getRange(r0, COL_N, nr, 1);
      const v = rg.getValues();
      for (let i = 0; i < v.length; i++) v[i][0] = normalizeMonthlyStatus_(v[i][0]);
      rg.setValues(v);
    }

    if (isMonthly && touchedO) {
      for (let i = 0; i < nr; i++) processReceiptRow_(sh, r0 + i);
    }

    // 領収書シート：C列（住所）変更時にD列（用途）を自動入力
    if (isReceipt && touchedC) {
      for (let i = 0; i < nr; i++) {
        const row = r0 + i;
        const addr = _toStr_(sh.getRange(row, COL_C).getValue());
        if (!addr) continue;
        const dCell = sh.getRange(row, 4); // D列：用途
        if (!_isBlank_(dCell.getValue())) continue; // 既入力はスキップ
        const amount = sh.getRange(row, 5).getValue(); // E列：金額
        const purpose = inferReceiptPurpose_(addr, amount);
        if (purpose) dCell.setValue(purpose);
      }
    }

  } catch (err) {
    console.error(err);
  }
}

/*******************************************************
 * onFormSubmit（フォーム → 月次 + 写真移動）
 *******************************************************/
function onFormSubmit(e) {
  try {
    if (!e || !e.range) return;

    const formSh = e.range.getSheet();
    const formName = formSh.getName();

    const isForm =
      (formName === SETTINGS.FORM_SHEET_NAME) ||
      (SETTINGS.FORM_SHEET_REGEX && SETTINGS.FORM_SHEET_REGEX.test(formName));
    if (!isForm) return;

    const ss = formSh.getParent();
    const row = e.range.getRow();
    if (row < 2) return;

    const values = formSh.getRange(row, 1, 1, formSh.getLastColumn()).getValues()[0];
    const FC = SETTINGS.FORM_COL;

    if (_toStr_(values[FC.TRANSFERRED - 1]) !== "") return;

    const ts          = values[FC.TIMESTAMP - 1];
    const senderEmail = _toStr_(values[FC.SENDER - 1]);
    const type        = values[FC.TYPE      - 1];
    const vehicle     = values[FC.VEHICLE   - 1];
    const addr        = values[FC.ADDRESS   - 1];
    const dateTime    = values[FC.DATE      - 1];
    const port        = values[FC.PORT      - 1];
    const advance     = values[FC.ADVANCE   - 1];
    const photoUrl    = values[FC.PHOTO     - 1];
    const driverName  = EMAIL_TO_NAME[senderEmail] || "";

    const { dateVal, timeVal } = splitDateTimeFromG_(dateTime);

    const baseDate = (ts instanceof Date) ? ts : new Date();
    const monthlyName = getTargetMonthSheetName_(baseDate);

    const targetSh = ss.getSheetByName(monthlyName);
    if (!targetSh) return;

    const vehicleFixed = normVehicle_(vehicle);
    if (!vehicleFixed) return;

    const addrFixed   = applyAddressMasterIfAvailable_(addr);
    const portFixed   = formatPortCode_(port);
    const statusFixed = normalizeMonthlyStatus_(type);

    // 回収報告 → 既存行を探す / それ以外 → 末尾追記
    const isCompletion = (_toStr_(type) === "回収報告");
    let writeRow;

    if (isCompletion) {
      writeRow = findExistingVehicleRow_(targetSh, vehicleFixed);
      if (!writeRow) writeRow = findAppendRowMonthly_(targetSh);
    } else {
      writeRow = findAppendRowMonthly_(targetSh);
    }

    markTransferredOnMonthly_(targetSh, writeRow);

    const cellH = targetSh.getRange(writeRow, 8);
    if (_isBlank_(cellH.getValue())) cellH.setValue(vehicleFixed);

    const cellJ = targetSh.getRange(writeRow, 10);
    if (!_isBlank_(addrFixed) && _isBlank_(cellJ.getValue())) cellJ.setValue(addrFixed);

    const cellK = targetSh.getRange(writeRow, 11);
    if (!_isBlank_(dateVal) && _isBlank_(cellK.getValue())) cellK.setValue(dateVal);

    const cellL = targetSh.getRange(writeRow, 12);
    if (!_isBlank_(timeVal) && _isBlank_(cellL.getValue())) cellL.setValue(timeVal);

    const cellM = targetSh.getRange(writeRow, 13);
    if (_isBlank_(cellM.getValue())) {
      if (!_isBlank_(portFixed)) {
        cellM.setValue(portFixed);
      } else if (!_isBlank_(addrFixed)) {
        const portGuess = lookupPortByAddress_(ss, addrFixed);
        if (portGuess) cellM.setValue(portGuess);
      }
    }

    const cellN = targetSh.getRange(writeRow, 14);
    if (!_isBlank_(statusFixed) && _isBlank_(cellN.getValue())) cellN.setValue(statusFixed);

   const cellO = targetSh.getRange(writeRow, 15);
    if (!_isBlank_(advance) && _isBlank_(cellO.getValue())) {
      const advanceNum = Number(String(advance).replace(/[^\d.]/g, ""));
      cellO.setValue(isNaN(advanceNum) || advanceNum === 0 ? advance : advanceNum);
      cellO.setNumberFormat("¥#,##0");
      processReceiptRow_(targetSh, writeRow, driverName);
    }

    if (!_isBlank_(photoUrl)) {
      const photoDate = (dateVal instanceof Date) ? dateVal : baseDate;
      movePhotosToFolder_(photoUrl, vehicleFixed, photoDate);
    }

    // ── 請求額自動計算 → 月次Q列へ書き込み ──
    // 月次シートのA〜P列（16列）を再取得して calculateCharge_ に渡す
    const chargeRowVals = targetSh.getRange(writeRow, 1, 1, 16).getValues()[0];
    const charge = calculateCharge_(chargeRowVals);
    if (charge > 0) {
      targetSh.getRange(writeRow, MONTHLY_COL_CHARGE)
        .setValue(charge)
        .setNumberFormat("¥#,##0");
    }

    formSh.getRange(row, FC.TRANSFERRED).setValue("転記済み");

  } catch (err) {
    console.error(err);
  }
}
