/*******************************************************
 * 共通関数.gs（統一版・完全版）
 *******************************************************/

/** 文字正規化（全角→半角寄せ含む） */
function normalizeText_(v) {
  return String(v ?? "")
    .replace(/\u3000/g, " ")
    .trim()
    .normalize("NFKC");
}

/** 車両番号の正規化（大文字・空白除去） */
function normVehicle_(v) {
  return normalizeText_(v).toUpperCase().replace(/\s+/g, "");
}

/**
 * 返却ポートコード整形
 * - 空白除去
 * - ハイフン類統一
 * - 許可文字（A-Z0-9-）以外除去
 * - D503 → D5-03（英字1+数字3桁）
 * - H1172 → H1-172（英字1+数字4桁）★追加
 */
function formatPortCode_(v) {
  if (v === "" || v === null || v === undefined) return v;

  let t = normalizeText_(v)
    .toUpperCase()
    .replace(/\s+/g, "")
    .replace(/[‐-‒–—―ー−]/g, "-")
    .replace(/[^A-Z0-9-]/g, "")
    .replace(/-+/g, "-")
    .replace(/^-|-$/g, "");

  // 英字1 + 数字4桁 → 1桁-3桁（H1172 → H1-172）
  {
    const m = t.match(/^([A-Z])(\d{4})$/);
    if (m) {
      t = `${m[1]}${m[2].slice(0, 1)}-${m[2].slice(1)}`;
      return t;
    }
  }

  // 英字1 + 数字3桁 → 1桁-2桁（D503 → D5-03）
  {
    const m = t.match(/^([A-Z])(\d{3})$/);
    if (m) {
      t = `${m[1]}${m[2].slice(0, 1)}-${m[2].slice(1)}`;
      return t;
    }
  }

  return t;
}

/** 郵便番号を削除 */
function removePostalCode_(s) {
  return String(s).replace(/〒?\s*\d{3}-?\d{4}\s*/g, "");
}

/**
 * 月次J列用 住所整形（フォーム転記・コピペ両対応で使用）
 * 要件：
 * - 郵便番号不要
 * - 都道府県不要
 * - 数字は半角（NFKC）
 * - 「5丁目50-10」→「5-50-10」★強化
 * - ハイフン類統一
 */
function formatAddressForMonthly_(s) {
  let t = normalizeText_(s).normalize("NFKC");

  // 郵便番号削除
  t = t.replace(/〒?\s*\d{3}-?\d{4}\s*/g, "");

  // 都道府県削除
  t = t.replace(
    /(東京都|北海道|大阪府|京都府|(?:青森|岩手|宮城|秋田|山形|福島|茨城|栃木|群馬|埼玉|千葉|神奈川|新潟|富山|石川|福井|山梨|長野|岐阜|静岡|愛知|三重|滋賀|兵庫|奈良|和歌山|鳥取|島根|岡山|広島|山口|徳島|香川|愛媛|高知|福岡|佐賀|長崎|熊本|大分|宮崎|鹿児島|沖縄)県)/g,
    ""
  );

  // ハイフン類統一
  t = t.replace(/[‐-‒–—―ー−]/g, "-");

  // 丁目（基本：数字が続く場合を優先）
  // 5丁目50-10 → 5-50-10
  t = t.replace(/(\d+)\s*丁目\s*(\d+)/g, "$1-$2");
  t = t.replace(/(\d+)\s*丁目/g, "$1-");

  // ★取りこぼしゼロ用：残った「丁目」を強制削除（最後の保険）
  t = t.replace(/丁目/g, "-");

  // 番地系
  t = t.replace(/(\d+)\s*番地\s*(\d+)/g, "$1-$2");
  t = t.replace(/(\d+)\s*番\s*(\d+)\s*号/g, "$1-$2");
  t = t.replace(/(\d+)\s*番地/g, "$1");
  t = t.replace(/(\d+)\s*番/g, "$1");

  // スペース整理
  t = t.replace(/\s+/g, " ").trim();

  // ハイフン整理
  t = t.replace(/-+/g, "-").replace(/^-|-$/g, "");

  return t;
}

function isVehicleCode_(v) {
  const s = normVehicle_(v);
  // TYO12345 / MNT1234 / CYD1234 / KWS1234 みたいな想定
  return /^(TYO|MNT|CYD|KWS)\d{3,}$/.test(s);
}

function formatTokyoAddressForMonthly_(s) {
  return formatAddressForMonthly_(s);
}

/**
 * 転記先の月次シート名を返す
 * ルール：対象日が21日以降 → 翌月のシート名を返す
 *         対象日が20日以下 → 当月のシート名を返す
 */
function getTargetMonthSheetName_(baseDate) {
  const day = baseDate.getDate();
  let year  = baseDate.getFullYear();
  let month = baseDate.getMonth() + 1; // 1〜12

  if (day >= 21) {
    // 翌月へ
    month += 1;
    if (month > 12) {
      month = 1;
      year += 1;
    }
  }

  return `${year}年${month}月`;
}
