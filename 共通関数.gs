/*******************************************************
 * （共通関数.gs統一版）
 *******************************************************/
function normalizeText_(v) {
  return String(v ?? "")
    .replace(/\u3000/g, " ")
    .trim()
    .normalize("NFKC");
}

function normVehicle_(v) {
  return normalizeText_(v).toUpperCase().replace(/\s+/g, "");
}

function formatPortCode_(v) {
  if (v === "" || v === null || v === undefined) return v;
  return normalizeText_(v)
    .toUpperCase()
    .replace(/\s+/g, "")
    .replace(/[‐-‒–—―ー−]/g, "-")
    .replace(/[^A-Z0-9-]/g, "")
    .replace(/-+/g, "-")
    .replace(/^-|-$/g, "");
}

function removePostalCode_(s) {
  return String(s).replace(/〒?\s*\d{3}-?\d{4}\s*/g, "");
}

// ★「どこにあっても」都道府県を消す（東京都新宿区…でも消える）
function removePrefecture_(s) {
  return String(s).replace(/(東京都|北海道|(?:大阪|京都)府|.{2,3}県)\s*/g, "");
}

function normalizeChomeBanGo_(s) {
  let t = String(s);
  t = t.replace(/(\d+)丁目/g, "$1-");
  t = t.replace(/(\d+)番/g, "$1-");
  t = t.replace(/(\d+)号/g, "$1");
  t = t.replace(/[‐-‒–—―ー−]/g, "-").replace(/-+/g, "-").replace(/-$/g, "");
  return t;
}

function ensureTokyoWard_(addr) {
  if (!addr) return addr;
  let s = normalizeText_(addr).replace(/\s+/g, "");

  if (s.match(/.+区/)) return s;

  const wardMap = {
    "新宿": "新宿区",
    "西新宿": "新宿区", // ★強化
    "渋谷": "渋谷区",
    "恵比寿": "渋谷区",
    "港": "港区",
    "赤坂": "港区",
    "六本木": "港区",
    // 必要に応じて追加
  };

  for (const key in wardMap) {
    if (s.startsWith(key)) return wardMap[key] + s;
  }
  return s;
}

// ★月次J列用：これだけ呼べば「東京都」も「丁目」も整形される
function formatTokyoAddressForMonthly_(addr) {
  if (!addr) return addr;
  let s = normalizeText_(addr);
  s = removePostalCode_(s);
  s = removePrefecture_(s);
  s = s.replace(/\s+/g, "");
  s = ensureTokyoWard_(s);
  s = normalizeChomeBanGo_(s);
  return s;
}

function isUnknown_(s) {
  const v = normalizeText_(s).toUpperCase();
  const unknownWords = ["不明", "なし", "未定", "UNKNOWN", "??", "ー", "-", "N/A", "NA"];
  return unknownWords.includes(v);
}

function toDate_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  const s = String(v || "").trim();
  const m = s.match(/(\d{4})[\/\-\.](\d{1,2})[\/\-\.](\d{1,2})/);
  if (!m) return null;
  const dt = new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
  return isNaN(dt.getTime()) ? null : dt;
}

function dbg_(label, obj) {
  try {
    Logger.log("%s: %s", label, JSON.stringify(obj));
  } catch (e) {
    Logger.log("%s: %s", label, String(obj));
  }
}
