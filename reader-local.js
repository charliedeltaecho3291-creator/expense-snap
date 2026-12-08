// iPhone の中だけでレシートを読み取る（無料・ネット不要。初回だけ読み取り用のデータを取得）
// 文字の読み取りは Tesseract.js、項目の取り出しは簡単な決まりで行う。結果は利用者が確認して直す前提。
/* global Tesseract */

const TESSERACT_URL = "https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js";
let workerPromise = null;

function loadScript(src) {
  return new Promise((resolve, reject) => {
    if (window.Tesseract) return resolve();
    const s = document.createElement("script");
    s.src = src;
    s.onload = resolve;
    s.onerror = () => reject(new Error("読み取り用のデータを取得できませんでした（初回はネットが必要です）"));
    document.head.appendChild(s);
  });
}

async function getWorker() {
  if (!workerPromise) {
    workerPromise = (async () => {
      await loadScript(TESSERACT_URL);
      return Tesseract.createWorker("jpn+eng");
    })().catch((e) => {
      workerPromise = null;
      throw e;
    });
  }
  return workerPromise;
}

// 読み取りやすくする：白黒にしてコントラストを上げる
async function prepare(blob) {
  const bmp = await createImageBitmap(blob);
  const c = document.createElement("canvas");
  c.width = bmp.width;
  c.height = bmp.height;
  const ctx = c.getContext("2d", { willReadFrequently: true });
  ctx.drawImage(bmp, 0, 0);
  bmp.close();
  const img = ctx.getImageData(0, 0, c.width, c.height);
  const d = img.data;
  let lo = 255, hi = 0;
  for (let i = 0; i < d.length; i += 4) {
    const g = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    d[i] = g;
    if (g < lo) lo = g;
    if (g > hi) hi = g;
  }
  const span = Math.max(1, hi - lo);
  for (let i = 0; i < d.length; i += 4) {
    const v = Math.max(0, Math.min(255, ((d[i] - lo) / span) * 255));
    d[i] = d[i + 1] = d[i + 2] = v;
  }
  ctx.putImageData(img, 0, 0);
  return c;
}

// 全角→半角、読み取りでよく混ざる空白を消す
export function normalize(text) {
  return text
    .replace(/[０-９Ａ-Ｚａ-ｚ]/g, (ch) => String.fromCharCode(ch.charCodeAt(0) - 0xfee0))
    .replace(/[，､]/g, ",")
    .replace(/[．。](?=\d)/g, ".")
    .replace(/[￥]/g, "¥")
    .replace(/[／]/g, "/")
    .replace(/[：]/g, ":")
    .replace(/[（]/g, "(")
    .replace(/[）]/g, ")")
    .replace(/[％]/g, "%")
    .replace(/(\d)[ \t]*[,.][ \t]*(\d{3})(?!\d)/g, "$1,$2") // 「3, 850」「33.600」→「3,850」
    .replace(/[¥\\][ \t]+(?=\d)/g, "¥")
    .replace(/\(\s*([株有])\s*\)/g, "($1)")
    .split(/\r?\n/)
    .map((l) => l.replace(/(?<=[^\x00-\x7F])\s+(?=[^\x00-\x7F])/g, "").replace(/\s+/g, " ").trim())
    .filter(Boolean)
    .join("\n");
}

const toNum = (s) => Number(String(s).replace(/[^\d]/g, ""));

export function findDate(text, year) {
  const pad = (n) => String(n).padStart(2, "0");
  const ok = (y, m, d) => m >= 1 && m <= 12 && d >= 1 && d <= 31 && y >= 2000 && y <= 2100;
  const pats = [
    [/(20\d{2})\s*[年/.\-]\s*(\d{1,2})\s*[月/.\-]\s*(\d{1,2})/, (m) => [+m[1], +m[2], +m[3]]],
    [/令和\s*(\d{1,2}|元)\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})/, (m) => [2018 + (m[1] === "元" ? 1 : +m[1]), +m[2], +m[3]]],
    [/R\s*(\d{1,2})[./](\d{1,2})[./](\d{1,2})/, (m) => [2018 + +m[1], +m[2], +m[3]]],
    [/(?<!\d)(\d{2})[/.](\d{1,2})[/.](\d{1,2})(?!\d)/, (m) => [2000 + +m[1], +m[2], +m[3]]],
    [/(?<!\d)(\d{1,2})\s*月\s*(\d{1,2})\s*日/, (m) => [year, +m[1], +m[2]]],
  ];
  for (const [re, f] of pats) {
    const m = re.exec(text);
    if (m) {
      const [y, mo, d] = f(m);
      if (ok(y, mo, d)) return `${y}-${pad(mo)}-${pad(d)}`;
    }
  }
  return "";
}

export function findAmount(text) {
  const lines = text.split("\n");
  const money = /[¥\\]?\s*(\d{1,3}(?:,\d{3})+|\d{2,7})\s*(?:円|-|ー)?/g;
  const strong = /(合計|総額|領収金額|支払|ご請求|請求額|運賃|料金計|総合計|税込合計|お会計|金額)/;
  const weak = /(小計|内税|消費税|税額|お預り|お預かり|お釣|釣銭|対象|ポイント|TEL|電話|No\.|番号)/i;
  let best = 0;
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i];
    if (!strong.test(l) || weak.test(l)) continue;
    const here = [...l.matchAll(money)].map((m) => toNum(m[1]));
    const next = here.length ? [] : [...(lines[i + 1] || "").matchAll(money)].map((m) => toNum(m[1]));
    for (const n of [...here, ...next]) if (n > best && n < 10000000) best = n;
  }
  if (best) return best;
  // 合計の行が読めなければ、¥ や 円 の付いた一番大きい数
  for (const m of text.matchAll(/(?:¥\s*(\d{1,3}(?:,\d{3})+|\d{2,7}))|(?:(\d{1,3}(?:,\d{3})+|\d{2,7})\s*円)/g)) {
    const n = toNum(m[1] || m[2]);
    if (n > best && n < 10000000) best = n;
  }
  return best;
}

export function findTax(text, amount = 0) {
  const t10 = /10\s*%/.test(text);
  const t8 = /(?<!\d)8\s*%|軽減/.test(text);
  if (t10 && !t8) return "10%";
  if (t8 && !t10) return "8%";
  // 「内消費税 ¥245」のように税額だけ書かれていれば、合計から税率を当てる
  const m = /(?:消費税|税額|内税)[^\d¥\\]*[¥\\]?\s*(\d{1,3}(?:,\d{3})+|\d+)/.exec(text);
  if (m && amount > 0) {
    const tax = toNum(m[1]);
    if (Math.abs((amount * 10) / 110 - tax) <= 1.5) return "10%";
    if (Math.abs((amount * 8) / 108 - tax) <= 1.5) return "8%";
  }
  return "不明";
}

const JP = /[぀-ヿ一-鿿]{2,}|[A-Za-z]{4,}/;
export function findVendor(text) {
  const all = text.split("\n");
  // 会社の印（株式会社・(株) など）のある行がいちばん確か。レシートの下のほうにあることも多い
  const corpLine = all.find((l) => /(株式会社|\(株\)|㈱|有限会社|\(有\))/.test(l) && !/(登録番号|相談|問合せ|問い合わせ)/.test(l));
  if (corpLine) return corpLine.replace(/^[^぀-ヿ一-鿿A-Za-z]+/, "").slice(0, 40);
  const bad = /(領収|レシート|お客様|様$|TEL|電話|〒|東京都|大阪|県|市|区|\d{2,}[-‐]\d{2,}|\d{4}[年/]|合計|No\.|登録番号|相談|問合せ)/;
  const top = all.slice(0, 10).filter((l) => !bad.test(l) && JP.test(l));
  const shop = /(商店|店|交通|タクシー|ホテル|食堂|屋|亭|カフェ|CAFE)/i;
  return (top.find((l) => shop.test(l)) || top[0] || "").slice(0, 40);
}

export function shortVendor(v) {
  return v.replace(/株式会社|\(株\)|㈱|有限会社|\(有\)/g, "").replace(/\s+/g, "").slice(0, 20);
}

// 区分の決まり：日本語の言葉 → 書式の区分名に含まれる英語
const RULES = [
  { re: /JR|鉄道|旅客|乗車券|切符|きっぷ|Suica|PASMO|ICOCA|新幹線|特急券|メトロ/, section: "travel", cat: /taxi|train/i, desc: "Train" },
  { re: /タクシー|交通\(株\)|交通株式会社|迎車|乗車|降車|メーター|運賃|基本運|車番|乗務員|営業回数/, section: "travel", cat: /taxi/i, desc: "Taxi" },
  { re: /航空|ANA|JAL|搭乗|航空券|Peach|Jetstar|スカイマーク/i, section: "travel", cat: /air/i, desc: "Airfare" },
  { re: /ホテル|旅館|宿泊|INN|HOTEL|泊/i, section: "travel", cat: /lodg|hotel/i, desc: "Hotel" },
  { re: /文具|文房具|事務用品|コピー用紙|ボールペン|ノート|ファイル|ASKUL|アスクル/i, section: "other", cat: /office/i, desc: "Office supplies" },
  { re: /書店|書籍|ブックス|BOOK|紀伊國屋|丸善|ジュンク/i, section: "other", cat: /book/i, desc: "Books" },
  { re: /郵便|ゆうパック|宅急便|ヤマト運輸|佐川|レターパック|配送|送料/, section: "other", cat: /ship|deliver/i, desc: "Shipping" },
  { re: /収入印紙|印紙/, section: "other", cat: /stamp/i, desc: "Stamp duty" },
  { re: /印刷|プリント|名刺/, section: "other", cat: /print/i, desc: "Printing" },
  { re: /食|酒|居酒屋|レストラン|カフェ|CAFE|珈琲|コーヒー|寿司|鮨|焼肉|焼鳥|ラーメン|そば|うどん|ランチ|ディナー|お通し|生ビール|ビール|ワイン|飲物|ドリンク|料理|膳|定食|コース|亭/i,
    section: "entertainment", cat: /dinner|lunch|meal/i, desc: "Meal" },
];

export function guessCategory(text, sections) {
  for (const rule of RULES) {
    if (!rule.re.test(text)) continue;
    const cats = sections[rule.section]?.categories || [];
    const cat = cats.find((c) => rule.cat.test(c)) || "";
    return { section: rule.section, category: cat, desc: rule.desc };
  }
  return { section: "other", category: "", desc: "" };
}

export function extract(raw, { sections, memo, year }) {
  const text = normalize(raw);
  const date = findDate(text, year);
  const amount = findAmount(text);
  const vendor = findVendor(text);
  const g = guessCategory(text + "\n" + vendor, sections);
  const missing = [!date && "日付", !amount && "金額", !g.category && "区分"].filter(Boolean);
  let description = g.desc;
  if (g.desc === "Meal") {
    const t = /(?<!\d)([01]?\d|2[0-3]):[0-5]\d(?!\d)/.exec(text);
    description = t && Number(t[1]) < 16 ? "Lunch" : t ? "Dinner" : "Meal";
  }
  if (memo) description = g.desc ? `${g.desc} (${memo})` : memo;
  return {
    date,
    vendor,
    vendorShort: shortVendor(vendor),
    section: g.section,
    category: g.category,
    location: "Tokyo",
    description,
    attendees: g.section === "entertainment" ? memo || "" : "",
    amount,
    taxRate: findTax(text, amount),
    hotelNights: 0,
    note: missing.length ? `読み取れなかった項目：${missing.join("・")}` : "",
    confidence: missing.length ? "低" : "中",
    ocrText: text,
  };
}

export async function readLocally({ image, memo, sections, year }) {
  const worker = await getWorker();
  const canvas = await prepare(image);
  const { data } = await worker.recognize(canvas);
  return extract(data.text || "", { sections, memo, year });
}
