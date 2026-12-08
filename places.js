// 経路（出発・到着の駅や場所）と会食の相手（会社・名前）の入力
// 駅の一覧 stations.json：[[日本語名, 英語名, "東京メトロ・都営"], ...]（Wikidata から _build/make_stations.py で作る）

let stationsPromise = null;
export function loadStations() {
  stationsPromise ||= fetch("stations.json")
    .then((r) => r.json())
    .then((a) => a.map(([ja, en, ops], i) => ({ ja, en, ops, i, latin: en.toLowerCase().replace(/[^a-z]/g, "") })))
    .catch(() => {
      stationsPromise = null;
      return [];
    });
  return stationsPromise;
}

const clean = (s) => (s || "").trim().replace(/\s+/g, "").replace(/駅$/, "");

export async function searchStations(q, limit = 6) {
  const list = await loadStations();
  const ja = clean(q);
  const latin = q.toLowerCase().replace(/[^a-z]/g, "");
  if (!ja && !latin) return [];
  const scored = [];
  for (const s of list) {
    let score = -1;
    if (s.ja === ja) score = 0;
    else if (ja && s.ja.startsWith(ja)) score = 1;
    else if (latin.length >= 2 && s.latin.startsWith(latin)) score = 2;
    else if (ja.length >= 2 && s.ja.includes(ja)) score = 3;
    if (score >= 0) scored.push([score, s.i, s]);
  }
  scored.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  return scored.slice(0, limit).map((x) => x[2]);
}

// 経路の文字（エクセルの内容欄の「( )」に入る）：英語名があれば英語、なければ入れたまま
export const placeText = (p) => (p ? p.en || p.ja : "");
export function routeText(route) {
  const a = placeText(route?.from);
  const b = placeText(route?.to);
  return a && b ? `${a} → ${b}` : a || b;
}

// 内容欄の末尾の「(前のメモ・経路)」を入れ替える
export function swapParen(desc, before, after) {
  let base = (desc || "").trim();
  if (before && base.endsWith(`(${before})`)) base = base.slice(0, -before.length - 2).trim();
  return after ? (base ? `${base} (${after})` : after) : base;
}

// 入力欄＋候補ボタン。history() は前に使った場所 [{ja, en}]
export function placeField(input, chipsEl, { history = () => [], onPick = () => {} } = {}) {
  const chip = (label, sub, onclick) => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "chip";
    b.append(label);
    if (sub) {
      const s = document.createElement("small");
      s.textContent = sub;
      b.append(s);
    }
    // 押した瞬間に入力欄のフォーカスが外れて候補が消えないように
    b.addEventListener("pointerdown", (e) => e.preventDefault());
    b.addEventListener("click", onclick);
    return b;
  };
  const pick = (p) => {
    input.value = p.ja;
    input.dataset.en = p.en || "";
    chipsEl.replaceChildren();
    onPick();
  };
  let seq = 0;
  async function refresh() {
    const q = input.value.trim();
    const my = ++seq;
    const past = history();
    let items;
    if (!q) items = past.slice(0, 6).map((p) => ({ ...p, sub: "前に使った" }));
    else {
      const qc = clean(q);
      const fromPast = past.filter((p) => clean(p.ja).includes(qc) || (p.en || "").toLowerCase().startsWith(q.toLowerCase()));
      const st = await searchStations(q, 8);
      if (my !== seq) return;
      const seen = new Set(fromPast.map((p) => p.ja));
      items = [
        ...fromPast.map((p) => ({ ...p, sub: "前に使った" })),
        ...st.filter((s) => !seen.has(s.ja)).map((s) => ({ ja: s.ja, en: s.en, sub: s.ops })),
      ].slice(0, 8);
    }
    chipsEl.replaceChildren(...items.map((p) => chip(p.ja, p.sub, () => pick(p))));
  }
  input.addEventListener("focus", () => {
    loadStations();
    refresh();
  });
  input.addEventListener("input", () => {
    input.dataset.en = ""; // 手で書き換えたら、選んだ駅の英語名は使わない
    refresh();
  });
  input.addEventListener("change", onPick);
  return {
    get: () => (input.value.trim() ? { ja: input.value.trim(), en: input.dataset.en || "" } : null),
    set: (p) => {
      input.value = p?.ja || "";
      input.dataset.en = p?.en || "";
      chipsEl.replaceChildren();
    },
    refresh,
  };
}

// 前に使った場所（新しい順・重複なし）
export function pastPlaces(receipts) {
  const seen = new Map();
  for (const r of [...receipts].sort((a, b) => b.createdAt - a.createdAt)) {
    for (const p of [r.route?.from, r.route?.to]) if (p?.ja && !seen.has(p.ja)) seen.set(p.ja, p);
  }
  return [...seen.values()];
}

// ---------- 会食の相手 ----------
// 「ABC : Yamada, Tanaka / XYZ : Suzuki」の形（同じ会社はまとめる）
export function attendeesText(guests, self) {
  const list = (guests || []).filter((g) => g.company || g.name);
  if (self?.name && !list.some((g) => g.company === self.company && g.name === self.name)) list.push(self);
  const byCompany = new Map();
  for (const g of list) {
    const k = (g.company || "").trim();
    if (!byCompany.has(k)) byCompany.set(k, []);
    if (g.name?.trim()) byCompany.get(k).push(g.name.trim());
  }
  return [...byCompany].map(([c, names]) => (c ? `${c} : ${names.join(", ")}`.replace(/ : $/, "") : names.join(", "))).join(" / ");
}

// 古い記録（文字だけ）から相手の一覧に戻す
export function parseAttendees(text) {
  const out = [];
  for (const part of (text || "").split(/\s*\/\s*/)) {
    if (!part.trim()) continue;
    const m = /^(.*?)\s*:\s*(.*)$/.exec(part);
    if (m) for (const n of m[2].split(/\s*,\s*/)) out.push({ company: m[1].trim(), name: n.trim() });
    else out.push({ company: "", name: part.trim() });
  }
  return out;
}

export function pastGuests(receipts) {
  const companies = new Map(); // 会社 → 名前の集合（新しい順）
  for (const r of [...receipts].sort((a, b) => b.createdAt - a.createdAt)) {
    for (const g of r.guests || []) {
      if (!g.company && !g.name) continue;
      if (!companies.has(g.company)) companies.set(g.company, new Set());
      if (g.name) companies.get(g.company).add(g.name);
    }
  }
  return companies;
}
