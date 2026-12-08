// 経費アプリ：撮影 → 読み取り → 月ごとのフォルダ → 精算（会社の書式のエクセル＋A4 の PDF）
import { inspectTemplate, fillTemplate } from "./xlsx-fill.js";
import { readLocally } from "./reader-local.js";
import { placeField, pastPlaces, routeText, swapParen, attendeesText, parseAttendees, pastGuests, loadStations } from "./places.js";

// ---------- 保存（IndexedDB） ----------
const DB_NAME = "expense-app";
const dbPromise = new Promise((resolve, reject) => {
  const req = indexedDB.open(DB_NAME, 1);
  req.onupgradeneeded = () => {
    const db = req.result;
    db.createObjectStore("receipts", { keyPath: "id" });
    db.createObjectStore("kv");
  };
  req.onsuccess = () => resolve(req.result);
  req.onerror = () => reject(req.error);
});
const tx = async (store, mode, fn) => {
  const db = await dbPromise;
  return new Promise((resolve, reject) => {
    const t = db.transaction(store, mode);
    const result = fn(t.objectStore(store));
    t.oncomplete = () => resolve(result instanceof IDBRequest ? result.result : result);
    t.onerror = () => reject(t.error);
  });
};
const db = {
  all: () => tx("receipts", "readonly", (s) => s.getAll()),
  get: (id) => tx("receipts", "readonly", (s) => s.get(id)),
  put: (r) => tx("receipts", "readwrite", (s) => s.put(r)),
  del: (id) => tx("receipts", "readwrite", (s) => s.delete(id)),
  kvGet: (k) => tx("kv", "readonly", (s) => s.get(k)),
  kvSet: (k, v) => tx("kv", "readwrite", (s) => s.put(v, k)),
};
navigator.storage?.persist?.(); // iPhone が勝手にデータを消さないようにお願いする

// ---------- 小物 ----------
const $ = (id) => document.getElementById(id);
const yen = (n) => (n > 0 ? "¥" + n.toLocaleString("ja-JP") : "—");
const today = () => new Date().toLocaleDateString("sv-SE"); // YYYY-MM-DD
const monthLabel = (m) => `${m.slice(0, 4)}年${Number(m.slice(5, 7))}月`;
const isDate = (s) => /^\d{4}-\d{2}-\d{2}$/.test(s || "");
const safeName = (s) => (s || "").replace(/[\\/:*?"<>|\s]+/g, "").slice(0, 30);
const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
let toastTimer;
function toast(msg, ms = 2600) {
  const el = $("toast");
  el.textContent = msg;
  el.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (el.hidden = true), ms);
}
const objectUrls = new Set();
function blobUrl(blob) {
  const u = URL.createObjectURL(blob);
  objectUrls.add(u);
  return u;
}
function freeUrls() {
  for (const u of objectUrls) URL.revokeObjectURL(u);
  objectUrls.clear();
}
function el(tag, props = {}, ...children) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) {
    if (k === "class") e.className = v;
    else if (k.startsWith("on")) e.addEventListener(k.slice(2), v);
    else e.setAttribute(k, v);
  }
  for (const c of children) if (c != null) e.append(c);
  return e;
}

// 写真を縮める（長い辺 1600px の JPEG）＋ 一覧用の小さい画像
async function shrink(file, max) {
  const img = await new Promise((resolve, reject) => {
    const i = new Image();
    i.onload = () => resolve(i);
    i.onerror = () => reject(new Error("画像を開けませんでした"));
    i.src = URL.createObjectURL(file);
  });
  const s = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
  const c = document.createElement("canvas");
  c.width = Math.round(img.naturalWidth * s);
  c.height = Math.round(img.naturalHeight * s);
  c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
  URL.revokeObjectURL(img.src);
  return new Promise((resolve) => c.toBlob(resolve, "image/jpeg", 0.85));
}

// ---------- 設定・書式 ----------
let template = null; // {buffer, info, fileName}
async function loadTemplate() {
  const t = await db.kvGet("template");
  if (t) template = { ...t, info: await inspectTemplate(t.buffer) };
}
async function settings() {
  return { apiKey: "", model: "claude-opus-5-5", selfCompany: "", selfName: "", ...((await db.kvGet("settings")) || {}) };
}
const selfOf = (s) => (s.selfName ? { company: s.selfCompany || "", name: s.selfName } : null);
// 会食の相手が入っているか（自分は数えない）
const hasGuests = (r) => (r.guests ? r.guests.some((g) => g.company || g.name) : !!r.attendees);

// ---------- 読み取り ----------
// ふだんは iPhone の中で読む。useClaude のときだけ Claude（API・有料）で読む
const reading = new Set();
async function readReceipt(id, { useClaude = false } = {}) {
  if (reading.has(id)) return;
  const r = await db.get(id);
  if (!r) return;
  const s = await settings();
  if (useClaude && !s.apiKey) {
    alert("Claude で読むには、設定で API キーを入れてください");
    return;
  }
  if (!template) {
    r.status = "error";
    r.error = "書式が未設定です（設定から読み込んでください）";
    await db.put(r);
    render();
    return;
  }
  reading.add(id);
  r.status = "reading";
  r.error = "";
  await db.put(r);
  render();
  try {
    const rt = routeText(r.route);
    const memo = [r.memo, rt && `経路 ${rt}`].filter(Boolean).join("／");
    const args = { image: r.image, memo: useClaude ? memo : r.memo, sections: template.info.sections, year: new Date().getFullYear() };
    const data = useClaude
      ? await (await import("./reader-claude.js")).readWithClaude({ ...args, apiKey: s.apiKey, model: s.model })
      : await readLocally(args);
    const cur = (await db.get(id)) || r;
    // 経路を選んであれば、内容欄の「( )」はメモより経路を優先
    if (rt && !useClaude) data.description = swapParen(data.description, r.memo, rt);
    if (rt && data.section === "other" && !data.category) {
      data.section = "travel";
      data.category = (template.info.sections.travel?.categories || []).find((c) => /taxi/i.test(c)) || "";
      if (!data.description || data.description.startsWith("(")) data.description = swapParen("Taxi", "", rt);
    }
    if (cur.guests && data.section === "entertainment") delete data.attendees;
    Object.assign(cur, data, { status: "done", error: "" });
    if (isDate(cur.date)) cur.month = cur.date.slice(0, 7);
    cur.name = `${isDate(cur.date) ? cur.date : today()}_${safeName(cur.vendorShort || cur.vendor) || "レシート"}`;
    await db.put(cur);
  } catch (e) {
    const cur = (await db.get(id)) || r;
    cur.status = "error";
    cur.error = String(e.message || e).slice(0, 200);
    await db.put(cur);
  } finally {
    reading.delete(id);
    // 確認画面で入力中なら上書きしない（読み取りが終わったことだけ知らせる）
    if (view.name === "receipt" && view.id === id && document.activeElement?.closest?.("#r-form")) toast("読み取りが終わりました");
    else render();
  }
}

// 起動時：読み取り待ち・失敗（ネットがなかった等）を読み直す
async function retryPending() {
  for (const r of await db.all()) {
    const netError = r.status === "error" && /ネット/.test(r.error || "");
    if (r.status === "pending" || netError || (r.status === "reading" && !reading.has(r.id))) readReceipt(r.id);
  }
}
window.addEventListener("online", retryPending);

// ---------- 撮影 ----------
async function addPhotos(files, askMemo) {
  for (const file of files) {
    let memo = "";
    let route = null;
    if (askMemo) {
      const res = await memoDialog(file);
      if (res === null) continue;
      ({ memo, route } = res);
    }
    const image = await shrink(file, 1600);
    const thumb = await shrink(file, 240);
    const now = today();
    const r = {
      id: newId(), createdAt: Date.now(), month: now.slice(0, 7), name: `${now}_読み取り中`,
      image, thumb, memo, route, status: "pending",
      date: "", vendor: "", vendorShort: "", section: "other", category: "", location: "",
      description: "", attendees: "", amount: 0, taxRate: "不明", hotelNights: 0, note: "", confidence: "",
    };
    await db.put(r);
    render();
    readReceipt(r.id);
  }
}
let placesCache = [];
const refreshPlaces = async () => (placesCache = pastPlaces(await db.all()));
const dFrom = placeField($("d-from"), $("sd-from"), { history: () => placesCache });
const dTo = placeField($("d-to"), $("sd-to"), { history: () => placesCache });
// メモの画面は1つずつ順番に開く（前の画面の「閉じた」知らせが、次の画面の答えとして読まれないように）
let dialogChain = Promise.resolve();
function memoDialog(file) {
  const run = dialogChain.then(() => openMemoDialog(file));
  dialogChain = run.catch(() => {});
  return run;
}
function openMemoDialog(file) {
  return new Promise((resolve) => {
    const d = $("memo-dialog");
    const wrap = $("memo-preview-wrap");
    wrap.replaceChildren(el("img", { class: "memo-preview", alt: "撮ったレシート", src: blobUrl(file) }));
    $("memo-text").value = "";
    dFrom.set(null);
    dTo.set(null);
    refreshPlaces();
    loadStations();
    d.onclose = () => {
      if (d.returnValue !== "save") return resolve(null);
      const from = dFrom.get(), to = dTo.get();
      resolve({ memo: $("memo-text").value.trim(), route: from || to ? { from, to } : null });
    };
    d.returnValue = "";
    d.showModal();
  });
}
$("camera").addEventListener("change", (e) => {
  addPhotos([...e.target.files], true);
  e.target.value = "";
});
$("library").addEventListener("change", (e) => {
  addPhotos([...e.target.files], e.target.files.length === 1);
  e.target.value = "";
});

// ---------- 画面 ----------
let view = { name: "home" };
function go(v) {
  view = v;
  render();
  window.scrollTo(0, 0);
}
$("back").addEventListener("click", () => {
  if (view.name === "receipt") go({ name: "month", month: view.month });
  else go({ name: "home" });
});
$("open-settings").addEventListener("click", () => go({ name: "settings" }));

function needsCheck(r) {
  if (r.status !== "done") return r.status === "error";
  if (r.confidence && r.confidence !== "高") return true;
  if (!(r.amount > 0) || !r.category) return true;
  if (r.section === "entertainment" && !hasGuests(r)) return true;
  return false;
}
function sortForReport(rows) {
  const order = ["travel", "entertainment", "other"];
  return [...rows].sort(
    (a, b) =>
      order.indexOf(a.section) - order.indexOf(b.section) ||
      (a.date || "9999").localeCompare(b.date || "9999") ||
      a.createdAt - b.createdAt,
  );
}

// 描画は1つずつ順番に（読み取りの完了と画面の移動が重なっても、古い描画が後から上書きしないように）
let renderChain = Promise.resolve();
function render() {
  renderChain = renderChain.then(doRender).catch((e) => console.error(e));
  return renderChain;
}
async function doRender() {
  freeUrls();
  for (const id of ["home", "month", "receipt", "settings"]) $("view-" + id).hidden = view.name !== id;
  $("back").hidden = view.name === "home";
  $("open-settings").hidden = view.name === "settings";
  document.querySelector(".capture").hidden = view.name === "settings" || view.name === "receipt";
  if (view.name === "home") return renderHome();
  if (view.name === "month") return renderMonth();
  if (view.name === "receipt") return renderReceipt();
  if (view.name === "settings") return renderSettings();
}

async function renderHome() {
  $("title").textContent = "Snapense";
  const notice = $("setup-notice");
  notice.hidden = !!template;
  notice.replaceChildren(
    "はじめに、設定で経費精算の書式（.xlsx）を読み込んでください。",
    el("br"),
    el("button", { class: "btn", onclick: () => go({ name: "settings" }) }, "設定を開く"),
  );
  const all = await db.all();
  const months = {};
  for (const r of all) (months[r.month] ||= []).push(r);
  const keys = Object.keys(months).sort().reverse();
  $("empty-home").hidden = keys.length > 0;
  const settled = (await db.kvGet("settled")) || {};
  $("months").replaceChildren(
    ...keys.map((m) => {
      const rows = months[m];
      const total = rows.reduce((t, r) => t + (r.amount || 0), 0);
      const checks = rows.filter(needsCheck).length;
      const busy = rows.filter((r) => r.status === "pending" || r.status === "reading").length;
      return el("li", {},
        el("button", { class: "row", onclick: () => go({ name: "month", month: m }) },
          el("span", { class: "folder" }, String(Number(m.slice(5, 7))) + "月"),
          el("span", { class: "main" },
            el("div", { class: "name" }, monthLabel(m),
              busy ? el("span", { class: "badge busy" }, `読み取り中 ${busy}`) : null,
              checks ? el("span", { class: "badge" }, `要確認 ${checks}`) : null),
            el("div", { class: "sub" }, `${rows.length}件` + (settled[m] ? `・精算済み ${settled[m]}` : ""))),
          el("span", { class: "amount" }, yen(total))));
    }),
  );
}

async function renderMonth() {
  const m = view.month;
  $("title").textContent = monthLabel(m);
  const rows = sortForReport((await db.all()).filter((r) => r.month === m));
  if (!rows.length) return go({ name: "home" });
  $("month-count").textContent = rows.length;
  $("month-total").textContent = yen(rows.reduce((t, r) => t + (r.amount || 0), 0));
  const checks = rows.filter(needsCheck);
  const box = $("month-checks");
  box.hidden = !checks.length;
  box.replaceChildren(
    "確認が必要なレシートがあります（タップして直せます）",
    el("ul", {}, ...checks.map((r) => el("li", {}, `${r.name}：${checkReason(r)}`))),
  );
  $("receipts").replaceChildren(
    ...rows.map((r) =>
      el("li", {},
        el("button", { class: "row", onclick: () => go({ name: "receipt", id: r.id, month: m }) },
          el("img", { class: "thumb", alt: "", src: blobUrl(r.thumb) }),
          el("span", { class: "main" },
            el("div", { class: "name" }, r.name,
              r.status === "reading" || r.status === "pending" ? el("span", { class: "badge busy" }, "読み取り中") : null,
              needsCheck(r) ? el("span", { class: "badge" }, "要確認") : null),
            el("div", { class: "sub" }, [r.category, r.description].filter(Boolean).join("・") || r.memo || "")),
          el("span", { class: "amount" }, yen(r.amount))))),
  );
  if ($("save-panel").dataset.month !== m) $("save-panel").hidden = true;
  const settled = (await db.kvGet("settled")) || {};
  $("settled-at").hidden = !settled[m];
  $("settled-at").textContent = settled[m] ? `前回の精算：${settled[m]}` : "";
}
function checkReason(r) {
  if (r.status === "error") return r.error || "読み取りに失敗";
  if (!(r.amount > 0)) return "金額";
  if (!r.category) return "区分";
  if (r.section === "entertainment" && !hasGuests(r)) return "出席者";
  return r.note || "読み取りの確認";
}

// 確認画面の選択（ボタン）の状態
const form = { section: "other", category: "", tax: "不明" };

function chips(container, options, current, onPick) {
  $(container).replaceChildren(
    ...options.map(([value, label]) =>
      el("button", {
        type: "button",
        class: "chip" + (value === current ? " on" : ""),
        "aria-pressed": String(value === current),
        onclick: () => onPick(value),
      }, label)),
  );
}
function drawChoices() {
  const secs = [["travel", "Travel（交通）"], ["entertainment", "Entertainment（会食）"], ["other", "Other（その他）"]];
  chips("c-section", secs, form.section, (v) => {
    form.section = v;
    if (!(template?.info.sections[v]?.categories || []).includes(form.category)) form.category = "";
    drawChoices();
  });
  const cats = template?.info.sections[form.section]?.categories || [];
  chips("c-category", cats.map((c) => [c, c.replace(/^T&E\s*/, "")]), form.category, (v) => {
    form.category = v;
    drawChoices();
  });
  chips("c-tax", [["10%", "10%"], ["8%", "8%"], ["不明", "不明"]], form.tax, (v) => {
    form.tax = v;
    drawChoices();
  });
  $("l-attendees").hidden = form.section !== "entertainment";
  $("l-route").hidden = form.section !== "travel";
}

// 前に入れたもの（確認済み）を候補として出す
async function drawSuggestions(r) {
  const done = (await db.all()).filter((x) => x.id !== r.id && x.confidence === "高").sort((a, b) => b.createdAt - a.createdAt);
  const pick = (field, filter = () => true) => {
    const seen = new Set();
    for (const x of done) {
      const v = (x[field] || "").trim();
      if (v && filter(x) && !seen.has(v)) seen.add(v);
      if (seen.size >= 6) break;
    }
    return [...seen];
  };
  const fill = (id, input, values) =>
    $(id).replaceChildren(...values.map((v) =>
      el("button", { type: "button", class: "chip", onclick: () => ($(input).value = v) }, v)));
  fill("s-description", "f-description", pick("description", (x) => x.section === form.section));
  fill("s-location", "f-location", pick("location"));
}

// 経路（出発・到着）
let lastParen = "";
const fFrom = placeField($("f-from"), $("s-from"), { history: () => placesCache, onPick: () => updateParen() });
const fTo = placeField($("f-to"), $("s-to"), { history: () => placesCache, onPick: () => updateParen() });

// 会食の相手（会社・名前の組を人数分）
let guestHistory = new Map();
function guestRow(g) {
  const company = el("input", { type: "text", class: "g-company", placeholder: "会社名（例 ABC）", autocomplete: "off", "aria-label": "会社名" });
  const name = el("input", { type: "text", class: "g-name", placeholder: "名前（例 Yamada）", autocomplete: "off", "aria-label": "名前" });
  company.value = g.company || "";
  name.value = g.name || "";
  const row = el("div", { class: "guest" }, company, name,
    el("button", { type: "button", class: "del", "aria-label": "この人を消す", onclick: () => {
      row.remove();
      if (!$("guest-rows").children.length) $("guest-rows").append(guestRow({}));
      $("s-guests").replaceChildren();
    } }, "×"));
  const suggest = (input, values) => {
    const q = input.value.trim().toLowerCase();
    $("s-guests").replaceChildren(...values.filter((v) => v && v.toLowerCase().startsWith(q) && v !== input.value.trim()).slice(0, 8).map((v) => {
      const b = el("button", { type: "button", class: "chip" }, v);
      b.addEventListener("pointerdown", (e) => e.preventDefault());
      b.addEventListener("click", () => {
        input.value = v;
        $("s-guests").replaceChildren();
        if (input === company && !name.value) name.focus();
      });
      return b;
    }));
  };
  const companies = () => [...guestHistory.keys()];
  const names = () => [...(guestHistory.get(company.value.trim()) || [])];
  for (const [input, values] of [[company, companies], [name, names]]) {
    input.addEventListener("focus", () => suggest(input, values()));
    input.addEventListener("input", () => suggest(input, values()));
  }
  return row;
}
function drawGuests(list) {
  $("guest-rows").replaceChildren(...list.map(guestRow));
  $("s-guests").replaceChildren();
}
function readGuests() {
  return [...$("guest-rows").querySelectorAll(".guest")]
    .map((row) => ({ company: row.querySelector(".g-company").value.trim(), name: row.querySelector(".g-name").value.trim() }))
    .filter((g) => g.company || g.name);
}
$("add-guest").addEventListener("click", () => {
  const rows = $("guest-rows");
  const last = rows.lastElementChild;
  const company = last?.querySelector(".g-company").value.trim() || "";
  const row = guestRow({ company });
  rows.append(row);
  row.querySelector(company ? ".g-name" : ".g-company").focus();
});

async function renderReceipt() {
  const r = await db.get(view.id);
  if (!r) return go({ name: "month", month: view.month });
  const s = await settings();
  $("title").textContent = r.name;
  $("r-image-wrap").replaceChildren(el("img", { class: "r-image", alt: "レシート", src: blobUrl(r.image) }));
  $("r-status").textContent =
    r.status === "reading" || r.status === "pending" ? "読み取り中です…（入力しながら待てます）" :
    r.status === "error" ? `読み取りできませんでした：${r.error}` :
    r.confidence === "高" ? "確認済み" : "読み取った内容を確かめて、違うところを直してください";
  $("f-memo").value = r.memo || "";
  $("f-date").value = r.date || "";
  $("f-vendor").value = r.vendor || "";
  $("f-location").value = r.location || "Tokyo";
  $("f-description").value = r.description || "";
  $("f-amount").value = r.amount || "";
  const all = await db.all();
  placesCache = pastPlaces(all.filter((x) => x.id !== r.id));
  guestHistory = pastGuests(all.filter((x) => x.id !== r.id));
  fFrom.set(r.route?.from);
  fTo.set(r.route?.to);
  lastParen = routeText(r.route) || r.memo || "";
  const self = selfOf(s);
  const guests = (r.guests || parseAttendees(r.attendees)).filter((g) => !(self && g.company === self.company && g.name === self.name));
  drawGuests(guests.length ? guests : [{ company: "", name: "" }]);
  $("self-hint").textContent = self ? `自分（${attendeesText([], self)}）は自動で入ります。変えるときは設定で。` : "設定で「自分」を入れておくと、毎回自動で入ります。";
  form.section = r.section || "other";
  form.category = r.category || "";
  form.tax = r.taxRate || "不明";
  drawChoices();
  drawSuggestions(r);
  $("r-note").textContent = r.note || "";
  $("r-ocr").hidden = !r.ocrText;
  $("r-ocr-text").textContent = r.ocrText || "";
  $("r-reread").hidden = !s.apiKey;
}
async function saveForm({ confirmed = true } = {}) {
  const r = await db.get(view.id);
  if (!r) return null;
  Object.assign(r, {
    memo: $("f-memo").value.trim(),
    date: $("f-date").value,
    vendor: $("f-vendor").value.trim(),
    section: form.section,
    category: form.category,
    location: $("f-location").value.trim(),
    description: $("f-description").value.trim(),
    route: form.section === "travel" && (fFrom.get() || fTo.get()) ? { from: fFrom.get(), to: fTo.get() } : null,
    guests: form.section === "entertainment" ? readGuests() : [],
    attendees: form.section === "entertainment" ? attendeesText(readGuests(), selfOf(await settings())) : "",
    amount: Math.max(0, Math.round(Number($("f-amount").value) || 0)),
    taxRate: form.tax,
  });
  if (confirmed) {
    r.confidence = "高"; // 自分で確かめた
    r.note = "";
    if (r.status !== "done") r.status = "done";
  }
  if (isDate(r.date)) r.month = r.date.slice(0, 7);
  r.vendorShort = r.vendorShort && r.vendor.includes(r.vendorShort) ? r.vendorShort : r.vendor;
  r.name = `${isDate(r.date) ? r.date : today()}_${safeName(r.vendorShort) || "レシート"}`;
  await db.put(r);
  return r;
}
$("r-form").addEventListener("submit", async (e) => {
  e.preventDefault();
  if (!form.category) return alert("区分を選んでください");
  if (!(Number($("f-amount").value) > 0)) return alert("金額を入れてください");
  const r = await saveForm();
  if (r) {
    toast("保存しました");
    go({ name: "month", month: r.month });
  }
});
$("r-reread").addEventListener("click", async () => {
  const r = await saveForm({ confirmed: false });
  if (!r) return;
  readReceipt(r.id, { useClaude: true });
  go({ name: "month", month: r.month });
});
$("r-delete").addEventListener("click", async () => {
  if (!confirm("このレシートを削除しますか？")) return;
  await db.del(view.id);
  go({ name: "month", month: view.month });
});

async function renderSettings() {
  $("title").textContent = "設定";
  const s = await settings();
  $("api-key").value = s.apiKey || "";
  $("self-company").value = s.selfCompany || "";
  $("self-name").value = s.selfName || "";
  $("model").value = s.model || "claude-opus-5-5";
  $("tpl-status").textContent = template
    ? `読み込み済み：${template.fileName}（${template.info.employeeName || "名前なし"}）` +
      (template.info.leftover ? `\n※ この書式には前の入力が ${template.info.leftover} 行残っています。精算のときは自動で消して、今月の分だけを入れます。` : "")
    : "まだ読み込んでいません";
  $("tpl-status").style.color = template ? "var(--muted)" : "";
}
$("save-settings").addEventListener("click", async () => {
  await db.kvSet("settings", { ...(await settings()), apiKey: $("api-key").value.trim(), model: $("model").value,
    selfCompany: $("self-company").value.trim(), selfName: $("self-name").value.trim() });
  toast("保存しました");
  retryErrors();
  go({ name: "home" });
});
async function retryErrors() {
  for (const r of await db.all()) {
    if (r.status === "error" && /書式|ネット/.test(r.error || "")) {
      r.status = "pending";
      await db.put(r);
    }
  }
  retryPending();
}
$("tpl-file").addEventListener("change", async (e) => {
  const file = e.target.files[0];
  e.target.value = "";
  if (!file) return;
  try {
    const buffer = await file.arrayBuffer();
    const info = await inspectTemplate(buffer);
    await db.kvSet("template", { buffer, fileName: file.name });
    template = { buffer, info, fileName: file.name };
    toast("書式を読み込みました");
    renderSettings();
    retryErrors();
  } catch (err) {
    alert("この書式は読み込めませんでした：" + err.message);
  }
});

// ---------- 精算（エクセル＋PDF） ----------
// 共有シート（「ファイルに保存」）で渡す。ボタンを押した直後に呼ぶこと（iPhone は時間がたつと共有を断る）
async function shareFiles(files, title) {
  // エクセルの形式が共有できないときは、汎用の形式にして渡し直す
  const variants = [files, files.map((f) => new File([f], f.name, { type: "application/octet-stream" }))];
  for (const fs of variants) {
    if (!navigator.canShare?.({ files: fs })) continue;
    try {
      await navigator.share({ files: fs, title });
      return true;
    } catch (e) {
      if (e.name === "AbortError") return false;
    }
  }
  for (const f of files) {
    const a = el("a", { href: URL.createObjectURL(f), download: f.name });
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  }
  return true;
}

async function buildPdf(rows) {
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: "mm", format: "a4" });
  const W = 210, H = 297, margin = 12, gap = 6, cap = 6;
  const cw = (W - 2 * margin - gap) / 2, ch = (H - 2 * margin - gap) / 2;
  for (let i = 0; i < rows.length; i++) {
    const j = i % 4;
    if (i > 0 && j === 0) doc.addPage();
    const r = rows[i];
    const x0 = margin + (j % 2) * (cw + gap);
    const y0 = margin + Math.floor(j / 2) * (ch + gap);
    doc.setFontSize(9);
    doc.text(`Ref ${r.ref}   ${r.date || ""}   ${r.amount > 0 ? "JPY " + r.amount.toLocaleString("en-US") : ""}`, x0, y0 + 4);
    const bmp = await createImageBitmap(r.image);
    const s = Math.min(cw / bmp.width, (ch - cap) / bmp.height);
    const w = bmp.width * s, h = bmp.height * s;
    bmp.close();
    const data = new Uint8Array(await r.image.arrayBuffer());
    doc.addImage(data, "JPEG", x0 + (cw - w) / 2, y0 + cap, w, h);
  }
  return doc.output("blob");
}

$("settle").addEventListener("click", async () => {
  const m = view.month;
  if (!template) return alert("先に設定で経費精算の書式を読み込んでください");
  const rows = sortForReport((await db.all()).filter((r) => r.month === m));
  if (rows.some((r) => r.status === "pending" || r.status === "reading")) return alert("読み取り中のレシートがあります。終わってからもう一度押してください");
  const checks = rows.filter(needsCheck);
  if (checks.length && !confirm(`確認が必要なレシートが ${checks.length} 件あります。このまま精算しますか？`)) return;
  const btn = $("settle");
  btn.disabled = true;
  btn.textContent = "作成中…";
  try {
    const self = selfOf(await settings());
    rows.forEach((r, i) => {
      r.ref = i + 1;
      if (r.section === "entertainment" && r.guests) r.attendees = attendeesText(r.guests, self);
    });
    const ym = m.replace("-", "");
    const who = template.info.employeeName || "";
    const suffix = who ? `_${who}` : "";
    const { blob: xlsx, overflow } = await fillTemplate(template.buffer, rows, template.info);
    const pdf = await buildPdf(rows);
    const files = [
      new File([xlsx], `${ym}_Expense Report${suffix}.xlsx`, { type: xlsx.type }),
      new File([pdf], `${ym}_Receipts${suffix}.pdf`, { type: "application/pdf" }),
    ];
    if (overflow.length) alert(`書式の行が足りず、Ref ${overflow.join(", ")} は書き込めませんでした`);
    // 作るのに時間がかかると iPhone が共有を断るので、保存はボタンを1つずつ押してもらう
    showSavePanel(m, files);
  } catch (e) {
    alert("作成できませんでした：" + e.message);
  } finally {
    btn.disabled = false;
    btn.textContent = "精算する（エクセル＋PDF）";
  }
});

function showSavePanel(month, files) {
  const panel = $("save-panel");
  // ファイルはもう出来ているので、ボタンを押した直後に共有が始まる（iPhone に断られない）
  const button = (list, label, primary) => {
    const b = el("button", { type: "button", class: primary ? "btn primary" : "btn" }, label);
    b.addEventListener("click", async () => {
      if (await shareFiles(list, `${monthLabel(month)}の経費精算`)) {
        b.textContent = "✓ " + label;
        b.classList.remove("primary");
        const settled = (await db.kvGet("settled")) || {};
        settled[month] = new Date().toLocaleString("ja-JP", { month: "numeric", day: "numeric", hour: "2-digit", minute: "2-digit" });
        await db.kvSet("settled", settled);
      }
    });
    return b;
  };
  panel.replaceChildren(
    el("div", {}, "できました。「Save to Files」で保存してください。"),
    el("div", { class: "actions" }, button(files, "エクセルと PDF をまとめて保存", true)),
    el("div", { class: "hint save-one" }, "片方しか入らなかったときは、1つずつ："),
    el("div", { class: "actions" }, button([files[0]], "エクセルだけ"), button([files[1]], "PDF だけ")),
  );
  panel.dataset.month = month;
  panel.hidden = false;
  panel.scrollIntoView({ behavior: "smooth", block: "center" });
}

$("export-photos").addEventListener("click", async () => {
  const rows = sortForReport((await db.all()).filter((r) => r.month === view.month));
  const used = {};
  const files = rows.map((r) => {
    let n = r.name;
    used[n] = (used[n] || 0) + 1;
    if (used[n] > 1) n += `_${used[n]}`;
    return new File([r.image], `${n}.jpg`, { type: "image/jpeg" });
  });
  await shareFiles(files, `${monthLabel(view.month)}のレシート`);
});

// ---------- 起動 ----------
if ("serviceWorker" in navigator && location.protocol === "https:") {
  navigator.serviceWorker.register("sw.js");
}
(async () => {
  try {
    await loadTemplate();
  } catch (e) {
    console.error(e);
  }
  await render();
  retryPending();
})();

// 経路を書き直したら、内容（Description）の「( )」も合わせる（備考はエクセルに入れない）
function updateParen() {
  const next = routeText({ from: fFrom.get(), to: fTo.get() });
  $("f-description").value = swapParen($("f-description").value, lastParen, next);
  lastParen = next;
}
