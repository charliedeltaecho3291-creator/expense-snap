// 会社の経費精算の書式（.xlsx）を読み、行を書き込んで新しい .xlsx を作る。
// 書式そのもの（区分・勘定コード・行の位置）は利用者が読み込んだファイルから毎回読み取る。
// このファイル（公開されるコード）には会社固有の情報を書かない。
/* global JSZip */

const NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";

const parseXml = (text) => new DOMParser().parseFromString(text, "application/xml");
const serialize = (doc) => {
  let s = new XMLSerializer().serializeToString(doc);
  if (!s.startsWith("<?xml")) s = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + s;
  return s;
};

const colToNum = (col) => [...col].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const splitRef = (ref) => {
  const m = /^([A-Z]+)(\d+)$/.exec(ref);
  return { col: m[1], row: Number(m[2]) };
};

// 日付（YYYY-MM-DD）→ Excel の通し番号
export function excelSerial(iso) {
  const [y, m, d] = iso.split("-").map(Number);
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
}

class Sheet {
  constructor(path, doc, shared) {
    this.path = path;
    this.doc = doc;
    this.shared = shared;
    this.sheetData = doc.getElementsByTagNameNS(NS, "sheetData")[0];
  }

  findRow(r) {
    for (const row of this.sheetData.getElementsByTagNameNS(NS, "row")) {
      if (Number(row.getAttribute("r")) === r) return row;
    }
    return null;
  }

  getCell(ref) {
    const row = this.findRow(splitRef(ref).row);
    if (!row) return null;
    for (const c of row.getElementsByTagNameNS(NS, "c")) if (c.getAttribute("r") === ref) return c;
    return null;
  }

  ensureCell(ref) {
    const { col, row: r } = splitRef(ref);
    let row = this.findRow(r);
    if (!row) {
      row = this.doc.createElementNS(NS, "row");
      row.setAttribute("r", String(r));
      const after = [...this.sheetData.getElementsByTagNameNS(NS, "row")].find((x) => Number(x.getAttribute("r")) > r);
      this.sheetData.insertBefore(row, after || null);
    }
    let cell = [...row.getElementsByTagNameNS(NS, "c")].find((c) => c.getAttribute("r") === ref);
    if (!cell) {
      cell = this.doc.createElementNS(NS, "c");
      cell.setAttribute("r", ref);
      const after = [...row.getElementsByTagNameNS(NS, "c")].find(
        (c) => colToNum(splitRef(c.getAttribute("r")).col) > colToNum(col),
      );
      row.insertBefore(cell, after || null);
    }
    return cell;
  }

  text(ref) {
    const c = this.getCell(ref);
    if (!c) return "";
    const t = c.getAttribute("t");
    if (t === "inlineStr") return [...c.getElementsByTagNameNS(NS, "t")].map((x) => x.textContent).join("");
    const v = c.getElementsByTagNameNS(NS, "v")[0];
    if (!v) return "";
    if (t === "s") return this.shared[Number(v.textContent)] ?? "";
    return v.textContent;
  }

  formula(ref) {
    const f = this.getCell(ref)?.getElementsByTagNameNS(NS, "f")[0];
    return f ? f.textContent : "";
  }

  clearValue(cell) {
    for (const tag of ["f", "v", "is"]) {
      for (const el of [...cell.getElementsByTagNameNS(NS, tag)]) cell.removeChild(el);
    }
    cell.removeAttribute("t");
  }

  setNumber(ref, n) {
    const cell = this.ensureCell(ref);
    this.clearValue(cell);
    const v = this.doc.createElementNS(NS, "v");
    v.textContent = String(n);
    cell.appendChild(v);
  }

  // 文字は共有文字列（sharedStrings）に入れる。iPhone のプレビューは「セルの中に直接書いた文字」を表示しないことがあるため
  setString(ref, s) {
    const cell = this.ensureCell(ref);
    this.clearValue(cell);
    if (s === "" || s == null) return;
    cell.setAttribute("t", "s");
    const v = this.doc.createElementNS(NS, "v");
    v.textContent = String(this.addShared(s));
    cell.appendChild(v);
  }

  addShared(s) {
    let i = this.shared.indexOf(s);
    if (i < 0) {
      i = this.shared.length;
      this.shared.push(s);
      (this.added ||= []).push(s);
    }
    return i;
  }

  number(ref) {
    const c = this.getCell(ref);
    const v = c?.getElementsByTagNameNS(NS, "v")[0];
    return v && !c.getAttribute("t") ? Number(v.textContent) : null;
  }

  // 式はそのまま残し、表示用の値（キャッシュ）だけ書き換える
  setCachedNumber(ref, n) {
    const cell = this.getCell(ref);
    if (!cell) return;
    cell.removeAttribute("t");
    let v = cell.getElementsByTagNameNS(NS, "v")[0];
    if (!v) {
      v = this.doc.createElementNS(NS, "v");
      cell.appendChild(v);
    }
    v.textContent = String(n);
  }

  // 式の表示用の値を文字で（「-」など）
  setCachedString(ref, str) {
    const cell = this.getCell(ref);
    if (!cell || !cell.getElementsByTagNameNS(NS, "f")[0]) return;
    cell.setAttribute("t", "str");
    let v = cell.getElementsByTagNameNS(NS, "v")[0];
    if (!v) {
      v = this.doc.createElementNS(NS, "v");
      cell.appendChild(v);
    }
    v.textContent = str;
  }

  // 値だけ消す（式・書式・入力規則は残す）
  clear(ref) {
    const cell = this.getCell(ref);
    if (!cell || cell.getElementsByTagNameNS(NS, "f")[0]) return;
    this.clearValue(cell);
  }

  maxRow() {
    const rows = [...this.sheetData.getElementsByTagNameNS(NS, "row")];
    return rows.length ? Number(rows[rows.length - 1].getAttribute("r")) : 0;
  }
}

async function openWorkbook(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const wbDoc = parseXml(await zip.file("xl/workbook.xml").async("string"));
  const relDoc = parseXml(await zip.file("xl/_rels/workbook.xml.rels").async("string"));
  const targets = {};
  for (const rel of relDoc.getElementsByTagNameNS(NS_PKG_REL, "Relationship")) {
    targets[rel.getAttribute("Id")] = rel.getAttribute("Target");
  }
  let shared = [];
  const sst = zip.file("xl/sharedStrings.xml");
  if (sst) {
    const sDoc = parseXml(await sst.async("string"));
    shared = [...sDoc.getElementsByTagNameNS(NS, "si")].map((si) =>
      [...si.getElementsByTagNameNS(NS, "t")].map((t) => t.textContent).join(""),
    );
  }
  const sheets = {};
  for (const s of wbDoc.getElementsByTagNameNS(NS, "sheet")) {
    const target = targets[s.getAttributeNS(NS_R, "id")];
    if (!target) continue;
    const path = target.startsWith("/") ? target.slice(1) : "xl/" + target.replace(/^\.\//, "");
    sheets[s.getAttribute("name")] = path;
  }
  return { zip, wbDoc, shared, sheets };
}

// 共有文字列の表に、新しく使った文字を書き足す
async function saveShared(wb, added) {
  const path = "xl/sharedStrings.xml";
  let doc;
  const f = wb.zip.file(path);
  if (f) doc = parseXml(await f.async("string"));
  else {
    doc = parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="${NS}" count="0" uniqueCount="0"></sst>`);
    // 新しく作るときは、ブックの関係と種類の一覧にも足す
    const rels = parseXml(await wb.zip.file("xl/_rels/workbook.xml.rels").async("string"));
    const rel = rels.createElementNS(NS_PKG_REL, "Relationship");
    rel.setAttribute("Id", "rIdSharedStrings");
    rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings");
    rel.setAttribute("Target", "sharedStrings.xml");
    rels.documentElement.appendChild(rel);
    wb.zip.file("xl/_rels/workbook.xml.rels", serialize(rels));
    const ct = parseXml(await wb.zip.file("[Content_Types].xml").async("string"));
    const CT = "http://schemas.openxmlformats.org/package/2006/content-types";
    const o = ct.createElementNS(CT, "Override");
    o.setAttribute("PartName", "/xl/sharedStrings.xml");
    o.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
    ct.documentElement.appendChild(o);
    wb.zip.file("[Content_Types].xml", serialize(ct));
  }
  const root = doc.documentElement;
  for (const s of added) {
    const si = doc.createElementNS(NS, "si");
    const t = doc.createElementNS(NS, "t");
    t.setAttribute("xml:space", "preserve");
    t.textContent = s;
    si.appendChild(t);
    root.appendChild(si);
  }
  const unique = root.getElementsByTagNameNS(NS, "si").length;
  root.setAttribute("uniqueCount", String(unique));
  root.setAttribute("count", String(Math.max(Number(root.getAttribute("count") || 0) + added.length, unique)));
  wb.zip.file(path, serialize(doc));
}

async function loadSheet(wb, name) {
  const path = wb.sheets[name];
  if (!path) throw new Error(`書式にシート「${name}」が見つかりません`);
  return new Sheet(path, parseXml(await wb.zip.file(path).async("string")), wb.shared);
}

// 書式の作り（3つの表の位置・区分・勘定コード・名前）を読み取る
export async function inspectTemplate(buffer) {
  const wb = await openWorkbook(buffer);
  const report = await loadSheet(wb, "Expense Report");
  const list = await loadSheet(wb, "List");

  // 表の見出し（C列）を探し、その下の SUM(Kxx:Kyy) から行の範囲を決める
  const keys = { travel: /TRAVEL/i, entertainment: /ENTERTAINMENT/i, other: /OTHER/i };
  const sections = {};
  const last = report.maxRow();
  for (let r = 1; r <= last; r++) {
    const t = report.text(`C${r}`);
    for (const [key, re] of Object.entries(keys)) {
      if (!sections[key] && re.test(t) && /COST/i.test(t)) sections[key] = { header: r };
    }
  }
  for (const [key, sec] of Object.entries(sections)) {
    for (let r = sec.header + 1; r <= last; r++) {
      const m = /^\+?SUM\(K(\d+):K(\d+)\)$/i.exec(report.formula(`K${r}`));
      if (m) {
        sec.first = Number(m[1]);
        sec.last = Number(m[2]);
        sec.sumRow = r;
        break;
      }
    }
    if (!sec.first) delete sections[key];
  }
  for (const key of Object.keys(keys)) {
    if (!sections[key]) throw new Error(`書式の表（${key}）が見つかりません`);
  }

  // List シート：1行目の見出しで列を探す（区分の列の右に勘定コード）
  const headerCols = {};
  for (let c = 1; c <= 20; c++) {
    const col = String.fromCharCode(64 + c);
    headerCols[list.text(`${col}1`).trim().toLowerCase()] = col;
  }
  const listHeads = { travel: "travel", entertainment: "entertainment", other: "other costs" };
  for (const [key, head] of Object.entries(listHeads)) {
    const col = headerCols[head];
    const sec = sections[key];
    sec.categories = [];
    sec.codes = {};
    if (!col) continue;
    const codeCol = String.fromCharCode(col.charCodeAt(0) + 1);
    for (let r = 2; r <= list.maxRow(); r++) {
      const name = list.text(`${col}${r}`).trim();
      if (!name) continue;
      sec.categories.push(name);
      const code = list.text(`${codeCol}${r}`);
      if (code) sec.codes[name] = code;
    }
  }
  // 前の月の入力が残っている行の数（精算のときは自動で消す）
  let leftover = 0;
  for (const sec of Object.values(sections)) {
    for (let r = sec.first; r <= sec.last; r++) if (report.text(`E${r}`) || report.text(`K${r}`)) leftover++;
  }
  return { sections, leftover, employeeName: report.text("G3").trim(), businessUnit: report.text("G5").trim() };
}

// 行（rows）を書き込んだ .xlsx の Blob を返す
// rows: {ref, section, date, category, location, description, attendees, amount, taxRate, hotelNights}
export async function fillTemplate(buffer, rows, info) {
  const wb = await openWorkbook(buffer);
  const sheet = await loadSheet(wb, "Expense Report");
  const { sections } = info;
  const next = Object.fromEntries(Object.entries(sections).map(([k, s]) => [k, s.first]));
  const overflow = [];
  const kValues = {};

  // 書式に前の月の入力が残っていても、表の行を空にしてから書く
  const INPUT_COLS = ["C", "D", "E", "F", "G", "H", "I", "K", "N", "O", "P"];
  for (const sec of Object.values(sections)) {
    for (let r = sec.first; r <= sec.last; r++) {
      for (const col of INPUT_COLS) sheet.clear(`${col}${r}`);
      sheet.setCachedString(`J${r}`, "-");
    }
  }
  sheet.clear("I3");
  sheet.clear("I5");

  const dates = rows.map((r) => r.date).filter((d) => /^\d{4}-\d{2}-\d{2}$/.test(d)).sort();
  if (dates.length) {
    sheet.setNumber("I3", excelSerial(dates[0]));
    sheet.setNumber("I5", excelSerial(dates[dates.length - 1]));
  }

  for (const r of rows) {
    const sec = sections[r.section] || sections.other;
    const key = sections[r.section] ? r.section : "other";
    const row = next[key];
    if (row > sec.last) {
      overflow.push(r.ref);
      continue;
    }
    next[key] += 1;
    sheet.setNumber(`C${row}`, r.ref);
    if (/^\d{4}-\d{2}-\d{2}$/.test(r.date || "")) sheet.setNumber(`D${row}`, excelSerial(r.date));
    sheet.setString(`E${row}`, r.category || "");
    sheet.setString(`F${row}`, r.location || "");
    sheet.setString(`G${row}`, r.description || "");
    if (key === "entertainment" && r.attendees) sheet.setString(`H${row}`, r.attendees);
    if (key === "travel" && r.hotelNights > 0) sheet.setNumber(`I${row}`, r.hotelNights);
    if (r.amount > 0) {
      sheet.setNumber(`K${row}`, r.amount);
      kValues[row] = r.amount;
    }
    if (r.taxRate === "10%") sheet.setNumber(`P${row}`, 0.1);
    if (r.taxRate === "8%") sheet.setNumber(`P${row}`, 0.08);
    // 勘定コード（J列の式）の表示用の値
    const code = sec.codes[r.category];
    if (code && /^\d+$/.test(code)) sheet.setCachedNumber(`J${row}`, Number(code));
  }

  // 小計・合計（K列の SUM 式）の表示用の値。iPhone のプレビューは式を計算しないため
  const sumOf = (expr) => {
    let total = 0;
    for (const part of expr.split(",")) {
      const range = /^K(\d+):K(\d+)$/i.exec(part.trim());
      const single = /^K(\d+)$/i.exec(part.trim());
      if (range) {
        for (let r = Number(range[1]); r <= Number(range[2]); r++) total += kValues[r] || 0;
      } else if (single) {
        total += kValues[Number(single[1])] || 0;
      }
    }
    return total;
  };
  for (let pass = 0; pass < 2; pass++) {
    for (let r = 1; r <= sheet.maxRow(); r++) {
      const m = /^\+?SUM\((.+)\)$/i.exec(sheet.formula(`K${r}`));
      if (!m) continue;
      kValues[r] = sumOf(m[1]);
      sheet.setCachedNumber(`K${r}`, kValues[r]);
    }
  }

  // SUMIF（税率別・プロジェクト別の集計）の表示用の値
  const colVals = (col, a, b) => {
    const out = [];
    for (let r = a; r <= b; r++) out.push([r, sheet.number(`${col}${r}`) ?? sheet.text(`${col}${r}`)]);
    return out;
  };
  for (let r = 1; r <= sheet.maxRow(); r++) {
    for (const col of ["S", "T", "U"]) {
      const f = sheet.formula(`${col}${r}`);
      const m = /^\+?SUMIF\(\$?([A-Z])\$?(\d+):\$?[A-Z]\$?(\d+),\s*\$?([A-Z])\$?(\d+),\s*\$?K\$?(\d+):\$?K\$?(\d+)\)$/i.exec(f);
      if (!m) continue;
      const key = sheet.number(`${m[4]}${m[5]}`) ?? sheet.text(`${m[4]}${m[5]}`);
      let total = 0;
      for (const [row, val] of colVals(m[1], Number(m[2]), Number(m[3]))) {
        if (val !== "" && val !== null && String(val) === String(key)) total += kValues[row] || 0;
      }
      kValues[`${col}${r}`] = total;
      sheet.setCachedNumber(`${col}${r}`, total);
    }
  }
  for (let r = 1; r <= sheet.maxRow(); r++) {
    for (const col of ["S", "T", "U"]) {
      const m = /^\+?SUM\(([A-Z])(\d+):([A-Z])(\d+)\)$/i.exec(sheet.formula(`${col}${r}`));
      if (!m || m[1] !== col) continue;
      let total = 0;
      for (let x = Number(m[2]); x <= Number(m[4]); x++) total += kValues[`${col}${x}`] || 0;
      sheet.setCachedNumber(`${col}${r}`, total);
    }
  }

  wb.zip.file(sheet.path, serialize(sheet.doc));
  if (sheet.added?.length) await saveShared(wb, sheet.added);
  // Excel で開いたときは全部計算し直してもらう
  let calcPr = wb.wbDoc.getElementsByTagNameNS(NS, "calcPr")[0];
  if (!calcPr) {
    calcPr = wb.wbDoc.createElementNS(NS, "calcPr");
    wb.wbDoc.documentElement.appendChild(calcPr);
  }
  calcPr.setAttribute("fullCalcOnLoad", "1");
  wb.zip.file("xl/workbook.xml", serialize(wb.wbDoc));

  const blob = await wb.zip.generateAsync({
    type: "blob",
    compression: "DEFLATE",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  return { blob, overflow };
}
