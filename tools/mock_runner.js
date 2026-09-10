// Office Scripts ロジックのモック実行テスト (Node.js)。
// ExcelScript の Workbook/Worksheet/Range のうち各スクリプトが使う最小限を2次元配列で模倣し、
// tsc で出力した JS を読み込んで main() を実行し、期待値を検証する。
// これは「Excel実機での実行」ではなく「スクリプトのロジック検証」である(README参照)。
"use strict";
const fs = require("fs");
const path = require("path");

const [,, outDir, fixturePath, sampleDir] = process.argv;
const fixture = JSON.parse(fs.readFileSync(fixturePath, "utf8"));

// ---------------- mock ExcelScript ----------------
function colLetter(n) { let s = ""; n = n + 1; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function colIndex(letters) { let n = 0; for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
function parseAddr(addr) {
  const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(addr.replace(/^.*!/, ""));
  if (!m) throw new Error("mock: unsupported address " + addr);
  const r0 = Number(m[2]) - 1, c0 = colIndex(m[1]);
  const r1 = m[4] ? Number(m[4]) - 1 : r0, c1 = m[3] ? colIndex(m[3]) : c0;
  return { r0, c0, rows: r1 - r0 + 1, cols: c1 - c0 + 1 };
}
class Format {
  constructor() { this.font = { setBold() {}, setColor() {}, setSize() {} }; this.fill = { setColor() {} }; }
  autofitColumns() {} autofitRows() {} getFont() { return this.font; } getFill() { return this.fill; } setColumnWidth() {} setHorizontalAlignment() {}
}
class Range {
  constructor(ws, r0, c0, rows, cols) { this.ws = ws; this.r0 = r0; this.c0 = c0; this.rows = rows; this.cols = cols; this.fmt = new Format(); }
  getValues() { const out = []; for (let r = 0; r < this.rows; r++) { const row = []; for (let c = 0; c < this.cols; c++) row.push(this.ws.get(this.r0 + r, this.c0 + c)); out.push(row); } return out; }
  setValues(v) {
    if (v.length !== this.rows || v.some((row) => row.length !== this.cols)) throw new Error(`mock: setValues size mismatch on ${this.ws.name} (${v.length}x${v[0] ? v[0].length : 0} into ${this.rows}x${this.cols})`);
    for (let r = 0; r < this.rows; r++) for (let c = 0; c < this.cols; c++) this.ws.set(this.r0 + r, this.c0 + c, v[r][c]);
  }
  getValue() { return this.ws.get(this.r0, this.c0); }
  setValue(v) { this.ws.set(this.r0, this.c0, v); }
  getRowCount() { return this.rows; } getColumnCount() { return this.cols; }
  getFormat() { return this.fmt; } setNumberFormat() {} setNumberFormatLocal() {}
  getAddress() { return `${this.ws.name}!${colLetter(this.c0)}${this.r0 + 1}:${colLetter(this.c0 + this.cols - 1)}${this.r0 + this.rows - 1}`; }
  clear() { for (let r = 0; r < this.rows; r++) for (let c = 0; c < this.cols; c++) this.ws.set(this.r0 + r, this.c0 + c, ""); }
}
class Chart { setTop() {} setLeft() {} setWidth() {} setHeight() {} getTitle() { return { setText() {} }; } }
class Worksheet {
  constructor(wb, name, grid) { this.wb = wb; this.name = name; this.grid = grid || []; this.charts = 0; }
  get(r, c) { const row = this.grid[r]; if (!row) return ""; const v = row[c]; return v === undefined || v === null ? "" : v; }
  set(r, c, v) { while (this.grid.length <= r) this.grid.push([]); const row = this.grid[r]; while (row.length <= c) row.push(""); row[c] = v; }
  getName() { return this.name; } setName(n) { this.name = n; } activate() {}
  getUsedRange() { let rows = this.grid.length; let cols = 0; for (const row of this.grid) cols = Math.max(cols, row.length); return new Range(this, 0, 0, Math.max(rows, 1), Math.max(cols, 1)); }
  getRange(addr) { const a = parseAddr(addr); return new Range(this, a.r0, a.c0, a.rows, a.cols); }
  getRangeByIndexes(r, c, rows, cols) { return new Range(this, r, c, rows, cols); }
  getCell(r, c) { return new Range(this, r, c, 1, 1); }
  delete() { this.wb.sheets = this.wb.sheets.filter((s) => s !== this); }
  addChart() { this.charts++; return new Chart(); }
  getTables() { return []; }
}
class Workbook {
  constructor(data) { this.sheets = Object.keys(data).map((n) => new Worksheet(this, n, data[n].map((r) => r.slice()))); }
  getWorksheet(name) { return this.sheets.find((s) => s.name === name); }
  getWorksheets() { return this.sheets; }
  getActiveWorksheet() { return this.sheets[0]; }
  addWorksheet(name) { if (this.getWorksheet(name)) throw new Error("mock: sheet exists " + name); const ws = new Worksheet(this, name, []); this.sheets.push(ws); return ws; }
}
const ExcelScript = { ChartType: { columnClustered: "ColumnClustered" } };

function load(name) {
  const src = fs.readFileSync(path.join(outDir, name + ".js"), "utf8");
  return new Function("ExcelScript", src + "\nreturn main;")(ExcelScript);
}
function fresh() { return new Workbook(fixture); }
const results = [];
function test(name, fn) {
  try { const info = fn(); results.push({ name, ok: true, info }); console.log("PASS", name, info ? JSON.stringify(info).slice(0, 220) : ""); }
  catch (e) { results.push({ name, ok: false, info: String(e && e.stack || e) }); console.log("FAIL", name, e && e.stack || e); }
}
function assert(cond, msg) { if (!cond) throw new Error("assert: " + msg); }

// ---------------- tests ----------------
test("01 申込検証: OK4件/NG4件・エラー理由", () => {
  const wb = fresh(); const r = load("01_validateVendorApplications")(wb);
  assert(r.total === 8 && r.ok === 4 && r.ng === 4, `total=${r.total} ok=${r.ok} ng=${r.ng}`);
  const ws = wb.getWorksheet("申込一覧"); const v = ws.getUsedRange().getValues();
  const errCol = v[0].indexOf("エラー内容");
  assert(v[2][errCol].includes("口座番号は7桁"), "A-0002 口座番号");
  assert(v[3][errCol].includes("顧客名が空欄"), "A-0003 顧客名");
  assert(v[4][errCol].includes("T+13桁"), "A-0004 登録番号");
  assert(v[7][errCol].includes("月額リース料"), "A-0007 月額");
  assert(r.okRows.map((x) => x.applicationNo).join() === "A-0001,A-0005,A-0006,A-0008", "okRows");
  return { ok: r.ok, ng: r.ng };
});

test("02 結果書き戻し: 2件更新・1件不明", () => {
  const wb = fresh();
  const r = load("02_writeBackRegistrationResults")(wb, JSON.stringify([
    { key: "L2020-0001", registeredNo: "K2026-000001", result: "OK", at: "2026/09/09 10:00" },
    { key: "L2021-0002", registeredNo: "K2026-000002", result: "OK", at: "2026/09/09 10:01" },
    { key: "L9999-0000", registeredNo: "", result: "NG", at: "" }]));
  assert(r.updated === 2 && r.notFound.length === 1, JSON.stringify(r));
  const v = wb.getWorksheet("契約台帳").getUsedRange().getValues();
  const c = v[0].indexOf("基幹登録番号");
  assert(v[1][c] === "K2026-000001" && v[1][c + 1] === "OK", "row1 written");
  return r;
});

test("03 市区町村別分割: 稼働のみ・合計整合", () => {
  const wb = fresh(); const r = load("03_splitAssetsByMunicipality")(wb, "2027/01/01");
  const led = wb.getWorksheet("契約台帳").getUsedRange().getValues();
  const st = led[0].indexOf("状態"), pr = led[0].indexOf("取得価額"), sd = led[0].indexOf("リース開始日");
  const active = led.slice(1).filter((x) => x[st] === "稼働" && x[sd] <= 46388 /*2027/01/01*/);
  assert(r.assets === active.length, `assets ${r.assets} vs ${active.length}`);
  const sum = r.rows.reduce((a, b) => a + b.totalPrice, 0);
  assert(sum === active.reduce((a, b) => a + b[pr], 0), "総額整合");
  assert(wb.getWorksheet("申告_明細") && wb.getWorksheet("申告_市区町村別集計"), "sheets");
  return { municipalities: r.municipalities, assets: r.assets };
});

test("04 満了予定: 期間内のみ・残日数昇順", () => {
  const wb = fresh(); const r = load("04_expiryNotices")(wb, JSON.stringify({ baseDate: "2026/09/01", months: 12 }));
  for (const it of r.items) assert(it.daysLeft >= 0 && it.daysLeft <= 366, "range");
  for (let i = 1; i < r.items.length; i++) assert(r.items[i - 1].daysLeft <= r.items[i].daysLeft, "sorted");
  assert(r.count > 0, "count>0");
  return { count: r.count, first: r.items[0] };
});

test("05 全銀91: 全レコード120バイト・件数金額整合・半角カナ変換", () => {
  const wb = fresh();
  const r = load("05_zenginTransferFile")(wb, JSON.stringify({ type: "91", consignorCode: "1234567890", consignorName: "リースカブシキガイシャ", dateMMDD: "0927", bankCode: "0001", bankName: "ミズホ", branchCode: "001", branchName: "ホンテン", accountType: "1", accountNo: "1234567", taxRate: 0.10 }));
  const lines = r.text.split("\r\n").filter((l) => l.length > 0);
  for (const l of lines) assert(l.length === 120 && Buffer.from(l, "latin1").length === 120 || /^[\x20-\x7E｡-ﾟ]{120}$/.test(l), "120 bytes: " + l.length);
  assert(lines[0].startsWith("1910"), "header type");
  assert(lines[0].substring(14, 54).startsWith("ﾘｰｽｶﾌﾞｼｷｶﾞｲｼｬ"), "kana convert: " + lines[0].substring(14, 54));
  const data = lines.filter((l) => l[0] === "2");
  const total = data.reduce((a, l) => a + Number(l.substring(80, 90)), 0);
  const trailer = lines.find((l) => l[0] === "8");
  assert(Number(trailer.substring(1, 7)) === data.length && Number(trailer.substring(7, 19)) === total, "trailer");
  assert(r.count === data.length && r.total === total, "summary");
  assert(r.warnings.length === 0, "warnings: " + r.warnings.join(";"));
  const r21 = load("05_zenginTransferFile")(fresh(), JSON.stringify({ type: "21", consignorCode: "1", consignorName: "ﾃｽﾄ", dateMMDD: "1001", bankCode: "1", bankName: "A", branchCode: "1", branchName: "B", accountType: "1", accountNo: "1" }));
  assert(r21.text.split("\r\n").filter((l) => l).every((l) => l.length === 120), "21 length");
  return { count: r.count, total: r.total };
});

test("06 口座振替結果消込: サンプル結果ファイルと突合", () => {
  const wb = fresh();
  const text = fs.readFileSync(path.join(sampleDir, "口座振替結果_sample_91.txt"));
  // Shift_JIS → 文字列(Node に cp932 デコーダは無いので半角カナ範囲を手動変換)
  let s = ""; for (const b of text) s += b >= 0xA1 && b <= 0xDF ? String.fromCharCode(0xFF61 + (b - 0xA1)) : String.fromCharCode(b);
  const r = load("06_reconcileDebitResults")(wb, s);
  assert(r.records === 32, "records " + r.records);
  assert(r.matched === 32 && r.unmatched.length === 0, "matched " + JSON.stringify(r.unmatched));
  assert(r.failed.length === 2 && r.failed.every((f) => f.status === "未収"), "failed " + JSON.stringify(r.failed));
  const v = wb.getWorksheet("消込結果").getUsedRange().getValues();
  assert(v.length === 33, "sheet rows");
  return { records: r.records, failed: r.failed.map((f) => f.contractNo + ":" + f.resultLabel), totalOk: r.totalOk };
});

test("07 登録番号: list=10件ずつ / apply=未登録・失効判定", () => {
  const wb = fresh();
  const list = load("07_invoiceRegistryCheck")(wb, JSON.stringify({ mode: "list" }));
  assert(list.batches.length === Math.ceil(list.checked / 10), "batches");
  assert(list.batches.every((b) => b.split(",").length <= 10), "<=10");
  const nums = list.batches.join(",").split(",");
  const resp = { count: nums.length - 2, announcement: nums.slice(0, nums.length - 2).map((n, i) => ({ registratedNumber: n, name: "テスト" + i, process: i === 0 ? "04" : "01", registrationDate: "2023-10-01" })) };
  const r = load("07_invoiceRegistryCheck")(fresh(), JSON.stringify({ mode: "apply", responses: [resp] }));
  assert(r.registered === nums.length - 3 && r.unregistered.length === 3, JSON.stringify({ reg: r.registered, un: r.unregistered }));
  return { checked: list.checked, batches: list.batches.length, unregistered: r.unregistered.length };
});

test("08 リース負債: 年金現価係数と一致・最終残高0", () => {
  const wb = fresh(); const r = load("08_leaseLiabilitySchedule")(wb);
  const car = r.items.find((x) => x.name === "社用車リース");
  const i = 0.02 / 12, n = 36, p = 120000;
  const pv = Math.round(p * (1 - Math.pow(1 + i, -n)) / i);
  assert(car.liability === pv, `pv ${car.liability} vs ${pv}`);
  const hq = r.items.find((x) => x.name === "本社ビル賃借");
  const i2 = 0.015 / 12, pv2 = Math.round(3000000 * (1 - Math.pow(1 + i2, -60)) / i2 * (1 + i2));
  assert(hq.liability === pv2, `pv advance ${hq.liability} vs ${pv2}`);
  const det = wb.getWorksheet("リース負債スケジュール").getUsedRange().getValues();
  const last = det.filter((x) => x[0] === "社用車リース").pop();
  assert(last[7] === 0 && last[9] === 0, "final balances 0: " + JSON.stringify(last));
  assert(Math.abs(hq.totalPayments - hq.liability - hq.totalInterest) <= 60, "支払=負債+利息(丸め誤差以内)");
  return { contracts: r.contracts, totalLiability: r.totalLiability };
});

test("09 電帳法索引: 命名規則・禁則置換・連番・NG理由", () => {
  const wb = fresh(); const r = load("09_denchoIndexAndRename")(wb);
  assert(r.ok === 5 && r.ng === 2, `ok=${r.ok} ng=${r.ng}`);
  const names = r.renames.map((x) => x.to);
  assert(names.includes("20260805_1320000_山田製作所_請求書.pdf"), "name1 " + names.join("|"));
  assert(names.includes("20260805_1320000_山田製作所_請求書_2.pdf"), "dup suffix");
  assert(names.some((x) => x.includes("青葉／建設(株)")), "sanitize");
  assert(r.renames.every((x) => /^\d{4}\\\d{2}$/.test(x.folder)), "folder");
  const v = wb.getWorksheet("索引簿").getUsedRange().getValues();
  const j = v[0].indexOf("判定");
  assert(v[3][j].includes("取引年月日") && v[4][j].includes("取引金額"), "NG reasons");
  return { ok: r.ok, ng: r.ng, sample: names[0] };
});

test("10 月次サマリ: 稼働件数一致・グラフ1件", () => {
  const wb = fresh(); const r = load("10_monthlyPortfolioReport")(wb, "2026-08");
  const led = wb.getWorksheet("契約台帳").getUsedRange().getValues();
  const st = led[0].indexOf("状態");
  assert(r.activeContracts === led.slice(1).filter((x) => x[st] === "稼働").length, "active count");
  assert(wb.getWorksheet("月次サマリ").charts === 1, "chart");
  return r;
});

test("11 基幹突合: 差異4種を検出", () => {
  const wb = fresh(); const r = load("11_reconcileWithCoreExport")(wb);
  const kinds = r.diffs.map((d) => d.kind);
  assert(kinds.includes("月額リース料相違") && kinds.includes("リース満了日相違"), "value diffs " + kinds.join("|"));
  assert(kinds.includes("台帳に無し(基幹のみ)") && kinds.includes("基幹のみに無し(台帳のみ)"), "missing diffs");
  assert(r.diffs.filter((d) => d.kind === "月額リース料相違").length === 1, "exactly one fee diff");
  return { compared: r.compared, diffs: r.diffs.length };
});

test("12 残高確認書: 顧客別シート・未経過リース料", () => {
  const wb = fresh(); const r = load("12_balanceConfirmation")(wb, JSON.stringify({ baseDate: "2026/09/30", customerCodes: ["C0001", "C0002"] }));
  assert(r.customers.length === 2, "2 customers");
  for (const c of r.customers) {
    const ws = wb.getWorksheet(c.sheet); assert(ws, "sheet " + c.sheet);
    const v = ws.getUsedRange().getValues();
    const totalRow = v.find((x) => x[0] === "合計");
    assert(totalRow && totalRow[6] === c.remainingTotal, "total row");
  }
  return r.customers.map((c) => ({ code: c.code, contracts: c.contracts, remaining: c.remainingTotal }));
});

test("13 CSV取込: クォート・CRLF・数値変換・11との連結", () => {
  const wb = fresh();
  const csv = "﻿契約番号,顧客名,月額リース料,リース満了日\r\n\"L2020-0001\",\"山田, 製作所\",\"123400\",2026/12/31\r\nL2021-0002,\"改行\n入り\",5000,2027/01/31\r\n";
  const r = load("13_loadCsvToSheet")(wb, csv, "基幹エクスポート");
  assert(r.rows === 2 && r.columns === 4, JSON.stringify(r));
  const v = wb.getWorksheet("基幹エクスポート").getUsedRange().getValues();
  assert(v[1][1] === "山田, 製作所" && v[1][2] === 123400 && v[2][1] === "改行\n入り", JSON.stringify(v));
  const d = load("11_reconcileWithCoreExport")(wb);
  assert(d.compared === 48 && d.diffs.some((x) => x.contractNo === "L2020-0001" && x.kind === "月額リース料相違"), "11 chained");
  return { rows: r.rows, diffs: d.diffs.length };
});

const failed = results.filter((r) => !r.ok).length;
console.log(`\n${results.length - failed}/${results.length} passed`);
fs.writeFileSync(path.join(path.dirname(fixturePath), "mock_results.json"), JSON.stringify(results, null, 1));
process.exit(failed ? 1 : 0);
