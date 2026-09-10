/**
 * 11 基幹システムのエクスポート(PADが基幹の帳票出力メニューを操作してCSV保存→クラウドフローが取込んだシート)と
 *    Excel契約台帳の突合。差異一覧を作り、戻り値で差異件数と明細を返す。
 *  - 入力: シート「契約台帳」「基幹エクスポート」(契約番号/顧客名/月額リース料/リース満了日)
 *  - 出力: シート「突合差異」を作り直し、{ compared, diffs[] } を返す
 *  - 差異種別: 台帳のみ / 基幹のみ / 顧客名相違 / 月額相違 / 満了日相違
 */
function main(workbook: ExcelScript.Workbook): DiffSummary {
  const ledger = readTable(workbook, "契約台帳");
  const core = readTable(workbook, "基幹エクスポート");
  const keyL = ledger.col("契約番号");
  const keyC = core.col("契約番号");
  const fields: { name: string; kind: "text" | "number" | "date" }[] = [
    { name: "顧客名", kind: "text" }, { name: "月額リース料", kind: "number" }, { name: "リース満了日", kind: "date" }
  ];
  const coreMap = new Map<string, (string | number | boolean)[]>();
  for (let r = 1; r < core.values.length; r++) coreMap.set(String(core.values[r][keyC]).trim(), core.values[r]);

  const diffs: DiffRow[] = [];
  const seen = new Set<string>();
  for (let r = 1; r < ledger.values.length; r++) {
    const row = ledger.values[r];
    const key = String(row[keyL]).trim();
    if (key === "") continue;
    seen.add(key);
    const c = coreMap.get(key);
    if (!c) { diffs.push({ contractNo: key, field: "-", ledgerValue: "", coreValue: "", kind: "基幹のみに無し(台帳のみ)" }); continue; }
    for (const f of fields) {
      const lv = norm(row[ledger.col(f.name)], f.kind);
      const cv = norm(c[core.col(f.name)], f.kind);
      if (lv !== cv) diffs.push({ contractNo: key, field: f.name, ledgerValue: lv, coreValue: cv, kind: f.name + "相違" });
    }
  }
  coreMap.forEach((_, key) => { if (!seen.has(key)) diffs.push({ contractNo: key, field: "-", ledgerValue: "", coreValue: "", kind: "台帳に無し(基幹のみ)" }); });

  const sheet = recreateSheet(workbook, "突合差異");
  const rows: (string | number)[][] = [["契約番号", "項目", "台帳の値", "基幹の値", "差異種別"]];
  for (const d of diffs) rows.push([d.contractNo, d.field, d.ledgerValue, d.coreValue, d.kind]);
  sheet.getRangeByIndexes(0, 0, rows.length, 5).setValues(rows);
  sheet.getRangeByIndexes(0, 0, 1, 5).getFormat().getFont().setBold(true);
  sheet.getUsedRange().getFormat().autofitColumns();
  return { compared: seen.size, diffs: diffs };
}

interface DiffRow { contractNo: string; field: string; ledgerValue: string; coreValue: string; kind: string; }
interface DiffSummary { compared: number; diffs: DiffRow[]; }

function readTable(workbook: ExcelScript.Workbook, name: string): { values: (string | number | boolean)[][]; col: (n: string) => number } {
  const ws = workbook.getWorksheet(name);
  if (!ws) throw new Error(`シート『${name}』が見つかりません`);
  const values = ws.getUsedRange().getValues();
  const header = values[0].map((v) => String(v));
  return {
    values: values,
    col: (n: string): number => {
      const i = header.indexOf(n);
      if (i < 0) throw new Error(`『${name}』に列『${n}』がありません`);
      return i;
    }
  };
}
function norm(v: string | number | boolean, kind: "text" | "number" | "date"): string {
  if (kind === "number") return String(Math.round(Number(v) * 100) / 100);
  if (kind === "date") {
    if (typeof v === "number") { const d = new Date(Math.round((v - 25569) * 86400 * 1000)); return `${d.getUTCFullYear()}/${String(d.getUTCMonth() + 1).padStart(2, "0")}/${String(d.getUTCDate()).padStart(2, "0")}`; }
    const m = /^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/.exec(String(v).trim());
    return m ? `${m[1]}/${m[2].padStart(2, "0")}/${m[3].padStart(2, "0")}` : String(v).trim();
  }
  return String(v).replace(/\s+/g, "").trim();
}
function recreateSheet(workbook: ExcelScript.Workbook, name: string): ExcelScript.Worksheet {
  const old = workbook.getWorksheet(name);
  if (old) old.delete();
  return workbook.addWorksheet(name);
}
