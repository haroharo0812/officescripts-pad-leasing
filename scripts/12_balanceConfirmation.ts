/**
 * 12 リース債権 残高確認書(監査対応・顧客あて)の作成。
 *  - 入力: シート「契約台帳」、パラメータ optionsJson 例: {"baseDate":"2026/09/30","customerCodes":["C0001","C0002"]}
 *          customerCodes を省略すると稼働契約を持つ全顧客
 *  - 出力: 顧客ごとにシート「残高確認書_<顧客コード>」を作り直し(契約明細・未経過リース料合計)、
 *          戻り値 { customers:[{code,name,contracts,remainingTotal,sheet}] }
 *  - 後続: クラウドフローで PDF 変換(OneDrive「ファイルの変換」)→ 送付。PAD は窓付き封筒の印刷や基幹の発送記録入力に使う
 *  未経過リース料 = 基準日の翌月から満了月までの月数 × 月額(税抜)。会計上の残高(リース投資資産等)は基幹の数値を正とし、
 *  本書は「契約上の未経過リース料」を確認する用途として明記する
 */
function main(workbook: ExcelScript.Workbook, optionsJson: string = "{}"): BalanceResult {
  const opt = JSON.parse(optionsJson || "{}") as { baseDate?: string; customerCodes?: string[] };
  const base = parseDateText(opt.baseDate ?? "") ?? new Date(Date.UTC(2026, 8, 30));
  const filter = new Set<string>((opt.customerCodes ?? []).map((s) => String(s)));

  const src = workbook.getWorksheet("契約台帳");
  if (!src) throw new Error("シート『契約台帳』が見つかりません");
  const values = src.getUsedRange().getValues();
  const header = values[0].map((v) => String(v));
  const col = (name: string): number => {
    const i = header.indexOf(name);
    if (i < 0) throw new Error(`列『${name}』が見つかりません`);
    return i;
  };
  const cNo = col("契約番号");
  const cCode = col("顧客コード");
  const cCust = col("顧客名");
  const cAsset = col("物件名");
  const cStart = col("リース開始日");
  const cEnd = col("リース満了日");
  const cFee = col("月額リース料");
  const cStatus = col("状態");

  type Line = { no: string; asset: string; start: string; end: string; fee: number; months: number; remaining: number };
  const byCustomer = new Map<string, { name: string; lines: Line[] }>();
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (String(row[cStatus]) !== "稼働") continue;
    const code = String(row[cCode]);
    if (filter.size > 0 && !filter.has(code)) continue;
    const start = toDate(row[cStart]);
    const end = toDate(row[cEnd]);
    if (!start || !end) continue;
    const months = monthsBetween(base, end);
    const fee = Number(row[cFee]);
    const e = byCustomer.get(code) ?? { name: String(row[cCust]), lines: [] };
    e.lines.push({ no: String(row[cNo]), asset: String(row[cAsset]), start: formatDate(start), end: formatDate(end), fee: fee, months: months, remaining: months * fee });
    byCustomer.set(code, e);
  }

  const customers: BalanceCustomer[] = [];
  byCustomer.forEach((e, code) => {
    const name = "残高確認書_" + code;
    const sheet = recreateSheet(workbook, name);
    const total = e.lines.reduce((a, b) => a + b.remaining, 0);
    const head: (string | number)[][] = [
      ["リース契約残高確認書"],
      [`${e.name} 御中`],
      [`基準日: ${formatDate(base)}`],
      ["下記のリース契約について、基準日現在の未経過リース料(税抜)をご確認ください。"],
      [""],
      ["契約番号", "物件名", "リース開始日", "リース満了日", "月額リース料", "残回数", "未経過リース料"]
    ];
    sheet.getRangeByIndexes(0, 0, 1, 1).setValue(head[0][0]);
    sheet.getRangeByIndexes(1, 0, 1, 1).setValue(head[1][0]);
    sheet.getRangeByIndexes(2, 0, 1, 1).setValue(head[2][0]);
    sheet.getRangeByIndexes(3, 0, 1, 1).setValue(head[3][0]);
    sheet.getRangeByIndexes(5, 0, 1, 7).setValues([head[5]]);
    sheet.getRangeByIndexes(5, 0, 1, 7).getFormat().getFont().setBold(true);
    const body: (string | number)[][] = e.lines.map((l) => [l.no, l.asset, l.start, l.end, l.fee, l.months, l.remaining]);
    body.push(["合計", "", "", "", "", "", total]);
    sheet.getRangeByIndexes(6, 0, body.length, 7).setValues(body);
    sheet.getRangeByIndexes(6, 4, body.length, 3).setNumberFormat("#,##0");
    sheet.getRangeByIndexes(6 + body.length - 1, 0, 1, 7).getFormat().getFont().setBold(true);
    sheet.getRangeByIndexes(0, 0, 1, 1).getFormat().getFont().setBold(true);
    sheet.getRangeByIndexes(6 + body.length + 1, 0, 1, 1).setValue("上記の内容に相違ないことを確認しました。      年   月   日   会社名               ご署名/ご捺印");
    sheet.getUsedRange().getFormat().autofitColumns();
    customers.push({ code: code, name: e.name, contracts: e.lines.length, remainingTotal: total, sheet: name });
  });
  return { baseDate: formatDate(base), customers: customers };
}

interface BalanceCustomer { code: string; name: string; contracts: number; remainingTotal: number; sheet: string; }
interface BalanceResult { baseDate: string; customers: BalanceCustomer[]; }

/** 基準日の翌月から満了月までの月数(満了月を含む)。満了日が基準日以前なら0 */
function monthsBetween(base: Date, end: Date): number {
  const m = (end.getUTCFullYear() - base.getUTCFullYear()) * 12 + (end.getUTCMonth() - base.getUTCMonth());
  return m > 0 ? m : 0;
}
function recreateSheet(workbook: ExcelScript.Workbook, name: string): ExcelScript.Worksheet {
  const old = workbook.getWorksheet(name);
  if (old) old.delete();
  return workbook.addWorksheet(name);
}
function toDate(v: string | number | boolean): Date | undefined {
  if (typeof v === "number") return new Date(Math.round((v - 25569) * 86400 * 1000));
  return parseDateText(String(v));
}
function parseDateText(text: string): Date | undefined {
  const m = /^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/.exec(String(text ?? "").trim());
  if (!m) return undefined;
  return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
}
function formatDate(d: Date): string {
  const p = (n: number): string => String(n).padStart(2, "0");
  return `${d.getUTCFullYear()}/${p(d.getUTCMonth() + 1)}/${p(d.getUTCDate())}`;
}
