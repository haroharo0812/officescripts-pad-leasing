/**
 * 04 リース満了予定の抽出(満了案内・再リース/返却の意思確認の起点)。
 *  - 入力: シート「契約台帳」、パラメータ optionsJson 例: {"baseDate":"2026/09/01","months":6}
 *  - 出力: シート「満了予定」を作り直し、戻り値に案内対象の一覧を返す
 *  - 後続: クラウドフローで顧客ごとに案内文書を生成/担当者へTeams通知。窓付き封筒印刷や基幹の満了処理入力はPADへ
 * 注意: 実行時 Date は UTC 固定。基準日は文字列で受け取り、日付比較は UTC のまま行う
 */
function main(workbook: ExcelScript.Workbook, optionsJson: string = "{}"): ExpirySummary {
  const opt = JSON.parse(optionsJson || "{}") as { baseDate?: string; months?: number };
  const months = opt.months && opt.months > 0 ? opt.months : 6;
  const base = parseDateText(opt.baseDate ?? "") ?? new Date(Date.UTC(2026, 8, 1));
  const limit = new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + months, base.getUTCDate()));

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
  const cEnd = col("リース満了日");
  const cFee = col("月額リース料");
  const cKind = col("契約区分");
  const cStatus = col("状態");

  const items: ExpiryItem[] = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (String(row[cStatus]) !== "稼働") continue;
    const end = toDate(row[cEnd]);
    if (!end) continue;
    if (end.getTime() < base.getTime() || end.getTime() > limit.getTime()) continue;
    const daysLeft = Math.round((end.getTime() - base.getTime()) / 86400000);
    items.push({
      contractNo: String(row[cNo]),
      customerCode: String(row[cCode]),
      customerName: String(row[cCust]),
      asset: String(row[cAsset]),
      expiryDate: formatDate(end),
      daysLeft: daysLeft,
      monthlyFee: Number(row[cFee]),
      kind: String(row[cKind]),
      noticeType: daysLeft <= 90 ? "最終案内" : "一次案内"
    });
  }
  items.sort((a, b) => a.daysLeft - b.daysLeft);

  const out = recreateSheet(workbook, "満了予定");
  const rows: (string | number)[][] = [["契約番号", "顧客コード", "顧客名", "物件名", "リース満了日", "残日数", "月額リース料", "契約区分", "案内区分"]];
  for (const it of items) rows.push([it.contractNo, it.customerCode, it.customerName, it.asset, it.expiryDate, it.daysLeft, it.monthlyFee, it.kind, it.noticeType]);
  out.getRangeByIndexes(0, 0, rows.length, 9).setValues(rows);
  out.getRangeByIndexes(0, 0, 1, 9).getFormat().getFont().setBold(true);
  if (rows.length > 1) out.getRangeByIndexes(1, 6, rows.length - 1, 1).setNumberFormat("#,##0");
  out.getUsedRange().getFormat().autofitColumns();

  return { baseDate: formatDate(base), until: formatDate(limit), count: items.length, items: items };
}

interface ExpiryItem {
  contractNo: string; customerCode: string; customerName: string; asset: string; expiryDate: string;
  daysLeft: number; monthlyFee: number; kind: string; noticeType: string;
}
interface ExpirySummary { baseDate: string; until: string; count: number; items: ExpiryItem[]; }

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
