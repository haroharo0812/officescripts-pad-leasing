/**
 * 08 新リース会計基準(企業会計基準第34号・2027年4月1日以後開始年度から強制適用)への準備計算。
 *  貴社自身が「借手」となる契約(本社ビル・社用車・データセンター等)について、
 *  リース負債(未払リース料の現在価値)と使用権資産の定額償却スケジュールを試算する。
 *  - 入力: シート「借手リース」(契約名/開始日/期間月数/月額リース料/支払時期(前払・後払)/割引率(年%))
 *  - 出力: シート「リース負債スケジュール」(契約ごとの月次明細) と「リース負債サマリ」。戻り値にサマリを返す
 *  - PADは不要(Office Scripts単独)。本試算は基準の適用判断・簡便法(短期/少額)・割引率の決定を代替しない
 * 計算: 月利 i = 年率/12。後払 PV = P×(1-(1+i)^-n)/i、前払 PV = 後払PV×(1+i)。i=0 のとき PV = P×n
 */
function main(workbook: ExcelScript.Workbook): LeaseSummary {
  const src = workbook.getWorksheet("借手リース");
  if (!src) throw new Error("シート『借手リース』が見つかりません");
  const values = src.getUsedRange().getValues();
  const header = values[0].map((v) => String(v));
  const col = (name: string): number => {
    const i = header.indexOf(name);
    if (i < 0) throw new Error(`列『${name}』が見つかりません`);
    return i;
  };
  const cName = col("契約名");
  const cStart = col("開始日");
  const cN = col("期間月数");
  const cP = col("月額リース料");
  const cTiming = col("支払時期");
  const cRate = col("割引率(年%)");

  const detail: (string | number)[][] = [["契約名", "回", "支払日", "期首リース負債", "支払額", "利息", "元本返済", "期末リース負債", "使用権資産償却", "使用権資産簿価"]];
  const summary: LeaseItem[] = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const name = String(row[cName]).trim();
    if (name === "") continue;
    const n = Number(row[cN]);
    const p = Number(row[cP]);
    const advance = String(row[cTiming]).indexOf("前") >= 0;
    const i = Number(row[cRate]) / 100 / 12;
    const start = toDate(row[cStart]) ?? new Date(Date.UTC(2027, 3, 1));
    const pvArrears = i === 0 ? p * n : p * (1 - Math.pow(1 + i, -n)) / i;
    const pv = advance ? pvArrears * (1 + i) : pvArrears;
    const liability0 = Math.round(pv);
    const rou0 = liability0; // 初期直接費用・原状回復費用は別途加算(ここでは無し)
    const dep = rou0 / n;

    let bal = liability0;
    let rou = rou0;
    let totalInterest = 0;
    for (let k = 1; k <= n; k++) {
      const payDate = new Date(Date.UTC(start.getUTCFullYear(), start.getUTCMonth() + (k - 1), start.getUTCDate()));
      const opening = bal;
      let interest: number;
      let principal: number;
      if (advance) {
        // 期首に支払 → 支払後の残高に1か月分の利息が付く
        principal = p;
        interest = Math.round((bal - p) * i);
        bal = bal - p + interest;
      } else {
        // 期末に支払 → 期首残高に利息が付いてから支払う
        interest = Math.round(bal * i);
        principal = p - interest;
        bal = bal + interest - p;
      }
      if (k === n) { // 端数調整: 最終回で残高を0に
        principal += bal;
        bal = 0;
      }
      totalInterest += interest;
      const rouDep = k === n ? rou : Math.round(dep);
      rou = rou - rouDep;
      detail.push([name, k, formatDate(payDate), Math.round(opening), p, interest, Math.round(principal), Math.round(bal), rouDep, Math.round(rou)]);
    }
    summary.push({ name: name, months: n, monthlyPayment: p, timing: advance ? "前払" : "後払", annualRate: Number(row[cRate]), liability: liability0, rightOfUseAsset: rou0, totalPayments: p * n, totalInterest: totalInterest });
  }

  const det = recreateSheet(workbook, "リース負債スケジュール");
  det.getRangeByIndexes(0, 0, detail.length, 10).setValues(detail);
  det.getRangeByIndexes(0, 0, 1, 10).getFormat().getFont().setBold(true);
  if (detail.length > 1) det.getRangeByIndexes(1, 3, detail.length - 1, 7).setNumberFormat("#,##0");
  det.getUsedRange().getFormat().autofitColumns();

  const sum = recreateSheet(workbook, "リース負債サマリ");
  const sumRows: (string | number)[][] = [["契約名", "期間月数", "月額", "支払時期", "割引率(年%)", "リース負債(現在価値)", "使用権資産", "総支払額", "利息総額"]];
  for (const s of summary) sumRows.push([s.name, s.months, s.monthlyPayment, s.timing, s.annualRate, s.liability, s.rightOfUseAsset, s.totalPayments, s.totalInterest]);
  sum.getRangeByIndexes(0, 0, sumRows.length, 9).setValues(sumRows);
  sum.getRangeByIndexes(0, 0, 1, 9).getFormat().getFont().setBold(true);
  if (sumRows.length > 1) sum.getRangeByIndexes(1, 5, sumRows.length - 1, 4).setNumberFormat("#,##0");
  sum.getUsedRange().getFormat().autofitColumns();

  return { contracts: summary.length, totalLiability: summary.reduce((a, b) => a + b.liability, 0), items: summary };
}

interface LeaseItem { name: string; months: number; monthlyPayment: number; timing: string; annualRate: number; liability: number; rightOfUseAsset: number; totalPayments: number; totalInterest: number; }
interface LeaseSummary { contracts: number; totalLiability: number; items: LeaseItem[]; }

function recreateSheet(workbook: ExcelScript.Workbook, name: string): ExcelScript.Worksheet {
  const old = workbook.getWorksheet(name);
  if (old) old.delete();
  return workbook.addWorksheet(name);
}
function toDate(v: string | number | boolean): Date | undefined {
  if (typeof v === "number") return new Date(Math.round((v - 25569) * 86400 * 1000));
  const m = /^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/.exec(String(v ?? "").trim());
  if (!m) return undefined;
  return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
}
function formatDate(d: Date): string {
  const p = (n: number): string => String(n).padStart(2, "0");
  return `${d.getUTCFullYear()}/${p(d.getUTCMonth() + 1)}/${p(d.getUTCDate())}`;
}
