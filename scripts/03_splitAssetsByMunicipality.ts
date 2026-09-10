/**
 * 03 償却資産税(固定資産税・償却資産)申告のための市区町村別 資産明細の作成。
 *  - リース会社は所有者として毎年1月1日現在の資産所在市町村へ1月31日までに申告する(自治体案内・eLTAX)
 *  - 入力: シート「契約台帳」。状態=稼働 の行を対象(パラメータで基準日を渡す)
 *  - 出力: シート「申告_市区町村別集計」「申告_明細」を作り直し、戻り値に市区町村別の件数・取得価額合計を返す
 *  - 後続: PAD がこの明細を PCdesk(DL版)の CSV 取込用に整形・配置する(列の並びは eLTAX 公開の CSV レイアウト仕様書に合わせて調整する)
 * 注意: 実行時 Date は UTC 固定なので基準日は文字列パラメータで受け取る
 */
function main(workbook: ExcelScript.Workbook, baseDateText: string = ""): MunicipalitySummary {
  const src = workbook.getWorksheet("契約台帳");
  if (!src) {
    throw new Error("シート『契約台帳』が見つかりません");
  }
  const values = src.getUsedRange().getValues();
  const header = values[0].map((v) => String(v));
  const col = (name: string): number => {
    const i = header.indexOf(name);
    if (i < 0) {
      throw new Error(`列『${name}』が見つかりません`);
    }
    return i;
  };
  const cNo = col("契約番号");
  const cCust = col("顧客名");
  const cAsset = col("物件名");
  const cKind = col("物件区分");
  const cPref = col("設置都道府県");
  const cCity = col("設置市区町村");
  const cPrice = col("取得価額");
  const cYm = col("取得年月");
  const cLife = col("耐用年数");
  const cStart = col("リース開始日");
  const cStatus = col("状態");

  const baseDate = parseDateText(baseDateText) ?? new Date(Date.UTC(2027, 0, 1));

  type Detail = { pref: string; city: string; no: string; cust: string; asset: string; kind: string; ym: string; price: number; life: number };
  const details: Detail[] = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (String(row[cStatus]) !== "稼働") continue;
    const start = toDate(row[cStart]);
    if (start && start.getTime() > baseDate.getTime()) continue; // 基準日時点で未開始は除外
    details.push({
      pref: String(row[cPref]),
      city: String(row[cCity]),
      no: String(row[cNo]),
      cust: String(row[cCust]),
      asset: String(row[cAsset]),
      kind: String(row[cKind]),
      ym: String(row[cYm]),
      price: Number(row[cPrice]),
      life: Number(row[cLife])
    });
  }
  details.sort((a, b) => (a.pref + a.city + a.no).localeCompare(b.pref + b.city + b.no, "ja"));

  // 市区町村別集計
  const groups = new Map<string, { pref: string; city: string; count: number; total: number }>();
  for (const d of details) {
    const key = d.pref + "|" + d.city;
    const g = groups.get(key) ?? { pref: d.pref, city: d.city, count: 0, total: 0 };
    g.count++;
    g.total += d.price;
    groups.set(key, g);
  }
  const summaryRows: MunicipalityRow[] = [];
  groups.forEach((g) => summaryRows.push({ prefecture: g.pref, municipality: g.city, count: g.count, totalPrice: g.total }));

  // 出力シート(作り直し)
  const sumSheet = recreateSheet(workbook, "申告_市区町村別集計");
  const sumValues: (string | number)[][] = [["都道府県", "市区町村", "件数", "取得価額合計"]];
  for (const s of summaryRows) sumValues.push([s.prefecture, s.municipality, s.count, s.totalPrice]);
  sumSheet.getRangeByIndexes(0, 0, sumValues.length, 4).setValues(sumValues);
  sumSheet.getRangeByIndexes(0, 0, 1, 4).getFormat().getFont().setBold(true);
  if (sumValues.length > 1) sumSheet.getRangeByIndexes(1, 3, sumValues.length - 1, 1).setNumberFormat("#,##0");
  sumSheet.getUsedRange().getFormat().autofitColumns();

  const detSheet = recreateSheet(workbook, "申告_明細");
  const detValues: (string | number)[][] = [["都道府県", "市区町村", "資産コード(契約番号)", "資産の名称", "種類", "取得年月", "取得価額", "耐用年数", "使用者(顧客名)"]];
  for (const d of details) detValues.push([d.pref, d.city, d.no, d.asset, d.kind, d.ym, d.price, d.life, d.cust]);
  detSheet.getRangeByIndexes(0, 0, detValues.length, 9).setValues(detValues);
  detSheet.getRangeByIndexes(0, 0, 1, 9).getFormat().getFont().setBold(true);
  if (detValues.length > 1) detSheet.getRangeByIndexes(1, 6, detValues.length - 1, 1).setNumberFormat("#,##0");
  detSheet.getUsedRange().getFormat().autofitColumns();

  return { baseDate: formatDate(baseDate), municipalities: summaryRows.length, assets: details.length, rows: summaryRows };
}

interface MunicipalityRow { prefecture: string; municipality: string; count: number; totalPrice: number; }
interface MunicipalitySummary { baseDate: string; municipalities: number; assets: number; rows: MunicipalityRow[]; }

function recreateSheet(workbook: ExcelScript.Workbook, name: string): ExcelScript.Worksheet {
  const old = workbook.getWorksheet(name);
  if (old) old.delete();
  return workbook.addWorksheet(name);
}

/** セル値(シリアル値 or 文字列)を Date(UTC) に変換する。空なら undefined */
function toDate(v: string | number | boolean): Date | undefined {
  if (typeof v === "number") {
    return new Date(Math.round((v - 25569) * 86400 * 1000));
  }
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
