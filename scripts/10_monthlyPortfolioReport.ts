/**
 * 10 月次ポートフォリオ・サマリ(管理会計向け)の自動整形。PAD不要(Office Scripts単独)。
 *  - 入力: シート「契約台帳」
 *  - 出力: シート「月次サマリ」を作り直し、物件区分別/契約区分別/状態別の件数・取得価額・月額料の集計表とグラフを配置
 *  - 注意: Power Automate から実行する場合、PivotTable.refresh は何もしないため、ピボットは使わず集計を配列で作る
 *          (公式トラブルシューティング)。グラフの追加は動作する
 */
function main(workbook: ExcelScript.Workbook, reportMonth: string = ""): ReportSummary {
  const src = workbook.getWorksheet("契約台帳");
  if (!src) throw new Error("シート『契約台帳』が見つかりません");
  const values = src.getUsedRange().getValues();
  const header = values[0].map((v) => String(v));
  const col = (name: string): number => {
    const i = header.indexOf(name);
    if (i < 0) throw new Error(`列『${name}』が見つかりません`);
    return i;
  };
  const cKind = col("物件区分");
  const cPrice = col("取得価額");
  const cFee = col("月額リース料");
  const cType = col("契約区分");
  const cStatus = col("状態");

  const agg = (key: number, onlyActive: boolean): (string | number)[][] => {
    const m = new Map<string, { n: number; price: number; fee: number }>();
    for (let r = 1; r < values.length; r++) {
      if (onlyActive && String(values[r][cStatus]) !== "稼働") continue;
      const k = String(values[r][key]);
      const e = m.get(k) ?? { n: 0, price: 0, fee: 0 };
      e.n++;
      e.price += Number(values[r][cPrice]);
      e.fee += Number(values[r][cFee]);
      m.set(k, e);
    }
    const rows: (string | number)[][] = [];
    Array.from(m.keys()).sort().forEach((k) => {
      const e = m.get(k) as { n: number; price: number; fee: number };
      rows.push([k, e.n, e.price, e.fee]);
    });
    return rows;
  };

  const sheet = recreateSheet(workbook, "月次サマリ");
  const title = reportMonth ? `月次サマリ ${reportMonth}` : "月次サマリ";
  sheet.getRange("A1").setValue(title);
  sheet.getRange("A1").getFormat().getFont().setBold(true);

  let rowPos = 2;
  const blocks: { name: string; rows: (string | number)[][] }[] = [
    { name: "物件区分別(稼働)", rows: agg(cKind, true) },
    { name: "契約区分別(稼働)", rows: agg(cType, true) },
    { name: "状態別(全件)", rows: agg(cStatus, false) }
  ];
  const summary: ReportSummary = { activeContracts: 0, activePrice: 0, activeMonthlyFee: 0, blocks: [] };
  for (const b of blocks) {
    const table: (string | number)[][] = [[b.name, "件数", "取得価額合計", "月額リース料合計"], ...b.rows];
    const rng = sheet.getRangeByIndexes(rowPos, 0, table.length, 4);
    rng.setValues(table);
    sheet.getRangeByIndexes(rowPos, 0, 1, 4).getFormat().getFont().setBold(true);
    sheet.getRangeByIndexes(rowPos, 0, 1, 4).getFormat().getFill().setColor("#DDEBF7");
    if (table.length > 1) sheet.getRangeByIndexes(rowPos + 1, 2, table.length - 1, 2).setNumberFormat("#,##0");
    if (b.name.indexOf("物件区分") === 0 && table.length > 1) {
      const chart = sheet.addChart(ExcelScript.ChartType.columnClustered, sheet.getRangeByIndexes(rowPos, 0, table.length, 2));
      chart.setTop(10);
      chart.setLeft(360);
      chart.getTitle().setText("稼働契約 件数(物件区分別)");
    }
    summary.blocks.push({ name: b.name, rows: b.rows.length });
    rowPos += table.length + 2;
  }
  for (const r of agg(cStatus, false)) {
    if (r[0] === "稼働") { summary.activeContracts = Number(r[1]); summary.activePrice = Number(r[2]); summary.activeMonthlyFee = Number(r[3]); }
  }
  sheet.getUsedRange().getFormat().autofitColumns();
  return summary;
}

interface ReportSummary { activeContracts: number; activePrice: number; activeMonthlyFee: number; blocks: { name: string; rows: number }[]; }

function recreateSheet(workbook: ExcelScript.Workbook, name: string): ExcelScript.Worksheet {
  const old = workbook.getWorksheet(name);
  if (old) old.delete();
  return workbook.addWorksheet(name);
}
