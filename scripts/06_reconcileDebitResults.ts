/**
 * 06 口座振替結果ファイル(全銀 種別91・120バイト固定長)を読み取り、契約台帳と突合して入金消込・未収一覧を作る。
 *  - 入力: resultText … 結果ファイルの本文(PADが Shift_JIS→UTF-8 変換して SharePoint に置き、クラウドフローの
 *          「ファイル コンテンツの取得」→ 文字列としてこのパラメータに渡す)
 *  - 出力: シート「消込結果」を作り直し、戻り値 { matched, unmatched[], failed[] , totalOk, totalNg }
 *  - 振替結果コード: 0=振替済 1=資金不足 2=取引なし 3=預金者都合 4=依頼書なし 8=委託者都合 9=その他(銀行マニュアル準拠)
 *  - 顧客番号(20桁)に契約番号を設定した前提(05のスクリプトと対)
 */
function main(workbook: ExcelScript.Workbook, resultText: string): ReconcileSummary {
  const CODE_LABEL: { [code: string]: string } = { "0": "振替済", "1": "資金不足", "2": "取引なし", "3": "預金者都合", "4": "依頼書なし", "8": "委託者都合", "9": "その他" };
  const src = workbook.getWorksheet("契約台帳");
  if (!src) throw new Error("シート『契約台帳』が見つかりません");
  const values = src.getUsedRange().getValues();
  const header = values[0].map((v) => String(v));
  const cNo = header.indexOf("契約番号");
  const cCust = header.indexOf("顧客名");
  const cFee = header.indexOf("月額リース料");
  if (cNo < 0 || cCust < 0 || cFee < 0) throw new Error("契約番号/顧客名/月額リース料 列が必要です");
  const ledger = new Map<string, { customer: string; fee: number }>();
  for (let r = 1; r < values.length; r++) {
    ledger.set(String(values[r][cNo]).trim(), { customer: String(values[r][cCust]), fee: Number(values[r][cFee]) });
  }

  const lines = String(resultText ?? "").split(/\r?\n/).filter((l) => l.length > 0);
  const out: ReconcileRow[] = [];
  const unmatched: string[] = [];
  const failed: ReconcileRow[] = [];
  let matched = 0;
  let totalOk = 0;
  let totalNg = 0;
  let trailerCount = -1;
  for (const line of lines) {
    const kind = line.charAt(0);
    if (kind === "2") {
      if (line.length < 112) { unmatched.push("桁不足レコード: " + line.slice(0, 20)); continue; }
      const amount = Number(line.substring(80, 90));
      const customerNo = line.substring(91, 111).trim();
      const code = line.charAt(111);
      const hit = ledger.get(customerNo);
      const row: ReconcileRow = {
        contractNo: customerNo, customerName: hit ? hit.customer : "(台帳なし)", amount: amount,
        resultCode: code, resultLabel: CODE_LABEL[code] ?? "不明", status: hit ? (code === "0" ? "消込" : "未収") : "未突合"
      };
      out.push(row);
      if (!hit) { unmatched.push(customerNo); continue; }
      matched++;
      if (code === "0") totalOk += amount; else { totalNg += amount; failed.push(row); }
    } else if (kind === "8") {
      trailerCount = Number(line.substring(1, 7));
    }
  }
  if (trailerCount >= 0 && trailerCount !== out.length) {
    unmatched.push(`トレーラ件数(${trailerCount})とデータ件数(${out.length})が不一致`);
  }

  const sheet = recreateSheet(workbook, "消込結果");
  const rows: (string | number)[][] = [["契約番号", "顧客名", "引落金額", "結果コード", "結果", "消込状態"]];
  for (const o of out) rows.push([o.contractNo, o.customerName, o.amount, o.resultCode, o.resultLabel, o.status]);
  sheet.getRangeByIndexes(0, 0, rows.length, 6).setValues(rows);
  sheet.getRangeByIndexes(0, 0, 1, 6).getFormat().getFont().setBold(true);
  if (rows.length > 1) sheet.getRangeByIndexes(1, 2, rows.length - 1, 1).setNumberFormat("#,##0");
  // 未収行を色付け(まとめて塗ると遅くならない範囲: 行数分ループでも数十件なら可)
  for (let i = 0; i < out.length; i++) {
    if (out[i].status !== "消込") sheet.getRangeByIndexes(i + 1, 0, 1, 6).getFormat().getFill().setColor("#FFE699");
  }
  sheet.getUsedRange().getFormat().autofitColumns();
  return { records: out.length, matched: matched, unmatched: unmatched, failed: failed, totalOk: totalOk, totalNg: totalNg };
}

interface ReconcileRow { contractNo: string; customerName: string; amount: number; resultCode: string; resultLabel: string; status: string; }
interface ReconcileSummary { records: number; matched: number; unmatched: string[]; failed: ReconcileRow[]; totalOk: number; totalNg: number; }

function recreateSheet(workbook: ExcelScript.Workbook, name: string): ExcelScript.Worksheet {
  const old = workbook.getWorksheet(name);
  if (old) old.delete();
  return workbook.addWorksheet(name);
}
