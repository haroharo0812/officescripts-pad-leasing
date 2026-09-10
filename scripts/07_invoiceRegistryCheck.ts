/**
 * 07 適格請求書発行事業者 登録番号の確認(国税庁 公表システム Web-API との突合)。
 *  Office Scripts は Power Automate から実行すると fetch が使えない(公式制限)ため、外部照会は行わず
 *  ①照会リストの作成 と ②照会結果の反映 の2モードに分ける。照会そのものは PAD「Web サービスを呼び出します」
 *  (アプリケーションID必須・1リクエスト最大10件) またはクラウドフローの HTTP アクションで行う。
 *  - mode="list"  : 台帳の登録番号を重複除去し、10件ずつカンマ区切りにした配列を返す { batches: ["T...,T...", ...] }
 *  - mode="apply" : responseJson(Web-API type=21 のJSON、または複数応答を配列にしたもの)を受け取り、
 *                   シート「登録番号確認」を作り直して { checked, registered, unregistered[] } を返す
 * パラメータ例: {"mode":"list"} / {"mode":"apply","responses":[{...API応答...},{...}]}
 */
function main(workbook: ExcelScript.Workbook, optionsJson: string): RegistryCheckResult {
  const opt = JSON.parse(optionsJson) as { mode: string; responses?: NtaResponse[] };
  const src = workbook.getWorksheet("契約台帳");
  if (!src) throw new Error("シート『契約台帳』が見つかりません");
  const values = src.getUsedRange().getValues();
  const header = values[0].map((v) => String(v));
  const cNo = header.indexOf("契約番号");
  const cCust = header.indexOf("顧客名");
  const cT = header.indexOf("適格請求書登録番号");
  const cStatus = header.indexOf("状態");
  if (cNo < 0 || cCust < 0 || cT < 0) throw new Error("契約番号/顧客名/適格請求書登録番号 列が必要です");

  // 台帳の登録番号(稼働のみ・重複除去)
  const numbers = new Map<string, { customer: string; contracts: string[] }>();
  for (let r = 1; r < values.length; r++) {
    if (cStatus >= 0 && String(values[r][cStatus]) !== "稼働") continue;
    const t = String(values[r][cT]).trim();
    if (!/^T\d{13}$/.test(t)) continue;
    const e = numbers.get(t) ?? { customer: String(values[r][cCust]), contracts: [] };
    e.contracts.push(String(values[r][cNo]));
    numbers.set(t, e);
  }

  if (opt.mode === "list") {
    const all = Array.from(numbers.keys());
    const batches: string[] = [];
    for (let i = 0; i < all.length; i += 10) batches.push(all.slice(i, i + 10).join(","));
    return { mode: "list", checked: all.length, registered: 0, unregistered: [], batches: batches };
  }

  // apply: Web-API 応答(type=21 JSON)から登録状況を作る
  const found = new Map<string, { name: string; process: string; registrationDate: string; updateDate: string }>();
  for (const res of opt.responses ?? []) {
    for (const a of res.announcement ?? []) {
      const key = "T" + String(a.registratedNumber ?? "").replace(/^T/, "");
      found.set(key, {
        name: String(a.name ?? ""),
        process: String(a.process ?? ""),                 // 01:新規 02:変更 03:取消 04:失効 99:削除(公表仕様)
        registrationDate: String(a.registrationDate ?? ""),
        updateDate: String(a.updateDate ?? "")
      });
    }
  }
  const rows: (string | number)[][] = [["登録番号", "台帳の顧客名", "公表名称", "処理区分", "登録年月日", "判定", "関連契約"]];
  const unregistered: string[] = [];
  let registered = 0;
  numbers.forEach((e, t) => {
    const f = found.get(t);
    let judge = "未確認(応答なし)";
    if (f) {
      if (f.process === "03" || f.process === "04" || f.process === "99") judge = "取消/失効";
      else { judge = "登録あり"; registered++; }
    } else if ((opt.responses ?? []).length > 0) {
      judge = "未登録";
    }
    if (judge !== "登録あり") unregistered.push(t);
    rows.push([t, e.customer, f ? f.name : "", f ? f.process : "", f ? f.registrationDate : "", judge, e.contracts.join(" ")]);
  });
  const sheet = recreateSheet(workbook, "登録番号確認");
  sheet.getRangeByIndexes(0, 0, rows.length, 7).setValues(rows);
  sheet.getRangeByIndexes(0, 0, 1, 7).getFormat().getFont().setBold(true);
  sheet.getUsedRange().getFormat().autofitColumns();
  return { mode: "apply", checked: numbers.size, registered: registered, unregistered: unregistered, batches: [] };
}

interface NtaAnnouncement { registratedNumber?: string; name?: string; process?: string; registrationDate?: string; updateDate?: string; }
interface NtaResponse { count?: number; announcement?: NtaAnnouncement[]; }
interface RegistryCheckResult { mode: string; checked: number; registered: number; unregistered: string[]; batches: string[]; }

function recreateSheet(workbook: ExcelScript.Workbook, name: string): ExcelScript.Worksheet {
  const old = workbook.getWorksheet(name);
  if (old) old.delete();
  return workbook.addWorksheet(name);
}
