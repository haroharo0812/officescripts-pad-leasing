/**
 * 09 電子帳簿保存法(電子取引データ保存)の索引簿検証と、検索要件を満たすファイル名の生成。
 *  国税庁パンフレットは「取引年月日・取引金額・取引先」の3要素で検索できること(索引簿方式/ファイル名方式)を求める。
 *  - 入力: シート「索引簿」(ファイル名(現)/取引年月日/取引金額/取引先名/書類種別)
 *  - 出力: 「新ファイル名」「判定」列を更新。戻り値 { ok, ng, renames:[{from,to,folder}] }
 *  - 後続: PAD が renames を受け取り、ファイルサーバー上で改名・年月フォルダへ移動(フロー PAD05)
 *  ファイル名規則: YYYYMMDD_金額_取引先_書類種別.pdf (禁則文字は全角へ置換、同名は _2, _3 … を付与)
 */
function main(workbook: ExcelScript.Workbook): DenchoResult {
  const KINDS = ["請求書", "領収書", "注文書", "納品書", "見積書", "契約書", "支払通知書"];
  const sheet = workbook.getWorksheet("索引簿");
  if (!sheet) throw new Error("シート『索引簿』が見つかりません");
  const values = sheet.getUsedRange().getValues();
  const header = values[0].map((v) => String(v));
  const col = (name: string): number => {
    const i = header.indexOf(name);
    if (i < 0) throw new Error(`列『${name}』が見つかりません`);
    return i;
  };
  const cFile = col("ファイル名(現)");
  const cDate = col("取引年月日");
  const cAmt = col("取引金額");
  const cParty = col("取引先名");
  const cKind = col("書類種別");
  const cNew = col("新ファイル名");
  const cJudge = col("判定");
  if (cJudge !== cNew + 1) throw new Error("『新ファイル名』『判定』は隣接列に配置してください");

  const used = new Map<string, number>();
  const out: (string | number)[][] = [];
  const renames: RenameItem[] = [];
  let ok = 0;
  let ng = 0;
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const from = String(row[cFile]).trim();
    if (from === "") { out.push(["", ""]); continue; }
    const errors: string[] = [];
    const d = toDate(row[cDate]);
    if (!d) errors.push("取引年月日が不正");
    const amt = Number(row[cAmt]);
    if (!(amt > 0) || !Number.isFinite(amt)) errors.push("取引金額は正の数");
    const party = String(row[cParty]).trim();
    if (party === "") errors.push("取引先名が空欄");
    const kind = String(row[cKind]).trim();
    if (KINDS.indexOf(kind) < 0) errors.push("書類種別が規定外(" + KINDS.join("/") + ")");
    if (errors.length > 0) { ng++; out.push(["", "NG: " + errors.join(" / ")]); continue; }

    const ext = /\.[A-Za-z0-9]+$/.exec(from)?.[0] ?? ".pdf";
    const base = `${formatYmd(d as Date)}_${Math.round(amt)}_${sanitize(party)}_${kind}`;
    let name = base;
    const n = (used.get(base) ?? 0) + 1;
    used.set(base, n);
    if (n > 1) name = `${base}_${n}`;
    const to = name + ext.toLowerCase();
    const folder = `${(d as Date).getUTCFullYear()}\\${String((d as Date).getUTCMonth() + 1).padStart(2, "0")}`;
    renames.push({ from: from, to: to, folder: folder, tradeDate: formatYmd(d as Date), amount: Math.round(amt), party: party, kind: kind });
    ok++;
    out.push([to, "OK"]);
  }
  if (out.length > 0) sheet.getRangeByIndexes(1, cNew, out.length, 2).setValues(out);
  sheet.getUsedRange().getFormat().autofitColumns();
  return { ok: ok, ng: ng, renames: renames };
}

interface RenameItem { from: string; to: string; folder: string; tradeDate: string; amount: number; party: string; kind: string; }
interface DenchoResult { ok: number; ng: number; renames: RenameItem[]; }

/** Windows のファイル名禁則文字を全角に置換し、前後空白を除く */
function sanitize(s: string): string {
  const map: { [k: string]: string } = { "\\": "￥", "/": "／", ":": "：", "*": "＊", "?": "？", "\"": "”", "<": "＜", ">": "＞", "|": "｜" };
  let out = "";
  for (const ch of s) out += map[ch] ?? ch;
  return out.trim().replace(/\s+/g, " ");
}
function toDate(v: string | number | boolean): Date | undefined {
  if (typeof v === "number") return v > 0 ? new Date(Math.round((v - 25569) * 86400 * 1000)) : undefined;
  const m = /^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/.exec(String(v ?? "").trim());
  if (!m) return undefined;
  return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
}
function formatYmd(d: Date): string {
  const p = (n: number): string => String(n).padStart(2, "0");
  return `${d.getUTCFullYear()}${p(d.getUTCMonth() + 1)}${p(d.getUTCDate())}`;
}
