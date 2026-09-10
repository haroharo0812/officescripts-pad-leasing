/**
 * 02 PAD(デスクトップフロー)が基幹システムへ登録した結果を契約台帳へ書き戻す。
 *  - 入力: resultsJson … PADの出力変数(JSON文字列)。例:
 *      [{"key":"L2024-0001","registeredNo":"K2026-000123","result":"OK","at":"2026/09/09 10:15"}, ...]
 *  - 出力: 契約台帳の「基幹登録番号」「登録結果」「登録日時」列を更新し、{ updated, notFound[] } を返す
 *  - キー列は既定で「契約番号」。申込一覧に書き戻す場合は keyColumn を「申込番号」に変える
 * 注意: Power Automateから実行される場合、日時は必ず文字列で受け取る(スクリプト内の Date は UTC 固定)
 */
function main(workbook: ExcelScript.Workbook, resultsJson: string, sheetName: string = "契約台帳", keyColumn: string = "契約番号"): WriteBackSummary {
  const sheet = workbook.getWorksheet(sheetName);
  if (!sheet) {
    throw new Error(`シート『${sheetName}』が見つかりません`);
  }
  let results: RegistrationResult[] = [];
  try {
    const parsed: unknown = JSON.parse(resultsJson);
    if (Array.isArray(parsed)) {
      results = parsed as RegistrationResult[];
    } else if (parsed && typeof parsed === "object" && Array.isArray((parsed as { items?: unknown }).items)) {
      results = (parsed as { items: RegistrationResult[] }).items;
    } else {
      throw new Error("配列ではありません");
    }
  } catch (e) {
    throw new Error("resultsJson の解析に失敗: " + String(e));
  }

  const used = sheet.getUsedRange();
  const values = used.getValues();
  const header = values[0].map((v) => String(v));
  const cKey = header.indexOf(keyColumn);
  const cNo = header.indexOf("基幹登録番号");
  const cRes = header.indexOf("登録結果");
  const cAt = header.indexOf("登録日時");
  if (cKey < 0 || cNo < 0 || cRes < 0 || cAt < 0) {
    throw new Error("必要な列(キー列/基幹登録番号/登録結果/登録日時)が見つかりません");
  }
  if (cRes !== cNo + 1 || cAt !== cNo + 2) {
    throw new Error("『基幹登録番号』『登録結果』『登録日時』は隣接3列に配置してください");
  }

  // キー→行番号の索引を先に作る(1行ずつ検索しない)
  const index = new Map<string, number>();
  for (let r = 1; r < values.length; r++) {
    const k = String(values[r][cKey] ?? "").trim();
    if (k !== "" && !index.has(k)) {
      index.set(k, r);
    }
  }

  // 書き込みは既存3列の内容を配列上で更新してから一括 setValues
  const block: (string | number | boolean)[][] = [];
  for (let r = 1; r < values.length; r++) {
    block.push([values[r][cNo], values[r][cRes], values[r][cAt]]);
  }
  const notFound: string[] = [];
  let updated = 0;
  for (const item of results) {
    const key = String(item.key ?? "").trim();
    const r = index.get(key);
    if (r === undefined) {
      notFound.push(key);
      continue;
    }
    block[r - 1] = [String(item.registeredNo ?? ""), String(item.result ?? ""), String(item.at ?? "")];
    updated++;
  }
  if (block.length > 0) {
    sheet.getRangeByIndexes(1, cNo, block.length, 3).setValues(block);
  }
  return { updated: updated, notFound: notFound };
}

interface RegistrationResult {
  key: string;
  registeredNo?: string;
  result?: string;
  at?: string;
}

interface WriteBackSummary {
  updated: number;
  notFound: string[];
}
