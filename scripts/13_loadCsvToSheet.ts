/**
 * 13 CSV テキストをシートへ取り込む(基幹エクスポート等の受け皿)。
 *  - 入力: csvText … クラウドフロー「ファイル コンテンツの取得」の本文(UTF-8 テキスト)。BOM・CRLF・ダブルクォート・
 *          クォート内のカンマ/改行に対応。sheetName … 取込先シート名(既定「基幹エクスポート」。作り直す)
 *  - 出力: { rows, columns } 。数字だけのセルは数値に変換し、yyyy/mm/dd 形式はそのまま文字列で保持(後続 11 が正規化する)
 *  - 使い方: PAD07 が配置した CSV → 「ファイルが作成されたとき」 → 「ファイル コンテンツの取得」 → このスクリプト → 11 突合
 */
function main(workbook: ExcelScript.Workbook, csvText: string, sheetName: string = "基幹エクスポート"): LoadResult {
  const text = String(csvText ?? "").replace(/^﻿/, "");
  const rows = parseCsv(text);
  while (rows.length > 0 && rows[rows.length - 1].every((c) => c === "")) rows.pop();
  if (rows.length === 0) throw new Error("CSV が空です");
  const width = rows.reduce((m, r) => Math.max(m, r.length), 0);
  const values: (string | number)[][] = rows.map((r) => {
    const out: (string | number)[] = [];
    for (let i = 0; i < width; i++) {
      const v = r[i] ?? "";
      out.push(/^-?\d+(\.\d+)?$/.test(v) ? Number(v) : v);
    }
    return out;
  });
  const old = workbook.getWorksheet(sheetName);
  if (old) old.delete();
  const sheet = workbook.addWorksheet(sheetName);
  sheet.getRangeByIndexes(0, 0, values.length, width).setValues(values);
  sheet.getRangeByIndexes(0, 0, 1, width).getFormat().getFont().setBold(true);
  sheet.getUsedRange().getFormat().autofitColumns();
  return { rows: values.length - 1, columns: width };
}

interface LoadResult { rows: number; columns: number; }

/** RFC 4180 相当の CSV パーサ(区切りはカンマ固定) */
function parseCsv(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === "\"") {
        if (text[i + 1] === "\"") { field += "\""; i++; } else { inQuotes = false; }
      } else {
        field += ch;
      }
    } else if (ch === "\"") {
      inQuotes = true;
    } else if (ch === ",") {
      row.push(field); field = "";
    } else if (ch === "\r") {
      // CRLF の CR は無視
    } else if (ch === "\n") {
      row.push(field); rows.push(row); row = []; field = "";
    } else {
      field += ch;
    }
  }
  if (field !== "" || row.length > 0) { row.push(field); rows.push(row); }
  return rows;
}
