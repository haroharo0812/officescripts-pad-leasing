/**
 * 01 ベンダー(販売会社)からのリース申込一覧を検証し、基幹登録に回せる行だけをJSONで返す。
 *  - 入力: シート「申込一覧」(見出し行あり)
 *  - 出力: 判定/エラー内容 列を書き込み、戻り値 { total, ok, ng, okRows[] } を Power Automate に返す
 *  - 後続: クラウドフローが okRows を「デスクトップフローの実行」の入力変数に渡し、PADが基幹画面へ入力する
 * 実行経路: Power Automate「スクリプトの実行」/ Excel「自動化」タブ どちらでも可(外部通信なし)
 */
function main(workbook: ExcelScript.Workbook): ValidationSummary {
  const sheet = workbook.getWorksheet("申込一覧");
  if (!sheet) {
    throw new Error("シート『申込一覧』が見つかりません");
  }
  const used = sheet.getUsedRange();
  const values = used.getValues();
  const header = values[0].map((v) => String(v));
  const col = (name: string): number => {
    const i = header.indexOf(name);
    if (i < 0) {
      throw new Error(`列『${name}』が見つかりません`);
    }
    return i;
  };
  const cNo = col("申込番号");
  const cName = col("顧客名");
  const cKana = col("顧客名カナ");
  const cPrice = col("取得価額");
  const cMonths = col("リース期間月数");
  const cFee = col("月額リース料");
  const cBank = col("銀行コード");
  const cBranch = col("支店コード");
  const cType = col("預金種目");
  const cAcct = col("口座番号");
  const cAcctKana = col("預金者名カナ");
  const cTnum = col("適格請求書登録番号");
  const cJudge = col("判定");
  const cErr = col("エラー内容");

  const okRows: ApplicationRow[] = [];
  const judgeOut: (string | number | boolean)[][] = [];
  let ok = 0;
  let ng = 0;

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const errors: string[] = [];
    const s = (i: number): string => String(row[i] ?? "").trim();
    const num = (i: number): number => Number(row[i]);

    if (s(cNo) === "") {
      // 完全な空行は無視
      judgeOut.push(["", ""]);
      continue;
    }
    if (s(cName) === "") errors.push("顧客名が空欄");
    if (s(cKana) === "") errors.push("顧客名カナが空欄");
    if (!(num(cPrice) > 0)) errors.push("取得価額は正の数");
    if (!Number.isInteger(num(cMonths)) || num(cMonths) < 12 || num(cMonths) > 120) errors.push("リース期間月数は12〜120の整数");
    if (!(num(cFee) > 0)) errors.push("月額リース料は正の数");
    if (!/^\d{4}$/.test(s(cBank))) errors.push("銀行コードは4桁");
    if (!/^\d{3}$/.test(s(cBranch))) errors.push("支店コードは3桁");
    if (!/^[12]$/.test(s(cType))) errors.push("預金種目は1(普通)/2(当座)");
    if (!/^\d{7}$/.test(s(cAcct))) errors.push("口座番号は7桁");
    if (!/^[｡-ﾟ0-9A-Z()\-\/. ]+$/.test(s(cAcctKana))) errors.push("預金者名カナは半角カナ・英数のみ");
    if (!/^T\d{13}$/.test(s(cTnum))) errors.push("登録番号はT+13桁");

    if (errors.length === 0) {
      ok++;
      judgeOut.push(["OK", ""]);
      okRows.push({
        applicationNo: s(cNo),
        customerName: s(cName),
        customerKana: s(cKana),
        price: num(cPrice),
        months: num(cMonths),
        monthlyFee: num(cFee),
        bankCode: s(cBank),
        branchCode: s(cBranch),
        accountType: s(cType),
        accountNo: s(cAcct),
        accountKana: s(cAcctKana),
        invoiceNo: s(cTnum),
        rowIndex: r + 1
      });
    } else {
      ng++;
      judgeOut.push(["NG", errors.join(" / ")]);
    }
  }

  if (judgeOut.length > 0) {
    // 判定・エラー内容は隣接列である前提(サンプル台帳と同じ並び)
    const target = sheet.getRangeByIndexes(1, cJudge, judgeOut.length, 2);
    target.setValues(judgeOut);
    if (cErr !== cJudge + 1) {
      throw new Error("『判定』『エラー内容』は隣接列に配置してください");
    }
  }
  sheet.getUsedRange().getFormat().autofitColumns();

  return { total: ok + ng, ok: ok, ng: ng, okRows: okRows };
}

interface ApplicationRow {
  applicationNo: string;
  customerName: string;
  customerKana: string;
  price: number;
  months: number;
  monthlyFee: number;
  bankCode: string;
  branchCode: string;
  accountType: string;
  accountNo: string;
  accountKana: string;
  invoiceNo: string;
  rowIndex: number;
}

interface ValidationSummary {
  total: number;
  ok: number;
  ng: number;
  okRows: ApplicationRow[];
}
