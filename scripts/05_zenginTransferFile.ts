/**
 * 05 全銀協フォーマット(120バイト固定長)の 総合振込(種別21) / 預金口座振替(種別91) データを契約台帳から生成する。
 *  - 入力: シート「契約台帳」(状態=稼働)、パラメータ optionsJson 例:
 *      {"type":"91","consignorCode":"1234567890","consignorName":"ﾘｰｽｶﾌﾞｼｷｶﾞｲｼｬ","dateMMDD":"0927",
 *       "bankCode":"0001","bankName":"ﾐｽﾞﾎ","branchCode":"001","branchName":"ﾎﾝﾃﾝ","accountType":"1","accountNo":"1234567","taxRate":0.10}
 *  - 出力: 戻り値 { text, count, total, lines, warnings[] }。text は CRLF 区切り。
 *  - 後続: クラウドフロー「ファイルの作成」(OneDrive/SharePoint)で保存 → PAD が Shift_JIS(ANSI) へ変換して銀行ポータルへの
 *          アップロードを人の操作(ログイン・承認)と組み合わせて行う。※認証情報はPADに持たせない
 * レイアウト出典: 全銀協「全銀協標準通信プロトコル(PC用)別冊 レコードフォーマット」・銀行公開マニュアル。
 * 半角カナ変換(全角→半角・濁点分離)を内蔵。文字種チェックで不正文字は warnings に記録し「?」ではなくスペースに置換する。
 */
function main(workbook: ExcelScript.Workbook, optionsJson: string): ZenginResult {
  const opt = JSON.parse(optionsJson) as ZenginOptions;
  const type = opt.type === "21" ? "21" : "91";
  const taxRate = typeof opt.taxRate === "number" ? opt.taxRate : 0.10;
  const warnings: string[] = [];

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
  const cFee = col("月額リース料");
  const cStatus = col("状態");
  const cBank = col("銀行コード");
  const cBranch = col("支店コード");
  const cType = col("預金種目");
  const cAcct = col("口座番号");
  const cKana = col("預金者名カナ");

  const lines: string[] = [];
  // ヘッダーレコード(21/91 共通構造: 1+2+1+10+40+4+4+15+3+15+1+7+17 = 120)
  lines.push(
    "1" + type + "0" + padN(opt.consignorCode, 10) + padC(opt.consignorName, 40, warnings, "委託者名") + padN(opt.dateMMDD, 4) +
    padN(opt.bankCode, 4) + padC(opt.bankName, 15, warnings, "銀行名") + padN(opt.branchCode, 3) + padC(opt.branchName, 15, warnings, "支店名") +
    padN(opt.accountType, 1) + padN(opt.accountNo, 7) + " ".repeat(17)
  );
  let count = 0;
  let total = 0;
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    if (String(row[cStatus]) !== "稼働") continue;
    const amount = Math.floor(Number(row[cFee]) * (1 + taxRate)); // 税込・円未満切捨て
    const contractNo = String(row[cNo]);
    const kana = padC(String(row[cKana]), 30, warnings, `預金者名カナ(${contractNo})`);
    let data: string;
    if (type === "91") {
      // 1+4+15+3+15+4+1+7+30+10+1+20+1+8 = 120
      data = "2" + padN(String(row[cBank]), 4) + " ".repeat(15) + padN(String(row[cBranch]), 3) + " ".repeat(15) + " ".repeat(4) +
        padN(String(row[cType]), 1) + padN(String(row[cAcct]), 7) + kana + padN(String(amount), 10) + "0" +
        padC(contractNo, 20, warnings, "顧客番号") + "0" + " ".repeat(8);
    } else {
      // 1+4+15+3+15+4+1+7+30+10+1+10+10+1+1+7 = 120
      data = "2" + padN(String(row[cBank]), 4) + " ".repeat(15) + padN(String(row[cBranch]), 3) + " ".repeat(15) + " ".repeat(4) +
        padN(String(row[cType]), 1) + padN(String(row[cAcct]), 7) + kana + padN(String(amount), 10) + "0" +
        padC(contractNo, 10, warnings, "顧客コード1") + " ".repeat(10) + "7" + " " + " ".repeat(7);
    }
    lines.push(data);
    count++;
    total += amount;
  }
  if (type === "91") {
    // 1+6+12+6+12+6+12+65 = 120 (振替済/不能は銀行が結果返却時に埋める→依頼時は0)
    lines.push("8" + padN(String(count), 6) + padN(String(total), 12) + padN("0", 6) + padN("0", 12) + padN("0", 6) + padN("0", 12) + " ".repeat(65));
  } else {
    lines.push("8" + padN(String(count), 6) + padN(String(total), 12) + " ".repeat(101));
  }
  lines.push("9" + " ".repeat(119));

  // 全レコード120バイト(半角のみ)であることを検証
  lines.forEach((l, i) => {
    if (l.length !== 120 || /[^\x20-\x7E｡-ﾟ]/.test(l)) {
      warnings.push(`レコード${i + 1}: 長さ${l.length}または全角文字混入`);
    }
  });
  return { type: type, count: count, total: total, lines: lines.length, text: lines.join("\r\n") + "\r\n", warnings: warnings };
}

interface ZenginOptions {
  type: string; consignorCode: string; consignorName: string; dateMMDD: string;
  bankCode: string; bankName: string; branchCode: string; branchName: string; accountType: string; accountNo: string; taxRate?: number;
}
interface ZenginResult { type: string; count: number; total: number; lines: number; text: string; warnings: string[]; }

/** 数字項目: 右詰め・前ゼロ */
function padN(v: string, w: number): string {
  const s = String(v ?? "").replace(/[^0-9]/g, "");
  return s.length >= w ? s.slice(-w) : "0".repeat(w - s.length) + s;
}
/** 文字項目: 半角カナ変換→許容文字チェック→左詰め・後ろスペース */
function padC(v: string, w: number, warnings: string[], label: string): string {
  let s = toHankakuKana(String(v ?? "")).toUpperCase();
  let cleaned = "";
  for (const ch of s) {
    if (/[0-9A-Z｡-ﾟ ()\-\/\.\\,]/.test(ch)) cleaned += ch; else { cleaned += " "; warnings.push(`${label}: 使用不可文字「${ch}」をスペースに置換`); }
  }
  if (cleaned.length > w) { warnings.push(`${label}: ${w}桁超過のため切詰め`); cleaned = cleaned.slice(0, w); }
  return cleaned + " ".repeat(w - cleaned.length);
}
/** 全角カナ・全角英数を半角へ(濁点・半濁点は分離)。すでに半角なら無変換 */
function toHankakuKana(text: string): string {
  const base = "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲンァィゥェォャュョッー、。「」";
  const half = "ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝｧｨｩｪｫｬｭｮｯｰ､｡｢｣";
  const daku = "ガギグゲゴザジズゼゾダヂヅデドバビブベボヴ";
  const dakuBase = "カキクケコサシスセソタチツテトハヒフヘホウ";
  const handaku = "パピプペポ";
  const handakuBase = "ハヒフヘホ";
  let out = "";
  for (const ch of text) {
    const code = ch.charCodeAt(0);
    let i: number;
    if ((i = daku.indexOf(ch)) >= 0) out += half[base.indexOf(dakuBase[i])] + "ﾞ";
    else if ((i = handaku.indexOf(ch)) >= 0) out += half[base.indexOf(handakuBase[i])] + "ﾟ";
    else if ((i = base.indexOf(ch)) >= 0) out += half[i];
    else if (ch === "　") out += " ";
    else if (ch === "（") out += "(";
    else if (ch === "）") out += ")";
    else if (ch === "－" || ch === "―") out += "-";
    else if (code >= 0xFF01 && code <= 0xFF5E) out += String.fromCharCode(code - 0xFEE0); // 全角英数記号→半角
    else out += ch;
  }
  return out;
}
