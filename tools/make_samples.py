# -*- coding: utf-8 -*-
"""検証用サンプル台帳を生成する (openpyxl)。実在の企業・個人・口座とは無関係のダミーデータ。"""
import random, datetime as dt, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

random.seed(20260909)
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "samples")
os.makedirs(OUT, exist_ok=True)

KANA = {"ア":"ｱ","イ":"ｲ","ウ":"ｳ","エ":"ｴ","オ":"ｵ","カ":"ｶ","キ":"ｷ","ク":"ｸ","ケ":"ｹ","コ":"ｺ","サ":"ｻ","シ":"ｼ","ス":"ｽ","セ":"ｾ","ソ":"ｿ",
        "タ":"ﾀ","チ":"ﾁ","ツ":"ﾂ","テ":"ﾃ","ト":"ﾄ","ナ":"ﾅ","ニ":"ﾆ","ヌ":"ﾇ","ネ":"ﾈ","ノ":"ﾉ","ハ":"ﾊ","ヒ":"ﾋ","フ":"ﾌ","ヘ":"ﾍ","ホ":"ﾎ",
        "マ":"ﾏ","ミ":"ﾐ","ム":"ﾑ","メ":"ﾒ","モ":"ﾓ","ヤ":"ﾔ","ユ":"ﾕ","ヨ":"ﾖ","ラ":"ﾗ","リ":"ﾘ","ル":"ﾙ","レ":"ﾚ","ロ":"ﾛ","ワ":"ﾜ","ヲ":"ｦ","ン":"ﾝ","ー":"ｰ","　":" "}
CUSTOMERS = [
 ("C0001","山田製作所","ヤマダセイサクショ"),("C0002","北海運輸","ホッカイウンユ"),("C0003","中央印刷","チュウオウインサツ"),
 ("C0004","青葉建設","アオバケンセツ"),("C0005","三波食品","サンナミショクヒン"),("C0006","東都メディカル","トウトメディカル"),
 ("C0007","湘南ロジスティクス","ショウナンロジスティクス"),("C0008","丸金金属","マルキンキンゾク"),("C0009","西日本商事","ニシニホンショウジ"),
 ("C0010","みなと自動車","ミナトジドウシャ"),("C0011","高原観光","タカハラカンコウ"),("C0012","大河内工業","オオコウチコウギョウ"),
]
PLACES = [("東京都","千代田区"),("東京都","大田区"),("神奈川県","横浜市"),("神奈川県","川崎市"),("大阪府","大阪市"),("愛知県","名古屋市"),
          ("北海道","札幌市"),("福岡県","福岡市"),("宮城県","仙台市"),("埼玉県","さいたま市"),("静岡県","浜松市"),("広島県","広島市")]
ASSETS = [("NC旋盤","機械装置",7),("マシニングセンタ","機械装置",10),("複合機","器具備品",5),("サーバー一式","器具備品",5),
          ("フォークリフト","車両運搬具",4),("冷凍冷蔵ショーケース","器具備品",6),("包装機","機械装置",10),("CTスキャナ","器具備品",6),
          ("ノートPC 50台","器具備品",4),("業務用厨房設備","器具備品",8),("ラック倉庫設備","機械装置",10),("計測器","工具",5)]
BANKS = [("0001","001"),("0005","010"),("0009","002"),("0010","012"),("0033","041")]

def to_hankaku(s):
    out = []
    for ch in s:
        if ch in "ガギグゲゴザジズゼゾダヂヅデドバビブベボ":
            base = "カキクケコサシスセソタチツテトハヒフヘホ"["ガギグゲゴザジズゼゾダヂヅデドバビブベボ".index(ch)]
            out.append(KANA[base] + "ﾞ")
        elif ch in "パピプペポ":
            base = "ハヒフヘホ"["パピプペポ".index(ch)]
            out.append(KANA[base] + "ﾟ")
        elif ch in "ァィゥェォャュョッ":
            out.append(KANA["アイウエオヤユヨツ"["ァィゥェォャュョッ".index(ch)]])
        else:
            out.append(KANA.get(ch, ch))
    return "".join(out)

def add_months(d, m):
    y = d.year + (d.month - 1 + m) // 12
    mo = (d.month - 1 + m) % 12 + 1
    return dt.date(y, mo, min(d.day, 28))

wb = Workbook()
ws = wb.active
ws.title = "契約台帳"
headers = ["契約番号","顧客コード","顧客名","顧客名カナ","物件名","物件区分","設置都道府県","設置市区町村","取得価額","取得年月","耐用年数",
           "リース開始日","リース満了日","リース期間月数","月額リース料","契約区分","状態","銀行コード","支店コード","預金種目","口座番号",
           "預金者名カナ","適格請求書登録番号","基幹登録番号","登録結果","登録日時"]
ws.append(headers)
rows = []
for i in range(1, 49):
    cust = CUSTOMERS[(i - 1) % len(CUSTOMERS)]
    place = random.choice(PLACES)
    asset = random.choice(ASSETS)
    bank = random.choice(BANKS)
    price = random.choice([1200000, 2500000, 4800000, 7500000, 12000000, 30000000, 55000000])
    months = random.choice([36, 48, 60, 72, 84])
    start = dt.date(2019 + (i % 7), 1 + (i * 5) % 12, 1)
    end = add_months(start, months) - dt.timedelta(days=1)
    monthly = int(price * (1.03 ** (months / 12)) / months / 100) * 100
    status = "稼働" if end >= dt.date(2026, 9, 1) else random.choice(["満了", "解約"])
    kind = "FL" if random.random() < 0.8 else "OL"
    tnum = "T" + str(1000000000000 + i * 7919)
    rows.append([f"L{start.year}-{i:04d}", cust[0], cust[1], cust[2], asset[0], asset[1], place[0], place[1], price,
                 start.strftime("%Y%m"), asset[2], start, end, months, monthly, kind, status, bank[0], bank[1], "1",
                 f"{1000000 + i * 1234:07d}", to_hankaku(cust[2]), tnum, "", "", ""])
for r in rows:
    ws.append(r)
for c in (12, 13):
    for row in ws.iter_rows(min_row=2, min_col=c, max_col=c):
        row[0].number_format = "yyyy/mm/dd"

ws2 = wb.create_sheet("申込一覧")
ws2.append(["申込番号","販売会社","顧客名","顧客名カナ","物件名","取得価額","リース期間月数","月額リース料","銀行コード","支店コード","預金種目","口座番号","預金者名カナ","適格請求書登録番号","判定","エラー内容"])
apps = [
 ["A-0001","販社A","山田製作所","ヤマダセイサクショ","複合機",1200000,60,22000,"0001","001","1","1001234","ﾔﾏﾀﾞｾｲｻｸｼｮ","T1000000007919","",""],
 ["A-0002","販社A","北海運輸","ホッカイウンユ","フォークリフト",4800000,48,108000,"0005","010","1","100246","ﾎｯｶｲｳﾝﾕ","T1000000015838","",""],
 ["A-0003","販社B","","チュウオウインサツ","印刷機",30000000,84,390000,"0009","002","1","1003702","ﾁｭｳｵｳｲﾝｻﾂ","T1000000023757","",""],
 ["A-0004","販社B","青葉建設","アオバケンセツ","バックホウ",7500000,60,140000,"0010","012","1","1004936","ｱｵﾊﾞｹﾝｾﾂ","1000000031676","",""],
 ["A-0005","販社C","三波食品","サンナミショクヒン","冷凍庫",2500000,36,75000,"0033","041","2","1006170","ｻﾝﾅﾐｼｮｸﾋﾝ","T1000000039595","",""],
 ["A-0006","販社C","東都メディカル","トウトメディカル","CT",55000000,72,830000,"0009","002","1","1007404","ﾄｳﾄﾒﾃﾞｨｶﾙ","T1000000047514","",""],
 ["A-0007","販社D","湘南ロジスティクス","ショウナンロジスティクス","ラック",12000000,60,-1,"0001","001","1","1008638","ｼｮｳﾅﾝﾛｼﾞｽﾃｨｸｽ","T1000000055433","",""],
 ["A-0008","販社D","丸金金属","マルキンキンゾク","NC旋盤",30000000,84,390000,"0005","010","1","1009872","ﾏﾙｷﾝｷﾝｿﾞｸ","T1000000063352","",""],
]
# 意図的な不備: A-0002 口座番号6桁 / A-0003 顧客名空欄 / A-0004 登録番号のT欠落 / A-0007 月額リース料が負数
for a in apps:
    ws2.append(a)

ws3 = wb.create_sheet("借手リース")
ws3.append(["契約名","開始日","期間月数","月額リース料","支払時期","割引率(年%)"])
ws3.append(["本社ビル賃借", dt.date(2027, 4, 1), 60, 3000000, "前払", 1.5])
ws3.append(["社用車リース", dt.date(2027, 4, 1), 36, 120000, "後払", 2.0])
ws3.append(["データセンター区画", dt.date(2027, 10, 1), 84, 900000, "後払", 1.8])
for row in ws3.iter_rows(min_row=2, min_col=2, max_col=2):
    row[0].number_format = "yyyy/mm/dd"

ws4 = wb.create_sheet("索引簿")
ws4.append(["ファイル名(現)","取引年月日","取引金額","取引先名","書類種別","新ファイル名","判定"])
docs = [["scan_0001.pdf", dt.date(2026, 8, 5), 1320000, "山田製作所", "請求書"],
        ["scan_0002.pdf", dt.date(2026, 8, 12), 495000, "北海運輸", "注文書"],
        ["scan_0003.pdf", None, 200000, "中央印刷", "請求書"],
        ["scan_0004.pdf", dt.date(2026, 8, 20), 0, "青葉建設", "請求書"],
        ["scan_0005.pdf", dt.date(2026, 8, 20), 880000, "青葉/建設(株)", "納品書"],
        ["scan_0006.pdf", dt.date(2026, 8, 5), 1320000, "山田製作所", "請求書"],
        ["scan_0007.pdf", dt.date(2026, 9, 1), 55000, "三波食品", "領収書"]]
# 意図的な不備: 0003 日付欠落 / 0004 金額0 / 0005 ファイル名禁則文字 / 0006 は 0001 と同名になる(連番付与)
for d in docs:
    ws4.append(d + ["", ""])
for row in ws4.iter_rows(min_row=2, min_col=2, max_col=2):
    row[0].number_format = "yyyy/mm/dd"

ws5 = wb.create_sheet("基幹エクスポート")
ws5.append(["契約番号","顧客名","月額リース料","リース満了日"])
for r in rows[:30]:
    name, fee, end = r[2], r[14], r[12]
    if r[0].endswith("0003"):
        fee = fee + 1000                      # 金額差異
    if r[0].endswith("0007"):
        end = end + dt.timedelta(days=30)     # 日付差異
    if r[0].endswith("0011"):
        continue                              # 基幹側に存在しない
    ws5.append([r[0], name, fee, end])
ws5.append(["L2099-9999", "存在しない契約", 1, dt.date(2099, 1, 1)])   # 台帳側に存在しない
for row in ws5.iter_rows(min_row=2, min_col=4, max_col=4):
    row[0].number_format = "yyyy/mm/dd"

for sh in wb.worksheets:
    for cell in sh[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DDEBF7")
    for i, _ in enumerate(sh.columns, 1):
        sh.column_dimensions[get_column_letter(i)].width = 14
path = os.path.join(OUT, "リース契約台帳_sample.xlsx")
wb.save(path)
print("saved", path, "contracts", len(rows))

# 口座振替結果ファイル(全銀 種別91・120バイト固定長)のサンプル (Shift_JIS/CRLF)
def n(v, w):
    return str(v).rjust(w, "0")[-w:]

def c(v, w):
    return str(v).ljust(w)[:w]

lines = []
lines.append("1" + "91" + "0" + n("1234567890", 10) + c("ﾘｰｽｶﾌﾞｼｷｶﾞｲｼｬ", 40) + "0927" + "0001" + c("ﾐｽﾞﾎ", 15) + "001" + c("ﾎﾝﾃﾝ", 15) + "1" + n("1234567", 7) + " " * 17)
cnt = total = ok = okamt = ng = ngamt = 0
for r in rows:
    if r[16] != "稼働":
        continue
    amt = int(r[14] * 1.1)
    code = "0"
    if r[0].endswith("0005") or r[0].endswith("0014"):
        code = "1"   # 資金不足
    if r[0].endswith("0026"):
        code = "3"   # 預金者都合
    lines.append("2" + n(r[17], 4) + c("ｷﾞﾝｺｳ", 15) + n(r[18], 3) + c("ｼﾃﾝ", 15) + " " * 4 + r[19] + n(r[20], 7) + c(r[21], 30) + n(amt, 10) + "0" + c(r[0], 20) + code + " " * 8)
    cnt += 1
    total += amt
    if code == "0":
        ok += 1
        okamt += amt
    else:
        ng += 1
        ngamt += amt
lines.append("8" + n(cnt, 6) + n(total, 12) + n(ok, 6) + n(okamt, 12) + n(ng, 6) + n(ngamt, 12) + " " * 65)
lines.append("9" + " " * 119)
bad = [(i, len(l.encode("cp932"))) for i, l in enumerate(lines) if len(l.encode("cp932")) != 120]
assert not bad, bad
with open(os.path.join(OUT, "口座振替結果_sample_91.txt"), "wb") as f:
    f.write(("\r\n".join(lines) + "\r\n").encode("cp932"))
print("furikae records", cnt, "ok", ok, "ng", ng)
