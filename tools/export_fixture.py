# -*- coding: utf-8 -*-
"""サンプル台帳をモック実行用のJSON(シート名→2次元配列)に書き出す。日付はExcelシリアル値に変換
(Power Automate からの実行時に getValues() が返す形と同じにする)。"""
import json, sys, os, datetime as dt
from openpyxl import load_workbook

src = sys.argv[1]
dst = sys.argv[2]
wb = load_workbook(src, data_only=True)
EPOCH = dt.datetime(1899, 12, 30)
data = {}
for ws in wb.worksheets:
    rows = []
    for row in ws.iter_rows(values_only=True):
        out = []
        for v in row:
            if v is None:
                out.append("")
            elif isinstance(v, dt.datetime):
                out.append((v - EPOCH).days + (v - EPOCH).seconds / 86400)
            elif isinstance(v, dt.date):
                out.append((dt.datetime(v.year, v.month, v.day) - EPOCH).days)
            else:
                out.append(v)
        rows.append(out)
    # 末尾の完全空行を落とす
    while rows and all(c == "" for c in rows[-1]):
        rows.pop()
    data[ws.title] = rows
with open(dst, "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False)
print("sheets:", {k: len(v) for k, v in data.items()})
