# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""熱橋の集計表を Excel のシートで作る（拾い図の熱橋の頁の値から、1行ずつ式で長さを出し、住戸・方位・種類ごとの計を SUMIFS で出す）。
集計表の PDF の「熱橋」の頁は、このシートを印刷して入れる。

使い方:
  python -I netsukyo_xlsx.py <熱橋.csv> <出力.xlsx> [--シート 熱橋集計]
熱橋.csv（UTF-8・見出しあり）の列：種類,階,住戸,方位,C,大きさ,本数,1本の長さ,出どころ
  - 種類＝柱・梁・スラブ など（熱橋の形の番号を付けてもよい）。C＝温度差係数。
  - 本数が空なら「1本の長さ」をそのまま長さにする（梁・スラブ）。上下の住戸で分ける行は 本数 に 0.5 を入れる（×1/2）。
  - 出どころ＝拾い図の頁（例「拾い図 p14」）。check_hiroi_refs.py の熱橋の照らしと同じ値になること。
出力は新しいファイル（あれば止める）。集計表の Excel の写しに入れたいときは、このシートを Excel で写す（元の集計表は書き換えない）。
作ったあと xlsx_fit_cells.py で、文字が切れていないか見る。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import argparse
import csv
import os
import sys

NEED = ["種類", "階", "住戸", "方位", "C", "大きさ", "本数", "1本の長さ", "出どころ"]


def num(s):
    s = (s or "").strip()
    return float(s) if s else None


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("csv")
    ap.add_argument("out")
    ap.add_argument("--シート", dest="sheet", default="熱橋集計")
    a = ap.parse_args()
    if os.path.exists(a.out):
        sys.exit("止めた：出力のファイルがもうある（上書きしない）：%s" % a.out)
    with open(a.csv, encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    if not rows:
        sys.exit("止めた：熱橋.csv に行が無い")
    miss = [k for k in NEED if k not in rows[0]]
    if miss:
        sys.exit("止めた：列が足りない：" + "・".join(miss))
    import openpyxl
    from openpyxl.styles import Font
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = a.sheet
    ws["A1"] = "集計表 熱橋（拾い図の熱橋の頁から。長さ＝本数×1本の長さ、本数が空ならそのまま）"
    ws["A1"].font = Font(name="游ゴシック", bold=False)
    hdr = ["種類", "階", "住戸", "方位", "温度差係数 C", "大きさ", "本数", "1本の長さ (m)", "長さ (m)", "出どころ"]
    for j, h in enumerate(hdr, 1):
        ws.cell(3, j, h).font = Font(name="游ゴシック", bold=False)
    r0 = 4
    for k, r in enumerate(rows):
        n = r0 + k
        vals = [r["種類"], r["階"], r["住戸"], r["方位"], num(r["C"]), r["大きさ"], num(r["本数"]), num(r["1本の長さ"])]
        for j, v in enumerate(vals, 1):
            if v not in (None, ""):
                ws.cell(n, j, v)
        ws.cell(n, 9, '=ROUND(IF(G%d="",H%d,G%d*H%d),3)' % (n, n, n, n))
        ws.cell(n, 10, r["出どころ"])
    last = r0 + len(rows) - 1
    keys = []
    for r in rows:
        t = (r["住戸"], r["方位"], r["種類"], r["C"])
        if t not in keys:
            keys.append(t)
    for j, h in enumerate(["住戸", "方位", "種類", "C", "計 (m)（計算に入れる値）"], 12):
        ws.cell(3, j, h).font = Font(name="游ゴシック", bold=False)
    for k, (u, d, t, c) in enumerate(keys):
        n = 4 + k
        ws.cell(n, 12, u); ws.cell(n, 13, d); ws.cell(n, 14, t)
        if c:
            ws.cell(n, 15, float(c))
        cond = ",$E$%d:$E$%d,O%d" % (r0, last, n) if c else ""
        ws.cell(n, 16, "=ROUND(SUMIFS($I$%d:$I$%d,$C$%d:$C$%d,L%d,$D$%d:$D$%d,M%d,$A$%d:$A$%d,N%d%s),2)" % (
            r0, last, r0, last, n, r0, last, n, r0, last, n, cond))
    bottom = max(last, 3 + len(keys))
    ws.print_area = "A1:P%d" % bottom
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for _ws in wb.worksheets:   # 色は白黒だけ・字は游ゴシック（太字なし）
        for _row in _ws.iter_rows():
            for _c in _row:
                if _c.value is not None:
                    _c.font = Font(name="游ゴシック", size=_c.font.size or 11, bold=False)
    wb.save(a.out)
    print("作った：%s（行 %d・計 %d）。xlsx_fit_cells.py で文字が切れていないか見る。" % (a.out, len(rows), len(keys)))


if __name__ == "__main__":
    main()
