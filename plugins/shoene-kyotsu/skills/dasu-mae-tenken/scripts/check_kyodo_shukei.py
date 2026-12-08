# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""共同住宅等の計算結果集計（WEBプロ）の PDF に、全住戸の一次エネルギー計算書が入っているかを照らす。

使い方：
  python -I check_kyodo_shukei.py <共同住宅集計.pdf> --csv <住戸リスト.csv> [--pdfdir <住戸ごとの計算書のフォルダ>]
  --csv    ：集計プログラムに読み込ませた住戸リスト（行番号,住戸の存する階,住戸の番号,住宅タイプの名称。UTF-8）
  --pdfdir ：集計プログラムに上げた住宅タイプごとの計算書 PDF のフォルダ（あれば、ファイルの数と PDF の中の計算書の数を照らす）

見ること（1つでも合わなければ NG・終了コード 1）：
  1. 表紙の「住棟全体の住戸数」＝住戸リストの行の数
  2. 住戸リストのどの住戸にも、PDF の中に計算書（「(1)住宅タイプの名称」で始まる組）が1つある
     （住宅タイプの名称に住戸の番号が入っているか、住戸リストの住宅タイプの名称と同じ）。抜け・2つある、は NG
  3. 住戸リストのどの住戸にも当たらない計算書が無い（違う物件・古い住戸の混ざり）
  4. 計算書ごとの頁の数がそろっている（違うものは注意。頁の抜け・白紙）
  5. --pdfdir があれば、そのフォルダの PDF の数＝PDF の中の計算書の数
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import argparse
import csv
import os
import re
import sys
import unicodedata

import pymupdf as fitz

START = "(1)住宅タイプの名称"
NAME_RE = re.compile(r"\(1\)住宅タイプの名称\s*\(建て方\)\s*(.+?)\s*\((?:共同住宅|長屋|一戸建て)[^)]*\)", re.S)


def nk(s):
    return unicodedata.normalize("NFKC", s or "").strip()


def read_csv(path):
    rows = []
    with open(path, encoding="utf-8-sig", newline="") as f:
        r = csv.reader(f)
        head = next(r, None)
        for row in r:
            if len(row) < 3 or not "".join(row).strip():
                continue
            rows.append({"no": nk(row[2]), "type": nk(",".join(row[3:])) if len(row) > 3 else ""})
    return rows, head


def sheets(doc):
    """計算書の組：[(始まりの頁, 頁の数, 住宅タイプの名称)]"""
    starts = []
    for i, p in enumerate(doc):
        t = nk(p.get_text())
        if START in t:
            m = NAME_RE.search(t)
            starts.append((i, nk(m.group(1)) if m else ""))
    res = []
    for k, (i, name) in enumerate(starts):
        end = starts[k + 1][0] if k + 1 < len(starts) else doc.page_count
        res.append((i + 1, end - i, name))
    return res


def covers(name, unit):
    """住宅タイプの名称に住戸の番号が、ほかの数字とつながらずに入っているか"""
    if not unit["no"]:
        return False
    if unit["type"] and unit["type"] == name:
        return True
    return re.search(r"(?<![0-9])" + re.escape(unit["no"]) + r"(?![0-9])", name.split("/")[-1]) is not None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("--csv", required=True)
    ap.add_argument("--pdfdir")
    a = ap.parse_args()
    ng, warn = [], []
    doc = fitz.open(a.pdf)
    units, _ = read_csv(a.csv)

    # 1. 表紙の住戸数
    # 集計の表紙は1枚目か2枚目（前に表紙を1枚付けたときも読む）
    cover = nk(doc[0].get_text()) + (nk(doc[1].get_text()) if doc.page_count > 1 else "")
    m = re.search(r"住棟全体の住戸数\s*([0-9]+)\s*戸", cover)
    if not m:
        warn.append("表紙に「住棟全体の住戸数」が読めない（頁1）")
    elif int(m.group(1)) != len(units):
        ng.append("表紙の住戸数 %s 戸 ≠ 住戸リスト %d 行" % (m.group(1), len(units)))

    # 2・3. 計算書と住戸の照らし合わせ
    sh = sheets(doc)
    if not sh:
        ng.append("PDF に住戸の計算書（「(1)住宅タイプの名称」）が1つも無い（集計の表紙だけで出していないか）")
    for s in sh:
        if not s[2]:
            warn.append("頁 %d：住宅タイプの名称が読めない" % s[0])
    used = {k: [] for k in range(len(sh))}
    for u in units:
        hit = [k for k, s in enumerate(sh) if s[2] and covers(s[2], u)]
        if not hit:
            ng.append("住戸 %s の計算書が PDF に無い（住宅タイプ「%s」）" % (u["no"], u["type"] or "空欄"))
        elif len(hit) > 1:
            ng.append("住戸 %s の計算書が2つ以上ある（頁 %s）" % (u["no"], [sh[k][0] for k in hit]))
        for k in hit:
            used[k].append(u["no"])
    for k, s in enumerate(sh):
        if s[2] and not used[k]:
            ng.append("住戸リストのどの住戸にも当たらない計算書（頁 %d「%s」）" % (s[0], s[2]))

    # 4. 頁の数
    if sh:
        cnt = {}
        for s in sh:
            cnt[s[1]] = cnt.get(s[1], 0) + 1
        usual = max(cnt, key=cnt.get)
        odd = [(s[0], s[1], s[2].split("/")[-1]) for s in sh if s[1] != usual]
        if odd:
            warn.append("頁の数がほかと違う計算書（ふつうは %d 頁）: %s" % (usual, odd))

    # 5. 上げたファイルの数
    if a.pdfdir:
        # 同じフォルダに集計の PDF 自身があっても数えない
        me = os.path.normcase(os.path.abspath(a.pdf))
        files = [f for f in os.listdir(a.pdfdir) if f.lower().endswith(".pdf")
                 and os.path.normcase(os.path.abspath(os.path.join(a.pdfdir, f))) != me and not f.startswith("共同住宅集計")]
        if len(files) != len(sh):
            ng.append("上げた計算書のファイル %d 個 ≠ PDF の中の計算書 %d 組（%s）" % (len(files), len(sh), a.pdfdir))

    print("計算書の組：%d（住戸リスト %d 戸）" % (len(sh), len(units)))
    for k, s in enumerate(sh):
        print("  頁 %3d から %d 頁  %s  → 住戸 %s" % (s[0], s[1], s[2].split("/")[-1] or "（名称なし）", "・".join(used[k]) or "なし"))
    for w in warn:
        print("注意", w)
    if ng:
        print("NG", os.path.basename(a.pdf))
        for n in ng:
            print("  -", n)
        print("集計を作り直す（住戸リストと上げた計算書を確かめてから、集計プログラムでもう一度出す）。")
        return 1
    print("OK", os.path.basename(a.pdf), "（全住戸の計算書が1つずつ入っている）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
