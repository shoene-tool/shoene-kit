# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""設計図書根拠資料（【AI出力】02_設計図書 の PDF）の頁が図番の順か確かめる。順でなければ止める（終了コード 1）。

使い方:
  python -I check_zuban_order.py <設計図書根拠資料の PDF> [ほかの PDF ...]
    … 一式と、分けたもの（意匠図だけの PDF など）のどちらにも使える。頁ごとに見つけた図番を表示する。

決まり:
  - 同じ記号（A・M・E・S など）の図番は、番号の小さい順に並ぶ（同じ番号が続くのはよい）。
  - 同じ記号の頁は続けて置く（A の途中に M が入って、また A に戻るのはだめ）。
  - 図番の見つからない頁（表紙・換気計算表・カタログなど）は数えない。メーカーの図面（見積図・承認図・納入仕様書）も数えない。
図番の見つけ方：頁の文字から「A-2」「Ｅ - 1」のような形を探し、右下の表題欄（右から 30%・下から 30%）にあるものを先に、
  無ければ頁の端（外側 15%）にあるものを図番とする。2つ以上あれば文字の大きいほう→右下に近いほう。
  右下に無く、端に図番の形が2つ以上ある頁（図面リストなど）は「図番なし」とする。
頁の番号は PDF の1枚目からの番号（表紙も数える）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import re
import sys
import unicodedata

import pymupdf as fitz

PAT = re.compile(r"(?<![A-Za-z0-9])([A-Z]{1,2})\s*[-‐‑–—―ｰ－]\s*(\d{1,3})(?![0-9])")
EDGE = 0.15
MAKER_WORDS = ("見積図", "承認図", "納入仕様書")


def zuban(page):
    """頁の図番 ('A', 2) か None"""
    if any(w in re.sub(r"\s+", "", unicodedata.normalize("NFKC", page.get_text())) for w in MAKER_WORDS):
        return None
    W, H = page.rect.width, page.rect.height
    cands = []
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            s = unicodedata.normalize("NFKC", "".join(sp["text"] for sp in l["spans"]))
            size = max((sp["size"] for sp in l["spans"]), default=0)
            for m in PAT.finditer(s):
                x0, y0, x1, y1 = fitz.Rect(l["bbox"]) * page.rotation_matrix
                x0, x1 = sorted((x0, x1))
                y0, y1 = sorted((y0, y1))
                corner = x1 >= W * 0.7 and y1 >= H * 0.7
                near_edge = x1 >= W * (1 - EDGE) or x0 <= W * EDGE or y1 >= H * (1 - EDGE) or y0 <= H * EDGE
                if corner or near_edge:
                    cands.append((not corner, -round(size, 1), -(x1 / W + y1 / H), m.group(1), int(m.group(2))))
    if not cands:
        return None
    cands.sort()
    if cands[0][0] and len(set(c[3:] for c in cands)) > 1:
        return None
    return cands[0][3], cands[0][4]


def check(path):
    doc = fitz.open(path)
    seq = []
    for i, page in enumerate(doc):
        z = zuban(page)
        print("  %d頁" % (i + 1), "%s-%d" % z if z else "図番なし")
        if z:
            seq.append((i + 1, z))
    bad, last, closed, prev = [], {}, set(), None
    for pg, (sym, no) in seq:
        if sym != prev:
            if prev is not None:
                closed.add(prev)
            if sym in closed:
                bad.append("%d頁 %s-%d：%s の頁が離れている（%s は続けて置く）" % (pg, sym, no, sym, sym))
            prev = sym
        if sym in last and no < last[sym][1]:
            bad.append("%d頁 %s-%d が %d頁 %s-%d のあと（図番の順でない）" % (pg, sym, no, last[sym][0], sym, last[sym][1]))
        last[sym] = (pg, no)
    return bad


def main(paths):
    if not paths:
        sys.exit(__doc__)
    allbad = []
    for p in paths:
        print(p)
        for b in check(p):
            print("  順でない：", b)
            allbad.append((p, b))
    if allbad:
        sys.exit("止めた：図番の順でない頁が %d か所ある（図番の順に並べ直し、根拠対応表の頁も直す）" % len(allbad))
    print("OK：図番の順に並んでいる")


if __name__ == "__main__":
    main(sys.argv[1:])
