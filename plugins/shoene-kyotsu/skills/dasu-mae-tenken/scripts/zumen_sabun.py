# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""図面の新しい版と前の版の違いを出す（読むだけ。出力は新しい PDF）。

使い方:
  python -I zumen_sabun.py <前の版.pdf> <新しい版.pdf> <出力.pdf> [--dpi 72] [--頁 1-3]

- 頁ごとに絵として比べ、変わったところを新しい版の上に赤い枠で囲んだ PDF を作る（元の PDF は書きかえない）。
- 文字（寸法・記号・室名）の違いも、頁ごとに「消えた」「増えた」で一覧にする（寸法が変わったかがすぐわかる）。
- 頁の数が違うときは、少ないほうの頁数まで比べ、残りの頁は「増えた頁・消えた頁」と出す。
必要な部品：pymupdf（無ければ止まる）。違いが見つかったら、その段の作り直し（saisaku_check.py）と、聞いたことの記録をする。
"""
import argparse
import os
import site as _site
import sys

sys.dont_write_bytecode = True
if _site.getusersitepackages() not in sys.path:
    sys.path.append(_site.getusersitepackages())

CELL = 12   # 比べるます目の大きさ（画素）


def page_range(s, n):
    if not s:
        return list(range(n))
    a, _, b = s.partition("-")
    return list(range(int(a) - 1, min(int(b or a), n)))


def diff_cells(pa, pb):
    """2つの絵（同じ大きさにそろえたもの）の、違うます目の [(x0,y0,x1,y1)]（画素）。"""
    w, h, n = min(pa.width, pb.width), min(pa.height, pb.height), pa.n
    sa, sb = pa.samples, pb.samples
    cells = []
    for cy in range(0, h, CELL):
        for cx in range(0, w, CELL):
            hit = False
            for y in range(cy, min(cy + CELL, h), 2):
                ia = (y * pa.width + cx) * n
                ib = (y * pb.width + cx) * n
                ln = (min(cx + CELL, w) - cx) * n
                ra, rb = sa[ia:ia + ln], sb[ib:ib + ln]
                if ra != rb and sum(abs(x - y2) for x, y2 in zip(ra, rb)) > 60 * n:
                    hit = True
                    break
            if hit:
                cells.append([cx, cy, min(cx + CELL, w), min(cy + CELL, h)])
    return merge(cells)


def merge(boxes):
    """となりあう・重なる枠を1つにまとめる。"""
    boxes = [b[:] for b in boxes]
    changed = True
    while changed:
        changed = False
        out = []
        while boxes:
            b = boxes.pop()
            i = 0
            while i < len(boxes):
                c = boxes[i]
                if b[0] <= c[2] + CELL and c[0] <= b[2] + CELL and b[1] <= c[3] + CELL and c[1] <= b[3] + CELL:
                    b = [min(b[0], c[0]), min(b[1], c[1]), max(b[2], c[2]), max(b[3], c[3])]
                    boxes.pop(i)
                    changed = True
                else:
                    i += 1
            out.append(b)
        boxes = out
    return boxes


def words(page):
    return [w[4] for w in page.get_text("words")]


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("old")
    ap.add_argument("new")
    ap.add_argument("out")
    ap.add_argument("--dpi", type=int, default=72)
    ap.add_argument("--頁", dest="pages", default="")
    a = ap.parse_args(argv)
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            print("NG pymupdf が入っていません（導入確認で入れる）")
            return 2
    if os.path.abspath(a.out) in (os.path.abspath(a.old), os.path.abspath(a.new)):
        print("NG 出力は元の PDF と別の名前にする")
        return 2
    da, db = fitz.open(a.old), fitz.open(a.new)
    n = min(da.page_count, db.page_count)
    out = fitz.open()
    out.insert_pdf(db)
    total = 0
    zoom = a.dpi / 72
    for i in page_range(a.pages, n):
        ma = fitz.Matrix(zoom * db[i].rect.width / max(da[i].rect.width, 1), zoom * db[i].rect.height / max(da[i].rect.height, 1))
        pa = da[i].get_pixmap(matrix=ma, colorspace=fitz.csGRAY, alpha=False)
        pb = db[i].get_pixmap(matrix=fitz.Matrix(zoom, zoom), colorspace=fitz.csGRAY, alpha=False)
        boxes = diff_cells(pa, pb)
        pg = out[i]
        for b in boxes:
            r = fitz.Rect(b[0] / zoom - 2, b[1] / zoom - 2, b[2] / zoom + 2, b[3] / zoom + 2)
            an = pg.add_rect_annot(r)
            an.set_colors(stroke=(1, 0, 0))
            an.set_border(width=1.2)
            an.set_info(title="図面の違い", content="前の版から変わったところ")
            an.update()
        wa, wb = words(da[i]), words(db[i])
        gone = sorted(set(wa) - set(wb))
        added = sorted(set(wb) - set(wa))
        total += len(boxes)
        print(f"頁{i + 1}：変わったところ {len(boxes)} か所" + (f"／消えた文字 {gone[:12]}" if gone else "") + (f"／増えた文字 {added[:12]}" if added else ""))
    if da.page_count != db.page_count:
        print(f"注意 頁の数が違う（前 {da.page_count}・新 {db.page_count}）。{n + 1} 頁より後は比べていない")
    out.save(a.out)
    print(f"図面の違い：{total} か所 → {a.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
