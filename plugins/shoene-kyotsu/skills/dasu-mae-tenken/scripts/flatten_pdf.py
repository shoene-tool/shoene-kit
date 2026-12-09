# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""納品で送る PDF の注釈をすべて焼き込んで（ページの絵にして）、注釈の無い PDF にする。
注釈が多い PDF は、審査機関の画面で正しく表示されないことがある。出す資料は、注釈を絵に焼き込んだ PDF にする。

使い方:
  python -I flatten_pdf.py <元.pdf> <出力.pdf>
  python -I flatten_pdf.py --check <確かめる.pdf> [...]   （注釈と回転の印が残っていないかだけ見る）

- 元の PDF は書き換えない（出力は別の名前か別の場所。元と同じパスを渡したら止める）。
- 焼き込み後に確かめる：注釈・フォームが 0 件、頁数が元と同じ、各頁の文字が元より減っていない。合わなければ止める（終了コード 1）。
- 頁の回転の印（/Rotate）も外す（中身を回して、印を 0 にする）。印を見ない画面・道具では、印のある頁が横倒しに出るため。
  注釈を焼き込んだあとに外すので、注釈の位置・形・重ね方はずれない。外したあと、各頁の見た目（注釈を入れた元の絵）と
  出力の絵を比べ、向き・大きさ・絵が違えば止める。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import os
import sys

import pymupdf as fitz


def count_annots(doc):
    n = 0
    for page in doc:
        n += len(list(page.annots() or []))
        n += len(list(page.widgets() or []))
    return n


def rotated_pages(doc):
    """回転の印（/Rotate）が 0 でない頁（1 始まり）。"""
    return [pg.number + 1 for pg in doc if pg.rotation % 360]


def look(page, dpi=36):
    """頁の見た目（表示の向き・注釈を入れた絵）を灰色の小さな絵にする。"""
    pix = page.get_pixmap(dpi=dpi, annots=True, colorspace=fitz.csGRAY)
    return pix.width, pix.height, pix.samples


def look_diff(a, b):
    """2つの絵の違い（画素の差の平均・0〜255）。大きさが違えば 999。"""
    if a[:2] != b[:2]:
        return 999.0
    return sum(abs(x - y) for x, y in zip(a[2], b[2])) / max(1, len(a[2]))


def check(paths):
    bad = 0
    for p in paths:
        with fitz.open(p) as d:
            n = count_annots(d)
            rot = rotated_pages(d)
        print(("OK  " if n == 0 and not rot else "残り ") + f"注釈 {n} 件・回転の印 {len(rot)} 頁{' ' + str(rot[:10]) if rot else ''}  {p}")
        bad += n > 0 or bool(rot)
    if bad:
        sys.exit(f"止めた：注釈か回転の印が残っている PDF が {bad} 個ある（flatten_pdf.py で焼き込む）")


def flatten(src, out):
    if os.path.abspath(src) == os.path.abspath(out):
        sys.exit("止めた：元と出力が同じパス。元は書き換えない")
    with fitz.open(src) as d0:
        pages0 = d0.page_count
        text0 = [len(pg.get_text("text").strip()) for pg in d0]
        ann0 = count_annots(d0)
        rot0 = rotated_pages(d0)
        look0 = [look(pg) for pg in d0]
    doc = fitz.open(src)
    doc.bake(annots=True, widgets=True)
    for pg in doc:                      # 焼き込んだあとに回転の印を外す（中身を回して印を 0 に）
        if pg.rotation % 360:
            pg.remove_rotation()
    tmp = out + ".tmp.pdf"
    doc.save(tmp, garbage=3, deflate=True)
    doc.close()
    with fitz.open(tmp) as d1:
        n = count_annots(d1)
        pages1 = d1.page_count
        text1 = [len(pg.get_text("text").strip()) for pg in d1]
        rot1 = rotated_pages(d1)
        look1 = [look(pg) for pg in d1]
    problems = []
    if rot1:
        problems.append(f"回転の印が残った頁: {rot1[:10]}")
    moved = [i + 1 for i, (a, b) in enumerate(zip(look0, look1)) if look_diff(a, b) > 3.0]
    if moved:
        problems.append(f"見た目が元と違う頁（向き・大きさ・絵）: {moved[:10]}")
    if n:
        problems.append(f"注釈が {n} 件残った")
    if pages1 != pages0:
        problems.append(f"頁数が変わった（元 {pages0}／出力 {pages1}）")
    less = [i + 1 for i, (a, b) in enumerate(zip(text0, text1)) if b < a]
    if less:
        problems.append(f"文字が減った頁: {less[:10]}")
    if problems:
        os.remove(tmp)
        sys.exit("止めた：" + "／".join(problems))
    os.replace(tmp, out)
    print(f"OK：注釈 {ann0} 件を焼き込んだ（頁 {pages1}）" + (f"・回転の印を {len(rot0)} 頁で外した（見た目は元と同じ）" if rot0 else "") + f" → {out}")


if __name__ == "__main__":
    a = sys.argv[1:]
    if a and a[0] == "--check":
        check(a[1:])
    elif len(a) == 2:
        flatten(a[0], a[1])
    else:
        sys.exit(__doc__)
