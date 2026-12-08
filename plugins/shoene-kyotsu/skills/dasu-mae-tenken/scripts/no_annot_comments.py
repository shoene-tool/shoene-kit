# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""PDF の注釈から「コメント」の機能を外す・残っていないか確かめる。
審査機関が PDF を開いたとき、注釈の作者やコメントの文（作った人・AI の名前・作業のメモ）が見えないようにする。

作者（title）は、事務所で決めた短い名前（環境変数 HIROI_AUTHOR。拾い図と同じ）にそろえる。決めていなければ空にする。
外すもの：決めた作者以外の作者・コメントの文（content。ただしテキストボックス FreeText は図面に見える文字そのものなので残す）・ポップアップ。
線・枠・塗り・テキストボックスの見た目は変えない。

使い方:
  python -I no_annot_comments.py check <PDF> [<PDF> ...]   … 残っていれば一覧を出して止める（終了コード 1）
  python -I no_annot_comments.py fix   <PDF> [<PDF> ...]   … その PDF の中で外して上書き保存（見た目は同じ。元を残したいときは先に写す）
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import os
import sys

import pymupdf

AUTHOR = os.environ.get("HIROI_AUTHOR", "")   # 注釈の作者（拾い図と同じ名前）


def problems(doc):
    out = []
    for pno, page in enumerate(doc):
        for a in page.annots() or []:
            i = a.info
            kind = a.type[1]
            if (i.get("title") or "") != AUTHOR:
                out.append((pno + 1, kind, "作者：" + (i.get("title") or "（空）")))
            if i.get("content") and kind != "FreeText":
                out.append((pno + 1, kind, "コメント：" + i["content"][:30]))
            if a.has_popup:
                out.append((pno + 1, kind, "ポップアップ"))
        for x in page.annot_xrefs():
            if x[1] == pymupdf.PDF_ANNOT_POPUP:
                out.append((pno + 1, "Popup", "ポップアップ"))
    return out


def fix(path):
    doc = pymupdf.open(path)
    n = 0
    for page in doc:
        for x in [x for x in page.annot_xrefs() if x[1] == pymupdf.PDF_ANNOT_POPUP]:
            page.delete_annot(page.load_annot(x[0]))
            n += 1
        for a in page.annots() or []:
            i = a.info
            kind = a.type[1]
            if a.has_popup:
                doc.xref_set_key(a.xref, "Popup", "null")
            if (i.get("title") or "") != AUTHOR or (i.get("content") and kind != "FreeText"):
                doc.xref_set_key(a.xref, "T", "(" + AUTHOR + ")")  # 作者は決めた名前
                if kind != "FreeText":
                    doc.xref_set_key(a.xref, "Contents", "null")  # コメントの文（テキストボックスの文字は残す）
                n += 1
    tmp = path + ".tmp.pdf"
    doc.save(tmp, garbage=1, deflate=True)
    doc.close()
    os.replace(tmp, path)
    return n


def main():
    if len(sys.argv) < 3 or sys.argv[1] not in ("check", "fix"):
        sys.exit(__doc__)
    mode, paths = sys.argv[1], sys.argv[2:]
    bad = 0
    for p in paths:
        if mode == "fix":
            print("外した", fix(p), p)
        d = pymupdf.open(p)
        pr = problems(d)
        d.close()
        if pr:
            bad += 1
            print("残っている", p, len(pr), pr[:5])
    if bad:
        sys.exit(f"止めた：作者が決めた名前でない・コメント・ポップアップが残っている注釈のある PDF が {bad} 個ある")
    print("OK：注釈の作者は全部決めた名前、コメント・ポップアップは無い")


if __name__ == "__main__":
    main()
