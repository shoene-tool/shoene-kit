# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""届いた資料が読めるかを、作業を始める前に確かめる（読むだけ）。

使い方:
  python -I yomeru_check.py <元資料のフォルダかファイル>...

  NG   壊れたファイル（開けない PDF・Excel・Word）
  NG   パスワードがかかっている
  注意 文字の無い PDF の頁（画像だけ。寸法・記号を文字で探せないので、目で読むか、設計者に CAD・文字のある PDF をお願いする）
  注意 古い形式（.xls・.doc・.jww）。そのままでは読めない道具がある
  注意 0 バイト・とても小さいファイル
読めない資料は、作業の途中で気づくと手戻りが大きいので、最初にまとめて設計者にお願いする（足りない資料の一覧に入れる）。
"""
import os
import site as _site
import sys
import zipfile

sys.dont_write_bytecode = True
if _site.getusersitepackages() not in sys.path:
    sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように

OLD = (".xls", ".doc", ".jww", ".jwc", ".dwg")
PICT = (".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".heic")


def pdf_check(p):
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            fitz = None
    if fitz:
        try:
            doc = fitz.open(p)
        except Exception as e:
            return "NG", f"開けない PDF（{str(e)[:40]}）"
        if doc.needs_pass:
            return "NG", "パスワードがかかっている"
        empty = [i + 1 for i, pg in enumerate(doc) if len(pg.get_text().strip()) < 5]
        n = doc.page_count
        doc.close()
    else:
        try:
            from pypdf import PdfReader
        except ImportError:
            return "注意", "PDF を読む部品（pymupdf か pypdf）が無いので中を見ていない"
        try:
            r = PdfReader(p)
            if r.is_encrypted:
                return "NG", "パスワードがかかっている"
            empty = [i + 1 for i, pg in enumerate(r.pages) if len((pg.extract_text() or "").strip()) < 5]
            n = len(r.pages)
        except Exception as e:
            return "NG", f"開けない PDF（{str(e)[:40]}）"
    if n == 0:
        return "NG", "頁が無い"
    if empty:
        s = "全部の頁" if len(empty) == n else "頁 " + ",".join(map(str, empty[:10])) + ("…" if len(empty) > 10 else "")
        return "注意", f"文字の無い頁（画像だけ）：{s}"
    return "OK", f"{n} 頁"


def zip_check(p):
    try:
        with zipfile.ZipFile(p) as z:
            bad = z.testzip()
            names = z.namelist()
        if bad:
            return "NG", f"壊れている（{bad}）"
        if any(n.endswith("EncryptionInfo") for n in names):
            return "NG", "パスワードがかかっている"
        return "OK", ""
    except zipfile.BadZipFile:
        with open(p, "rb") as f:
            head = f.read(8)
        if head.startswith(b"\xd0\xcf\x11\xe0"):
            return "NG", "パスワードがかかっている（暗号化された Office のファイル）"
        return "NG", "壊れている（開けない）"


def check(p):
    ext = os.path.splitext(p)[1].lower()
    size = os.path.getsize(p)
    if size == 0:
        return "NG", "0 バイト（中身が無い）"
    if ext == ".pdf":
        return pdf_check(p)
    if ext in (".xlsx", ".docx", ".xlsm"):
        return zip_check(p)
    if ext in OLD:
        return "注意", "古い形式（xlsx・docx・pdf・dxf にしてもらうと読みやすい）"
    if ext in PICT:
        return "注意", "写真・画像（寸法を文字で探せない。目で読む）"
    if size < 200 and ext not in (".md", ".txt", ".csv", ".json"):
        return "注意", "とても小さいファイル"
    return "OK", ""


def main(argv=None):
    paths = list(argv if argv is not None else sys.argv[1:])
    if not paths:
        print(__doc__)
        return 2
    files = []
    for p in paths:
        if os.path.isfile(p):
            files.append(p)
        else:
            for dp, dn, fn in os.walk(p):
                dn[:] = [d for d in dn if not d.startswith(".")]
                files += [os.path.join(dp, f) for f in sorted(fn) if not f.startswith("~$")]
    ng = warn = 0
    for f in files:
        k, msg = check(f)
        if k != "OK":
            print(f"{k} {os.path.basename(f)}：{msg}")
        ng += k == "NG"
        warn += k == "注意"
    print(f"読めるかの点検：{len(files)} ファイル・NG {ng}・注意 {warn}")
    if ng or warn:
        print("→ 読めない資料は、足りない資料の一覧（ashiri_shiryou.py）に入れて、設計者にまとめてお願いする。")
    return 1 if ng else 0


if __name__ == "__main__":
    sys.exit(main())
