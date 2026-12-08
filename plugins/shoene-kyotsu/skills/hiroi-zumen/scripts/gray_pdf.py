# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""PDF の色をグレースケールにする（線・文字・塗りの位置と形は変えない）。拾い図の下絵用（01 の【必須】グレースケール）。

グレースケール版は、PDF-XChange Editor の印刷で「色の上書き」＝グレースケールにして PDF に印刷して作るのが基本。
画面が使えないとき・印刷できないときは、この道具で作ってよい。使ったら .data/参照/取得記録.md に「gray_pdf.py で作った」と書く。

使い方：
  python -I gray_pdf.py <元.pdf> <.data/参照/<元の名前>_グレースケール.pdf>
やること：
  - 内容の流れ（頁・Form XObject）の色の命令を灰色に置き換える：rg/RG・k/K → g/G。
    cs/CS で DeviceRGB・DeviceCMYK・ICCBased(N=3/4)・CalRGB を選んでいたら DeviceGray に変え、続く sc/scn/SC/SCN の数を1つの灰色にする。
    Separation・DeviceN・Indexed・Pattern はそのまま（あとの色の点検で残りを見る）。
  - 画像（XObject）は灰色の画像に差し替える。インライン画像（BI…EI）は触らない。
  - 最後に hiroi_lib.color_pages で色の残る頁を出す（残っていれば PDF-XChange Editor の印刷で作り直す）。
  元の PDF は開くだけで書き換えない。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import os
import re
import sys

import pymupdf as fitz

TOK = re.compile(rb"""
  (?P<ws>\s+)|
  (?P<com>%[^\r\n]*)|
  (?P<str>\((?:\\.|[^\\()]|\((?:\\.|[^\\()])*\))*\))|
  (?P<hex><[0-9A-Fa-f\s]*>)|
  (?P<dict><<|>>)|
  (?P<arr>[\[\]])|
  (?P<name>/[^\s/\[\]()<>{}%]*)|
  (?P<num>[+-]?(?:\d+\.?\d*|\.\d+))|
  (?P<op>[A-Za-z'"*][A-Za-z0-9'"*]*)|
  (?P<other>.)
""", re.X | re.S)


def gray3(r, g, b):
    return 0.299 * r + 0.587 * g + 0.114 * b


def gray4(c, m, y, k):
    return max(0.0, 1.0 - min(1.0, 0.3 * c + 0.59 * m + 0.11 * y + k))


def fmt(v):
    s = ("%.4f" % v).rstrip("0").rstrip(".")
    return (s if s else "0").encode()


def cs_components(doc, resxref, name):
    """名前の色空間の成分数（3/4 なら灰色にする）。分からなければ None。"""
    n = name.decode()
    if n in ("/DeviceRGB", "/RGB", "/CalRGB"):
        return 3
    if n in ("/DeviceCMYK", "/CMYK"):
        return 4
    if n in ("/DeviceGray", "/G", "/Pattern"):
        return None
    if resxref is None:
        return None
    try:
        t, v = doc.xref_get_key(resxref, "Resources/ColorSpace" + n) if resxref else (None, None)
    except Exception:
        return None
    if not v or v == "null":
        return None
    s = v
    if t == "xref":
        s = doc.xref_object(int(v.split()[0]))
    if "/DeviceRGB" in s and "Indexed" not in s and "Separation" not in s:
        return 3
    if "/DeviceCMYK" in s and "Indexed" not in s and "Separation" not in s and "DeviceN" not in s:
        return 4
    if "/CalRGB" in s:
        return 3
    if "/ICCBased" in s and "Indexed" not in s:
        m = re.search(r"/ICCBased\s+(\d+)\s+0\s+R", s)
        if m:
            try:
                nn = doc.xref_get_key(int(m.group(1)), "N")[1]
                return int(nn) if nn in ("3", "4") else None
            except Exception:
                return None
    return None


def convert_stream(doc, data, resxref):
    out = []
    ops = []  # 直前の被演算子（トークン）
    fillcs = None
    strokecs = None
    i = 0
    n = len(data)
    while i < n:
        m = TOK.match(data, i)
        if not m:
            out.append(data[i:i + 1]); i += 1; continue
        kind = m.lastgroup
        tok = m.group(0)
        i = m.end()
        if kind in ("ws", "com"):
            ops.append(tok)
            continue
        if kind != "op":
            ops.append(tok)
            continue
        op = tok
        if op == b"BI":  # インライン画像はそのまま
            j = data.find(b"EI", i)
            while j != -1 and not (data[j - 1:j].isspace() and (j + 2 >= n or data[j + 2:j + 3].isspace())):
                j = data.find(b"EI", j + 2)
            j = n if j == -1 else j + 2
            out.extend(ops); ops = []
            out.append(op + data[i:j]); i = j
            continue
        nums = [t for t in ops if TOK.match(t).lastgroup == "num"]
        head = [t for t in ops]
        new = None
        if op in (b"rg", b"RG") and len(nums) >= 3:
            v = gray3(*map(float, nums[-3:]))
            new = b" " + fmt(v) + (b" g" if op == b"rg" else b" G")
        elif op in (b"k", b"K") and len(nums) >= 4:
            v = gray4(*map(float, nums[-4:]))
            new = b" " + fmt(v) + (b" g" if op == b"k" else b" G")
        elif op in (b"cs", b"CS"):
            names = [t for t in ops if t.startswith(b"/")]
            comp = cs_components(doc, resxref, names[-1]) if names else None
            if op == b"cs":
                fillcs = comp
            else:
                strokecs = comp
            if comp:
                new = b" /DeviceGray " + op
        elif op in (b"sc", b"scn", b"SC", b"SCN"):
            comp = fillcs if op in (b"sc", b"scn") else strokecs
            has_name = any(t.startswith(b"/") for t in ops)
            if comp and not has_name and len(nums) >= comp:
                vals = list(map(float, nums[-comp:]))
                v = gray3(*vals) if comp == 3 else gray4(*vals)
                new = b" " + fmt(v) + b" " + op
        if new is not None:
            # 被演算子の数値・名前を落として置き換える（空白は残す）
            keep = [t for t in head if TOK.match(t).lastgroup in ("ws",)]
            out.append(b"".join(keep[:1]) or b"\n")
            out.append(new.strip())
        else:
            out.extend(ops)
            out.append(op)
        ops = []
    out.extend(ops)
    return b"".join(out)


def main():
    src, dst = sys.argv[1], sys.argv[2]
    doc = fitz.open(src)
    done = set()
    # 頁の内容
    for page in doc:
        for x in page.get_contents():
            if x in done:
                continue
            done.add(x)
            doc.update_stream(x, convert_stream(doc, doc.xref_stream(x), page.xref))
    # Form XObject（自分の Resources を持つ）
    for x in range(1, doc.xref_length()):
        if x in done:
            continue
        try:
            if not doc.xref_is_stream(x):
                continue
            st = doc.xref_get_key(x, "Subtype")[1]
        except Exception:
            continue
        if st == "/Form":
            res = x if doc.xref_get_key(x, "Resources")[0] != "null" else None
            doc.update_stream(x, convert_stream(doc, doc.xref_stream(x), res))
            done.add(x)
    # 画像
    for page in doc:
        for img in page.get_images(full=True):
            xref = img[0]
            if xref in done:
                continue
            done.add(xref)
            try:
                pix = fitz.Pixmap(doc, xref)
                if pix.n - pix.alpha >= 3:
                    g = fitz.Pixmap(fitz.csGRAY, pix)
                    page.replace_image(xref, pixmap=g)
            except Exception as e:
                print("画像", xref, "そのまま：", e)
    doc.save(dst, garbage=3, deflate=True)
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    try:
        import hiroi_lib as hl
        cp = hl.color_pages(fitz.open(dst))
        print("色の残る頁：", cp if cp else "なし")
    except Exception as e:
        print("color_pages を呼べなかった：", e)


if __name__ == "__main__":
    main()
