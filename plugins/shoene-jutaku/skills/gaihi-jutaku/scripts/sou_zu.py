# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""部位の層の図（室外側から室内側へ層を重ねた断面の図）を PNG にする。外皮計算書の部位リストに入れる。

模様：断熱材は斜めの格子・金属の板は縦の線・空気層は白・そのほかは白地に小さな＋。層の厚さに合わせた高さ（薄い層も見える高さにする）。
右に 層No・厚さ を書く（材料の名前は隣の表）。PyMuPDF で描く（Pillow は使わない）。

  python -I sou_zu.py <出す.png> "材料,厚さmm" "材料,厚さmm" ...     （試しに1枚描く）
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（openpyxl・pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import re
import sys

sys.dont_write_bytecode = True
INS = re.compile(r"断熱|グラスウール|GW|ロックウール|ウレタン|フォーム|ポリスチレン|XPS|EPS|フェノール|セルロース|ビーズ|スタイロ|押出|発泡|ウール|ファイバー")
METAL = re.compile(r"鋼板|ガルバ|金属|鉄板|アルミ|ステンレス|鋼製|デッキプレート")
AIR = re.compile(r"空気層|通気層|中空層")
PX_W, PX_H = 150, 190       # Excel に貼る大きさ（px）


def kind(name):
    s = str(name or "")
    if AIR.search(s):
        return "空気"
    if INS.search(s):
        return "断熱"
    if METAL.search(s):
        return "金属"
    return "そのほか"


def _clip(p, q, r):
    """線分 p-q を長方形 r（x0, y0, x1, y1）で切る（Liang–Barsky）。外なら None"""
    x0, y0, x1, y1 = r
    dx, dy = q[0] - p[0], q[1] - p[1]
    t0, t1 = 0.0, 1.0
    for pp, qq in ((-dx, p[0] - x0), (dx, x1 - p[0]), (-dy, p[1] - y0), (dy, y1 - p[1])):
        if pp == 0:
            if qq < 0:
                return None
            continue
        t = qq / pp
        if pp < 0:
            t0 = max(t0, t)
        else:
            t1 = min(t1, t)
        if t0 > t1:
            return None
    return (p[0] + t0 * dx, p[1] + t0 * dy), (p[0] + t1 * dx, p[1] + t1 * dy)


def png(layers):
    """layers：[(材料, 厚さmm)]（室外側から）。PNG のバイト列。描けないときは None"""
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf
        except ImportError:
            return None
    lays = [(str(m or ""), float(d) if isinstance(d, (int, float)) or re.fullmatch(r"\d+(\.\d+)?", str(d or "")) else None)
            for m, d in layers if str(m or "").strip()]
    if not lays:
        return None
    W, H = PX_W * 0.75, PX_H * 0.75
    doc = pymupdf.open()
    pg = doc.new_page(width=W, height=H)
    pg.insert_text((3, 9), "室外側", fontname="japan", fontsize=6.5)
    pg.insert_text((3, H - 3), "室内側", fontname="japan", fontsize=6.5)
    x0, x1, y0, y1 = 4, W * 0.62, 13, H - 11
    ds = [d if d and d > 0 else 10.0 for _, d in lays]
    mn = 7.0
    tot = y1 - y0
    hs = [max(mn, tot * d / sum(ds)) for d in ds]
    over = sum(hs) - tot
    if over > 0:
        big = [i for i, h in enumerate(hs) if h > mn]
        room = sum(hs[i] - mn for i in big) or 1
        hs = [h - (h - mn) / room * over if i in big else h for i, h in enumerate(hs)]
    y = y0
    for i, ((m, d), h) in enumerate(zip(lays, hs), 1):
        r = (x0, y, x1, y + h)
        k = kind(m)
        sh = pg.new_shape()
        if k == "断熱":
            step = 6.0
            c = -h
            while c < (x1 - x0) + h:
                for p, q in (((x0 + c, y), (x0 + c + h, y + h)), ((x0 + c + h, y), (x0 + c, y + h))):
                    seg = _clip(p, q, r)
                    if seg:
                        sh.draw_line(*seg)
                c += step
        elif k == "金属":
            xx = x0 + 2
            while xx < x1:
                sh.draw_line((xx, y), (xx, y + h))
                xx += 2.5
        elif k == "そのほか":
            for yy in [y + h / 2] if h < 9 else [y + v for v in range(4, int(h), 6)]:
                xx = x0 + 3
                while xx < x1 - 1:
                    sh.draw_line((xx - 1.2, yy), (xx + 1.2, yy))
                    sh.draw_line((xx, yy - 1.2), (xx, yy + 1.2))
                    xx += 6
        sh.finish(color=(0.25, 0.25, 0.25), width=0.35)
        sh.draw_rect(pymupdf.Rect(*r))
        sh.finish(color=(0, 0, 0), width=0.6)
        sh.commit()
        dd = ("" if d is None else ("%g mm" % d))
        pg.insert_text((x1 + 4, y + h / 2 + 2.4), f"{i}   {dd}".strip(), fontname="helv", fontsize=6.5)
        y += h
    pix = pg.get_pixmap(dpi=192)
    return pix.tobytes("png")


def xl_image(data, anchor, w=PX_W):
    """openpyxl に貼る画像（Pillow なしで PNG のバイト列をそのまま）。w は貼る幅（px。高さは比を保つ）"""
    from openpyxl.drawing.image import Image

    class _Img(Image):
        def __init__(self, b):
            self.ref, self._b, self.format = None, b, "png"
            self.width, self.height = w, round(PX_H * w / PX_W)

        def _data(self):
            return self._b
    im = _Img(data)
    im.anchor = anchor
    return im


KX_W, KX_H = 96, 82         # 基礎のイメージ図（px）


def _grid(sh, r, step=4.0):
    # 断熱材の模様（斜めの格子）を長方形 r に描く
    x0, y0, x1, y1 = r
    h = y1 - y0
    c = -max(h, x1 - x0)
    while c < (x1 - x0) + h:
        for p, q in (((x0 + c, y0), (x0 + c + h, y1)), ((x0 + c + h, y0), (x0 + c, y1))):
            seg = _clip(p, q, r)
            if seg:
                sh.draw_line(*seg)
        c += step


def kiso_pos(text):
    """断熱の位置の書き方から 外側・内側・両側 を読む（読めなければ None）"""
    t = str(text or "")
    if "両" in t or ("外" in t and "内" in t):
        return "両側"
    if "外" in t:
        return "外側"
    if "内" in t:
        return "内側"
    return None


def kiso_png(pos=None):
    """基礎（土間床の外周部・基礎壁）のイメージ図。pos：外側・内側・両側・None（断熱の位置が分からない）"""
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf
        except ImportError:
            return None
    W, H = KX_W * 0.75, KX_H * 0.75
    doc = pymupdf.open()
    pg = doc.new_page(width=W, height=H)
    pg.insert_text((2, 7), "室外", fontname="japan", fontsize=5.5)
    pg.insert_text((W - 13, 7), "室内", fontname="japan", fontsize=5.5)
    gl = 20.0
    sh = pg.new_shape()
    sh.draw_line((0, gl), (22, gl))                         # 地盤面
    xx = 1.0
    while xx < 22:
        sh.draw_line((xx, gl), (xx - 2.5, gl + 2.5))
        xx += 3
    sh.finish(color=(0.25, 0.25, 0.25), width=0.35)
    sh.commit()
    pg.insert_text((2, gl - 2), "GL", fontname="helv", fontsize=5)
    wall = (24, 9, 31, 47)                                  # 立上り
    foot = (18, 47, 38, 53)                                 # 底盤
    slab = (31, 22, W - 2, 28)                              # 土間
    for r in (wall, foot, slab):
        sh = pg.new_shape()
        x0, y0, x1, y1 = r
        yy = y0 + 3
        while yy < y1 - 1:
            xx = x0 + 2.5
            while xx < x1 - 1:
                sh.draw_line((xx - 1, yy), (xx + 1, yy))
                sh.draw_line((xx, yy - 1), (xx, yy + 1))
                xx += 4.5
            yy += 4.5
        sh.finish(color=(0.25, 0.25, 0.25), width=0.3)
        sh.draw_rect(pymupdf.Rect(*r))
        sh.finish(color=(0, 0, 0), width=0.5)
        sh.commit()
    ins = []
    if pos in ("外側", "両側"):
        ins.append((20.5, 9, 24, 47))
    if pos in ("内側", "両側"):
        ins += [(31, 28, 34.5, 47), (34.5, 28, 54, 31.5)]
    for r in ins:
        sh = pg.new_shape()
        _grid(sh, r, 3.0)
        sh.finish(color=(0.25, 0.25, 0.25), width=0.3)
        sh.draw_rect(pymupdf.Rect(*r))
        sh.finish(color=(0, 0, 0), width=0.5)
        sh.commit()
    pg.insert_text((2, H - 2), "断熱：" + (pos or "図面で確かめる"), fontname="japan", fontsize=5)
    return pg.get_pixmap(dpi=192).tobytes("png")


def xl_kiso(data, anchor, w=KX_W):
    im = xl_image(data, anchor, w)
    im.height = round(KX_H * w / KX_W)
    return im


if __name__ == "__main__":
    out = sys.argv[1]
    ls = [tuple(a.split(",")) for a in sys.argv[2:]]
    b = png(ls)
    open(out, "wb").write(b)
    print("作った：" + out)
