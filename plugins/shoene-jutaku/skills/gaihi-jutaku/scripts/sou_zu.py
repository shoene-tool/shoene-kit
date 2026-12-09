# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""部位の参考図（室外側から室内側へ層を重ねた図）を PNG にする。外皮計算書の部位リストに入れる。

模様：断熱材は斜めの格子・金属の板は層に直角の線・空気層は白・そのほかは白地に小さな＋。壁は層を左（室外側）から右へ縦に並べ、屋根・天井・床は上から下へ重ねる（部位の向き）。層の厚さに合わせた高さ（薄い層も見える高さにする）。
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
PX_W, PX_H = 150, 190       # 描く大きさの比（px）
ZU_W, ZU_H = 79, 100        # 部位リスト（木造）に貼る参考図の大きさ（px。層の表の最初の行から下へ7行の中に収まる）
ZU_RC = 81                  # RC造・鉄骨造の頁は表が広く縮んで印刷されるので、少し大きく貼って PDF で木造と同じ大きさにする
ZU_KISO = 77                # 基礎の頁も同じ（PDF で同じ幅）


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


def _sizes(ds, tot, mn=7.0):
    # 層の厚さに合わせた大きさ（薄い層も mn は取る）。合計は tot
    hs = [max(mn, tot * d / sum(ds)) for d in ds]
    over = sum(hs) - tot
    if over > 0:
        big = [i for i, h in enumerate(hs) if h > mn]
        room = sum(hs[i] - mn for i in big) or 1
        hs = [h - (h - mn) / room * over if i in big else h for i, h in enumerate(hs)]
    return hs


def _pattern(sh, r, k, strip):
    """長方形 r に層の模様。strip：壁（層が縦に並ぶ）なら True（金属の線は層に直角）"""
    x0, y0, x1, y1 = r
    w, h = x1 - x0, y1 - y0
    if k == "断熱":
        step = 6.0
        c = -max(w, h)
        while c < w + h:
            for p, q in (((x0 + c, y0), (x0 + c + h, y1)), ((x0 + c + h, y0), (x0 + c, y1))):
                seg = _clip(p, q, r)
                if seg:
                    sh.draw_line(*seg)
            c += step
    elif k == "金属":
        if strip:
            yy = y0 + 2
            while yy < y1:
                sh.draw_line((x0, yy), (x1, yy))
                yy += 2.5
        else:
            xx = x0 + 2
            while xx < x1:
                sh.draw_line((xx, y0), (xx, y1))
                xx += 2.5
    elif k == "そのほか":
        ys = [y0 + h / 2] if h < 9 else [y0 + v for v in range(4, int(h), 6)]
        xs = [x0 + w / 2] if w < 9 else [x0 + v for v in range(3, int(w), 6)]
        for yy in ys:
            for xx in xs:
                if xx < x1 - 1:
                    sh.draw_line((xx - 1.2, yy), (xx + 1.2, yy))
                    sh.draw_line((xx, yy - 1.2), (xx, yy + 1.2))


def png(layers, wall=False, floor=False):
    """layers：[(材料, 厚さmm)]（室外側から）。wall：壁なら層を左（室外側）から右へ縦に並べる。
    屋根・天井は上（室外側＝屋外・小屋裏）から下（室内側）へ、床（floor）は上が室内側・下が室外側（床下）に重ねる。
    PNG のバイト列。描けないときは None"""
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
    ds = [d if d and d > 0 else 10.0 for _, d in lays]
    if wall:
        pg.insert_text((3, 8), "室外側", fontname="japan", fontsize=6)
        pg.insert_text((W - 21, 8), "室内側", fontname="japan", fontsize=6)
        x0, x1, y0, y1 = 4, W - 4, 18, 88
        ws = _sizes(ds, x1 - x0, 6.0)
        x = x0
        for i, ((m, d), w) in enumerate(zip(lays, ws), 1):
            r = (x, y0, x + w, y1)
            sh = pg.new_shape()
            _pattern(sh, r, kind(m), True)
            sh.finish(color=(0.25, 0.25, 0.25), width=0.35)
            sh.draw_rect(pymupdf.Rect(*r))
            sh.finish(color=(0, 0, 0), width=0.6)
            sh.commit()
            pg.insert_text((x + w / 2 - 1.8, y0 - 2.5), str(i), fontname="helv", fontsize=5.5)
            x += w
        for i, (m, d) in enumerate(lays):            # 層No と厚さの一覧（5 つずつ 2 列）
            col, row = divmod(i, 5)
            dd = "" if d is None else "%g mm" % d
            pg.insert_text((4 + col * 54, 98 + row * 8), f"{i + 1}   {dd}".strip(), fontname="helv", fontsize=6)
    else:
        pg.insert_text((3, 9), "室内側" if floor else "室外側", fontname="japan", fontsize=6.5)
        pg.insert_text((3, H - 3), "室外側（床下）" if floor else "室内側", fontname="japan", fontsize=6.5)
        x0, x1, y0, y1 = 4, W * 0.62, 13, H - 11
        hs = _sizes(ds, y1 - y0)
        y = y0
        order = list(enumerate(zip(lays, hs), 1))
        for i, ((m, d), h) in (order[::-1] if floor else order):
            r = (x0, y, x1, y + h)
            sh = pg.new_shape()
            _pattern(sh, r, kind(m), False)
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


KX_W, KX_H = 96, 82         # 基礎の参考図（px）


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
    """基礎（土間床の外周部・基礎壁）の参考図。pos：外側・内側・両側・None（断熱の位置が分からない）"""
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
    # 断熱材は基礎壁の室外側・室内側・両側に、地盤面に垂直で、底盤上端から基礎天端まで連続（告示266号 1(2)イ 注5）
    slab = (34.5 if pos in ("内側", "両側") else 31, 22, W - 2, 28)   # 土間（室内側の断熱材があれば、その内側から）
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
        ins.append((31, 9, 34.5, 47))
    for r in ins:
        sh = pg.new_shape()
        _grid(sh, r, 3.0)
        sh.finish(color=(0.25, 0.25, 0.25), width=0.3)
        sh.draw_rect(pymupdf.Rect(*r))
        sh.finish(color=(0, 0, 0), width=0.5)
        sh.commit()
    pg.insert_text((2, H - 2), "断熱：" + (pos or "図面で確かめる"), fontname="japan", fontsize=5)
    return pg.get_pixmap(dpi=192).tobytes("png")


def xl_fixed(data, ws, col, row, w, h, top=3):
    """参考図を決まった大きさ（w×h px）で、col 列の row 行の上から top px・列の真ん中に貼る（欄の枠からはみ出さない）"""
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils import column_index_from_string
    from openpyxl.utils.units import pixels_to_EMU
    cw = ws.column_dimensions[col].width or 8.43
    left = max(0, int((cw * 7 + 5 - w) / 2))
    im = xl_image(data, f"{col}{row}", w)
    im.width, im.height = w, h
    im.anchor = OneCellAnchor(_from=AnchorMarker(col=column_index_from_string(col) - 1, colOff=pixels_to_EMU(left), row=row - 1, rowOff=pixels_to_EMU(top)),
                              ext=XDRPositiveSize2D(pixels_to_EMU(w), pixels_to_EMU(h)))
    ws.add_image(im)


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
