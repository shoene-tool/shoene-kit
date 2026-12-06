# -*- coding: utf-8 -*-
r"""拾い図を PDF-XChange と同じ形式の注釈で描くための共通部品（hiroi_lib）。

案件のデータは一切含まない。案件ごとの寸法・高さ・開口部は、案件フォルダの
.data/拾い図作業/make_hiroi.py（make_hiroi_template.py を写して作る）に書く。

決まり（references/01_拾い図の作り方.md 3.3〜3.4）：
- 元図面の頁の中身は書き換えない。線・塗り・文字はすべて注釈で描く。
- 文字は游ゴシック Medium（題名も太字にしない）、8pt 以上。題名は図面枠の内側の空いている所に自動で置く。テキストボックスは ふち 0.5pt・黒字・白背景。
- 図面の中の拾い寸法・凡例の文字は ふち無し・白背景・線と同じ色（keep_color=True, border=False）。
- 外壁はポリライン 2.5pt、床・屋根は塗り＋同じ色の線の範囲、求積で使った数値は乗算の赤枠。

游ゴシックの場所は既定で C:\Windows\Fonts。違う場所なら環境変数 HIROI_FONT_DIR で指定する。
"""
import math
import os

import pymupdf as fitz

RED, BLUE, MAG, GRN, ORG, BLK = (1, 0, 0), (0, 0, 1), (1, 0, 1), (0, 0.6, 0), (1, 0.5, 0), (0, 0, 0)
GRY = (0.45, 0.45, 0.45)
WHITE = (1, 1, 1)
# 文字はすべて游ゴシック。これまでの拾い図（PDF-XChange）と同じ「游ゴシック Medium」。
FONTDIR = os.environ.get("HIROI_FONT_DIR", r"C:\Windows\Fonts")
FONTFILE = {"M": os.path.join(FONTDIR, "YuGothM.ttc"), "B": os.path.join(FONTDIR, "YuGothB.ttc")}
FONT = {k: fitz.Font(fontfile=v) for k, v in FONTFILE.items()}
DS_NAME = {"M": "游ゴシック Medium", "B": "游ゴシック Bold"}
MINSIZE = 8          # 文字はできるだけ 8pt 以上
PAD = 2.5
LH = 1.3             # 行の高さ（文字の大きさの倍）


def tw(s, size, bold=False):
    return FONT["B" if bold else "M"].text_length(s, fontsize=size)


def wrap(s, size, width, bold=False):
    out = []
    for para in s.split("\n"):
        line = ""
        for ch in para:
            if line and tw(line + ch, size, bold) > width:
                out.append(line)
                line = ch
            else:
                line += ch
        out.append(line)
    return out


_TMP = {}


def _tmp_page(doc):
    """外観（AP）を作るための作業用の頁（保存の前に消す）。游ゴシック Medium をここに一度だけ入れる。
    Bold は使うときだけ入れる（使わない游ゴシックが残ると縮小できずに PDF が大きくなる）。"""
    if "p" not in _TMP:
        p = doc.new_page(width=2000, height=2000)
        p.insert_font(fontname="YuGM", fontfile=FONTFILE["M"])
        _TMP["p"] = p
        _TMP["B"] = False
    return _TMP["p"]


def drop_tmp_page(doc):
    if "p" in _TMP:
        p = _TMP.pop("p")
        _TMP["B"] = False
        _TMP["yu"] = [x[0] for x in p.get_fonts()]   # 游ゴシックのフォントの番号（縮小に使う）
        doc.delete_page(p.number)


def _reach(doc, x, seen):
    """フォントの辞書からたどれる番号（子のフォント・説明・本体・ToUnicode）"""
    if x in seen:
        return
    seen.add(x)
    for k in ("DescendantFonts", "FontDescriptor", "FontFile2", "FontFile3", "FontFile", "ToUnicode", "W", "CIDSystemInfo"):
        t, v = doc.xref_get_key(x, k)
        for tok in v.replace("[", " ").replace("]", " ").split():
            pass
        if t in ("xref", "array"):
            parts = v.strip("[]").split()
            for i in range(len(parts) - 2):
                if parts[i + 1] == "0" and parts[i + 2] == "R" and parts[i].isdigit():
                    _reach(doc, int(parts[i]), seen)
            if t == "xref":
                _reach(doc, int(v.split()[0]), seen)


def subset_yu_only(doc):
    """游ゴシックだけ小さくする（元図面のフォントは1バイトも変えない：変わったら元に戻す）。"""
    yu = set()
    for x in _TMP.get("yu", []):
        _reach(doc, x, yu)
    snap = {}
    for x in range(1, doc.xref_length()):
        if x in yu:
            continue
        try:
            obj = doc.xref_object(x, compressed=False)
        except Exception:
            continue
        st = doc.xref_stream(x) if doc.xref_is_stream(x) else None
        snap[x] = (obj, st)
    doc.subset_fonts()
    back = 0
    for x, (obj, st) in snap.items():
        try:
            o2 = doc.xref_object(x, compressed=False)
        except Exception:
            o2 = None
        s2 = doc.xref_stream(x) if (o2 is not None and doc.xref_is_stream(x)) else None
        if o2 != obj or s2 != st:
            doc.update_object(x, obj)
            if st is not None:
                doc.update_stream(x, st)
            back += 1
    return back


class Pg:
    """注釈だけで描く（頁の中身＝元図面は書き換えない）。座標は表示の向き（回転後）で渡す。"""

    def __init__(self, page):
        self.p = page
        self.D = page.derotation_matrix
        self.doc = page.parent

    def poly(self, pts, color, w=2.5, closed=False, dashes=None, fill=None, subject=None, opacity=None):
        q = [fitz.Point(x) * self.D for x in pts]
        a = self.p.add_polygon_annot(q) if closed else self.p.add_polyline_annot(q)
        a.set_colors(stroke=color, fill=fill)
        a.set_border(width=w, dashes=dashes)
        if opacity is not None:
            a.set_opacity(opacity)
        a.set_info(subject=subject or ("ポリゴン" if closed else "ポリライン"))
        a.update()
        return a

    def arrow(self, p1, p2, color, w=1.0, both=True):
        a = self.p.add_line_annot(fitz.Point(p1) * self.D, fitz.Point(p2) * self.D)
        a.set_colors(stroke=color)
        a.set_border(width=w)
        le = fitz.PDF_ANNOT_LE_OPEN_ARROW
        a.set_line_ends(le if both else fitz.PDF_ANNOT_LE_NONE, le)
        a.set_info(subject="矢印")
        a.update()
        return a

    def mark(self, rect, color=RED, w=1.5):
        """求積表などで使った数値の強調：乗算の四角形（赤枠）"""
        a = self.p.add_rect_annot(fitz.Rect(rect) * self.D)
        a.set_colors(stroke=color)
        a.set_border(width=w)
        a.set_blendmode(fitz.PDF_BM_Multiply)
        a.set_info(subject="四角形")
        a.update()
        return a

    def _ft(self, r, s, lines, size, color, bold, border, bg):
        """テキストボックス：ふち 0.5・黒字・白背景。外観は游ゴシックで作る。
        本文（Contents）は改行を意図したところだけにし、書式は DS（PDF-XChange と同じ形）にする。"""
        doc = self.doc
        a = self.p.add_freetext_annot(r * self.D, "x", fontsize=size, text_color=color,
                                      fill_color=(WHITE if bg else None), rotate=self.p.rotation,
                                      border_width=(0.5 if border else 0))
        a.update()
        hexc = "#%02X%02X%02X" % tuple(int(v * 255) for v in color)
        k = "B" if bold else "M"
        doc.xref_set_key(a.xref, "Contents", fitz.get_pdf_str(s.replace("\n", "\r")))
        doc.xref_set_key(a.xref, "DS", fitz.get_pdf_str(f"font-family:{DS_NAME[k]};font-size:{size:g}pt;color:{hexc};"))
        doc.xref_set_key(a.xref, "Subj", fitz.get_pdf_str("テキストボックス"))
        # 外観（AP）を游ゴシックで描き直す
        tp = _tmp_page(doc)
        if bold and not _TMP.get("B"):
            tp.insert_font(fontname="YuGB", fontfile=FONTFILE["B"])
            _TMP["B"] = True
        w, h = r.width, r.height
        sh = tp.new_shape()
        if bg or border:
            sh.draw_rect(fitz.Rect(0, 0, w, h))
            sh.finish(color=(BLK if border else None), fill=(WHITE if bg else None), width=0.5)
        y = PAD + size * 0.95
        for ln in lines:
            if ln:
                sh.insert_text((PAD, y), ln, fontname=("YuGB" if bold else "YuGM"), fontsize=size, color=color)
            y += size * LH
        sh.commit()
        cont = tp.read_contents()
        for x in tp.get_contents():
            doc.update_stream(x, b"")
        apx = int(doc.xref_get_key(a.xref, "AP/N")[1].split()[0])
        doc.update_stream(apx, cont)
        H0 = tp.mediabox.height
        doc.xref_set_key(apx, "BBox", "[0 %g %g %g]" % (H0 - h, w, H0))
        doc.xref_set_key(apx, "Matrix", "[%g %g %g %g %g %g]" % tuple(fitz.Matrix(self.p.rotation)))   # 頁の回転に合わせて文字を立てる
        res = doc.xref_get_key(tp.xref, "Resources")
        doc.xref_set_key(apx, "Resources", res[1])
        return a

    def text(self, x, y, s, color=BLK, size=MINSIZE, w=None, bold=False, border=True, bg=True, keep_color=False):
        s = s.replace("\n　", "")   # 段落の途中の改行は入れない（折り返しは箱の幅で決まる）
        size = max(size, MINSIZE)
        color = color if keep_color else BLK
        if w is None:
            w = max(tw(l, size, bold) for l in s.split("\n")) + 2 * PAD + 1
        lines = wrap(s, size, w - 2 * PAD, bold)
        h = len(lines) * size * LH + 2 * PAD
        return self._ft(fitz.Rect(x, y, x + w, y + h), s, lines, size, color, bold, border, bg)

    def text_rot(self, cx, cy, s, color=BLK, size=MINSIZE, ang=0.0, border=True, bg=True, keep_color=False):
        """1行の文字を中心 (cx, cy)・反時計回り ang 度で描く。"""
        size = max(size, MINSIZE)
        color = color if keep_color else BLK
        w = tw(s, size) + 2 * PAD + 1
        h = size * LH + 2 * PAD
        r = fitz.Rect(cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2)
        a = self._ft(r, s, [s], size, color, False, border, bg)
        if abs(ang) < 0.05:
            return a
        apx = int(self.doc.xref_get_key(a.xref, "AP/N")[1].split()[0])
        m = self.doc.xref_get_key(apx, "Matrix")
        M0 = fitz.Matrix(*[float(v) for v in m[1].strip("[]").split()]) if m[0] == "array" else fitz.Matrix(1, 0, 0, 1, 0, 0)
        bb = [float(v) for v in self.doc.xref_get_key(apx, "BBox")[1].strip("[]").split()]
        M1 = M0 * fitz.Matrix(ang)
        self.doc.xref_set_key(apx, "Matrix", "[%g %g %g %g %g %g]" % tuple(M1))
        tb = fitz.Rect(bb).transform(M1)
        c = fitz.Point(cx, cy) * self.D
        hgt = self.p.mediabox.height
        x0, x1 = c.x - tb.width / 2, c.x + tb.width / 2
        y0, y1 = hgt - (c.y + tb.height / 2), hgt - (c.y - tb.height / 2)
        self.doc.xref_set_key(a.xref, "Rect", "[%g %g %g %g]" % (x0, y0, x1, y1))
        return a

    def title(self, x=None, y=None, s="", size=12, frame=None):
        """頁の題名。太字にせず、本文より 4pt 大きく（既定 16pt）。
        すぐには描かず、place_titles() で図面枠の内側の、図面の線・文字・ほかの注釈と重ならない所に置く
        （枠の左上から右へ、次に下へ探す）。x, y は使わない（呼び方を前と同じにするため残してある）。
        frame：図面枠の Rect（頁の見た目の座標）。省略すると頁でいちばん大きい四角形の線を図面枠とみなす。"""
        TITLE_TODO.append((self, s, size + 4, frame))


TITLE_TODO = []


def find_frame(page):
    """図面枠（頁でいちばん大きい四角形の線）を探す。見つからなければ頁の端から 20pt 内側。"""
    W, H = page.rect.width, page.rect.height
    M = page.rotation_matrix
    best = None
    for dr in page.get_drawings():
        r = dr["rect"] * M
        if r.width > 0.6 * W and r.height > 0.6 * H and r.width < W and r.height < H:
            if best is None or r.get_area() > best.get_area():
                best = r
    return best or fitz.Rect(20, 20, W - 20, H - 20)


def place_titles():
    """title() でためた題名を、図面枠の内側の空いている所に置く。すべての注釈を描いたあと、finish の前に呼ぶ。
    表題欄の上に置きたいときは、title(frame=Rect(…)) で枠の下端を表題欄の上の線にする。"""
    for g, s, size, frame in TITLE_TODO:
        page = g.p
        W, H = page.rect.width, page.rect.height
        M = page.rotation_matrix
        fr = frame or find_frame(page)
        obs = [fitz.Rect(w_[:4]) * M for w_ in page.get_text("words")]
        for dr in page.get_drawings():
            r = dr["rect"] * M
            if r.width > 0.5 * W or r.height > 0.5 * H:
                continue
            obs.append(r)
        for a in page.annots():
            obs.append(a.rect * M)
        tw_ = max(tw(l, size, False) for l in s.split("\n")) + 2 * PAD + 1
        th_ = size * LH + 2 * PAD
        best = None
        y = fr.y0 + 3
        while best is None and y < fr.y0 + 200:
            x = fr.x0 + 3
            while x + tw_ < fr.x1 - 3:
                r = fitz.Rect(x - 2, y - 2, x + tw_ + 2, y + th_ + 2)
                if not any(r.intersects(o) for o in obs):
                    best = (x, y)
                    break
                x += 5
            y += 5
        if best is None:
            best = (fr.x0 + 3, fr.y0 + 3)
            print("題名の置き場所が見つからない（枠の左上に置いた。PDF-XChange で動かす）:", s)
        g.text(best[0], best[1], s, BLK, size, bold=False)
        print("題名", s, "→", round(best[0]), round(best[1]))
    TITLE_TODO.clear()


def legend(pg, x, y, items):
    """凡例：短い色の線（壁）または塗りの見本（床・屋根の範囲）＋右に文字。文字は ふち無し・線と同じ色。
    items: (色, 文字, 破線, 塗りの色=None, 塗りの濃さ)"""
    for i, it in enumerate(items):
        color, label, dashes = it[:3]
        fill = it[3] if len(it) > 3 else None
        op = it[4] if len(it) > 4 else AREA_OP
        yy = y + i * 16
        if fill is None:
            pg.poly([(x, yy + 7), (x + 30, yy + 7)], color, 2.5, dashes=dashes)
        else:
            pg.poly([(x, yy + 1), (x + 30, yy + 1), (x + 30, yy + 13), (x, yy + 13)], color, AREA_W, closed=True,
                    fill=fill, opacity=op, subject="凡例")
        pg.text(x + 34, yy, label, color, 8, border=False, keep_color=True)   # 凡例の文字：ふち無し


# 範囲（床・屋根）の描き方：塗り＋同じ色の線（平面図に平行なものは範囲で示す）
AREA_W = 1.2
AREA_OP = 0.35
FILL = {"red": (1, 0.6, 0.6), "blue": (0.6, 0.7, 1), "org": (1, 0.8, 0.5), "grn": (0.6, 0.9, 0.6)}


def seg_label(pg, a, b, txt, color, to_pt, off=-8, along=0.0):
    """壁の寸法：壁の向きに合わせて回す。a, b は図面の mm 座標、to_pt は mm→頁の pt に直す関数。
    off＞0 は外側、＜0 は内側。along は壁に沿ってずらす（pt）。"""
    pa, pb = to_pt(a), to_pt(b)
    dx, dy = pb.x - pa.x, pb.y - pa.y
    L = math.hypot(dx, dy)
    ux, uy = dx / L, dy / L
    nx, ny = dy / L, -dx / L          # 線の左手側（外回りに描いているので外側）
    cx = (pa.x + pb.x) / 2 + nx * off + ux * along
    cy = (pa.y + pb.y) / 2 + ny * off + uy * along
    phi = math.degrees(math.atan2(dy, dx))
    while phi >= 90:
        phi -= 180
    while phi < -90:
        phi += 180
    pg.text_rot(cx, cy, txt, color, MINSIZE, -phi, border=False, keep_color=True)   # 拾い寸法：ふち無し・白背景・線と同じ色


def fmt(v):
    r = round(v, 2)
    return f"{r:.2f}".rstrip("0").rstrip(".") if abs(r - round(r)) > 1e-6 else str(int(round(r)))


def length(a, b):
    return math.hypot(b[0] - a[0], b[1] - a[1])


def poly_area(P):
    """多角形の面積（mm 座標 → ㎡）"""
    s = 0
    for i in range(len(P)):
        x1, y1 = P[i]
        x2, y2 = P[(i + 1) % len(P)]
        s += x1 * y2 - x2 * y1
    return abs(s) / 2 / 1e6


def hoi(up_deg, normal_deg_from_up):
    """外向きの向き（図面の上から時計回りの度）→（8方位, 真北からの方位角）。up_deg＝図面の上の方位角。"""
    a = (up_deg + normal_deg_from_up) % 360
    names = ["北", "北東", "東", "南東", "南", "南西", "西", "北西"]
    return names[int(((a + 22.5) % 360) // 45)], round(a, 1)


def copy_pages(src_path, pages):
    """元図面の写しから必要な頁だけを新しい PDF に写す（元のファイルは開くだけで保存しない）。pages は 1 始まり。"""
    src = fitz.open(src_path)
    doc = fitz.open()
    for p in pages:
        doc.insert_pdf(src, from_page=p - 1, to_page=p - 1)
    return doc


def finish(doc, out_path):
    """題名を置き（place_titles）、作業用の頁を消し、游ゴシックだけ縮めて保存する。
    保存したら頁数とファイルの大きさを前の版と比べる（作業用の頁が残ると白紙が1枚増え、PDF が大きくなる）。"""
    if TITLE_TODO:
        place_titles()
    drop_tmp_page(doc)
    back = subset_yu_only(doc)
    doc.save(out_path, garbage=3, deflate=True)
    print("頁数:", doc.page_count, "／大きさ:", round(os.path.getsize(out_path) / 1e6, 2), "MB")
    return back
