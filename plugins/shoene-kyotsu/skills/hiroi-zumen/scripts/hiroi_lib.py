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
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import math
import os
import re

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
DIM_SIZE = 6         # 図面の中の寸法（外壁の長さ・開口部の寸法）は 6pt（01 の 3.3b）
DIM_PAD = 1.2        # その箱の余白
LH = 1.3             # 行の高さ（文字の大きさの倍）
# 注釈の作者（PDF の注釈の「作成者」）。事務所で決めた短い名前（例：事務所の略称）を環境変数 HIROI_AUTHOR に入れる。
# 人の名前・AI の名前は入れない（審査機関が開いたときに見える）。コメント・ポップアップは入れない（require_no_comments）。
AUTHOR = os.environ.get("HIROI_AUTHOR", "")


HEIGHT_CODE = re.compile(r"^(H[0-9]+[A-Za-z]*|HP)(?=[\s　:：=0-9,]|$)")   # 使わない高さの名前（01 の【必須】62）
OPENING_LABEL = re.compile(r"^(W|AW|SD|D|AD|WD|FIX|SW)[-‐]?[0-9]+[A-Za-z]?$")   # 開口部番号の札（68）
RS, RE = "\x01", "\x02"   # 箱の中で赤にする文字の始めと終わり（01 の【必須】65：計算書に入力する数値は赤文字）


def red(s):
    """箱の中の一部を赤にする（text の文字に入れる。例 "＝" + red("11.45") + "㎡"）。"""
    return RS + s + RE


def plain(s):
    return s.replace(RS, "").replace(RE, "")


def tw(s, size, bold=False):
    return FONT["B" if bold else "M"].text_length(plain(s), fontsize=size)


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
        a.set_info(title=AUTHOR, subject=subject or ("ポリゴン" if closed else "ポリライン"))
        a.update()
        return a

    def arrow(self, p1, p2, color, w=1.0, both=True):
        a = self.p.add_line_annot(fitz.Point(p1) * self.D, fitz.Point(p2) * self.D)
        a.set_colors(stroke=color)
        a.set_border(width=w)
        le = fitz.PDF_ANNOT_LE_OPEN_ARROW
        a.set_line_ends(le if both else fitz.PDF_ANNOT_LE_NONE, le)
        a.set_info(title=AUTHOR, subject="矢印")
        a.update()
        return a

    def mark(self, rect, color=RED, w=1.5):
        """求積表などで使った数値の強調：乗算の四角形（赤枠）"""
        a = self.p.add_rect_annot(fitz.Rect(rect) * self.D)
        a.set_colors(stroke=color)
        a.set_border(width=w)
        a.set_blendmode(fitz.PDF_BM_Multiply)
        a.set_info(title=AUTHOR, subject="四角形")
        a.update()
        return a

    def diagonal(self, rect, color, w=1.0):
        """矩形の面積の範囲を対角線で示す（01 の【必須】65）。rect は表示の向きの (x0, y0, x1, y1)。"""
        r = fitz.Rect(rect)
        return self.poly([(r.x0, r.y0), (r.x1, r.y1)], color, w=w, subject="対角線")

    def circle(self, cx, cy, rad, color, w=1.0):
        """図面に垂直な方向の熱橋（柱など）を丸で示す（01 の【必須】66。矩形だと図面の線と重なるため）。"""
        r = fitz.Rect(cx - rad, cy - rad, cx + rad, cy + rad)
        a = self.p.add_circle_annot(r * self.D)
        a.set_colors(stroke=color)
        a.set_border(width=w)
        a.set_info(title=AUTHOR, subject="楕円形")
        a.update()
        return a

    def height(self, p1, p2, name, color, off=4.0):
        """高さの両矢印と札（01 の【必須】62・63）：名前は「3F高さ 2,650」の形、札は枠無し・線と同じ色・矢印と同じ向き。
        札は矢印に重ねず、すぐ横（off pt）に置く（61）。p1・p2 は表示の向きの点。"""
        first = name.split()[0] if name.split() else ""
        if HEIGHT_CODE.match(first) or "高さ" not in first:
            raise ValueError(f"高さの名前は「3F高さ」の形にする（H1・H3N・HP などは使わない）：{name}")
        self.arrow(p1, p2, color)
        (x1, y1), (x2, y2) = p1, p2
        ang = math.degrees(math.atan2(-(y2 - y1), x2 - x1))
        if ang > 90:
            ang -= 180
        elif ang <= -90:
            ang += 180
        L = math.hypot(x2 - x1, y2 - y1) or 1.0
        nx, ny = -(y2 - y1) / L, (x2 - x1) / L          # 矢印に垂直な向き
        h = MINSIZE * LH + 2 * PAD
        d = off + h / 2
        cx, cy = (x1 + x2) / 2 + nx * d, (y1 + y2) / 2 + ny * d
        return self.text_rot(cx, cy, name, color=color, ang=ang, border=False, bg=True, keep_color=True)

    def _ft(self, r, s, lines, size, color, bold, border, bg):
        """テキストボックス：ふち 0.5・黒字・白背景。外観は游ゴシックで作る。
        本文（Contents）は改行を意図したところだけにし、書式は DS（PDF-XChange と同じ形）にする。"""
        doc = self.doc
        a = self.p.add_freetext_annot(r * self.D, "x", fontsize=size, text_color=color,
                                      fill_color=(WHITE if bg else None), rotate=self.p.rotation,
                                      border_width=(0.5 if border else 0))
        a.set_info(title=AUTHOR)
        a.update()
        hexc = "#%02X%02X%02X" % tuple(int(v * 255) for v in color)
        k = "B" if bold else "M"
        doc.xref_set_key(a.xref, "Contents", fitz.get_pdf_str(plain(s).replace("\n", "\r")))
        doc.xref_set_key(a.xref, "DS", fitz.get_pdf_str(f"font-family:{DS_NAME[k]};font-size:{size:g}pt;color:{hexc};"))
        if RS in s:
            # 一部を赤にした箱：PDF-XChange で開き直しても色が残るように RC（リッチテキスト）も書く
            def esc(t):
                return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            paras = []
            for para in s.split("\n"):
                h_ = esc(para).replace(RS, '<span style="color:#FF0000">').replace(RE, "</span>")
                paras.append("<p>" + (h_ or " ") + "</p>")
            rc = ('<?xml version="1.0"?><body xmlns="http://www.w3.org/1999/xhtml" '
                  'xmlns:xfa="http://www.xfa.org/schema/xfa-data/1.0/" xfa:APIVersion="Acrobat:11.0.0" xfa:spec="2.0.2" '
                  f'style="font-family:{DS_NAME[k]};font-size:{size:g}pt;color:{hexc}">' + "".join(paras) + "</body>")
            doc.xref_set_key(a.xref, "RC", fitz.get_pdf_str(rc))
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
        is_red = False
        fn_ = "YuGB" if bold else "YuGM"
        for ln in lines:
            if ln and RS not in ln and RE not in ln and not is_red:
                sh.insert_text((PAD, y), ln, fontname=fn_, fontsize=size, color=color)
            elif ln:
                x_ = PAD
                for part in re.split("(\x01|\x02)", ln):
                    if part == RS:
                        is_red = True
                    elif part == RE:
                        is_red = False
                    elif part:
                        sh.insert_text((x_, y), part, fontname=fn_, fontsize=size, color=(RED if is_red else color))
                        x_ += tw(part, size, bold)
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

    def dim(self, cx, cy, s, color=BLK, ang=0.0, border=False, bg=True, keep_color=True):
        """図面の中の寸法（外壁の長さ・開口部の寸法）を 6pt・余白 1.2pt で描く（01 の 3.3b・【必須】13）。"""
        global PAD, MINSIZE
        old = (PAD, MINSIZE)
        PAD, MINSIZE = DIM_PAD, DIM_SIZE
        try:
            return self.text_rot(cx, cy, s, color=color, size=DIM_SIZE, ang=ang, border=border, bg=bg, keep_color=keep_color)
        finally:
            PAD, MINSIZE = old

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
        すぐには描かず、place_titles() で図面枠の内側の右上か右下の、図面の線・文字・ほかの注釈を隠さない所に置く
        （01 の【必須】21）。x, y は使わない（呼び方を前と同じにするため残してある）。
        frame：図面枠の Rect（頁の見た目の座標）。省略すると頁でいちばん大きい四角形の線を図面枠とみなす。"""
        TITLE_TODO.append((self, s, size + 4, frame))


TITLE_TODO = []


def find_frame(page):
    """図面枠（頁でいちばん大きい四角形の線）を探す。見つからなければ頁の端から 20pt 内側。"""
    return _frame_of(page.get_drawings(), page.rect.width, page.rect.height, page.rotation_matrix)


def _frame_of(drawings, W, H, M):
    best = None
    for dr in drawings:
        r = dr["rect"] * M
        if r.width > 0.6 * W and r.height > 0.6 * H and r.width < W and r.height < H:
            if best is None or r.get_area() > best.get_area():
                best = r
    return best or fitz.Rect(20, 20, W - 20, H - 20)


def place_titles():
    """title() でためた題名を、図面枠の内側の右上か右下の、空いているほうに置く（01 の【必須】21）。
    隠す線・文字・注釈がいちばん少なく、角にいちばん近い所を選ぶ。同じなら右上。すべての注釈を描いたあと、finish の前に呼ぶ。
    表題欄の上に置きたいときは、title(frame=Rect(…)) で枠の下端を表題欄の上の線にする。"""
    for g, s, size, frame in TITLE_TODO:
        page = g.p
        W, H = page.rect.width, page.rect.height
        M = page.rotation_matrix
        drs = page.get_drawings()   # 建築の図面では数万本あるので 1 回だけ読む
        fr = frame or _frame_of(drs, W, H, M)
        tw_ = max(tw(l, size, False) for l in s.split("\n")) + 2 * PAD + 1
        th_ = size * LH + 2 * PAD
        # 候補（右上・右下の角の近く）の範囲にかかるものだけを数える（頁の全部と比べると、1 頁で何分もかかる）
        zones = [fitz.Rect(fr.x1 - 3 - tw_ - 5 * 49 - 2, y0 - 2 - 75 * (dy < 0), fr.x1, y0 + th_ + 2 + 75 * (dy > 0))
                 for y0, dy in ((fr.y0 + 3, 1), (fr.y1 - 3 - th_, -1))]

        def near(r):
            return any(r.intersects(z) for z in zones)
        obs = [r for r in (fitz.Rect(w_[:4]) * M for w_ in page.get_text("words")) if near(r)]
        for dr in drs:
            r = dr["rect"] * M
            if r.width > 0.5 * W or r.height > 0.5 * H:
                continue
            if near(r):
                obs.append(r)
        for a in page.annots():
            r = a.rect * M
            if near(r):
                obs.append(r)
        cands = []
        for corner, y0, dy in (("右上", fr.y0 + 3, 1), ("右下", fr.y1 - 3 - th_, -1)):
            for k in range(50):            # 右端から左へ 250pt まで
                for m in range(16):        # 角から縦に 80pt まで
                    x = fr.x1 - 3 - tw_ - 5 * k
                    y = y0 + dy * 5 * m
                    r = fitz.Rect(x - 2, y - 2, x + tw_ + 2, y + th_ + 2)
                    hit = sum(1 for o in obs if r.intersects(o))
                    cands.append((hit, 0.01 * (5 * k + 5 * m), corner != "右上", x, y, corner))
        hit, _, _, x, y, corner = min(cands)
        if hit:
            print("題名の置き場所：どこも何かにかかる（いちばん少ない所に置いた。PDF-XChange で確かめる）:", s)
        g.text(x, y, s, BLK, size, bold=False)
        print("題名", s, "→", corner, round(x), round(y))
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


def seg_label(pg, a, b, txt, color, to_pt, off=-6, along=0.0):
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
    pg.dim(cx, cy, txt, color, -phi)   # 図面の中の寸法：6pt・余白 1.2pt・ふち無し・白背景・線と同じ色（3.3b）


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
    _TMP.clear()
    _tmp_page(doc)   # 作業用の頁はここで先に作る（あとで頁を足すと、作った Pg の頁の参照が切れる）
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


# ---------------- グレースケールの確かめ（01 の【必須】グレースケール） ----------------
def color_pages(doc, pages=None, dpi=30, tol=30, limit=0.0001):
    """注釈を除いた頁の絵に色（R・G・B の差が tol を超える画素）が残る頁を返す。[(頁番号1始まり, 割合), ...]"""
    bad = []
    for i in (pages if pages is not None else range(doc.page_count)):
        pix = doc[i].get_pixmap(dpi=dpi, annots=False, colorspace=fitz.csRGB)
        smp, n = pix.samples, pix.n
        tot = pix.width * pix.height
        c = 0
        for k in range(0, len(smp), n):
            r, g, b = smp[k], smp[k + 1], smp[k + 2]
            if max(r, g, b) - min(r, g, b) > tol:
                c += 1
        if c / tot > limit:
            bad.append((i + 1, round(c / tot, 5)))
    return bad


def require_gray(path_or_doc, pages=None):
    """元図面（下絵）がグレースケールでなければ止める。グレースケール版の作り方は 01 の【必須】グレースケール
    （PDF-XChange Editor の印刷で「色の上書き」＝グレースケール、または scripts/gray_pdf.py）。置き場は .data/参照/。"""
    import sys as _sys
    doc = fitz.open(path_or_doc) if isinstance(path_or_doc, str) else path_or_doc
    bad = color_pages(doc, pages)
    if bad:
        _sys.exit("止めた：下絵に色が残っている頁がある（グレースケール版を作ってから使う。01 の【必須】グレースケール）: " + str(bad[:10]))
    return True


def swap_base(doc, mapping, gray_doc):
    """拾い図の下絵（頁の中身）だけを、新しい図面のグレースケール版の頁に替える。注釈はそのまま残す。
    mapping = {拾い図の頁(1から): グレースケール版の頁(1から)}。グレースケール版に色が残っていたら止める（require_gray）。"""
    gd = fitz.open(gray_doc) if isinstance(gray_doc, str) else gray_doc
    require_gray(gd, pages=sorted({g - 1 for g in mapping.values()}))
    for pno, gno in mapping.items():
        page = doc[pno - 1]
        xs = page.get_contents()
        for x in xs:
            doc.update_stream(x, b" ")
        if xs:
            doc.xref_set_key(page.xref, "Contents", f"{xs[0]} 0 R")
        doc.xref_set_key(page.xref, "Resources", "<<>>")
        page.show_pdf_page(page.rect, gd, gno - 1, overlay=False)
    return doc


def place_verified(src_pdf, dest_pdf, gray_pages=None, wait=30):
    """出来上がった PDF を置き場所に写し、wait 秒あとに MD5 と色を読み直して確かめる（同期するフォルダ
    （クラウドのドライブ・Dropbox など）で前のファイルに戻ることがあるため）。違えば止める。
    gray_pages＝色が残ってはいけない頁（0から）。戻り値は MD5。"""
    import hashlib
    import shutil
    import sys as _sys
    import time

    def md5(q):
        return hashlib.md5(open(q, "rb").read()).hexdigest()
    want = md5(src_pdf)
    tmp = dest_pdf + ".tmp"
    shutil.copyfile(src_pdf, tmp)
    os.replace(tmp, dest_pdf)
    time.sleep(wait)
    got = md5(dest_pdf)
    if got != want:
        _sys.exit(f"止めた：置いたファイルの MD5 が違う（{got[:8]}… ≠ {want[:8]}…）。置き直して確かめる")
    if gray_pages is not None:
        bad = color_pages(fitz.open(dest_pdf), gray_pages)
        if bad:
            _sys.exit("止めた：置いたファイルの下絵に色が残っている: " + str(bad))
    return want


# ---------------- 出す前の点検（01 の 3.3b・3.6） ----------------
WIDTHS = (0, 0.5, 0.6, 0.8, 1.0, 1.2, 1.5, 2.5)   # 3.3b の線の太さ（pt）。0 はラベル・数字の箱（ふち無し）
ARROW_W_HOUI = 1.4                                # 方位確認の頁の方位の矢印（線・ポリライン）だけ 1.4 も良い


def _houi_page(page):
    for a in page.annots():
        if a.type[1] == "FreeText" and "方位" in (a.info.get("content") or ""):
            return True
    return "方位確認" in page.get_text()


def check_widths(path_or_doc, allowed=WIDTHS, tol=0.01):
    """全部の注釈の線の太さを出し、3.3b の値に無いものを返す: [(頁(1から), 注釈の種類, 太さ, 中身の頭)]。"""
    doc = fitz.open(path_or_doc) if isinstance(path_or_doc, str) else path_or_doc
    bad = []
    for i, page in enumerate(doc):
        for a in page.annots():
            w = (a.border or {}).get("width")
            if w is None or w < 0:
                w = 0
            if not any(abs(w - v) <= tol for v in allowed):
                if abs(w - ARROW_W_HOUI) <= tol and a.type[1] in ("Line", "PolyLine") and _houi_page(page):
                    continue
                bad.append((i + 1, a.type[1], round(w, 2), (a.info.get("content") or "")[:20]))
    return bad


def table_pages(path_or_doc, words=("拾い表",)):
    """「拾い表」の頁（頁の文字か注釈の中身に「拾い表」がある頁）を返す: [頁(1から)]。"""
    doc = fitz.open(path_or_doc) if isinstance(path_or_doc, str) else path_or_doc
    bad = []
    for i, page in enumerate(doc):
        txt = page.get_text() + "".join((a.info.get("content") or "") for a in page.annots())
        if any(w in txt for w in words):
            bad.append(i + 1)
    return bad


def require_no_table(path_or_doc):
    """拾い図に拾い表の頁が入っていたら止める（01 の【必須】25：拾い表は .data/途中 の記録だけ。提出しない）。"""
    import sys as _sys
    bad = table_pages(path_or_doc)
    if bad:
        _sys.exit("止めた：拾い図に「拾い表」の頁がある（01 の【必須】25。拾い表は .data/途中 に置き、拾い図に入れない）: 頁 " + str(bad))
    return True


def check_comments(path_or_doc, author=None):
    """注釈の作者が決めた名前（AUTHOR）でないもの・コメントの文（テキストボックスの文字は除く）・ポップアップを返す: [(頁, 種類, 何)]。"""
    author = AUTHOR if author is None else author
    doc = fitz.open(path_or_doc) if isinstance(path_or_doc, str) else path_or_doc
    bad = []
    for i, page in enumerate(doc):
        for a in page.annots():
            k = a.type[1]
            if (a.info.get("title") or "") != author:
                bad.append((i + 1, k, "作者が決めた名前でない"))
            if a.info.get("content") and k != "FreeText":
                bad.append((i + 1, k, "コメント"))
            if a.has_popup or k == "Popup":
                bad.append((i + 1, k, "ポップアップ"))
    return bad


def require_no_comments(path_or_doc, author=None):
    """注釈に決めた名前でない作者・コメント・ポップアップがあれば止める（審査機関が PDF を開いたときに、
    作業した人や AI のメモが見えないようにする。01 の 2章）。"""
    import sys as _sys
    bad = check_comments(path_or_doc, author)
    if bad:
        _sys.exit("止めた：注釈の作者が決めた名前でない・コメント・ポップアップがある（01 の 2章）: " + str(bad[:10]))
    return True


def _ft_size(doc, a):
    """FreeText の文字の大きさ（DA の Tf）。読めなければ 0。"""
    import re
    try:
        da = doc.xref_get_key(a.xref, "DA")[1]
        m = re.search(r"([\d.]+)\s+Tf", da)
        return float(m.group(1)) if m else 0.0
    except Exception:
        return 0.0


def title_missing(path_or_doc, min_size=14, band_x=300, band_y=170):
    """題名（14pt 以上の FreeText、または 14pt 以上の「拾い図」「集計表」で始まる文字）が
    頁の四隅（左右の端から 300pt・上下の端から 170pt の範囲）のどこにも無い頁を返す: [頁(1から)]。"""
    doc = fitz.open(path_or_doc) if isinstance(path_or_doc, str) else path_or_doc
    bad = []
    for i, page in enumerate(doc):
        W, H = page.cropbox.width, page.cropbox.height
        bx, by = (band_x, band_y) if W >= H else (band_y, band_x)
        rects = [a.rect for a in page.annots() if a.type[1] == "FreeText" and _ft_size(doc, a) >= min_size]
        for b in page.get_text("dict")["blocks"]:
            for ln in b.get("lines", []):
                for sp in ln["spans"]:
                    if sp["size"] >= min_size and sp["text"].strip().startswith(("拾い図", "集計表")):
                        rects.append(fitz.Rect(sp["bbox"]))
        if not any((r.x1 >= W - bx or r.x0 <= bx) and (r.y0 <= by or r.y1 >= H - by) for r in rects):
            bad.append(i + 1)
    return bad


def _seg_hits_rect(p, q, R):
    """線分 p-q が四角 R に入るか（端と途中の点で見る。細かい線の触れは数えない）"""
    for k in range(21):
        x = p.x + (q.x - p.x) * k / 20.0
        y = p.y + (q.y - p.y) * k / 20.0
        if R.x0 + 0.5 < x < R.x1 - 0.5 and R.y0 + 0.5 < y < R.y1 - 0.5:
            return True
    return False


def checkback_59_70(path_or_doc):
    """見た目の決まり（01 の【必須】59〜70）のうち道具で見られるものを見る。返り値 (ng, warn)：[文字列]。
    NG：高さの名前が H3・H3N・HP の形（62）／高さの札に枠（63）／矢印が文字の箱に重なる（61）／
        熱橋の頁の題名に「見下げ」「見上げ」が無い（67）／温度差係数の頁の題名が「温度差係数判定」でない（70）／
        備考の1行に「・」の項目が2つ以上（59）
    注意：備考の項目が4つ以上（59：作図で示す）／壁の頁の開口部番号の札 W1・AW2 など（68）
    方位の円弧（60）・台形の CAD 求積（64）・赤文字と対角線（65）・垂直の熱橋の丸（66）・式と図が同じ頁（69）は目で見る。"""
    doc = fitz.open(path_or_doc) if isinstance(path_or_doc, str) else path_or_doc
    ng, warn = [], []
    for i, page in enumerate(doc):
        fts, lines, tit = [], [], []
        for a in page.annots():
            kind = a.type[1]
            if kind == "FreeText":
                c = (a.info.get("content") or "").replace(chr(13), chr(10)).strip()
                if _ft_size(doc, a) >= 14:
                    tit.append(c.replace(chr(10), " "))
                    continue
                fts.append((a, c))
            elif kind in ("Line", "PolyLine"):
                le = a.line_ends or (0, 0)
                if any(le):
                    lines.append(a)
        title = " ".join(tit)
        n = i + 1
        for a, c in fts:
            first = c.split(chr(10))[0].strip()
            head = first.split()[0] if first.split() else ""
            bw = (a.border or {}).get("width") or 0
            if HEIGHT_CODE.match(first):
                ng.append(f"頁{n} 高さの名前「{first[:16]}」→「3F高さ」の形に（62。H3N・HP なども意図が伝わらない）")
            if (HEIGHT_CODE.match(first) or ("高さ" in head and len(c) <= 24 and chr(10) not in c)) and bw > 0:
                ng.append(f"頁{n} 高さの札「{first[:16]}」に枠がある（63。枠無し・矢印と同じ向き）")
            if "壁" in title and "開口" not in title and OPENING_LABEL.match(first):
                warn.append(f"頁{n} 壁の頁に開口部番号の札「{first}」（68。開口部番号の拾いはしない）")
            if first.startswith("備考"):
                items = 0
                for ln in c.split(chr(10))[1:]:
                    s = ln.strip()
                    if s.startswith("・"):
                        items += 1
                        if re.search(r"[。\s　]・\S", s[1:]):   # 「。・」「 ・」＝次の項目が同じ行（「A・B」の並びは数えない）
                            ng.append(f"頁{n} 備考の1行に項目が2つ以上「{s[:20]}」（59。項目ごとに改行）")
                if items >= 4:
                    warn.append(f"頁{n} 備考の項目が {items} 個（59。作図で示せるものは作図に。備考はできるだけ使わない）")
        for la in lines:
            pts = [fitz.Point(p) for p in (la.vertices or [])]
            if len(pts) < 2:
                continue
            for a, c in fts:
                if any(_seg_hits_rect(pts[k], pts[k + 1], a.rect) for k in range(len(pts) - 1)):
                    ng.append(f"頁{n} 矢印が文字の箱「{c.split(chr(10))[0][:14]}」に重なる（61。重ねず、すぐ近くに）")
                    break
        if "熱橋" in title and "見下げ" not in title and "見上げ" not in title:
            ng.append(f"頁{n} 熱橋の頁の題名に「見下げ図」か「見上げ図」が無い（67）：{title[:30]}")
        if "温度差係数" in title and "温度差係数判定" not in title:
            ng.append(f"頁{n} 温度差係数の頁の題名は「温度差係数判定」（70）：{title[:30]}")
    return list(dict.fromkeys(ng)), list(dict.fromkeys(warn))


def require_titles(path_or_doc):
    """題名が四隅のどこにも無い頁があれば止める（01 の【必須】21）。"""
    import sys as _sys
    bad = title_missing(path_or_doc)
    if bad:
        _sys.exit("止めた：題名（14pt 以上）が四隅のどこにも無い頁がある（01 の【必須】21。title で題名を付け、place_titles で置く）: 頁 " + str(bad))
    return True


def require_widths(path_or_doc, allowed=WIDTHS):
    """出す前の点検をまとめて行う（出力した PDF を開き直して使う。作るスクリプトの最後に必ず入れる）：
    3.3b に無い線の太さ・拾い表の頁・作者／コメント／ポップアップ・題名の無い頁があれば止める。"""
    import sys as _sys
    bad = check_widths(path_or_doc, allowed)
    if bad:
        _sys.exit("止めた：3.3b に無い線の太さの注釈がある（01 の 3.3b）: " + str(bad[:15]) + (" ほか %d 個" % (len(bad) - 15) if len(bad) > 15 else ""))
    require_no_table(path_or_doc)
    require_no_comments(path_or_doc)
    require_titles(path_or_doc)
    return True


if __name__ == "__main__":
    import sys as _sys
    # 使い方: python -I hiroi_lib.py <PDF> …   色が残る頁・線の太さ・拾い表・作者とコメント・題名を表示する
    for f in _sys.argv[1:]:
        print(f, "色が残る頁:", color_pages(fitz.open(f)) or "なし")
        print(f, "3.3b に無い線の太さ:", check_widths(f) or "なし")
        print(f, "拾い表の頁:", table_pages(f) or "なし")
        print(f, "注釈の作者・コメント・ポップアップ:", check_comments(f) or "なし")
        print(f, "題名が四隅に無い頁:", title_missing(f) or "なし")
