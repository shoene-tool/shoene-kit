# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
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
GRY = (0.45, 0.45, 0.45)   # 灰色・黒（BLK）は凡例に載せる線には使わない（01 の【必須】95・点検 50）
PUR, TEAL, BRN, DPK = (0.5, 0, 0.7), (0, 0.55, 0.6), (0.6, 0.3, 0), (0.85, 0.2, 0.45)   # 色を増やすときはこれらを使う
LEGEND_GRAY_CHROMA = 0.2   # RGB の最大−最小がこれ未満＝色の無い色（check_hiroi_all の 50 と同じ）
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


HEIGHT_CODE = re.compile(r"^(H[0-9]{1,2}[A-Za-z]{0,2}|HP)(?=[\s　:：=,]|$)")   # 使わない高さの名前（01 の【必須】62）
OPENING_LABEL = re.compile(r"^(W|AW|SD|D|AD|WD|FIX|SW)[-‐]?[0-9]+[A-Za-z]?$")   # 開口部番号の札（68）
DOUBLE_TB = re.compile(r"\d\s*[×xX]\s*2(?![\d.,])|上下\s*の?\s*2\s*本|長さ\s*[×xX]\s*2")   # 熱橋の長さの二重計上（02 の 2.9）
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


def open_pg(doc, i, existing=True):
    """doc の i 番目（0始まり）の頁の Pg を作る入口。先に作業用の頁（_tmp_page）を作ってから頁を取る
    （Pg を作った後に _tmp_page を呼ぶと、頁が入れ替わって「page is None」で落ちる）。
    existing=True なら、頁に前からある注釈を置き場の判定に読み込む（load_existing）。"""
    _tmp_page(doc)
    pg = Pg(doc[i])
    if existing:
        pg.load_existing()
    return pg


class Pg:
    """注釈だけで描く（頁の中身＝元図面は書き換えない）。座標は表示の向き（回転後）で渡す。"""

    def __init__(self, page):
        self.p = page
        self.D = page.derotation_matrix
        self.doc = page.parent
        self._obs = None          # 元図面の線・文字（表示の向き）。置き場所の判定（score・best・text_free）に使う
        self._frame = None        # 図面枠（表示の向き）。best が枠の外の候補を外すのに使う
        self.own_segs = []        # 自分で描いた線・矢印
        self.own_boxes = []       # 自分で描いた文字の箱 (cx, cy, w, h, ang)
        self.lead_segs = []       # 自分で描いた引出線 (x0, y0, x1, y1)。dim_lead が交わらない置き場を選ぶのに使う（check_hiroi_all 32）
        self.two_segs = []        # 2点の線（短い寸法線など）。片方の端が札の縁にあれば check_hiroi_all 32 は引出線と数えるので、dim_lead もよける
        self.rec = []             # 描いたものの記録（CAD 求積の頁は、これから DXF を書く：write_dxf）

    def poly(self, pts, color, w=2.5, closed=False, dashes=None, fill=None, subject=None, opacity=None):
        q = [fitz.Point(x) * self.D for x in pts]
        a = self.p.add_polygon_annot(q) if closed else self.p.add_polyline_annot(q)
        a.set_colors(stroke=color, fill=fill)
        a.set_border(width=w, dashes=dashes)
        if opacity is not None:
            a.set_opacity(opacity)
        a.set_info(title=AUTHOR, subject=subject or ("ポリゴン" if closed else "ポリライン"))
        a.update()
        self.rec.append(("poly", list(pts), color, w, closed, dashes, fill, opacity))
        pp = list(pts) + ([pts[0]] if closed else [])
        for i in range(len(pp) - 1):
            self.own_segs.append((pp[i][0], pp[i][1], pp[i + 1][0], pp[i + 1][1]))
        if len(pts) == 2 and not closed:
            self.two_segs.append((pts[0][0], pts[0][1], pts[1][0], pts[1][1]))
        return a

    def load_existing(self):
        """頁に前からある注釈（前の回・手で直したもの・別のスクリプト）を、置き場の判定に読み込む。
        できた PDF に後から札や引出線を足すときは、Pg を作ったらすぐ呼ぶ（open_pg が呼ぶ。呼ばないと dim_lead は今ある札・線を知らずに重ねる）。
        文字の箱は表示の向きの四角（回した札も軸にそろえた外側の四角＝よけ方が広くなる側）で入れる。"""
        M = self.p.rotation_matrix
        n = 0
        for a in self.p.annots() or []:
            t = a.type[1]
            if t == "FreeText":
                R = a.rect * M
                R.normalize()
                self.own_boxes.append(((R.x0 + R.x1) / 2, (R.y0 + R.y1) / 2, R.width, R.height, 0.0))
                n += 1
            elif t in ("Line", "PolyLine", "Polygon"):
                v = [fitz.Point(q) * M for q in (a.vertices or [])]
                pp = v + ([v[0]] if (t == "Polygon" and v) else [])
                for i in range(len(pp) - 1):
                    self.own_segs.append((pp[i].x, pp[i].y, pp[i + 1].x, pp[i + 1].y))
                if t == "Line" and len(v) == 2:
                    self.lead_segs.append((v[0].x, v[0].y, v[1].x, v[1].y))
                elif t == "PolyLine" and len(v) == 2:
                    self.two_segs.append((v[0].x, v[0].y, v[1].x, v[1].y))
                n += 1
        return n

    def _touches_box(self, x, y, e=2.0):
        """点が自分の文字の箱の縁の近く（e pt 以内）にあるか"""
        for cx, cy, w, h, ang in self.own_boxes:
            a_ = math.radians(-ang)
            c, s_ = math.cos(a_), math.sin(a_)
            dx, dy = x - cx, y - cy
            u, v = dx * c + dy * s_, -dx * s_ + dy * c
            if abs(u) <= w / 2 + e and abs(v) <= h / 2 + e and not (abs(u) < w / 2 - e and abs(v) < h / 2 - e):
                return True
        return False

    def area_cross(self, x0, y0, x1, y1, color, w=0.8, dashes=(3, 2)):
        """矩形の面積の範囲に、範囲と同じ色の点線で対角線の × を描く（01 の【必須】65・82。check_hiroi_all 26 が見る）。
        color は範囲の線の色（塗りでなく線の色）を渡す。"""
        out = []
        for a_, b_ in (((x0, y0), (x1, y1)), ((x1, y0), (x0, y1))):
            out.append(self.poly([a_, b_], color, w, dashes=dashes, subject="対角線"))
        return out

    def leader(self, box, target, color=BLK, w=0.5):
        """引出線：文字の箱 box=(cx, cy, w, h, ang) のいちばん近い辺の中点から、指す所 target=(x, y) まで線を引く。
        指す先の端に小さな点（黒丸）を付けて、どの線・どの部分の寸法かを分かるようにする（01 の【必須】86。check_hiroi_all 30 が見る）。"""
        p0 = lead_end(*box, target)
        a = self.p.add_line_annot(fitz.Point(p0) * self.D, fitz.Point(target) * self.D)
        a.set_colors(stroke=color, fill=color)
        a.set_border(width=w)
        a.set_line_ends(fitz.PDF_ANNOT_LE_NONE, fitz.PDF_ANNOT_LE_CIRCLE)
        a.set_info(title=AUTHOR, subject="引出線")
        a.update()
        self.own_segs.append((p0[0], p0[1], target[0], target[1]))
        if self.lead_crosses(p0, target):
            print("注意：引出線が前の引出線と交わる（%s の %s）。dim_lead(off=None) で置き場を選ぶ（check_hiroi_all 32）" % (self.p.number + 1, str(target)))
        if self.lead_over_box(p0, target):
            print("注意：引出線がほかの文字の箱の上を通る（%s の %s）。dim_lead(off=None) で置き場を選ぶ（check_hiroi_all 43）" % (self.p.number + 1, str(target)))
        self.lead_segs.append((p0[0], p0[1], target[0], target[1]))
        return a

    def lead_over_box(self, p0, p1, skip=None):
        """p0-p1 の線が、自分で描いたほかの文字の箱の上を通るか（01 の【必須】92）。
        p0 が縁にある箱（自分の札）と skip の箱は数えない。箱の縁から 1pt 内側より中に入るときだけ数える。"""
        for b in self.own_boxes:
            if skip is not None and b == skip:
                continue
            cx, cy, w, h, ang = b
            a_ = math.radians(-ang)
            c, s_ = math.cos(a_), math.sin(a_)

            def loc(x, y):
                dx, dy = x - cx, y - cy
                return dx * c + dy * s_, -dx * s_ + dy * c
            u0, v0 = loc(*p0)
            if abs(u0) <= w / 2 + 1.5 and abs(v0) <= h / 2 + 1.5:
                continue
            if _clip(u0, v0, *loc(*p1), max(w / 2 - 1.0, 0.1), max(h / 2 - 1.0, 0.1)):
                return True
        return False

    def lead_crosses(self, p0, p1):
        """p0-p1 の線が、これまでの引出線と途中で交わるか（端が触れるだけは数えない）"""
        def cr(a, b, c, d, e=0.03):
            den = (b[0] - a[0]) * (d[1] - c[1]) - (b[1] - a[1]) * (d[0] - c[0])
            if abs(den) < 1e-9:
                return False
            t_ = ((c[0] - a[0]) * (d[1] - c[1]) - (c[1] - a[1]) * (d[0] - c[0])) / den
            u_ = ((c[0] - a[0]) * (b[1] - a[1]) - (c[1] - a[1]) * (b[0] - a[0])) / den
            return e < t_ < 1 - e and e < u_ < 1 - e
        if any(cr(p0, p1, (x0, y0), (x1, y1)) for x0, y0, x1, y1 in self.lead_segs):
            return True
        # 片方の端が札の縁にある2点の線（短い寸法線など）も、check_hiroi_all 32 は引出線と数える
        return any(cr(p0, p1, (x0, y0), (x1, y1)) for x0, y0, x1, y1 in self.two_segs
                   if self._touches_box(x0, y0) or self._touches_box(x1, y1))

    LEAD_OFFS = [(18, -14), (-18, -14), (18, 14), (-18, 14), (0, -20), (0, 20), (22, 0), (-22, 0),
                 (26, -22), (-26, -22), (26, 22), (-26, 22), (0, -30), (0, 30), (34, 0), (-34, 0)]

    def dim_lead(self, target, s, off=None, color=BLK, ang=0.0, bg=False):
        """寸法の文字を target から off だけ離した所に置き、引出線でつなぐ（線が短い・混みあう所の寸法。01 の【必須】78・86）。
        off は引出線が 8pt 以上になるように取る（短すぎる引出線は check_hiroi_all 30 が止める）。
        off=None（決まり）なら、前の引出線と交わらず（01 の【必須】90。check_hiroi_all 32）・ほかの文字の箱の上を通らず（92。43）、
        元図面の線・文字・自分の線をいちばん隠さない置き場を LEAD_OFFS から選ぶ。off を渡しても交わるときは選び直す。"""
        size = max(DIM_SIZE, MINSIZE)
        w = tw(s, DIM_SIZE) + 2 * DIM_PAD + 1
        h = DIM_SIZE * LH + 2 * DIM_PAD
        cands = ([tuple(off)] if off is not None else []) + [o for o in self.LEAD_OFFS if off is None or tuple(o) != tuple(off)]
        # 近くの候補で何かを隠すときは、同じ向きで 1.6・2.2・3 倍の遠さと、全方向（20°おき）の 45〜150pt も試す
        # （括弧の式で札が長くなり、混みあう頁で札どうしが重なった。check_hiroi_all 11c・43・61）。近くで隠さない所があれば今までどおり。
        far = [(o[0] * m, o[1] * m) for m in (1.6, 2.2, 3.0) for o in self.LEAD_OFFS]
        far += [(r_ * math.cos(math.radians(t_)), r_ * math.sin(math.radians(t_))) for r_ in (45, 65, 90, 120, 150) for t_ in range(0, 360, 20)]
        best = None
        for k, o in enumerate(cands + far):
            if k == len(cands) and best is not None and best[0] == 0:
                break
            cx, cy = target[0] + o[0], target[1] + o[1]
            p0 = lead_end(cx, cy, w, h, ang, target)
            if self.lead_crosses(p0, target) or self.lead_over_box(p0, target):
                continue
            if off is not None and k == 0:
                best = (0, o)
                break
            sc = score(self, cx, cy, w, h, ang)
            if best is None or sc < best[0]:
                best = (sc, o)
                if sc == 0:
                    break
        if best is None:
            best = (None, cands[0])
            print("注意：引出線が交わらず・文字の箱の上も通らない置き場が無い（%s の %s）。目で見て直す（check_hiroi_all 32・43）" % (self.p.number + 1, str(target)))
        o = best[1]
        cx, cy = target[0] + o[0], target[1] + o[1]
        a = self.dim(cx, cy, s, color=color, ang=ang, bg=bg)
        box = self.own_boxes[-1]
        self.leader(box, target, color)
        return a

    def arrow(self, p1, p2, color, w=1.0, both=True):
        a = self.p.add_line_annot(fitz.Point(p1) * self.D, fitz.Point(p2) * self.D)
        a.set_colors(stroke=color)
        a.set_border(width=w)
        le = fitz.PDF_ANNOT_LE_OPEN_ARROW
        a.set_line_ends(le if both else fitz.PDF_ANNOT_LE_NONE, le)
        a.set_info(title=AUTHOR, subject="矢印")
        a.update()
        self.own_segs.append((p1[0], p1[1], p2[0], p2[1]))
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
        self.own_boxes.append((x + w / 2, y + h / 2, w, h, 0.0))
        self.rec.append(("text", (x, y, w, h), lines, size, color, 0.0, border, bg))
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
        self.own_boxes.append((cx, cy, w, h, ang))
        self.rec.append(("text", (cx - w / 2, cy - h / 2, w, h), [s], size, color, ang, border, bg))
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

    def title(self, x=None, y=None, s="", size=12, frame=None, sub=None):
        """頁の題名。太字にせず、本文より 4pt 大きく（既定 16pt）。
        すぐには描かず、place_titles() で図面枠の内側の右上か右下の、図面の線・文字・ほかの注釈を隠さない所に置く
        （01 の【必須】21）。x, y は使わない（呼び方を前と同じにするため残してある）。
        frame：図面枠の Rect（頁の見た目の座標）。省略すると頁でいちばん大きい四角形の線を図面枠とみなす。"""
        TITLE_TODO.append((self, s, size + 4, frame, sub))   # sub：題名の下の1行（例「面積 CAD求積」）


TITLE_TODO = []
TITLE_GAP = 0.5      # 題名の箱と図面枠の線のすきま（pt）
# 図面枠を手で決めるとき（全頁同じ枠の案件・見本・雛形）：案件のスクリプトで hl.FRAME_X0〜Y1 を入れる（表示の向きの pt）。
# 4つとも入っていれば、その枠を全頁で使う。None のままなら頁ごとに図面枠を探す（find_frame）。
FRAME_X0 = FRAME_Y0 = FRAME_X1 = FRAME_Y1 = None


def frame_set():
    """hl.FRAME_* が4つとも入っていれば、その四角（fitz.Rect）。無ければ None"""
    v = (FRAME_X0, FRAME_Y0, FRAME_X1, FRAME_Y1)
    return fitz.Rect(*v) if all(x is not None for x in v) else None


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
    隠す線・文字・注釈がいちばん少なく（文字の置き場と同じ数え方：線は1本ずつ箱にかかるかを見る）、角にいちばん近い所を選ぶ。
    同じなら右上。すべての注釈を描いたあと、finish の前に呼ぶ。
    表題欄の上に置きたいときは、title(frame=Rect(…)) で枠の下端を表題欄の上の線にする。"""
    for item in TITLE_TODO:
        g, s, size, frame = item[:4]
        sub = item[4] if len(item) > 4 else None
        fr = frame or _pg_frame(g)
        tw_ = max([tw(l, size, False) for l in s.split("\n")] + ([tw(sub, 9, False)] if sub else [])) + 2 * PAD + 1
        th0 = size * LH + 2 * PAD
        th_ = th0 + (9 * LH + 2 * PAD + 2 if sub else 0)
        res = []
        # 縦は図面枠の線に接するところから探す（枠のすぐ内側に通り芯の記号が並ぶ図面で、3pt あけると記号にかかって下へずれるため）
        for corner, y_start, dy in (("右上", fr.y0 + TITLE_GAP, 1), ("右下", fr.y1 - TITLE_GAP - th_, -1)):
            cands = []
            for k in range(50):            # 右端から左へ 250pt まで
                for m in range(16):        # 角から縦に 80pt まで
                    x = fr.x1 - 3 - tw_ - 5 * k
                    y = y_start + dy * 5 * m
                    cands.append((x + tw_ / 2, y + th_ / 2, 0.0, 0.01 * (5 * k + 5 * m)))
            b = best(g, tw_, th_, cands, margin=TITLE_GAP)
            if b:
                res.append((b[0], corner, b[1] - tw_ / 2, b[2] - th_ / 2))
        res.sort(key=lambda r: (round(r[0], 1), r[1] != "右上"))
        v, corner, x, y = res[0]
        if v >= 1:
            print("題名の置き場所：どこも何かにかかる（いちばん少ない所に置いた。PDF-XChange で確かめる）:", s)
        g.text(x, y, s, BLK, size, bold=False)
        if sub:
            g.text(x, y + th0 + 2, sub, BLK, 9, bold=False, border=False, bg=False)   # 説明の1行は枠無し・白地無し（01 の【必須】72）
        print("題名", s, "→", corner, round(x), round(y), "隠す線", round(v, 1))
    TITLE_TODO.clear()


def legend(pg, x, y, items):
    """凡例：短い色の線（壁）または塗りの見本（床・屋根の範囲）＋右に文字。文字は ふち無し・線と同じ色。
    items: (色, 文字, 破線, 塗りの色=None, 塗りの濃さ)"""
    for i, it in enumerate(items):
        color, label, dashes = it[:3]
        if max(color[:3]) - min(color[:3]) < LEGEND_GRAY_CHROMA:
            print("【NG】凡例の線「%s」が色の無い色 %s（黒・灰色・白とそれに近い色は使わない。PUR・TEAL・BRN・DPK などに。【必須】95）" % (label, tuple(color)))
        fill = it[3] if len(it) > 3 else None
        op = it[4] if len(it) > 4 else AREA_OP
        yy = y + i * 16
        if fill is None:
            pg.poly([(x, yy + 7), (x + 30, yy + 7)], color, 2.5, dashes=dashes)
        else:
            pg.poly([(x, yy + 1), (x + 30, yy + 1), (x + 30, yy + 13), (x, yy + 13)], color, AREA_W, closed=True,
                    fill=fill, opacity=op, subject="凡例")
        pg.text(x + 34, yy, label, color, 8, border=False, bg=False, keep_color=True)   # 凡例の文字：ふち無し・地無し（01 の 3.3b の表）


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
    SRC.append(src_path)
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
    merge_prev(doc)     # --頁 のとき、描き直さない頁は前の版から
    doc.save(out_path, garbage=3, deflate=True)
    print("頁数:", doc.page_count, "／大きさ:", round(os.path.getsize(out_path) / 1e6, 2), "MB")
    return back


# ---------------- グレースケールの確かめ（01 の【必須】グレースケール） ----------------

# ---------------- 文字の置き場所（線・矢印・文字を隠さない所を選ぶ。01 の【必須】26・33） ----------------
def _pg_frame(pg):
    """その頁の図面枠（表示の向き）。hl.FRAME_* が入っていればそれ、無ければ一度だけ探す。"""
    fs = frame_set()
    if fs is not None:
        return fs
    if pg._frame is None:
        pg._frame = find_frame(pg.p)
    return pg._frame


CELL = 20.0
W_DRAW, W_WORD, W_OWN, W_BOX = 1.0, 3.0, 30.0, 100.0


def _clip(u1, v1, u2, v2, hw, hh):
    """線分が原点中心・半幅 hw・半高 hh の箱にかかるか（Liang-Barsky）"""
    t0, t1 = 0.0, 1.0
    du, dv = u2 - u1, v2 - v1
    for p, q in ((-du, u1 + hw), (du, hw - u1), (-dv, v1 + hh), (dv, hh - v1)):
        if abs(p) < 1e-12:
            if q < 0:
                return False
        else:
            t = q / p
            if p < 0:
                t0 = max(t0, t)
            else:
                t1 = min(t1, t)
            if t0 > t1:
                return False
    return True


def _obs_build(pg):
    page = pg.p
    M = page.rotation_matrix
    segs = []
    for dr in page.get_drawings():
        for it in dr["items"]:
            k = it[0]
            if k == "l":
                pts = [it[1] * M, it[2] * M]
            elif k == "c":
                pts = [it[1] * M, it[2] * M, it[3] * M, it[4] * M]
            elif k == "re":
                r = it[1]
                pts = [r.tl * M, r.tr * M, r.br * M, r.bl * M, r.tl * M]
            elif k == "qu":
                q = it[1]
                pts = [q.ul * M, q.ur * M, q.lr * M, q.ll * M, q.ul * M]
            else:
                continue
            for i in range(len(pts) - 1):
                segs.append((pts[i].x, pts[i].y, pts[i + 1].x, pts[i + 1].y, W_DRAW))
    for w_ in page.get_text("words"):
        r = fitz.Rect(w_[:4]) * M
        segs += [(r.x0, r.y0, r.x1, r.y0, W_WORD), (r.x1, r.y0, r.x1, r.y1, W_WORD), (r.x1, r.y1, r.x0, r.y1, W_WORD),
                 (r.x0, r.y1, r.x0, r.y0, W_WORD), (r.x0, (r.y0 + r.y1) / 2, r.x1, (r.y0 + r.y1) / 2, W_WORD)]
    grid = {}
    for n, (x1, y1, x2, y2, _) in enumerate(segs):
        for gx in range(int(min(x1, x2) // CELL), int(max(x1, x2) // CELL) + 1):
            for gy in range(int(min(y1, y2) // CELL), int(max(y1, y2) // CELL) + 1):
                grid.setdefault((gx, gy), []).append(n)
    pg._obs = (segs, grid)


def _box_corners(cx, cy, w, h, ang):
    a = math.radians(-ang)          # 表示の座標（y 下向き）では反時計回り ang は -ang
    c, s_ = math.cos(a), math.sin(a)
    out = []
    for u, v in ((-w / 2, -h / 2), (w / 2, -h / 2), (w / 2, h / 2), (-w / 2, h / 2)):
        out.append((cx + u * c - v * s_, cy + u * s_ + v * c))
    return out


def score(pg, cx, cy, w, h, ang=0.0, detail=False):
    """箱 (中心 cx,cy・幅 w・高さ h・反時計回り ang 度) が隠す線の重み。0 なら何も隠さない。"""
    if pg._obs is None:
        _obs_build(pg)
    segs, grid = pg._obs
    a = math.radians(-ang)
    c, s_ = math.cos(a), math.sin(a)
    hw, hh = w / 2, h / 2

    def loc(x, y):
        dx, dy = x - cx, y - cy
        return dx * c + dy * s_, -dx * s_ + dy * c

    cs = _box_corners(cx, cy, w, h, ang)
    xs, ys = [p[0] for p in cs], [p[1] for p in cs]
    seen = set()
    tot = 0.0
    nd = no = nb = 0
    for gx in range(int(min(xs) // CELL), int(max(xs) // CELL) + 1):
        for gy in range(int(min(ys) // CELL), int(max(ys) // CELL) + 1):
            for n in grid.get((gx, gy), ()):
                if n in seen:
                    continue
                seen.add(n)
                x1, y1, x2, y2, wt = segs[n]
                u1, v1 = loc(x1, y1)
                u2, v2 = loc(x2, y2)
                if _clip(u1, v1, u2, v2, hw, hh):
                    tot += wt
                    nd += 1
    for x1, y1, x2, y2 in pg.own_segs:
        u1, v1 = loc(x1, y1)
        u2, v2 = loc(x2, y2)
        if _clip(u1, v1, u2, v2, hw, hh):
            tot += W_OWN
            no += 1
    for b in pg.own_boxes:
        bc = _box_corners(*b)
        hit = any(_clip(*loc(*bc[i]), *loc(*bc[(i + 1) % 4]), hw, hh) for i in range(4))
        u, v = loc(b[0], b[1])
        inside = abs(b[4]) < 1 and abs(cx - b[0]) <= b[2] / 2 and abs(cy - b[1]) <= b[3] / 2   # 前の箱の中にすっぽり入る（札が式の箱の中に入るのを防ぐ）
        if hit or inside or (abs(u) <= hw and abs(v) <= hh):
            tot += W_BOX
            nb += 1
    return (tot, nd, no, nb) if detail else tot


def best(pg, w, h, cands, near=None, margin=2):
    """cands: (cx, cy, ang, 罰点) の中から、隠す線が一番少ない所。margin：図面枠の線から離す幅（pt）"""
    bestv = None
    free = None          # 何も隠さない候補のうち、罰点（＝線からの遠さ）が一番小さい所（01 の【必須】33：隠れないぎりぎりの位置）
    for cx, cy, ang, pen in cands:
        fr = _pg_frame(pg)
        if cx - w / 2 < fr.x0 + margin or cx + w / 2 > fr.x1 - margin or cy - h / 2 < fr.y0 + margin or cy + h / 2 > fr.y1 - margin:
            if abs(ang) < 1:
                continue
        sc = score(pg, cx, cy, w, h, ang)
        v = sc + pen
        if near is not None and sc < 0.5 and pen <= near and (free is None or pen < free[0]):
            free = (pen, cx, cy, ang)
        if bestv is None or v < bestv[0]:
            bestv = (v, cx, cy, ang)
    if free is not None:
        return free
    if bestv is None:
        cx, cy, ang, pen = cands[0]
        bestv = (score(pg, cx, cy, w, h, ang) + pen, cx, cy, ang)
    return bestv


def box_size(s, size=MINSIZE, w=None, bold=False):
    size = max(size, MINSIZE)
    if w is None:
        w = max(tw(l, size, bold) for l in s.split("\n")) + 2 * PAD + 1
    lines = wrap(s.replace("\n　", ""), size, w - 2 * PAD, bold)
    return w, len(lines) * size * LH + 2 * PAD


def text_free(pg, s, region, pref, color=BLK, size=MINSIZE, w=None, step=6, border=True, keep_color=False):
    """注記の箱：region (x0,y0,x1,y1) の中で、pref (左上) に近く、線・文字を隠さない所に置く"""
    W_, H_ = box_size(s, size, w)
    x0, y0, x1, y1 = region
    cands = []
    y = y0
    while y + H_ <= y1:
        x = x0
        while x + W_ <= x1:
            cands.append((x + W_ / 2, y + H_ / 2, 0.0, 0.02 * (abs(x - pref[0]) + abs(y - pref[1]))))
            x += step
        y += step
    b = best(pg, W_, H_, cands)
    return pg.text(b[1] - W_ / 2, b[2] - H_ / 2, s, color, size, w=W_, border=border, keep_color=keep_color), b[0]


def report(pg, name):
    """文字の箱が隠している線の数（確かめ用）"""
    out = []
    boxes = list(pg.own_boxes)
    for i, b in enumerate(boxes):
        pg.own_boxes = boxes[:i] + boxes[i + 1:]
        v = score(pg, *b, detail=True)
        if v[0] > 0:
            out.append((round(v[0], 1), v[1], v[2], v[3], tuple(round(t) for t in b[:2])))
    pg.own_boxes = boxes
    return out


def line_pen(pg, p0, p1):
    """引出線 p0→p1 が、自分の文字の箱・線を横切る重み（文字を線で消さないため）"""
    v = 0.0
    for b in pg.own_boxes:
        cx, cy, w, h, ang = b
        a = math.radians(-ang)
        c, s_ = math.cos(a), math.sin(a)

        def loc(x, y):
            dx, dy = x - cx, y - cy
            return dx * c + dy * s_, -dx * s_ + dy * c
        if _clip(*loc(*p0), *loc(*p1), w / 2, h / 2):
            v += W_BOX
    for x1, y1, x2, y2 in pg.own_segs:
        # 端を共有する線（引出線の元の壁）は数えない
        if min(math.hypot(p0[0] - x, p0[1] - y) for x, y in ((x1, y1), (x2, y2))) < 1.0:
            continue
        d1 = (p1[0] - p0[0], p1[1] - p0[1])
        d2 = (x2 - x1, y2 - y1)
        den = d1[0] * d2[1] - d1[1] * d2[0]
        if abs(den) < 1e-9:
            continue
        t = ((x1 - p0[0]) * d2[1] - (y1 - p0[1]) * d2[0]) / den
        u = ((x1 - p0[0]) * d1[1] - (y1 - p0[1]) * d1[0]) / den
        if 0.02 < t < 0.98 and 0 <= u <= 1:
            v += 10.0
    return v


def lead_end(cx, cy, w, h, ang, p0):
    cs = _box_corners(cx, cy, w, h, ang)
    mids = [((cs[i][0] + cs[(i + 1) % 4][0]) / 2, (cs[i][1] + cs[(i + 1) % 4][1]) / 2) for i in range(4)]
    return min(mids, key=lambda q: math.hypot(q[0] - p0[0], q[1] - p0[1]))


# ---------------- CAD 求積の頁：描いた記録（Pg.rec）から DXF を書く（01 の 3.5・【必須】43） ----------------
_ACI = {1: (1, 0, 0), 2: (1, 1, 0), 3: (0, 1, 0), 4: (0, 1, 1), 5: (0, 0, 1), 6: (1, 0, 1), 7: (0, 0, 0), 8: (0.5, 0.5, 0.5), 30: (1, 0.5, 0)}


def _aci(c):
    return min(_ACI, key=lambda k: sum((a - b) ** 2 for a, b in zip(_ACI[k], c)))


def _tc(c):
    return (int(c[0] * 255) << 16) + (int(c[1] * 255) << 8) + int(c[2] * 255)


def write_dxf(path, rec, S, X0, Y1, head=None):
    """rec（頁の座標 pt）を実寸 mm の DXF に。S＝pt/mm（縮尺）。原点は図面枠の左下。"""
    M = lambda x, y: ((x - X0) / S, (Y1 - y) / S)
    with open(path, "w", encoding="cp932", errors="replace", newline="\r\n") as f:
        def wr(*kv):
            for k, v in zip(kv[::2], kv[1::2]):
                f.write(f"{k}\n{v}\n")

        def col(c):
            wr(62, _aci(c), 420, _tc(c))
        wr(0, "SECTION", 2, "ENTITIES")
        for e in rec:
            if e[0] == "poly":
                _, pts, c, w, closed, dashes, fill, op = e
                mm = [M(*p) for p in pts]
                if fill is not None and closed and len(mm) >= 3:
                    wr(0, "HATCH", 8, "FILL")
                    col(fill)
                    wr(10, 0, 20, 0, 30, 0, 210, 0, 220, 0, 230, 1, 2, "SOLID", 70, 1, 71, 0, 91, 1, 92, 2, 72, 0, 73, 1, 93, len(mm))
                    for x, y in mm:
                        wr(10, f"{x:.2f}", 20, f"{y:.2f}")
                    wr(97, 0, 75, 0, 76, 1, 98, 0)
                pp = mm + ([mm[0]] if closed else [])
                ly = "LINE_DASH" if dashes else "LINE"
                for i in range(len(pp) - 1):
                    (x1, y1), (x2, y2) = pp[i], pp[i + 1]
                    if abs(x1 - x2) + abs(y1 - y2) < 0.01:
                        continue
                    wr(0, "LINE", 8, ly)
                    col(c)
                    wr(10, f"{x1:.2f}", 20, f"{y1:.2f}", 11, f"{x2:.2f}", 21, f"{y2:.2f}")
            else:
                _, (x, y, w, h), lines, size, c, ang, border, bg = e
                cx, cy = x + w / 2, y + h / 2
                ca, sa = math.cos(math.radians(ang)), math.sin(math.radians(ang))
                R = lambda px, py: (cx + (px - cx) * ca + (py - cy) * sa, cy - (px - cx) * sa + (py - cy) * ca)
                if border:
                    bx = [R(x, y), R(x + w, y), R(x + w, y + h), R(x, y + h), R(x, y)]
                    for i in range(4):
                        (x1, y1), (x2, y2) = M(*bx[i]), M(*bx[i + 1])
                        wr(0, "LINE", 8, "TEXTBOX", 62, 7, 10, f"{x1:.2f}", 20, f"{y1:.2f}", 11, f"{x2:.2f}", 21, f"{y2:.2f}")
                yb = y + PAD + size * 0.95
                for ln in lines:
                    if ln:
                        X, Y = M(*R(x + PAD, yb))
                        wr(0, "TEXT", 8, "TEXT")
                        col(c)
                        wr(10, f"{X:.2f}", 20, f"{Y:.2f}", 40, f"{size * 0.8 / S:.1f}", 1, plain(ln), 50, f"{ang:.2f}")
                    yb += size * LH
        if head:
            wr(0, "TEXT", 8, "TEXT", 62, 7, 10, "0", 20, f"{-12 / S:.1f}", 40, f"{8 * 0.8 / S:.1f}", 1, head)
        wr(0, "ENDSEC", 0, "EOF")


def bake_pages(doc, idxs):
    """指定の頁だけ、注釈を頁の中身に焼き込む（CAD の図を印刷した PDF と同じ形）"""
    tmp = fitz.open()
    for i in idxs:
        tmp.insert_pdf(doc, from_page=i, to_page=i)
    tmp.bake(annots=True, widgets=True)
    for k, i in enumerate(idxs):
        doc.delete_page(i)
        doc.insert_pdf(tmp, from_page=k, to_page=k, start_at=i)


def word_boxes(page, display=True):
    """元図面の語の枠を、文字の基線（origin）・向き（dir）・大きさ・ascender/descender から作り直して返す：[(Rect, 語), ...]。
    PyMuPDF の get_text("words") は、逆向き（dir＝(-1,0) など）の文字で枠を基線の反対側に出す（縦に見える寸法で 6pt ほどずれる）。
    参照数値の赤枠（mark）・印と数字の位置の点検は、この枠を使う。display=True で表示の座標（rotation_matrix をかけた）。"""
    M = page.rotation_matrix if display else fitz.Matrix(1, 0, 0, 1, 0, 0)
    out = []
    for b in page.get_text("rawdict")["blocks"]:
        for ln in b.get("lines", []):
            dx, dy = ln["dir"]
            ux, uy = dy, -dx                      # 文字の「上」の向き（dir＝(1,0) で上＝(0,-1)）
            cur, pts = "", []

            def flush():
                if cur.strip() and pts:
                    xs = [p[0] for p in pts]
                    ys = [p[1] for p in pts]
                    out.append((fitz.Rect(min(xs), min(ys), max(xs), max(ys)) * M, cur.strip()))
            for sp in ln["spans"]:
                asc, desc, size = sp["ascender"], sp["descender"], sp["size"]
                for ch in sp["chars"]:
                    if ch["c"].isspace():
                        flush()
                        cur, pts = "", []
                        continue
                    ox, oy = ch["origin"]
                    r = fitz.Rect(ch["bbox"])
                    # 文字の進む向きの範囲は bbox のまま、上下の向きは基線から asc・desc で作る
                    a0 = (r.x0 - ox) * dx + (r.y0 - oy) * dy
                    a1 = (r.x1 - ox) * dx + (r.y1 - oy) * dy
                    for a in (a0, a1):
                        for v in (asc * size, desc * size):
                            pts.append((ox + dx * a + ux * v, oy + dy * a + uy * v))
                    cur += ch["c"]
            flush()
    return out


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
WIDTHS = (0, 0.5, 0.6, 0.8, 1.0, 1.2, 1.5, 1.6, 2.5)   # 3.3b の線の太さ（pt）。0 はラベル・数字の箱（ふち無し）。1.6：範囲の外形が図面の線に対して細すぎるとき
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
        熱橋の頁の題名に「見下げ」「見上げ」が無い（67。断面図・立面図の頁は除く）／熱橋の長さを上下2本にしている「×2」（02 の 2.9）／温度差係数の頁の題名が「温度差係数判定」でない（70）／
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
                ng.append(f"頁{n} 壁の頁に開口部番号の札「{first}」（68・91。開口部番号の拾いはしない）")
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
        if "熱橋" in title:
            for a, c in fts:
                if DOUBLE_TB.search(c):
                    ng.append(f"頁{n} 熱橋の長さを上下2本にしている「{c.split(chr(10))[0][:20]}」"
                              f"（取合い1か所につき1本。上下の住戸は ψ を按分。同じ取合いが2か所なら2つに分けて書く。02 の 2.9）")
                    break
        if "熱橋" in title and "見下げ" not in title and "見上げ" not in title and "断面" not in title and "立面" not in title \
                and not title.startswith("集計表"):   # 断面図・立面図の熱橋と、集計表の頁（図の無い長さの表）は見下げ／見上げが無い
            ng.append(f"頁{n} 熱橋の頁の題名に「見下げ図」か「見上げ図」が無い（67）：{title[:30]}")
        if "温度差係数" in title and "温度差係数判定" not in title:
            ng.append(f"頁{n} 温度差係数の頁の題名は「温度差係数判定」（70）：{title[:30]}")
    return list(dict.fromkeys(ng)), list(dict.fromkeys(warn))


FLOOR_KIND = re.compile(r"外気(に接する)?床|^(床|土間床|その他の床|一般の床)([\s（(①-⑳0-9]|$)")


# 住戸ごとの色分け（床面積の頁。01 の【必須】79「101〜104 の共同住宅なら4色。似た色を隣に置かない」）。
# 色相を 45 度ずつずらした 8 色（塗りは透け 0.35〜0.5 で使う）。線は同じ色相の濃い色。
UNIT_PALETTE = [
    ((1.0, 0.6, 0.6), (0.85, 0.1, 0.1)),    # 0 赤
    ((1.0, 0.8, 0.5), (0.9, 0.5, 0.0)),     # 1 橙
    ((1.0, 0.95, 0.5), (0.7, 0.6, 0.0)),    # 2 黄
    ((0.6, 0.9, 0.6), (0.0, 0.55, 0.0)),    # 3 緑
    ((0.55, 0.9, 0.9), (0.0, 0.55, 0.6)),   # 4 水色
    ((0.6, 0.7, 1.0), (0.1, 0.2, 0.9)),     # 5 青
    ((0.8, 0.65, 1.0), (0.45, 0.15, 0.8)),  # 6 紫
    ((1.0, 0.7, 1.0), (0.8, 0.1, 0.7)),     # 7 桃
]
UNIT_NAME = re.compile(r"([1-9][0-9]{2})\s*(?:号室|住戸)|住戸\s*([0-9]{1,3}|[A-Z])(?![0-9A-Za-z])")  # 101号室・101住戸・住戸1・住戸A（寸法の 610 は数えない）


def _hue_gap(a, b, n=len(UNIT_PALETTE)):
    d = abs(a - b) % n
    return min(d, n - d)


def unit_colors(units, neighbors=None):
    """住戸の名前の並び units（例 ["101","102","103","104"]）に、UNIT_PALETTE の色を割り当てる（01 の【必須】79）。
    neighbors：{住戸: [隣の住戸, …]}（壁・床で接する住戸）。無ければ並びの前後を隣とみなす。
    使っていない色の中から、隣どうしの色相の差がいちばん大きくなる色を選ぶ（住戸の数だけ色を使い、似た色を隣に置かない）。
    返り値：{住戸: (塗り, 線)}。9戸以上は色を使い回すが、隣どうしは同じ色にしない。"""
    units = list(units)
    if neighbors is None:
        neighbors = {u: [v for v in (units[i - 1] if i > 0 else None, units[i + 1] if i + 1 < len(units) else None) if v]
                     for i, u in enumerate(units)}
    pick = {}
    n = len(UNIT_PALETTE)
    for u in units:
        near = [pick[v] for v in neighbors.get(u, []) if v in pick]
        used = set(pick.values())

        def score(c):
            gap = min([_hue_gap(c, k) for k in near] or [n])
            return (c not in used, gap, -c)
        pick[u] = max(range(n), key=score)
    return {u: UNIT_PALETTE[c] for u, c in pick.items()}


def checkback_72_76(path_or_doc):
    """見た目の決まり（01 の【必須】72〜76）のうち道具で見られるものを見る。返り値 (ng, warn)：[文字列]。
    NG：「面積 CAD求積」などの CAD求積の説明の箱に枠がある（72）／
        床の頁の図の中に「外気床」「床」など床の種類の札（74：凡例の色分けで示すので、図には寸法と求積番号だけ。凡例の文字＝地無しは除く）
        1頁に説明の箱（2行以上か 25 字以上。式の箱・凡例・備考・題名は除く）が3つ以上（76・80：1つの箱にまとめて改行で整理。2回目の指摘なので NG）／
        壁・床の頁で文字の箱が10個以上あるのに、白地の箱がある（77：注釈が多い頁は bg=False にして拾い線に近づける）
    注意：床面積の頁で、住戸の名前（101号室・住戸1 など）が2つ以上あるのに、塗りの色が住戸の数より少ない（79：住戸ごとに色分け。unit_colors）
    文字の箱どうしの重なり（73）は check_hiroi_all の annot_layout が NG にする。引出線（75）・寸法線（78）は目で見る。"""
    doc = fitz.open(path_or_doc) if isinstance(path_or_doc, str) else path_or_doc
    ng, warn = [], []
    for i, page in enumerate(doc):
        n = i + 1
        notes = 0
        tit, n_ft, n_white, units, fills = [], 0, 0, set(), set()
        n_decl = 0
        for a in page.annots():
            if a.type[1] in ("Polygon", "Square") and (a.colors or {}).get("fill"):
                fills.add(tuple(round(x, 2) for x in a.colors["fill"]))
            if a.type[1] != "FreeText":
                continue
            c = (a.info.get("content") or "").replace(chr(13), chr(10)).strip()
            if not c or _ft_size(doc, a) >= 14:
                tit.append(c.replace(chr(10), " "))
                continue                     # 題名
            n_ft += 1
            bw_ = (a.border or {}).get("width") or 0
            is_formula = ("＝" in c and ("㎡" in c or "m" in c)) and bw_ > 0
            if list((a.colors or {}).get("stroke") or []) == [1.0, 1.0, 1.0] and not is_formula and bw_ <= 0:
                n_white += 1                 # ふち無しの札・寸法の地（/C）が白（ふちのある箱は白地にする決まり＝84・98② なので数えない）
            for m in UNIT_NAME.finditer(c):
                units.add(m.group(1) or m.group(2))
            mN = re.search(r"住戸の数\s*([0-9]+)", c)     # 「住戸の数 24」の形（番号だけの札は住戸と数えられないため）
            if mN:
                n_decl = max(n_decl, int(mN.group(1)))   # 札の名前と重ねて数えない
            first = c.split(chr(10))[0].strip()
            bw = (a.border or {}).get("width") or 0
            if "CAD求積" in c and ("とする" in c or "全て" in c or re.match(r"\s*面積\s*CAD求積\s*$", c)) and bw > 0:
                ng.append(f"頁{n} CAD求積の説明の箱「{first[:16]}」に枠がある（72。ふち 0 にする）")
            legend = not (a.colors or {}).get("stroke")   # 凡例の文字はふち無し・地無し（3.3b）。図の中の札は白地
            cad_area = re.search(r"[0-9]+\.[0-9]{2,3}\s*㎡", c) and not re.search(r"[×＝＋=+*]", c)   # CAD求積の範囲の面積の札「土間床 58.70㎡」（83）は床の種類の札と見ない
            if chr(10) not in c and len(c) <= 24 and FLOOR_KIND.search(c) and not legend and not cad_area and not c.startswith(("凡例", "拾い図")):
                ng.append(f"頁{n} 図の中に床の種類の札「{c[:16]}」（74。凡例の色分けで示すので、図には寸法と求積番号だけ）")
            if c.startswith(("凡例", "備考", "拾い図")) or ("＝" in c and ("㎡" in c or "m" in c or "×" in c)):
                continue
            if legend and chr(10) not in c:      # 凡例の行の文字（ふち無しの1行）は説明の箱と数えない
                continue
            if chr(10) in c or len(c) > 24:
                notes += 1
        title = " ".join(tit)
        if n_decl > len(units):
            units = {"#%d" % k for k in range(1, n_decl + 1)}
        if notes >= 3:
            ng.append(f"頁{n} 説明の箱が {notes} 個（76・80。1つの箱にまとめ、改行で整理する。2回目の指摘）")
        if ("壁" in title or "床" in title) and n_ft >= 10 and n_white:
            ng.append(f"頁{n} 文字の箱が {n_ft} 個ある頁に白地の箱が {n_white} 個（77。注釈が多い頁は bg=False にして、拾い線に近づける）")
        if "床面積" in title and len(units) >= 2 and len(fills) < len(units):
            warn.append(f"頁{n} 住戸 {len(units)} 戸（{'・'.join(sorted(units)[:6])}）に塗りの色が {len(fills)} 色"
                        "（79。住戸ごとに色分けし、隣に似た色を置かない。hiroi_lib.unit_colors）")
    return list(dict.fromkeys(ng)), list(dict.fromkeys(warn))


checkback_72_80 = checkback_72_76   # 77〜80 も見る（名前は前のまま使える）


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


# ---------------- 直した頁だけ描き直す（--頁 3,5 --前の版 <前の拾い図.pdf>）・描いた直後の点検 ----------------
# 案件のスクリプトの引数から取りのぞく（前からあるスクリプトの「引数は3つ」の決まりはそのまま使える）。
# 頁の番号は、このスクリプトが書き出す PDF の頁（1 枚目から数える。スクリプトが表紙の頁も書き出すなら、表紙が 1）。
ONLY = set()      # 描き直す頁（空なら全部）
PREV = ""         # 前の版の拾い図（描き直さない頁はここから写す）
SRC = []          # 下絵（copy_pages で開いたもの。描いた直後の点検の --base に使う）


def _pages_arg(t):
    out = set()
    for part in str(t).replace("、", ",").split(","):
        part = part.strip()
        if "-" in part:
            a, b = part.split("-", 1)
            out.update(range(int(a), int(b) + 1))
        elif part:
            out.add(int(part))
    return out


def _take_args(argv):
    global ONLY, PREV
    i = 1
    while i < len(argv):
        if argv[i] in ("--頁", "--pages") and i + 1 < len(argv):
            ONLY = _pages_arg(argv[i + 1])
            del argv[i:i + 2]
        elif argv[i] in ("--前の版", "--prev-hiroi") and i + 1 < len(argv):
            PREV = argv[i + 1]
            del argv[i:i + 2]
        else:
            i += 1
    if ONLY and not PREV:
        raise SystemExit("--頁 を使うときは --前の版 <前の拾い図.pdf> も付ける（描き直さない頁はそこから写す）")


_take_args(_sys.argv)


def want(n):
    """この頁（拾い図の頁・1 始まり）を描くか。--頁 が無ければ全部描く。案件のスクリプトは頁ごとに if H.want(n): で囲む。"""
    return not ONLY or n in ONLY


def merge_prev(doc):
    """描き直さない頁を、前の版の拾い図の同じ頁と入れ替える（注釈ごと写す。作業用の頁を消したあとに呼ぶ）。入れ替えた頁の数。"""
    if not ONLY:
        return 0
    if not os.path.exists(PREV):
        raise SystemExit(f"前の版の拾い図が無い：{PREV}")
    prev = fitz.open(PREV)
    if prev.page_count != doc.page_count:
        raise SystemExit(f"前の版の頁の数（{prev.page_count}）と今の頁の数（{doc.page_count}）が違う。頁を足した・減らしたときは全部描き直す（--頁 を付けない）")
    bad = sorted(n for n in ONLY if n < 1 or n > doc.page_count)
    if bad:
        raise SystemExit(f"--頁 の番号が頁の外：{bad}")
    k = 0
    for i in range(doc.page_count):
        if (i + 1) in ONLY:
            continue
        doc.delete_page(i)
        doc.insert_pdf(prev, from_page=i, to_page=i, start_at=i)
        k += 1
    print("前の版から写した頁:", k, "／描き直した頁:", ",".join(str(n) for n in sorted(ONLY)))
    for w in cross_values(doc):
        print("注意", w)
    return k


_VAL = re.compile(r"H\s*=\s*([0-9][0-9,]*)")


def cross_values(doc):
    """描き直した頁と前の版から写した頁で、高さの札（H=…）の値の組が食い違う所（直した値をほかの頁も使っていないかの注意）。"""
    def vals(i):
        out = set()
        for a in doc[i].annots() or []:
            out.update(x.replace(",", "") for x in _VAL.findall(a.info.get("content", "") or ""))
        return out
    new = set().union(*[vals(n - 1) for n in ONLY]) if ONLY else set()
    old = set().union(*[vals(i) for i in range(doc.page_count) if (i + 1) not in ONLY])
    if new and old and (old - new):
        return [f"前の版から写した頁に、描き直した頁に無い高さ H={','.join(sorted(old - new))} がある。直した値をその頁でも使っていれば、その頁も --頁 に入れて描き直す"]
    return []


CHECK = []        # 描いた直後の点検に足す引数（案件のスクリプトで H.CHECK = ["--type", "戸建", "--no-kyuseki", "理由"] など）


def check_after(out):
    """描いた直後に、機械の点検（check_hiroi_all.py）をまとめて流す。目で見るのはこのあと（NG を先に直す）。終了コードを返す。"""
    import subprocess
    if os.environ.get("HIROI_NO_CHECK"):
        return 0
    me = os.path.join(os.path.dirname(os.path.abspath(__file__)), "check_hiroi_all.py")
    args = [_sys.executable, "-I", me, out]
    for b in dict.fromkeys(SRC):
        args += ["--base", b]
    if PREV:
        args += ["--prev", PREV]
    args += list(CHECK)
    print("―― 描いた直後の点検（機械）――")
    r = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace")
    lines = (r.stdout + r.stderr).strip().splitlines()
    ng = [x for x in lines if x.startswith("NG")]
    for x in (ng[:30] if ng else lines[-5:]):
        print(x)
    if ng:
        print(f"NG {len(ng)} 件：目で見る前に、先にこれを直して描き直す（直した頁だけなら --頁 と --前の版）")
    return r.returncode
