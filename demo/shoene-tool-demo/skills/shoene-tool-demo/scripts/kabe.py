# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""省エネ計算 自動ツール 体験版：平面図 PDF 1枚から、外壁拾い図（PDF・注釈で描く。方位ごとの面積の式つき）を作る（集計表は作らない）。

使い方:
  python kabe.py base  <平面図.pdf> <頁> <下図.pdf>        … 使う頁だけを写してグレースケールにした下図を作る（頁の回転も直す）
  python kabe.py lines <下図.pdf>                          … 長い直線・寸法の数字・通り芯の記号・方位記号の手がかりを座標つきで出す
  python kabe.py make  <壁.json> <下図.pdf> <出力フォルダ>   … 外壁拾い図.pdf を作る（最後に check もする）
  python kabe.py check <出力フォルダ>                       … 渡す前の点検：拾い図が1つか（階ごとの別ファイル・下図の複製・集計表は NG）

座標（pt）：頁の左上が原点、右が x＋、下が y＋。lines が出す座標と同じ。
壁.json の形:
{
  "名前": "1階平面図",                                     … 図面の図名
  "通り芯": {"x": [[x_pt, 位置mm], [x_pt, 位置mm]],          … 縦の通り芯2本の x 座標と、その位置（寸法の数字を足して出した mm）
            "y": [[y_pt, 位置mm], [y_pt, 位置mm]]},         … 横の通り芯2本の y 座標と、その位置（mm。下へ増やす）
  "外周": [[X, Y], ...],                                     … 壁心の角（mm・寸法の数字から）。外周をひと回りする順。最後の点は最初に戻さない
                                                              建物が2つ以上あるときは [[[X, Y], ...], [[X, Y], ...]]
  "北": 30,                                                  … 真北が、図面の上向きから時計回りに何度か
  "方位記号": {"中心": [x, y], "半径": 30},                  … 図面に方位記号があるとき（方位確認の頁を作る）。無ければ null
  "高さ": {"扱い": "仮数値", "mm": 3000},                    … 扱い：仮数値（3000）／なし（高さ・面積を書かない）／指定（mm を入れる）
  "開口部": [{"外周": 1, "辺": 1, "記号": "AW1", "幅mm": 1650, "高さmm": 1100, "数": 1}],  … 差し引くときだけ（無ければ空の配列）
  "縮尺で測った辺": []                                       … 寸法の数字が無く、縮尺で測った辺の番号（[1, 3] や 外周が2つ以上なら ["1-2"]）
}
1枚の図面に複数の階（1階平面図・2階平面図…）が並んでいるときは、階ごとに分けて make しない。
「階」に階ごとの 名前・通り芯・外周（と、階で違えば 高さ・開口部・縮尺で測った辺）を並べ、1回の make で
1つの拾い図（同じ下図の1頁に全部の階）にする。北・方位記号は紙に1つなので上に書く:
{
  "名前": "平面図（1階〜2階）", "北": 30, "方位記号": {...}, "高さ": {"扱い": "仮数値", "mm": 3000},
  "階": [{"階名": "1F", "名前": "1階平面図", "通り芯": {...}, "外周": [...]},
         {"階名": "2F", "名前": "2階平面図", "通り芯": {...}, "外周": [...], "高さ": {"扱い": "指定", "mm": 2700}}]
}
長さは寸法の数字（mm）から出す。図面上の距離は、点が線にのっているかを確かめるためだけに使う。
方位は壁の外向きで決める（8方位。真北から時計回り ±22.5° ごと）。
部品：pypdf（必須）。線を読むのは pdfplumber か PyMuPDF。画像の白黒化は Pillow。
"""
import datetime
import json
import math
import os
import re
import sys

DIRS = ["北", "北東", "東", "南東", "南", "南西", "西", "北西"]
RED, BLUE, MAG, GRN, ORG = (1, 0, 0), (0, 0, 1), (1, 0, 1), (0, 0.6, 0), (1, 0.5, 0)
PUR, TEAL, BRN = (0.5, 0, 0.7), (0, 0.55, 0.6), (0.6, 0.3, 0)
BLK, WHITE = (0, 0, 0), (1, 1, 1)
COLORS = {"北": BLUE, "北東": TEAL, "東": GRN, "南東": BRN, "南": RED, "南西": ORG, "西": MAG, "北西": PUR}
WALL_W = 2.5          # 外壁の線
DIM_SIZE = 6          # 図面の中の寸法
TEXT_SIZE = 8         # 本文・凡例
TITLE_SIZE = 16       # 題名
PAD = 2.5
DIM_PAD = 1.2
LH = 1.3


def fmt(v, nd=3):
    r = round(v, nd)
    s = ("%." + str(nd) + "f") % r
    return s.rstrip("0").rstrip(".") if "." in s else s


# ---------- 図面を読む ----------
def read_page(pdf):
    """[(x0, y0, x1, y1)], [(x0, y0, x1, y1, 文字)], (幅, 高さ)。読めなければ ([], [], 大きさ)。"""
    try:
        import pdfplumber
        with pdfplumber.open(pdf) as doc:
            pg = doc.pages[0]
            segs = [(l["x0"], l["top"], l["x1"], l["bottom"]) for l in pg.lines]
            for r in pg.rects:
                x0, y0, x1, y1 = r["x0"], r["top"], r["x1"], r["bottom"]
                segs += [(x0, y0, x1, y0), (x1, y0, x1, y1), (x1, y1, x0, y1), (x0, y1, x0, y0)]
            for c in pg.curves:
                pts = c.get("pts") or []
                for (ax, ay), (bx, by) in zip(pts, pts[1:]):
                    segs.append((ax, ay, bx, by))
            words = [(w["x0"], w["top"], w["x1"], w["bottom"], w["text"]) for w in pg.extract_words()]
            return segs, words, (pg.width, pg.height)
    except ImportError:
        pass
    try:
        import pymupdf as fitz
    except ImportError:
        try:
            import fitz
        except ImportError:
            from pypdf import PdfReader
            mb = PdfReader(pdf).pages[0].mediabox
            print("注意：pdfplumber も PyMuPDF も無いので、図面の線と文字を読めない（文字の置き場所を線とぶつからないように選べない）")
            return [], [], (float(mb.width), float(mb.height))
    doc = fitz.open(pdf)
    pg = doc[0]
    segs = []
    for d in pg.get_drawings():
        for it in d["items"]:
            if it[0] == "l":
                segs.append((it[1].x, it[1].y, it[2].x, it[2].y))
            elif it[0] == "re":
                r = it[1]
                segs += [(r.x0, r.y0, r.x1, r.y0), (r.x1, r.y0, r.x1, r.y1), (r.x1, r.y1, r.x0, r.y1), (r.x0, r.y1, r.x0, r.y0)]
            elif it[0] == "c":
                segs.append((it[1].x, it[1].y, it[4].x, it[4].y))
    words = [(w[0], w[1], w[2], w[3], w[4]) for w in pg.get_text("words")]
    return segs, words, (pg.rect.width, pg.rect.height)


def num_of(t):
    s = t.replace(",", "").replace("，", "")
    return int(s) if s.isdigit() else None


def dim_numbers(words):
    """図面の寸法の数字の集まり。縦書きの寸法も拾う：
    - 縦長の1語（下から上へ書いた寸法は「005,4」のように逆に読めることがある）は、逆から読んだ数も足す。
    - 1字ずつに分かれた縦書き（「4」「,」「5」「0」「0」が縦に並ぶ）は、上から・下からつないだ数を足す。"""
    out = {}
    for x0, y0, x1, y1, t in words:
        n = num_of(t)
        if n is not None:
            out.setdefault(n, "横")
        if re.fullmatch(r"[0-9,，]{3,}", t) and (y1 - y0) > (x1 - x0) * 1.5:
            r = num_of(t[::-1])
            if r is not None:
                out.setdefault(r, "縦")
    singles = sorted(((x0 + x1) / 2, y0, y1, t) for x0, y0, x1, y1, t in words if re.fullmatch(r"[0-9,，]", t))
    used = set()
    for i, (cx, ya, yb, t) in enumerate(singles):
        if i in used:
            continue
        col = [(ya, yb, t)]
        used.add(i)
        for j in range(i + 1, len(singles)):
            if j in used:
                continue
            cx2, ya2, yb2, t2 = singles[j]
            if abs(cx2 - cx) <= 1.5:
                col.append((ya2, yb2, t2))
                used.add(j)
        col.sort()
        run = [col[0]]
        for c in col[1:] + [None]:
            if c is not None and c[0] - run[-1][1] <= (run[-1][1] - run[-1][0]) * 0.8:
                run.append(c)
                continue
            txt = "".join(x[2] for x in run)
            for v in (txt, txt[::-1]):
                n = num_of(v)
                if n is not None and len(str(n)) >= 3:
                    out.setdefault(n, "縦")
            if c is not None:
                run = [c]
    return out


def cmd_lines(pdf):
    segs, words, (W, H) = read_page(pdf)
    minlen = max(W, H) * 0.04
    seen, out = set(), []
    for x0, y0, x1, y1 in segs:
        L = math.hypot(x1 - x0, y1 - y0)
        if L < minlen:
            continue
        k = tuple(round(v) for v in (min((x0, y0), (x1, y1)) + max((x0, y0), (x1, y1))))
        if k in seen:
            continue
        seen.add(k)
        out.append((L, x0, y0, x1, y1))
    out.sort(reverse=True)
    print("頁の大きさ：幅 %.1f × 高さ %.1f pt（左上が原点・下が y＋）" % (W, H))
    print("長い直線（長い順・上から 80 本）：")
    for L, x0, y0, x1, y1 in out[:80]:
        print("  (%.2f, %.2f) → (%.2f, %.2f)  長さ %.2f pt" % (x0, y0, x1, y1, L))
    nums = [w for w in words if num_of(w[4]) is not None and len(str(num_of(w[4]))) >= 3]
    print("寸法の数字（3けた以上・中心の座標）：")
    for x0, y0, x1, y1, t in nums[:200]:
        print("  %s  (%.2f, %.2f)%s" % (t, (x0 + x1) / 2, (y0 + y1) / 2, "  縦書き" if (y1 - y0) > (x1 - x0) * 1.5 else ""))
    tate = sorted(n for n, k in dim_numbers(words).items() if k == "縦" and len(str(n)) >= 3)
    if tate:
        print("縦書きの寸法の候補（逆から読んだ・1字ずつをつないだ数。画像で照らして使う）：" + "・".join("{:,}".format(n) for n in tate[:60]))
    grid = [w for w in words if re.fullmatch(r"[XYxyＸＹ][0-9０-９]{1,2}", w[4])]
    if grid:
        print("通り芯の記号：", "・".join("%s (%.1f, %.1f)" % (t, (a + c) / 2, (b + d) / 2) for a, b, c, d, t in grid[:40]))
    marks = [w for w in words if w[4] in ("N", "Ｎ", "北", "真北", "NORTH", "North")]
    for x0, y0, x1, y1, t in marks[:6]:
        cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
        cand = []
        for sx0, sy0, sx1, sy1 in segs:
            L = math.hypot(sx1 - sx0, sy1 - sy0)
            if not 12 <= L <= 150:
                continue
            for (nx, ny), (fx, fy) in (((sx0, sy0), (sx1, sy1)), ((sx1, sy1), (sx0, sy0))):
                d = math.hypot(nx - cx, ny - cy)
                if d < 30:
                    ang = math.degrees(math.atan2(nx - fx, -(ny - fy))) % 360
                    cand.append((d, L, ang, fx, fy))
        cand.sort()
        print("方位記号の手がかり：「%s」(%.1f, %.1f)" % (t, cx, cy) + ("　近くの線の向き（上から時計回り）：" + "・".join(
            "%.1f°（長さ %.0f pt・根元 %.0f, %.0f）" % (a, L, fx, fy) for d, L, a, fx, fy in cand[:4]) if cand else "　近くに線が見つからない"))


# ---------- 下図（使う頁だけ・グレースケール） ----------
def gray3(r, g, b):
    return 0.299 * r + 0.587 * g + 0.114 * b


def gray4(c, m, y, k):
    return max(0.0, 1.0 - min(1.0, 0.3 * c + 0.59 * m + 0.11 * y + k))


def cs_n(name, res):
    """色空間の成分数（3・4 なら灰色にする。1 はそのまま）。分からなければ None。"""
    from pypdf.generic import ArrayObject
    n = str(name)
    if n in ("/DeviceRGB", "/RGB", "/CalRGB"):
        return 3
    if n in ("/DeviceCMYK", "/CMYK"):
        return 4
    if n in ("/DeviceGray", "/G", "/CalGray"):
        return 1
    try:
        cs = res["/ColorSpace"].get_object()[n].get_object()
    except Exception:
        return None
    if isinstance(cs, ArrayObject):
        kind = str(cs[0])
        if kind == "/ICCBased":
            return int(cs[1].get_object().get("/N", 0)) or None
        if kind == "/CalRGB":
            return 3
        if kind == "/CalGray":
            return 1
    return None


def gray_stream(obj, res, reader):
    """内容の流れの色の命令を灰色に置き換えた bytes と、そのままにした色の命令の数。"""
    from pypdf.generic import ContentStream, FloatObject, NameObject, NumberObject
    cs = ContentStream(obj, reader)
    out, kept = [], 0
    mode = {"f": None, "s": None}
    for operands, op in cs.operations:
        if op in (b"rg", b"RG") and len(operands) == 3:
            out.append(([FloatObject(round(gray3(*map(float, operands)), 4))], b"g" if op == b"rg" else b"G"))
        elif op in (b"k", b"K") and len(operands) == 4:
            out.append(([FloatObject(round(gray4(*map(float, operands)), 4))], b"g" if op == b"k" else b"G"))
        elif op in (b"cs", b"CS") and operands:
            n = cs_n(operands[0], res)
            key = "f" if op == b"cs" else "s"
            mode[key] = n
            out.append(([NameObject("/DeviceGray")] if n in (3, 4) else operands, op))
            if n not in (1, 3, 4):
                kept += 1
        elif op in (b"sc", b"scn", b"SC", b"SCN"):
            n = mode["f" if op in (b"sc", b"scn") else "s"]
            if n in (3, 4) and len(operands) == n and all(isinstance(v, (FloatObject, NumberObject)) for v in operands):
                v = list(map(float, operands))
                out.append(([FloatObject(round(gray3(*v) if n == 3 else gray4(*v), 4))], op))
            else:
                out.append((operands, op))
        else:
            out.append((operands, op))
    cs.operations = out
    return cs.get_data(), kept


def set_stream(xobj, data):
    from pypdf.generic import NameObject
    try:
        xobj.set_data(data)
    except Exception:
        for k in ("/Filter", "/DecodeParms"):
            if k in xobj:
                del xobj[NameObject(k)]
        xobj._data = data


def gray_forms(res, reader, seen):
    """Form XObject の中も灰色にする（入れ子も）。そのままにした色の命令の数。"""
    kept = 0
    try:
        xo = res["/XObject"].get_object()
    except Exception:
        return 0
    for name in list(xo.keys()):
        x = xo[name].get_object()
        if id(x) in seen or x.get("/Subtype") != "/Form":
            continue
        seen.add(id(x))
        xres = x.get("/Resources")
        xres = xres.get_object() if xres is not None else res
        data, k = gray_stream(x, xres, reader)
        set_stream(x, data)
        kept += k + gray_forms(xres, reader, seen)
    return kept


def cmd_base(src, page_no, out):
    from pypdf import PdfReader, PdfWriter, Transformation
    from pypdf.generic import NameObject, RectangleObject
    reader = PdfReader(src)
    i = int(page_no) - 1
    if not 0 <= i < len(reader.pages):
        sys.exit("止めた：頁 %s が無い（全部で %d 頁）" % (page_no, len(reader.pages)))
    wr = PdfWriter()
    pg = wr.add_page(reader.pages[i])
    if "/Annots" in pg:
        n = len(pg["/Annots"])
        del pg[NameObject("/Annots")]
        print("元の注釈 %d 個は下図に写さなかった" % n)
    rot = int(pg.get("/Rotate", 0) or 0) % 360
    if rot:
        pg.transfer_rotation_to_content()
        print("頁の回転（%d°）を中身に移した（見たままの向きで座標を取れる）" % rot)
    box = pg.cropbox
    llx, lly, urx, ury = float(box.left), float(box.bottom), float(box.right), float(box.top)
    if abs(llx) > 0.01 or abs(lly) > 0.01:
        pg.add_transformation(Transformation().translate(-llx, -lly))
    rect = RectangleObject([0, 0, urx - llx, ury - lly])
    pg.mediabox = rect
    pg.cropbox = rect
    for k in ("/TrimBox", "/BleedBox", "/ArtBox"):
        if k in pg:
            del pg[NameObject(k)]
    res = pg["/Resources"].get_object() if "/Resources" in pg else {}
    contents = pg.get_contents()
    kept = 0
    if contents is not None:
        data, kept = gray_stream(contents, res, wr)
        from pypdf.generic import DecodedStreamObject
        s = DecodedStreamObject()
        s.set_data(data)
        pg.replace_contents(s)
    kept += gray_forms(res, wr, set())
    imgs, bad = 0, []
    try:
        for img in pg.images:
            try:
                pil = img.image
                if pil.mode not in ("L", "1", "LA"):
                    img.replace(pil.convert("L"))
                imgs += 1
            except Exception as e:
                bad.append("%s（%s）" % (img.name, e.__class__.__name__))
    except Exception as e:
        bad.append("画像を読めない（%s）" % e.__class__.__name__)
    wr.compress_identical_objects() if hasattr(wr, "compress_identical_objects") else None
    with open(out, "wb") as f:
        wr.write(f)
    print("下図：%s（%.0f × %.0f pt・画像 %d 個を灰色に）" % (out, urx - llx, ury - lly, imgs))
    if kept or bad:
        print("注意：灰色にできなかった色が残るかもしれない（特別な色空間 %d か所・画像 %s）。画像にして目で見る" % (kept, "・".join(bad) or "なし"))


# ---------- 計算 ----------
def inside(pt, poly):
    x, y = pt
    c = False
    n = len(poly)
    for i in range(n):
        (x1, y1), (x2, y2) = poly[i], poly[(i + 1) % n]
        if (y1 > y) != (y2 > y) and x < (x2 - x1) * (y - y1) / (y2 - y1) + x1:
            c = not c
    return c


def direction(az):
    return DIRS[int(((az % 360) + 22.5) // 45) % 8]


def mapping(spec):
    g = spec["通り芯"]
    (xa, ma), (xb, mb) = g["x"]
    (ya, na), (yb, nb) = g["y"]
    if ma == mb or na == nb:
        sys.exit("止めた：通り芯の2本の位置（mm）が同じ")
    sx = (float(xb) - float(xa)) / (float(mb) - float(ma))
    sy = (float(yb) - float(ya)) / (float(nb) - float(na))
    if abs(abs(sx) - abs(sy)) / abs(sx) > 0.01:
        sys.exit("止めた：縦と横の縮尺が 1%% 以上違う（横 1mm＝%.5f pt・縦 1mm＝%.5f pt）。通り芯の座標か寸法を読み直す" % (sx, sy))

    def to_pt(X, Y):
        return (float(xa) + (float(X) - float(ma)) * sx, float(ya) + (float(Y) - float(na)) * sy)
    return to_pt, (abs(sx) + abs(sy)) / 2


def polys_of(spec):
    P = spec["外周"]
    if P and isinstance(P[0][0], (int, float)):
        P = [P]
    out = []
    for k, poly in enumerate(P, 1):
        poly = [(float(x), float(y)) for x, y in poly]
        if len(poly) < 3:
            sys.exit("止めた：外周 %d の角が 3 つより少ない" % k)
        if poly[0] == poly[-1]:
            poly = poly[:-1]
        out.append(poly)
    return out


def height_of(spec):
    h = spec.get("高さ") or {"扱い": "なし"}
    kind = h.get("扱い", "なし")
    if kind == "仮数値":
        return kind, float(h.get("mm") or 3000)
    if kind == "指定":
        if not h.get("mm"):
            sys.exit("止めた：高さを「指定」にしたのに mm が無い")
        return kind, float(h["mm"])
    return "なし", None


def floors_of(spec):
    """「階」があれば、階ごとの spec（上の 北・方位記号・高さ などを引き継ぐ）のリスト。無ければ spec 1つ。"""
    fl = spec.get("階")
    if not fl:
        return [dict(spec, 階名="")]
    out = []
    for i, f in enumerate(fl, 1):
        g = {k: v for k, v in spec.items() if k != "階"}
        g.update(f)
        g["階名"] = str(f.get("階名") or f.get("名前") or i)
        out.append(g)
    names = [g["階名"] for g in out]
    if len(set(names)) != len(names):
        sys.exit("止めた：階名が重なっている（%s）" % "・".join(names))
    return out


def compute(spec):
    """全部の階の辺を1つの表にする。返り値 (rows, scale, polys, to_pt（最初の階）)"""
    floors = floors_of(spec)
    rows, polys, scales, first = [], [], [], None
    kinds = set()
    for g in floors:
        r, sc, ps, tp = compute_one(g, g["階名"] if len(floors) > 1 else "")
        rows += r
        polys += ps
        scales.append(sc)
        kinds.add(height_of(g)[0] == "なし")
        first = first or tp
    if len(kinds) > 1:
        sys.exit("止めた：高さを書く階と書かない階が混ざっている（全部の階で 仮数値・指定 か、全部 なし にする）")
    if max(scales) / min(scales) > 1.01:
        print("注意：階によって縮尺が 1% 以上違う（%s）。通り芯の座標か寸法を読み直す" % "・".join("%.5f" % v for v in scales))
    return rows, sum(scales) / len(scales), polys, first


def compute_one(spec, kai=""):
    to_pt, scale = mapping(spec)
    north = float(spec.get("北", 0) or 0)
    kind, hmm = height_of(spec)
    polys = polys_of(spec)
    multi = len(polys) > 1
    sokutei = {str(x) for x in (spec.get("縮尺で測った辺") or [])}
    rows = []
    for k, poly in enumerate(polys, 1):
        ptpoly = [to_pt(*p) for p in poly]
        for i in range(len(poly)):
            a, b = poly[i], poly[(i + 1) % len(poly)]
            pa, pb = ptpoly[i], ptpoly[(i + 1) % len(poly)]
            Lmm = math.hypot(b[0] - a[0], b[1] - a[1])
            if Lmm == 0:
                sys.exit("止めた：外周 %d の %d 番目と次の点が同じ" % (k, i + 1))
            dx, dy = pb[0] - pa[0], pb[1] - pa[1]
            L = math.hypot(dx, dy)
            nx, ny = dy / L, -dx / L
            mx, my = (pa[0] + pb[0]) / 2, (pa[1] + pb[1]) / 2
            if inside((mx + nx * 0.5, my + ny * 0.5), ptpoly):
                nx, ny = -nx, -ny
            screen = math.degrees(math.atan2(nx, -ny)) % 360   # 図面の上向きから時計回り
            az = (screen - north) % 360
            length_m = Lmm / 1000
            h = hmm / 1000 if hmm else None
            nm = ("%d-%d" % (k, i + 1)) if multi else str(i + 1)
            rows.append({"階": kai, "外周": k, "辺": i + 1, "名": ("%s-%s" % (kai, nm)) if kai else nm, "縮尺": nm in sokutei,
                         "始点": pa, "終点": pb, "外向き": (nx, ny), "長さm": round(length_m, 3),
                         "方位角": round(az, 1), "方位": direction(az), "高さm": h,
                         "総面積": round(length_m * h, 2) if h else None, "開口部": 0.0, "開口の記号": []})
    for op in spec.get("開口部") or []:
        k, e = int(op.get("外周", 1)), int(op["辺"])
        r = next((r for r in rows if r["外周"] == k and r["辺"] == e), None)
        if r is None:
            sys.exit("止めた：%s開口部の 外周 %d・辺 %d が無い" % (("%s の" % kai) if kai else "", k, e))
        a = float(op["幅mm"]) * float(op["高さmm"]) / 1e6 * int(op.get("数", 1))
        r["開口部"] = round(r["開口部"] + a, 2)
        r["開口の記号"].append("%s×%d" % (op.get("記号", "?"), int(op.get("数", 1))))
    for r in rows:
        r["正味"] = round(r["総面積"] - r["開口部"], 2) if r["総面積"] is not None else None
        if r["正味"] is not None and r["正味"] < 0:
            sys.exit("止めた：辺 %s の開口部が壁より大きい" % r["名"])
    return rows, scale, polys, to_pt


# ---------- 注釈（PDF-XChange などで動かせる・消せる形） ----------
FONT_RES = "/SJ"


def is_half(ch):
    o = ord(ch)
    return o < 0x7F or 0xFF61 <= o <= 0xFF9F


RS, RE = "\x01", "\x02"   # 箱の中で赤にする文字の始めと終わり（計算書に入れる答え）


def red(s):
    return RS + s + RE


def plain(s):
    return s.replace(RS, "").replace(RE, "")


def tw(s, size):
    return sum((0.5 if is_half(ch) else 1.0) for ch in plain(s)) * size


def hexs(s):
    return "<" + s.encode("utf-16-be").hex().upper() + ">"


class Drawer:
    """1頁に注釈を足す。座標は頁の左上が原点（pt）。"""

    def __init__(self, writer, page, font_ref, segs, words, now):
        self.w, self.pg, self.font = writer, page, font_ref
        self.H = float(page.mediabox.height)
        self.W = float(page.mediabox.width)
        self.now = now
        self.n = 0
        self.boxes = [(a, b, c, d) for a, b, c, d, t in words]
        self.cell = 24.0
        self.grid = {}
        for s in segs:
            self._index(s)

    def _index(self, s):
        x0, y0, x1, y1 = s
        for gx in range(int(min(x0, x1) // self.cell), int(max(x0, x1) // self.cell) + 1):
            for gy in range(int(min(y0, y1) // self.cell), int(max(y0, y1) // self.cell) + 1):
                self.grid.setdefault((gx, gy), []).append(s)

    # 置き場所の点数（線の本数＋文字＋置いた箱。少ないほどよい）
    def score(self, x, y, w, h):
        if x < 6 or y < 6 or x + w > self.W - 6 or y + h > self.H - 6:
            return 1e9
        segs = set()
        for gx in range(int(x // self.cell), int((x + w) // self.cell) + 1):
            for gy in range(int(y // self.cell), int((y + h) // self.cell) + 1):
                segs.update(self.grid.get((gx, gy), []))
        v = 0.0
        for s in segs:
            if seg_hits(s, (x, y, x + w, y + h)):
                v += 1
        for a, b, c, d in self.boxes:
            if a < x + w and c > x and b < y + h and d > y:
                v += 3
        return v

    def pick(self, w, h, cands):
        best = None
        for cx, cy, pen in cands:
            v = self.score(cx - w / 2, cy - h / 2, w, h) + pen
            if best is None or v < best[0]:
                best = (v, cx, cy)
        return best

    def occupy(self, x0, y0, x1, y1):
        self.boxes.append((x0, y0, x1, y1))

    def occupy_line(self, pts):
        for a, b in zip(pts, pts[1:]):
            self._index((a[0], a[1], b[0], b[1]))

    # 低いところ
    def P(self, x, y):
        return "%.2f %.2f" % (x, self.H - y)

    def _add(self, subtype, rect, extra, ops, fonts=False):
        from pypdf.generic import (ArrayObject, DecodedStreamObject, DictionaryObject, FloatObject, NameObject,
                                   NumberObject, TextStringObject)
        x0, y0, x1, y1 = rect
        R = [x0, self.H - y1, x1, self.H - y0]
        self.n += 1
        ap = DecodedStreamObject()
        ap.update({NameObject("/Type"): NameObject("/XObject"), NameObject("/Subtype"): NameObject("/Form"),
                   NameObject("/BBox"): ArrayObject([FloatObject(round(v, 2)) for v in R])})
        if fonts:
            ap[NameObject("/Resources")] = DictionaryObject({NameObject("/Font"): DictionaryObject({NameObject(FONT_RES): self.font})})
        ap.set_data(ops.encode("latin-1"))
        d = DictionaryObject({NameObject("/Type"): NameObject("/Annot"), NameObject("/Subtype"): NameObject(subtype),
                              NameObject("/Rect"): ArrayObject([FloatObject(round(v, 2)) for v in R]),
                              NameObject("/F"): NumberObject(4),
                              NameObject("/NM"): TextStringObject("kabe-%04d" % self.n),
                              NameObject("/M"): TextStringObject(self.now),
                              NameObject("/CreationDate"): TextStringObject(self.now)})
        for k, v in extra.items():
            d[NameObject(k)] = v
        d[NameObject("/AP")] = DictionaryObject({NameObject("/N"): self.w._add_object(ap)})
        ref = self.w._add_object(d)
        if "/Annots" not in self.pg:
            self.pg[NameObject("/Annots")] = ArrayObject()
        self.pg["/Annots"].append(ref)
        return d

    @staticmethod
    def _col(c):
        from pypdf.generic import ArrayObject, FloatObject
        return ArrayObject([FloatObject(v) for v in c])

    @staticmethod
    def _bs(w, dash=None):
        from pypdf.generic import ArrayObject, DictionaryObject, FloatObject, NameObject
        d = DictionaryObject({NameObject("/Type"): NameObject("/Border"), NameObject("/W"): FloatObject(w),
                              NameObject("/S"): NameObject("/D" if dash else "/S")})
        if dash:
            d[NameObject("/D")] = ArrayObject([FloatObject(v) for v in dash])
        return d

    def polyline(self, pts, color, width, subject="外壁", dash=None, closed=False):
        from pypdf.generic import ArrayObject, FloatObject, TextStringObject
        xs, ys = [p[0] for p in pts], [p[1] for p in pts]
        m = width + 1
        rect = (min(xs) - m, min(ys) - m, max(xs) + m, max(ys) + m)
        verts = ArrayObject()
        for x, y in pts:
            verts += [FloatObject(round(x, 2)), FloatObject(round(self.H - y, 2))]
        ops = "q %.3f %.3f %.3f RG %.2f w 1 J 1 j %s" % (color + (width,) + (("[%s] 0 d " % " ".join("%g" % v for v in dash)) if dash else "",))
        ops += "%s m " % self.P(*pts[0]) + " ".join("%s l" % self.P(*p) for p in pts[1:]) + (" h" if closed else "") + " S Q"
        self.occupy_line(pts + ([pts[0]] if closed else []))
        return self._add("/Polygon" if closed else "/PolyLine", rect,
                         {"/Vertices": verts, "/C": self._col(color), "/BS": self._bs(width, dash),
                          "/Subj": TextStringObject(subject)}, ops)

    def arrow(self, a, b, color, width, subject="矢印"):
        """a→b の開いた矢印（矢じりは線）。"""
        from pypdf.generic import ArrayObject, FloatObject, NameObject, TextStringObject
        L = math.hypot(b[0] - a[0], b[1] - a[1])
        ux, uy = (b[0] - a[0]) / L, (b[1] - a[1]) / L
        hl = 7.0
        h1 = (b[0] - hl * ux + hl * 0.45 * uy, b[1] - hl * uy - hl * 0.45 * ux)
        h2 = (b[0] - hl * ux - hl * 0.45 * uy, b[1] - hl * uy + hl * 0.45 * ux)
        xs = [a[0], b[0], h1[0], h2[0]]
        ys = [a[1], b[1], h1[1], h2[1]]
        rect = (min(xs) - 2, min(ys) - 2, max(xs) + 2, max(ys) + 2)
        ops = "q %.3f %.3f %.3f RG %.2f w 1 J 1 j %s m %s l S %s m %s l %s l S Q" % (
            color + (width, self.P(*a), self.P(*b), self.P(*h1), self.P(*b), self.P(*h2)))
        self.occupy_line([a, b])
        return self._add("/Line", rect, {"/L": ArrayObject([FloatObject(round(v, 2)) for v in (a[0], self.H - a[1], b[0], self.H - b[1])]),
                                         "/LE": ArrayObject([NameObject("/None"), NameObject("/OpenArrow")]),
                                         "/C": self._col(color), "/BS": self._bs(width),
                                         "/Subj": TextStringObject(subject)}, ops)

    def square(self, x0, y0, x1, y1, color, width, subject="基準"):
        from pypdf.generic import TextStringObject
        m = width / 2
        ops = "q %.3f %.3f %.3f RG %.2f w %.2f %.2f %.2f %.2f re S Q" % (color + (width, x0, self.H - y1, x1 - x0, y1 - y0))
        self.occupy_line([(x0, y0), (x1, y0), (x1, y1), (x0, y1), (x0, y0)])
        return self._add("/Square", (x0 - m, y0 - m, x1 + m, y1 + m),
                         {"/C": self._col(color), "/BS": self._bs(width), "/Subj": TextStringObject(subject)}, ops)

    def text(self, x, y, s, color=BLK, size=TEXT_SIZE, border=0.0, bg=True, pad=PAD, angle=0.0, subject="文字", center=False):
        """左上 (x, y) から文字の箱。center=True か angle（時計回りの度）があれば (x, y) は箱の中心。返り値：箱 (x0, y0, x1, y1)。"""
        from pypdf.generic import FloatObject, NameObject, TextStringObject
        lines = s.split("\n")
        w = max(tw(l, size) for l in lines) + 2 * pad
        h = len(lines) * size * LH + 2 * pad - (LH - 1) * size
        if angle or center:
            cx, cy = x, y
            th = math.radians(angle)
            c, si = abs(math.cos(th)), abs(math.sin(th))
            bw, bh = w * c + h * si, w * si + h * c
            rect = (cx - bw / 2, cy - bh / 2, cx + bw / 2, cy + bh / 2)
        else:
            rect = (x, y, x + w, y + h)
            cx, cy = x + w / 2, y + h / 2
        # 箱の中身は、箱の中心を原点にして描き、回して置く
        ops = "q 1 0 0 1 %s cm " % self.P(cx, cy)
        if angle:
            th = math.radians(-angle)
            ops += "%.5f %.5f %.5f %.5f 0 0 cm " % (math.cos(th), math.sin(th), -math.sin(th), math.cos(th))
        if bg:
            ops += "1 1 1 rg %.2f %.2f %.2f %.2f re f " % (-w / 2, -h / 2, w, h)
        if border:
            ops += "0 0 0 RG %.2f w %.2f %.2f %.2f %.2f re S " % (border, -w / 2 + border / 2, -h / 2 + border / 2, w - border, h - border)
        ops += "BT %s %.2f Tf %.3f %.3f %.3f rg " % ((FONT_RES, size) + tuple(color))
        for k, l in enumerate(lines):
            ty = h / 2 - pad - size * 0.88 - k * size * LH
            ops += "1 0 0 1 %.2f %.2f Tm " % (-w / 2 + pad, ty)
            for part in re.split("(\x01[^\x02]*\x02)", l):
                if not part:
                    continue
                if part.startswith(RS):
                    ops += "1 0 0 rg %s Tj %.3f %.3f %.3f rg " % ((hexs(plain(part)),) + tuple(color))
                else:
                    ops += "%s Tj " % hexs(part)
        ops += "ET Q"
        self.occupy(*rect)
        da = "%.3f %.3f %.3f rg %s %.1f Tf" % (tuple(color) + (FONT_RES, size))
        extra = {"/Contents": TextStringObject(plain(s)), "/DA": TextStringObject(da), "/Subj": TextStringObject(subject),
                 "/BS": self._bs(border)}
        if bg:
            extra["/IC"] = self._col(WHITE)
        if angle and abs(angle % 90) < 0.01:
            extra["/Rotate"] = FloatObject(int(round(-angle)) % 360)
        self._add("/FreeText", rect, extra, ops, fonts=True)
        return rect

    def text_size(self, s, size, pad=PAD):
        lines = s.split("\n")
        return max(tw(l, size) for l in lines) + 2 * pad, len(lines) * size * LH + 2 * pad - (LH - 1) * size


def seg_hits(s, R):
    """線分 s が箱 R にかかるか（Liang–Barsky）。"""
    x0, y0, x1, y1 = s
    rx0, ry0, rx1, ry1 = R
    dx, dy = x1 - x0, y1 - y0
    t0, t1 = 0.0, 1.0
    for p, q in ((-dx, x0 - rx0), (dx, rx1 - x0), (-dy, y0 - ry0), (dy, ry1 - y0)):
        if p == 0:
            if q < 0:
                return False
        else:
            t = q / p
            if p < 0:
                if t > t1:
                    return False
                t0 = max(t0, t)
            else:
                if t < t0:
                    return False
                t1 = min(t1, t)
    return True


def make_font(writer):
    """和文の CID フォント（埋め込まない・平成角ゴシック W5。英数字は半角）。"""
    from pypdf.generic import (ArrayObject, DictionaryObject, FloatObject, NameObject, NumberObject,
                               TextStringObject)
    desc = DictionaryObject({NameObject("/Type"): NameObject("/FontDescriptor"), NameObject("/FontName"): NameObject("/HeiseiKakuGo-W5"),
                             NameObject("/Flags"): NumberObject(4),
                             NameObject("/FontBBox"): ArrayObject([NumberObject(v) for v in (-92, -250, 1010, 922)]),
                             NameObject("/ItalicAngle"): NumberObject(0), NameObject("/Ascent"): NumberObject(752),
                             NameObject("/Descent"): NumberObject(-221), NameObject("/CapHeight"): NumberObject(737),
                             NameObject("/StemV"): NumberObject(114)})
    cid = DictionaryObject({NameObject("/Type"): NameObject("/Font"), NameObject("/Subtype"): NameObject("/CIDFontType0"),
                            NameObject("/BaseFont"): NameObject("/HeiseiKakuGo-W5"),
                            NameObject("/CIDSystemInfo"): DictionaryObject({NameObject("/Registry"): TextStringObject("Adobe"),
                                                                            NameObject("/Ordering"): TextStringObject("Japan1"),
                                                                            NameObject("/Supplement"): NumberObject(2)}),
                            NameObject("/FontDescriptor"): writer._add_object(desc),
                            NameObject("/DW"): NumberObject(1000),
                            NameObject("/W"): ArrayObject([NumberObject(231), NumberObject(389), NumberObject(500)])})
    f = DictionaryObject({NameObject("/Type"): NameObject("/Font"), NameObject("/Subtype"): NameObject("/Type0"),
                          NameObject("/BaseFont"): NameObject("/HeiseiKakuGo-W5-UniJIS-UCS2-HW-H"),
                          NameObject("/Encoding"): NameObject("/UniJIS-UCS2-HW-H"),
                          NameObject("/DescendantFonts"): ArrayObject([writer._add_object(cid)])})
    return writer._add_object(f)


def copy_base_page(writer, src_page):
    """下図の頁をもう1枚（中身と資源は共有し、注釈は別）。"""
    from pypdf.generic import DictionaryObject, NameObject
    pg = writer.add_blank_page(float(src_page.mediabox.width), float(src_page.mediabox.height))
    for k in ("/Contents", "/Resources", "/Group"):
        if k in src_page:
            pg[NameObject(k)] = src_page.raw_get(k) if hasattr(src_page, "raw_get") else src_page[k]
    return pg


def paper(W, H):
    a, b = sorted((W, H))
    for name, (x, y) in (("A4", (595, 842)), ("A3", (842, 1191)), ("A2", (1191, 1684)), ("A1", (1684, 2384))):
        if abs(a - x) < 15 and abs(b - y) < 15:
            return name
    return None


def scale_text(scale_pt_per_mm, W, H):
    den = 72 / 25.4 / scale_pt_per_mm
    for d in (20, 30, 50, 60, 100, 150, 200, 250, 300, 400, 500, 600):
        if abs(den - d) / d < 0.03:
            p = paper(W, H)
            return "縮尺 1/%d%s" % (d, "（%s）" % p if p else "")
    return None


def title_at(dr, s, sub=None):
    """題名：右上か右下の、隠す線・文字がいちばん少ない所。"""
    w, h = dr.text_size(s, TITLE_SIZE)
    sw, sh = dr.text_size(sub, 9) if sub else (0, 0)
    W2, H2 = max(w, sw), h + (sh + 2 if sub else 0)
    cands = []
    for k in range(40):
        for m in range(14):
            x = dr.W - 24 - W2 - 6 * k
            cands.append((x + W2 / 2, 24 + 6 * m + H2 / 2, 0.02 * (k + m)))
            cands.append((x + W2 / 2, dr.H - 24 - 6 * m - H2 / 2, 0.02 * (k + m) + 0.01))
    v, cx, cy = dr.pick(W2, H2, cands)
    x, y = cx - W2 / 2, cy - H2 / 2
    dr.text(x, y, s, BLK, TITLE_SIZE, border=0.5, subject="題名")
    if sub:
        dr.text(x, y + h + 2, sub, BLK, 9, border=0, bg=False, subject="題名")
    return (x, y, x + W2, y + H2)


def legend_at(dr, items, near=None, head="凡例"):
    """凡例：見出し＋（色の線 30pt・右に文字）。items: (色, 文字, 種類) 種類＝"線"・"矢印"・"弧"・"字"。"""
    rows = len(items)
    lw = max(tw(t, TEXT_SIZE) for c, t, k in items) + 30 + 4 + 2 * PAD
    hw, hh = dr.text_size(head, 9)
    W2 = max(lw, hw) + 6
    H2 = hh + rows * 16 + 6
    cands = []
    for gx in range(0, int(dr.W), 18):
        for gy in range(0, int(dr.H), 18):
            pen = 0.0
            if near:
                pen = math.hypot(gx - near[0], gy - near[1]) / 400.0
            cands.append((gx + W2 / 2, gy + H2 / 2, pen))
    v, cx, cy = dr.pick(W2, H2, cands)
    x, y = cx - W2 / 2, cy - H2 / 2
    dr.text(x, y, head, BLK, 9, border=0, bg=True, subject="凡例")
    for i, (c, t, kind) in enumerate(items):
        yy = y + hh + 3 + i * 16
        if kind == "線":
            dr.polyline([(x + 3, yy + 7), (x + 33, yy + 7)], c, WALL_W, subject="凡例")
        elif kind == "細線":
            dr.polyline([(x + 3, yy + 7), (x + 33, yy + 7)], c, 1.5, subject="凡例")
        elif kind == "矢印":
            dr.arrow((x + 3, yy + 7), (x + 33, yy + 7), c, 1.4, subject="凡例")
        elif kind == "弧":
            pts = [(x + 3 + 30 * j / 12, yy + 11 - 7 * math.sin(math.pi * j / 12)) for j in range(13)]
            dr.polyline(pts, c, 0.8, subject="凡例")
        dr.text(x + 37, yy, t, c, TEXT_SIZE, border=0, bg=False, subject="凡例")
    return (x, y, x + W2, y + H2)


def edge_label(dr, r, txt, color):
    """壁の寸法：壁の向きに合わせて回し、外側の空いている所に置く（6pt・ふち無し・白地・線と同じ色）。"""
    (x1, y1), (x2, y2) = r["始点"], r["終点"]
    nx, ny = r["外向き"]
    phi = math.degrees(math.atan2(y2 - y1, x2 - x1))
    while phi >= 90:
        phi -= 180
    while phi < -90:
        phi += 180
    w, h = dr.text_size(txt, DIM_SIZE, DIM_PAD)
    th = math.radians(phi)
    bw, bh = w * abs(math.cos(th)) + h * abs(math.sin(th)), w * abs(math.sin(th)) + h * abs(math.cos(th))
    L = math.hypot(x2 - x1, y2 - y1)
    ux, uy = (x2 - x1) / L, (y2 - y1) / L
    mx, my = (x1 + x2) / 2, (y1 + y2) / 2
    cands = []
    half = bh / 2 * abs(ny) + bw / 2 * abs(nx)      # 箱の、外向きの方向の半分の幅
    for off in (5, 8, 12, 17):
        for along in (0, -0.15, 0.15, -0.3, 0.3):
            cx = mx + nx * (off + half) + ux * along * L
            cy = my + ny * (off + half) + uy * along * L
            cands.append((cx, cy, 0.05 * off + abs(along)))
    v, cx, cy = dr.pick(bw, bh, cands)
    dr.text(cx, cy, txt, color, DIM_SIZE, border=0, bg=True, pad=DIM_PAD, angle=phi, subject="寸法", center=True)


def arc_pts(c, R, a0, a1, n=24):
    """図面の上向きから時計回りの角度 a0→a1 の円弧の点。"""
    if a1 < a0:
        a1 += 360
    return [(c[0] + R * math.sin(math.radians(a0 + (a1 - a0) * j / n)),
             c[1] - R * math.cos(math.radians(a0 + (a1 - a0) * j / n))) for j in range(n + 1)]


def draw_houi(dr, spec, rows):
    """方位確認の頁：方位記号に赤枠・真北の線・方位ごとの外向きの矢印と円弧と角度・方位の表・凡例。"""
    m = spec["方位記号"]
    c = tuple(map(float, m["中心"]))
    r0 = float(m.get("半径", 25))
    north = float(spec.get("北", 0) or 0)
    dr.square(c[0] - r0 - 4, c[1] - r0 - 4, c[0] + r0 + 4, c[1] + r0 + 4, RED, 1.5, subject="方位の基準")
    # 方位角図は方位記号のそばの空いている所に（記号そのものを隠さない）
    groups = {}
    for r in rows:
        groups.setdefault(round(r["方位角"], 1), []).append(r)
    R = max(50.0, r0 * 1.8)
    S = 2 * R + 70
    cands = []
    for gx in range(0, int(dr.W), 15):
        for gy in range(0, int(dr.H), 15):
            cands.append((gx + S / 2, gy + S / 2, math.hypot(gx + S / 2 - c[0], gy + S / 2 - c[1]) / 300.0))
    v, cx, cy = dr.pick(S, S, cands)
    o = (cx, cy)
    nt = (o[0] + R * math.sin(math.radians(north)), o[1] - R * math.cos(math.radians(north)))
    dr.polyline([o, nt], RED, 1.5, subject="真北")
    obst_r, obst_p = [], [(o[0] + (nt[0] - o[0]) * j / 12, o[1] + (nt[1] - o[1]) * j / 12) for j in range(13)]
    for k, (az, rs) in enumerate(sorted(groups.items())):
        sc = (north + az) % 360
        tip = (o[0] + R * 0.95 * math.sin(math.radians(sc)), o[1] - R * 0.95 * math.cos(math.radians(sc)))
        dr.arrow(o, tip, BLUE, 1.4, subject="外向き")
        ra = R * (0.3 + 0.12 * (k % 5))
        dr.polyline(arc_pts(o, ra, north, sc), MAG, 0.8, subject="真北からの角度")
        lab = "%s %s°" % (rs[0]["方位"], fmt(az, 1))
        lw, lh = dr.text_size(lab, TEXT_SIZE)
        ex, ey = math.sin(math.radians(sc)), -math.cos(math.radians(sc))
        lx = tip[0] + ex * (lw / 2 + 4) - lw / 2
        ly = tip[1] + ey * (lh / 2 + 4) - lh / 2
        dr.text(lx, ly, lab, BLUE, TEXT_SIZE, border=0, bg=False, subject="方位")
        obst_r.append((lx, ly, lx + lw, ly + lh))
        obst_p.extend([(o[0] + (tip[0] - o[0]) * j / 12, o[1] + (tip[1] - o[1]) * j / 12) for j in range(13)])
        obst_p.extend(arc_pts(o, ra, north, sc, 90))
    # 「真北」の字：線のそばの候補から、矢印・円弧・方位の字に重ならない所に置く（「北 4.2°」と重ねない）
    nlw, nlh = dr.text_size("真北", TEXT_SIZE)
    ux, uy = math.sin(math.radians(north)), -math.cos(math.radians(north))
    lx_, ly_ = uy, -ux   # 線の左（反時計回り）の側
    cand = []
    for rr, side in ((0.6, 1), (1.0, 1), (1.0 + (nlh + 6) / R, 0), (1.05, -1), (0.35, 1), (1.3, 1), (1.3, -1)):
        off = (nlw / 2 + 5) if side else 0
        cx_ = o[0] + rr * R * ux + side * lx_ * off
        cy_ = o[1] + rr * R * uy + side * ly_ * off
        cand.append((cx_ - nlw / 2, cy_ - nlh / 2))

    def _free(x0, y0):
        x1, y1 = x0 + nlw, y0 + nlh
        if any(x0 - 2 <= px <= x1 + 2 and y0 - 2 <= py <= y1 + 2 for px, py in obst_p):
            return False
        return not any(x0 < r[2] and r[0] < x1 and y0 < r[3] and r[1] < y1 for r in obst_r)
    nx, ny = next((c for c in cand if _free(*c)), cand[0])
    dr.text(nx, ny, "真北", RED, TEXT_SIZE, border=0, bg=False, subject="真北")
    # 方位の表
    lines = ["方位の表（真北から時計回り・壁の外向き）"]
    for az, rs in sorted(groups.items()):
        lines.append("%s %s°：辺 %s" % (rs[0]["方位"], fmt(az, 1), "・".join(r["名"] for r in rs)))
    s = "\n".join(lines)
    w, h = dr.text_size(s, TEXT_SIZE)
    cands = [(gx + w / 2, gy + h / 2, math.hypot(gx - o[0], gy - o[1]) / 500.0) for gx in range(0, int(dr.W), 15) for gy in range(0, int(dr.H), 15)]
    v, tx, ty = dr.pick(w, h, cands)
    dr.text(tx - w / 2, ty - h / 2, s, BLK, TEXT_SIZE, border=0.5, subject="方位の表")
    legend_at(dr, [(RED, "真北", "細線"), (BLUE, "壁の外向き", "矢印"), (MAG, "真北から外向きまでの角度（時計回り）", "弧")], near=o)


def check_dims(rows, polys, words):
    """外周の幅・奥行き（mm）が、図面に書かれた寸法の数字にあるか。"""
    nums = set(dim_numbers(words))
    msgs = []
    for k, poly in enumerate(polys, 1):
        xs, ys = [p[0] for p in poly], [p[1] for p in poly]
        for name, v in (("幅", max(xs) - min(xs)), ("奥行き", max(ys) - min(ys))):
            v = int(round(v))
            if not nums:
                continue
            if v in nums:
                msgs.append(("外周 %d の%s %d mm：図面の寸法にある" % (k, name, v), True))
                continue
            big = sorted(n for n in nums if 100 <= n < v)
            pair = next(("{:,}＋{:,}".format(a, v - a) for a in reversed(big) if v - a <= a and (v - a) in nums), "")
            if pair:
                msgs.append(("外周 %d の%s %d mm：図面の寸法の %s で合う（出っ張り・へこみの分。画像で確かめる）" % (k, name, v, pair), True))
            else:
                msgs.append(("外周 %d の%s %d mm：図面の寸法に見つからない（寸法の足し算か角の位置を見直す）" % (k, name, v), False))
    return msgs


def cmd_make(spec_path, base_pdf, outdir):
    from pypdf import PdfReader, PdfWriter
    with open(spec_path, encoding="utf-8") as f:
        spec = json.load(f)
    rows, scale, polys, to_pt = compute(spec)
    kind, hmm = height_of(floors_of(spec)[0])
    os.makedirs(outdir, exist_ok=True)
    segs, words, (W, H) = read_page(base_pdf)
    reader = PdfReader(base_pdf)
    wr = PdfWriter()
    base = wr.add_page(reader.pages[0])
    font = make_font(wr)
    now = datetime.datetime.now().strftime("D:%Y%m%d%H%M%S")
    pages = []
    if spec.get("方位記号"):
        pages.append(("方位確認", base))
        pages.append(("外壁", copy_base_page(wr, base)))
    else:
        pages.append(("外壁", base))
    stext = scale_text(scale, W, H)
    for kind_pg, pg in pages:
        dr = Drawer(wr, pg, font, segs, words, now)
        if kind_pg == "方位確認":
            title_at(dr, "方位確認", "真北：図面の上向きから時計回りに %s°（方位記号から）" % fmt(float(spec.get("北", 0) or 0), 1))
            draw_houi(dr, spec, rows)
            continue
        fl = floors_of(spec)
        nm = spec.get("名前") or ""
        if len(fl) > 1 and not nm:
            nm = "・".join(g.get("名前") or g["階名"] for g in fl)
        title_at(dr, "拾い図 外壁", "%s%s" % (nm, ("　" + stext) if stext else ""))
        # 外壁：辺ごとに方位の色で（ポリライン 2.5pt）
        for r in rows:
            dr.polyline([r["始点"], r["終点"]], COLORS[r["方位"]], WALL_W, subject="外壁 %s" % r["方位"])
        for r in rows:
            txt = fmt(r["長さm"]) + ("(H=%s)" % fmt(r["高さm"]) if r["高さm"] else "") + ("※縮尺" if r["縮尺"] else "")
            edge_label(dr, r, txt, COLORS[r["方位"]])
        used = [d for d in DIRS if any(r["方位"] == d for r in rows)]
        items = [(COLORS[d], "外壁 %s" % d, "線") for d in used]
        cen = (sum(p[0] for r in rows for p in (r["始点"],)) / len(rows), sum(p[1] for r in rows for p in (r["始点"],)) / len(rows))
        lb = legend_at(dr, items, near=(cen[0] + 300, cen[1]))
        # 計算式の箱：1行を「凡例名 計算式＝答え」（答えは赤）。位置・長さは図面で示しているので書き直さない
        notes = []
        for d in used:
            rd = [r for r in rows if r["方位"] == d]
            if hmm:
                parts = []
                for h in sorted({r["高さm"] for r in rd}):
                    Ls = [fmt(r["長さm"]) for r in rd if r["高さm"] == h]
                    parts.append(("(%s)" % "+".join(Ls) if len(Ls) > 1 else Ls[0]) + "×" + fmt(h))
                expr = "+".join(parts)
                ans = fmt(sum(r["総面積"] for r in rd), 2)
            else:
                expr = "+".join(fmt(r["長さm"]) for r in rd)
                ans = fmt(sum(r["長さm"] for r in rd))
            notes.append("外壁 %s %s＝%s" % (d, expr, red(ans)))
        kari = []
        for g in floors_of(spec):
            k_, h_ = height_of(g)
            if k_ == "仮数値" and "H=%s は仮数値" % fmt(h_ / 1000) not in kari:
                kari.append("H=%s は仮数値" % fmt(h_ / 1000))
        notes += kari
        if any(r["縮尺"] for r in rows):
            notes.append("※縮尺：寸法の数字が無く、縮尺で測った長さ（辺 %s）" % "・".join(r["名"] for r in rows if r["縮尺"]))
        s = "\n".join(notes)
        w, h = dr.text_size(s, TEXT_SIZE)
        cands = [(lb[0] + w / 2, lb[3] + 4 + h / 2 + 18 * k, 0.1 * k) for k in range(8)]
        cands += [(gx + w / 2, gy + h / 2, 5 + math.hypot(gx - lb[0], gy - lb[3]) / 300) for gx in range(0, int(dr.W), 18) for gy in range(0, int(dr.H), 18)]
        v, cx, cy = dr.pick(w, h, cands)
        dr.text(cx - w / 2, cy - h / 2, s, BLK, TEXT_SIZE, border=0.5, bg=True, subject="算定式")
    pdf_out = os.path.join(outdir, "外壁拾い図.pdf")
    with open(pdf_out, "wb") as f:
        wr.write(f)
    print("縮尺：1 mm ＝ %.5f pt%s" % (scale, ("（" + stext + "）") if stext else ""))
    for r in rows:
        print("辺 %s  %s（%.1f°）  長さ %.3f m%s%s" % (r["名"], r["方位"], r["方位角"], r["長さm"], "（縮尺で測った）" if r["縮尺"] else "",
              ("" if r["高さm"] is None else " × 高さ %.2f m ＝ %.2f ㎡  開口 %.2f ㎡  正味 %.2f ㎡" % (r["高さm"], r["総面積"], r["開口部"], r["正味"]))))
    tot = {}
    for r in rows:
        t = tot.setdefault(r["方位"], [0, 0])
        t[0] += r["長さm"]
        t[1] += r["正味"] or 0
    print("方位ごと：" + "・".join(("%s %.3f m" % (d, v[0])) + ("／正味 %.2f ㎡" % v[1] if kind != "なし" else "") for d, v in tot.items()))
    print("周の長さ %.3f m" % sum(r["長さm"] for r in rows))
    kais = []
    for r in rows:
        if r["階"] and r["階"] not in kais:
            kais.append(r["階"])
    if len(kais) > 1:
        print("階ごとの周の長さ：" + "・".join("%s %.3f m" % (k, sum(r["長さm"] for r in rows if r["階"] == k)) for k in kais)
              + "（結果を伝えるときはこの数字を使う。自分で足し直さない）")
    for msg, ok in check_dims(rows, polys, words):
        print(("確かめ：" if ok else "注意：") + msg)
    edge_on_lines(rows, segs)
    print("拾い図：" + pdf_out + "（%d 頁・注釈で描いた。PDF-XChange などで動かせる）" % len(pages))
    cmd_check(outdir, stop=False)


def cmd_check(outdir, stop=True):
    """渡す前の点検。拾い図は 外壁拾い図.pdf 1つ（方位確認の頁＋外壁の頁1つ）。集計表は作らない。
    階ごとに分けたファイル（外壁拾い図_1F.pdf など）・下図を写して増やした頁・集計表の Excel は NG（1枚の図面の全部の階を1つにまとめる）。"""
    import glob
    from pypdf import PdfReader
    ng = []
    pdfs = sorted(os.path.basename(f) for f in glob.glob(os.path.join(outdir, "*拾い図*.pdf")))
    xls = sorted(os.path.basename(f) for f in glob.glob(os.path.join(outdir, "*集計表*.xlsx")))
    if pdfs != ["外壁拾い図.pdf"]:
        ng.append("拾い図は 外壁拾い図.pdf 1つにする（今：%s）。階ごとの別ファイルにしない" % ("・".join(pdfs) or "無い"))
    if xls:
        ng.append("集計表は作らない（面積は拾い図の式の箱に出す。今：%s）" % "・".join(xls))
    f = os.path.join(outdir, "外壁拾い図.pdf")
    if os.path.exists(f):
        rd = PdfReader(f)
        kinds = []
        for pg in rd.pages:
            ts = [str(a.get_object().get("/Contents", "")) for a in (pg.get("/Annots") or [])]
            kinds.append("外壁" if "拾い図 外壁" in ts else "方位確認" if "方位確認" in ts else "?")
        if kinds.count("外壁") != 1 or len(kinds) > 2:
            ng.append("拾い図の頁は 方位確認（方位記号があるとき）と 外壁 の1頁ずつ（今：%s）。下図を写して階ごとの頁にしない" % "・".join(kinds))
    for m in ng:
        print("NG：" + m)
    if not ng:
        print("点検：OK（拾い図 1つ・外壁の頁 1つ）")
    elif stop:
        sys.exit(1)
    return not ng


def edge_on_lines(rows, segs):
    """なぞった辺の近く（壁の厚さの半分ほど）に、図面の線が平行に走っているか。"""
    if not segs:
        return
    bad = []
    for r in rows:
        (x1, y1), (x2, y2) = r["始点"], r["終点"]
        L = math.hypot(x2 - x1, y2 - y1)
        ux, uy = (x2 - x1) / L, (y2 - y1) / L
        cover = 0.0
        for sx0, sy0, sx1, sy1 in segs:
            sl = math.hypot(sx1 - sx0, sy1 - sy0)
            if sl < 3:
                continue
            vx, vy = (sx1 - sx0) / sl, (sy1 - sy0) / sl
            if abs(ux * vx + uy * vy) < 0.995:
                continue
            d = abs((sx0 - x1) * uy - (sy0 - y1) * ux)
            if d > 6:
                continue
            t0 = (sx0 - x1) * ux + (sy0 - y1) * uy
            t1 = (sx1 - x1) * ux + (sy1 - y1) * uy
            cover += max(0.0, min(L, max(t0, t1)) - max(0.0, min(t0, t1)))
        if cover < L * 0.5:
            bad.append(r["名"])
    if bad:
        print("注意：辺 %s のそばに図面の壁の線が見つからない（角の位置・通り芯の座標を見直す。画像で見る）" % "・".join(bad))
    else:
        print("確かめ：どの辺のそばにも図面の壁の線がある")


if __name__ == "__main__":
    a = sys.argv[1:]
    if len(a) == 4 and a[0] == "base":
        cmd_base(a[1], a[2], a[3])
    elif len(a) == 2 and a[0] == "lines":
        cmd_lines(a[1])
    elif len(a) == 4 and a[0] == "make":
        cmd_make(a[1], a[2], a[3])
    elif len(a) == 2 and a[0] == "check":
        cmd_check(a[1])
    else:
        sys.exit(__doc__)
