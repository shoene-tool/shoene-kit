# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""拾い図PDF（色分けした外壁の線）から、壁の長さ・方位・仕様（凡例の高さ・温度差係数）を読み出す。

使い方（references/05_拾い図から集計表入力.md の 2.1 参照）:
  python -I hiroi_walls.py <拾い図.pdf> --page 1 --scale 100 --up 北 --out <出力フォルダ>

  --up      図面の上が向いている方位（北/北東/東/南東/南/南西/西/北西）。
  --up-deg  図面の上の方位を角度で（真北から時計回りの度。例：真北が図面の上から右へ15.5°傾いている → -15.5）。
            指定すると --up より優先。斜めの壁の方位も、この角度から8方位に分ける。
  --source  線の読み方。auto（既定）＝PDF-XChange の注釈の線があれば注釈、無ければ図面の描画線。
            annots＝注釈だけ、drawings＝描画線だけ。
  --minw    描画線を壁とみなす太さ（pt。既定 4）
  --minw-annot 注釈の線（ポリライン・ポリゴン）を壁とみなす太さ（pt。既定 1.5）

出力:
  walls_segments.csv  線1本ごと（階・色・破線・方位・長さ・凡例・C・高さ）
  walls_grouped.csv   階×方位×仕様 でまとめた行（集計表の壁の行の下書き）
  walls.json          上の2つと凡例・寸法の読み取り結果
  walls_check.png     線に番号を振った確認用の画像（開口部の割り付けと人の確認に使う）

読み取りの考え方:
  - 注釈（2026-12-04 追加）：過去の拾い図は PDF-XChange の注釈（ポリライン 2〜3pt）で描かれている。
    ポリライン・ポリゴン・ラインの頂点を直接読む。塗りだけの図形（線の太さ 0）・矩形・寸法線・矢印は壁にしない。
    注釈の座標はページの回転前の座標なので、表示の向き（回転後）に直してから扱う。
  - 描画線：太い色線（線幅 >= minw、白・黒・灰以外）＝外壁。濃い色の破線は床下の壁など。
  - 長さ = 線の長さ(pt) × 25.4/72 × 縮尺。近くの寸法の数字（ページの文字とタイプライター注釈）に合わせる（±snap＋線の太さ分）。
    「7648(H=2425)」のような数字は、長さ 7648・高さ 2425 として読む。
  - 斜めの壁も読む。外向きは、その階の外壁の線で囲まれた形の外側（点の内外判定）。方位は外向きの角度から8方位。
  - 凡例：短い色線の右の文字（「RC H=300mm + W H=2030mm」「C＝1.0 ・基礎壁」など）、
    または「実線：日射有 C=1.0」「点線：日射無 C=0.7」のような線種の凡例。
読めないもの・あいまいなものは flag 欄に書く。flag のある行は画像で確かめてから使う。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import argparse, csv, json, math, os, re, sys

import pymupdf

DIRS8 = ["北", "北東", "東", "南東", "南", "南西", "西", "北西"]


def color_key(c):
    if not c:
        return None
    return tuple(round(x, 2) for x in c[:3])


def color_name(c):
    if max(c) - min(c) < 0.12:
        return "黒" if max(c) < 0.35 else ("灰" if max(c) < 0.85 else "白")
    names = {
        "赤": (1, 0, 0), "緑": (0, 0.8, 0), "青": (0, 0, 1), "紫": (0.5, 0, 0.5),
        "水色": (0.3, 0.9, 0.9), "橙": (1, 0.45, 0.1), "黄": (1, 1, 0), "黄緑": (0.6, 0.9, 0.4),
        "桃": (1, 0.75, 0.8),
    }
    return min(names.items(), key=lambda kv: sum((a - b) ** 2 for a, b in zip(kv[1], c)))[0]


def is_gray(c):
    return max(c) - min(c) < 0.12


def seg_len(p, q):
    return math.hypot(q[0] - p[0], q[1] - p[1])


def is_horiz(p, q):
    return abs(q[1] - p[1]) <= abs(q[0] - p[0]) * 0.02


def is_vert(p, q):
    return abs(q[0] - p[0]) <= abs(q[1] - p[1]) * 0.02


# ---------- 線を集める ----------
def extract_drawings(page, minw, rot):
    out = []
    for d in page.get_drawings():
        w = d.get("width") or 0
        col = color_key(d.get("color"))
        if col is None or w < minw * 0.5:
            continue
        dashed = bool(d.get("dashes")) and d.get("dashes") not in ("[] 0", "[] 0.0")
        for it in d["items"]:
            if it[0] == "l":
                p, q = it[1] * rot, it[2] * rot
            elif it[0] == "re":
                r = it[1] * rot
                if r.width > r.height * 6:
                    p, q = pymupdf.Point(r.x0, (r.y0 + r.y1) / 2), pymupdf.Point(r.x1, (r.y0 + r.y1) / 2)
                elif r.height > r.width * 6:
                    p, q = pymupdf.Point((r.x0 + r.x1) / 2, r.y0), pymupdf.Point((r.x0 + r.x1) / 2, r.y1)
                else:
                    continue
            else:
                continue
            p, q = (p.x, p.y), (q.x, q.y)
            if seg_len(p, q) < 1:
                continue
            out.append({"p": p, "q": q, "w": w, "color": col, "dashed": dashed, "src": "描画"})
    return out


def extract_annots(page, minw, rot):
    out = []
    for a in page.annots() or []:
        t = a.type[1]
        if t not in ("PolyLine", "Polygon", "Line"):
            continue
        if t == "Line":
            # 「ライン」だけ（矢印・寸法線＝計測ツールは除く）。熱橋や外壁を直線で描いた拾い図がある
            if a.line_ends != (0, 0) or "Measure" in page.parent.xref_object(a.xref):
                continue
        if t == "Polygon" and a.colors.get("fill"):
            # 塗りのある多角形は床・屋根の範囲（平面図に平行）で、壁ではない（壁は線、床・屋根は範囲）
            continue
        col = color_key(a.colors.get("stroke"))
        w = a.border.get("width")
        w = 1.0 if (w is None or w < 0) else w
        if col is None or w < minw:
            continue
        dashed = bool(a.border.get("dashes"))
        v = [pymupdf.Point(x, y) * rot for x, y in a.vertices]
        v = [(pt.x, pt.y) for pt in v]
        if t == "Polygon" and len(v) > 2:
            v = v + [v[0]]
        for i in range(len(v) - 1):
            if seg_len(v[i], v[i + 1]) < 1:
                continue
            out.append({"p": v[i], "q": v[i + 1], "w": w, "color": col, "dashed": dashed, "src": "注釈", "annot": a.xref, "kind": t})
    return out


def merge_collinear(segs, tol=1.5):
    """描画線のうち、同じ色・同じ線上でつながっている水平・垂直の線を1本にする（破線の細切れもまとめる）。斜めの線はそのまま。"""
    res, used = [], [False] * len(segs)
    for i, s in enumerate(segs):
        if used[i]:
            continue
        used[i] = True
        h, vv = is_horiz(s["p"], s["q"]), is_vert(s["p"], s["q"])
        if not (h or vv):
            res.append(dict(s))
            continue
        c = (s["p"][1] + s["q"][1]) / 2 if h else (s["p"][0] + s["q"][0]) / 2
        a, b = sorted([s["p"][0], s["q"][0]]) if h else sorted([s["p"][1], s["q"][1]])
        changed = True
        while changed:
            changed = False
            for j, t in enumerate(segs):
                if used[j] or t["color"] != s["color"] or t["dashed"] != s["dashed"]:
                    continue
                if (is_horiz(t["p"], t["q"]) if h else is_vert(t["p"], t["q"])) is False:
                    continue
                tc = (t["p"][1] + t["q"][1]) / 2 if h else (t["p"][0] + t["q"][0]) / 2
                if abs(tc - c) > tol:
                    continue
                ta, tb = sorted([t["p"][0], t["q"][0]]) if h else sorted([t["p"][1], t["q"][1]])
                gap = 6 if s["dashed"] else tol
                if ta <= b + gap and tb >= a - gap:
                    a, b = min(a, ta), max(b, tb)
                    used[j] = changed = True
        p, q = ((a, c), (b, c)) if h else ((c, a), (c, b))
        n = dict(s)
        n.update(p=p, q=q)
        res.append(n)
    return res


# ---------- 文字を集める ----------
def texts_on_page(page, rot):
    """ページの文字（行単位）とタイプライター注釈の文字を、表示の向きの座標で返す。"""
    out = []
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            txt = "".join(s["text"] for s in l["spans"]).strip()
            if txt:
                r = pymupdf.Rect(l["bbox"]) * rot
                out.append({"t": txt, "r": r, "src": "ページ"})
    for a in page.annots() or []:
        if a.type[1] != "FreeText":
            continue
        txt = (a.info.get("content") or "").strip()
        if not txt:
            continue
        r = a.rect * rot
        lines = [ln.strip() for ln in re.split(r"[\r\n]+", txt) if ln.strip()]
        # 複数行のタイプライターは、枠を行の数で上下に分ける（文字が横書きで表示される前提）
        hstep = (r.y1 - r.y0) / len(lines)
        for i, line in enumerate(lines):
            out.append({"t": line, "r": pymupdf.Rect(r.x0, r.y0 + hstep * i, r.x1, r.y0 + hstep * (i + 1)), "src": "注釈", "full": " ".join(lines)})
    return out


Z2H = str.maketrans("０１２３４５６７８９＝（）．，：", "0123456789=().,:")


def norm(t):
    return t.translate(Z2H).replace(" ", "").replace("　", "")


def numbers_from_texts(texts):
    nums = []
    for tx in texts:
        t = norm(tx["t"]).replace(",", "")
        cx, cy = (tx["r"].x0 + tx["r"].x1) / 2, (tx["r"].y0 + tx["r"].y1) / 2
        m = re.fullmatch(r"\(?H=(\d+)\)?(\d{3,5}(?:\.\d)?)|(\d{3,5}(?:\.\d)?)(?:\(H=(\d+)\))?(?:mm)?", t)
        if not m:
            continue
        if m.group(2):
            v, h = float(m.group(2)), int(m.group(1))
        else:
            v, h = float(m.group(3)), (int(m.group(4)) if m.group(4) else None)
        nums.append({"v": v, "h": h, "x": cx, "y": cy, "r": tx["r"], "t": tx["t"], "src": tx["src"]})
    return nums


def parse_spec(t):
    t2 = norm(t)
    rc = re.search(r"RCH?=?(\d+)", t2)
    wh = re.search(r"(?<![A-Z])WH?=?(\d+)", t2)
    c = re.search(r"C=(\d(?:\.\d+)?)", t2)
    return (int(rc.group(1)) if rc else 0, int(wh.group(1)) if wh else None, float(c.group(1)) if c else None)


def legend_items(segs, texts):
    """短い色線＋右の文字 を凡例として読む。"""
    items = []
    for s in segs:
        L = seg_len(s["p"], s["q"])
        if L > 40 or L < 8 or not is_horiz(s["p"], s["q"]):
            continue
        cy = (s["p"][1] + s["q"][1]) / 2
        right = max(s["p"][0], s["q"][0])
        cand = [tx for tx in texts if 0 <= tx["r"].x0 - right <= 25 and tx["r"].y0 - 3 <= cy <= tx["r"].y1 + 3]
        if not cand:
            continue
        # 横の近さ → 仕様（C= や H=）が書いてある行 → 縦の中心の近さ の順で選ぶ
        tx = min(cand, key=lambda tx: (round(tx["r"].x0 - right), 0 if parse_spec(tx["t"]) != (0, None, None) else 1,
                                       abs((tx["r"].y0 + tx["r"].y1) / 2 - cy)))
        full = tx.get("full", tx["t"])
        rc_h, w_h, c = parse_spec(full)
        items.append({"_s": s, "color": s["color"], "dashed": s["dashed"], "y": cy, "x": (s["p"][0] + right) / 2,
                      "text": full, "rc_h": rc_h, "w_h": w_h, "C": c, "kind": "色線"})
    return items


def linestyle_legend(texts):
    """「実線：日射有 C=1.0」「点線：日射無 C=0.7」のような線種の凡例。"""
    out = {}
    for tx in texts:
        t = norm(tx["t"])
        m = re.match(r"(実線|点線|破線)[:：]?(.*)", t)
        if m:
            rc_h, w_h, c = parse_spec(m.group(2))
            out[m.group(1) != "実線"] = {"text": tx["t"], "C": c, "rc_h": rc_h, "w_h": w_h}
    return out


def point_inside(pt, edges):
    x, y = pt
    inside = False
    for (x1, y1), (x2, y2) in edges:
        if (y1 > y) != (y2 > y):
            xi = x1 + (y - y1) * (x2 - x1) / (y2 - y1)
            if xi > x:
                inside = not inside
    return inside


def enclosed(pt, edges):
    """点の上下左右に線があるか（部屋ごとに囲んだ拾い図で、建物の内側かどうかを見る）。"""
    x, y = pt
    hit = {"l": False, "r": False, "u": False, "d": False}
    for (x1, y1), (x2, y2) in edges:
        if (y1 > y) != (y2 > y):
            xi = x1 + (y - y1) * (x2 - x1) / (y2 - y1)
            hit["r" if xi > x else "l"] = True
        if (x1 > x) != (x2 > x):
            yi = y1 + (x - x1) * (y2 - y1) / (x2 - x1)
            hit["d" if yi > y else "u"] = True
    return all(hit.values())


def dist_to_seg(pt, p, q):
    """点から線分への垂直距離と、線分上に投影が入るか。"""
    dx, dy = q[0] - p[0], q[1] - p[1]
    L2 = dx * dx + dy * dy
    t = ((pt[0] - p[0]) * dx + (pt[1] - p[1]) * dy) / L2
    px, py = p[0] + t * dx, p[1] + t * dy
    L = math.sqrt(L2)
    return math.hypot(pt[0] - px, pt[1] - py), -4 / L <= t <= 1 + 4 / L


def label_near(n, p, q, maxd=25):
    """数字の文字の枠が線の近くにあるか。戻り値：(線からの距離pt, 線上の位置0〜1) か None。"""
    dx, dy = q[0] - p[0], q[1] - p[1]
    L = math.hypot(dx, dy)
    ux, uy = dx / L, dy / L
    rr = n["r"]
    corners = ((rr.x0, rr.y0), (rr.x1, rr.y0), (rr.x0, rr.y1), (rr.x1, rr.y1))
    ts = [((cx - p[0]) * ux + (cy - p[1]) * uy) / L for cx, cy in corners]
    sd = [(cx - p[0]) * uy - (cy - p[1]) * ux for cx, cy in corners]
    d = 0.0 if min(sd) < 0 < max(sd) else min(abs(v) for v in sd)
    if d > maxd or max(ts) < -0.02 or min(ts) > 1.02:
        return None
    tc = ((n["x"] - p[0]) * ux + (n["y"] - p[1]) * uy) / L
    return d, min(max(tc, 0.0), 1.0)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("--page", type=int, default=1)
    ap.add_argument("--scale", type=float, default=75)
    ap.add_argument("--up", default="北", help="図面の上の方位")
    ap.add_argument("--up-deg", type=float, default=None, help="図面の上の方位（真北から時計回りの度）")
    ap.add_argument("--source", default="auto", choices=["auto", "annots", "drawings"])
    ap.add_argument("--minw", type=float, default=4)
    ap.add_argument("--minw-annot", type=float, default=1.5)
    # 出力先。指定が無いときは作業用の一時フォルダ（作業フォルダの直下に散らからないように）
    ap.add_argument("--out", default=os.path.join(os.environ.get("TEMP", "."), "shoene-kit", "hiroi_walls"),
                    help="出力フォルダ（案件では <案件>/.data/拾い図読み取り/。省略時は %%TEMP%%\\shoene-kit\\hiroi_walls）")
    ap.add_argument("--snap", type=float, default=50, help="寸法の数字に合わせる許容差(mm。これに線の太さ分を足す)")
    a = ap.parse_args()
    if a.up not in DIRS8:
        sys.exit("--up は " + "/".join(DIRS8))
    up_deg = a.up_deg if a.up_deg is not None else DIRS8.index(a.up) * 45.0
    os.makedirs(a.out, exist_ok=True)
    print("出力先:", os.path.abspath(a.out), file=sys.stderr)
    doc = pymupdf.open(a.pdf)
    page = doc[a.page - 1]
    rot = page.rotation_matrix  # 回転前の座標 → 表示の向き
    k = 25.4 / 72 * a.scale  # pt → mm

    ann = extract_annots(page, a.minw_annot, rot)
    drw = merge_collinear(extract_drawings(page, a.minw, rot))
    has_poly = any(s.get("kind") in ("PolyLine", "Polygon") for s in ann)
    has_drw = any(s["w"] >= a.minw and not is_gray(s["color"]) for s in drw)
    # auto：ポリライン・ポリゴンの注釈があれば注釈。ラインの注釈だけなら、描画線で壁が読めれば描画線、読めなければ注釈
    if a.source == "annots" or (a.source == "auto" and ann and (has_poly or not has_drw)):
        source, segs, minw = "注釈", ann, a.minw_annot
    else:
        source, segs, minw = "描画線", drw, a.minw
    texts = texts_on_page(page, rot)
    legend = legend_items(segs, texts)
    style_leg = linestyle_legend(texts)
    leg_ids = {id(g["_s"]) for g in legend}
    walls = [s for s in segs if id(s) not in leg_ids and s["w"] >= minw
             and (not is_gray(s["color"]) or s["dashed"]) and seg_len(s["p"], s["q"]) * k >= 300]
    if not walls:
        sys.exit(f"壁の線が見つからない（読み方：{source}）。--source・--minw を見直す")

    # 階のまとまり（y の範囲）
    walls.sort(key=lambda s: min(s["p"][1], s["q"][1]))
    floors = []
    for s in walls:
        y0, y1 = sorted([s["p"][1], s["q"][1]])
        for f in floors:
            if y0 <= f["y1"] + 15 and y1 >= f["y0"] - 15:
                f["y0"], f["y1"] = min(f["y0"], y0), max(f["y1"], y1)
                f["segs"].append(s)
                break
        else:
            floors.append({"y0": y0, "y1": y1, "segs": [s]})
    floors.sort(key=lambda f: f["y0"])
    for i, f in enumerate(floors):
        xs = [x for s in f["segs"] for x in (s["p"][0], s["q"][0])]
        f["box"] = (min(xs), f["y0"], max(xs), f["y1"])
        f["name"] = f"{i + 1}F"
    nums = numbers_from_texts(texts)
    leg_colors = {g["color"] for g in legend}

    seg_rows, sid = [], 0
    for f in floors:
        if source == "注釈":
            outline = [(s["p"], s["q"]) for s in f["segs"]]  # 注釈は破線（C=0.7 など）も外形の一部
        else:
            outline = [(s["p"], s["q"]) for s in f["segs"] if not s["dashed"] and (s["color"] in leg_colors or not leg_colors)]
        fy = (f["y0"] + f["y1"]) / 2
        for s in sorted(f["segs"], key=lambda s: (s["dashed"], round(s["p"][1]), s["p"][0])):
            sid += 1
            flags = []
            L_raw = seg_len(s["p"], s["q"]) * k
            mx, my = (s["p"][0] + s["q"][0]) / 2, (s["p"][1] + s["q"][1]) / 2
            # 寸法の数字に合わせる（1つの数字が合わなければ、線に沿って並ぶ2〜3個の数字の合計で合わせ、線を分ける）
            tol = a.snap + s["w"] * k
            cand = []
            for n in nums:
                z = label_near(n, s["p"], s["q"])
                if z:
                    cand.append((z[0], z[1], n))
            parts = None
            single = [c for c in cand if abs(c[2]["v"] - L_raw) <= tol]
            if single:
                n = sorted(single, key=lambda c: (abs(c[2]["v"] - L_raw), c[0]))[0][2]
                parts = [(n["v"], n["h"], "寸法")]
            else:
                import itertools
                best = None
                for m in (2, 3):
                    for comb in itertools.combinations(cand, m):
                        tot = sum(c[2]["v"] for c in comb)
                        if abs(tot - L_raw) <= tol * m and (best is None or abs(tot - L_raw) < best[0]):
                            best = (abs(tot - L_raw), sorted(comb, key=lambda c: c[1]))
                    if best:
                        break
                if best:
                    parts = [(c[2]["v"], c[2]["h"], "寸法（分割）") for c in best[1]]
                    flags.append("1本の線を寸法の数字で分けた（" + "+".join(f"{c[2]['v']:g}" for c in best[1]) + "）")
            if parts is None:
                parts = [(int(round(L_raw / 5.0) * 5), None, "計測")]
                flags.append("寸法の数字なし（計測値）")
            # 外向き（線の法線の両側で内外を判定）
            dx, dy = s["q"][0] - s["p"][0], s["q"][1] - s["p"][1]
            ln = math.hypot(dx, dy)
            nx, ny = -dy / ln, dx / ln
            eps = 4.0
            a_in = point_inside((mx + nx * eps, my + ny * eps), outline)
            b_in = point_inside((mx - nx * eps, my - ny * eps), outline)
            if a_in and not b_in:
                ox, oy = -nx, -ny
            elif b_in and not a_in:
                ox, oy = nx, ny
            else:
                ox = oy = None
                a_enc = enclosed((mx + nx * eps, my + ny * eps), outline)
                b_enc = enclosed((mx - nx * eps, my - ny * eps), outline)
                if a_enc != b_enc:
                    ox, oy = (-nx, -ny) if a_enc else (nx, ny)
                    flags.append("外向きは囲みで判定（部屋ごとの囲み）")
            if ox is None:
                flags.append("外向きが決まらない（内部の壁か、輪郭が閉じていない）")
                hoi, bearing, face = "", None, ""
            else:
                ang = math.degrees(math.atan2(ox, -oy))  # 表示の上から時計回り
                bearing = (up_deg + ang) % 360
                hoi = DIRS8[int(((bearing + 22.5) % 360) // 45)]
                face = f"{ang % 360:.0f}°"
                if abs(((bearing + 22.5) % 45) - 22.5) > 20:
                    flags.append(f"方位の境目に近い（{bearing:.1f}°）")
            # 凡例
            cands = [g for g in legend if g["color"] == s["color"]]
            leg = None
            if cands:
                leg = min(cands, key=lambda g: abs(g["y"] - fy))
                if [g for g in cands if g is not leg and abs(abs(g["y"] - fy) - abs(leg["y"] - fy)) < 1]:
                    flags.append("同じ色の凡例が複数")
            elif s["dashed"] in style_leg:
                leg = style_leg[s["dashed"]]
            else:
                flags.append("凡例が見つからない")
            for j, (L, label_h, src) in enumerate(parts):
                fl = list(flags)
                w_h = leg.get("w_h") if leg else None
                if label_h is not None:
                    if w_h is not None and w_h != label_h:
                        fl.append(f"凡例の高さ {w_h} と線の数字の高さ {label_h} が違う（線の数字を使った）")
                    w_h = label_h
                if j:
                    sid += 1
                seg_rows.append({
                    "id": sid, "階": f["name"], "色": color_name(s["color"]), "rgb": s["color"], "破線": s["dashed"],
                    "線の出どころ": s["src"], "図面の向き": face, "方位角": None if bearing is None else round(bearing, 1),
                    "方位": hoi, "長さmm": L, "長さの出どころ": src, "計測mm": round(L_raw),
                    "凡例": leg["text"] if leg else "", "C": leg.get("C") if leg else None,
                    "RC_Hmm": leg.get("rc_h") if leg else None, "W_Hmm": w_h,
                    "x1": round(s["p"][0], 1), "y1": round(s["p"][1], 1), "x2": round(s["q"][0], 1), "y2": round(s["q"][1], 1),
                    "flag": " / ".join(fl),
                })

    # 階×方位×仕様でまとめる
    groups = {}
    for r in seg_rows:
        key = (r["階"], r["方位"], r["C"], r["RC_Hmm"], r["W_Hmm"], r["破線"])
        g = groups.setdefault(key, {"階": r["階"], "方位": r["方位"], "C": r["C"], "RC_Hmm": r["RC_Hmm"], "W_Hmm": r["W_Hmm"],
                                    "破線": r["破線"], "色": r["色"], "長さmm": 0, "線id": [], "本数": 0, "flag": set()})
        g["長さmm"] += r["長さmm"]
        g["線id"].append(r["id"])
        g["本数"] += 1
        if r["flag"]:
            g["flag"].add(r["flag"])
    grouped = []
    for g in groups.values():
        g["長さmm"] = round(g["長さmm"], 1)
        g["線id"] = ",".join(map(str, g["線id"]))
        g["flag"] = " / ".join(sorted(g["flag"]))
        grouped.append(g)

    for name, rows in (("walls_segments.csv", seg_rows), ("walls_grouped.csv", grouped)):
        with open(os.path.join(a.out, name), "w", encoding="utf-8-sig", newline="") as fp:
            w = csv.DictWriter(fp, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)
    json.dump({"pdf": a.pdf, "page": a.page, "scale": a.scale, "up_deg": up_deg, "source": source,
               "floors": [{"name": f["name"], "box": f["box"]} for f in floors],
               "legend": [{k2: v for k2, v in g.items() if k2 != "_s"} for g in legend],
               "linestyle_legend": {("破線" if kk else "実線"): vv for kk, vv in style_leg.items()},
               "segments": seg_rows, "grouped": grouped},
              open(os.path.join(a.out, "walls.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)

    # 確認用の画像：線に番号（表示の向きの座標 → 回転前の座標に戻して書く）
    derot = page.derotation_matrix
    shape = page.new_shape()
    for r in seg_rows:
        pt = pymupdf.Point((r["x1"] + r["x2"]) / 2 + 2, (r["y1"] + r["y2"]) / 2 - 2) * derot
        shape.insert_text(pt, str(r["id"]), fontsize=9, color=(0, 0, 0), rotate=page.rotation)
    shape.commit()
    page.get_pixmap(dpi=150).save(os.path.join(a.out, "walls_check.png"))
    print(f"読み方 {source}、階 {len(floors)}、壁の線 {len(seg_rows)} 本、まとめ {len(grouped)} 行、凡例 {len(legend)} 件"
          + (f"、線種の凡例 {len(style_leg)} 件" if style_leg else ""))
    for r in seg_rows:
        print(r["id"], r["階"], r["色"], "破線" if r["破線"] else "", r["方位"], r["方位角"], r["長さmm"], r["長さの出どころ"],
              r["計測mm"], "C=" + str(r["C"]), "H=" + str(r["W_Hmm"]), r["凡例"][:20], r["flag"])


if __name__ == "__main__":
    main()
