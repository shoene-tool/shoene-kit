# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""拾いにくい部分（三角形・台形の壁、吹抜・仮想床、複雑な形の床・屋根など）を、寸法から求積して DXF を書く。

CAD ソフトを操作して作図はしない。形は図面に書いてある寸法の数字（mm）で決め、面積は座標から出す。
人は【人間測定用】の DXF を、DXF を開ける CAD（Jw_cad など何でもよい）で開いて確かめる。

使い方:
  python -I dxf_kyuseki.py <形.yaml> <AI用DXFのフォルダ> <人間測定用のフォルダ>
    → <名前>【人間上書き不可】.dxf（正本）と、同じ中身の <名前>【人間測定用】.dxf（写し）を書き、
      DXF を読み直して面積を出し直し、同じかを確かめる（違えば終了コード 1）。
  python -I dxf_kyuseki.py <形.yaml> --check     面積と式を表示するだけ（DXF を書かない）

形.yaml の書き方（長さはすべて mm。根拠には、どの図面のどの寸法から決めたかを書く）:
  名前: 壁別紙_<案件名>
  縮尺: 100                      # 拾い図の頁の縮尺（1/100 なら 100）。DXF は実寸 mm で書き、縮尺は文字で添える
  図形:
    - 名前: 妻壁（北）
      種類: 多角形                # 頂点の座標を順に（右回り・左回りどちらでもよい）
      点: [[0, 0], [7280, 0], [3640, 1820]]
      根拠: 立面図 北 の幅 7,280・屋根勾配 5/10
    - 名前: 外壁（東）ロフト
      種類: 壁                    # 壁に沿った位置ごとの上端（と下端）の高さ。区間ごとに台形で足す
      上端: [[0, 2400], [3640, 2400], [5460, 3310]]   # [壁に沿った位置, 高さ]
      下端: [[0, 0], [5460, 0]]                      # 省くと高さ 0 の水平
      根拠: 断面図 A-A の高さ 2,400・勾配 5/10
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import math
import os
import sys

import json

try:
    import yaml
except ImportError:  # pyyaml が無いときは JSON で書いた形だけ読める
    yaml = None


def load_spec(path):
    txt = open(path, encoding="utf-8").read()
    if yaml is not None:
        return yaml.safe_load(txt)
    try:
        return json.loads(txt)
    except ValueError:
        sys.exit("pyyaml が無いので YAML を読めない（python -m pip install pyyaml）。JSON で書けば読める")

GAP = 2000  # DXF の中で図形を横に並べるすき間（mm）


def poly_area_mm2(pts):
    s = 0.0
    for (x1, y1), (x2, y2) in zip(pts, pts[1:] + pts[:1]):
        s += x1 * y2 - x2 * y1
    return abs(s) / 2.0


def m2(v_mm2):
    return v_mm2 / 1e6


def num(v):
    """式に書く数字（m・小数3桁まで、余分な 0 は付けない）。"""
    return f"{v / 1000:.3f}".rstrip("0").rstrip(".")


def interp(prof, s):
    for (s1, h1), (s2, h2) in zip(prof, prof[1:]):
        if s1 <= s <= s2:
            return h1 if s2 == s1 else h1 + (h2 - h1) * (s - s1) / (s2 - s1)
    raise ValueError(f"位置 {s} が高さの表の範囲の外")


def wall_shape(top, bottom):
    """壁の上端・下端の表から、多角形の点と、区間ごとの台形の式を作る。"""
    top = [tuple(map(float, p)) for p in top]
    bottom = [tuple(map(float, p)) for p in (bottom or [[top[0][0], 0], [top[-1][0], 0]])]
    if abs(top[0][0] - bottom[0][0]) > 0.01 or abs(top[-1][0] - bottom[-1][0]) > 0.01:
        raise ValueError("上端と下端の、壁の始まりと終わりの位置をそろえる")
    cuts = sorted({p[0] for p in top} | {p[0] for p in bottom})
    terms, total = [], 0.0
    for a, b in zip(cuts, cuts[1:]):
        h1 = interp(top, a) - interp(bottom, a)
        h2 = interp(top, b) - interp(bottom, b)
        total += (h1 + h2) / 2 * (b - a)
        terms.append(f"{num(b - a)}×{num(h1)}" if abs(h1 - h2) < 0.01 else f"({num(h1)}＋{num(h2)})÷2×{num(b - a)}")
    pts = [(s, h) for s, h in bottom] + [(s, h) for s, h in reversed(top)]
    return pts, total, "＋".join(terms)


def build(spec):
    shapes = []
    for i, g in enumerate(spec.get("図形") or []):
        name = str(g.get("名前") or f"図形{i + 1}")
        kind = g.get("種類")
        if kind == "多角形":
            pts = [tuple(map(float, p)) for p in g["点"]]
            if len(pts) < 3:
                raise ValueError(f"{name}: 点が 3 つ以上要る")
            area = poly_area_mm2(pts)
            formula = "座標から"
        elif kind == "壁":
            pts, area, formula = wall_shape(g["上端"], g.get("下端"))
            if abs(area - poly_area_mm2(pts)) > 1.0:
                raise ValueError(f"{name}: 台形の足し算と座標からの面積が合わない（形の点を確かめる）")
        else:
            raise ValueError(f"{name}: 種類は 多角形 か 壁")
        shapes.append({"name": name, "pts": pts, "area": area, "formula": formula, "basis": g.get("根拠", "")})
    if not shapes:
        raise ValueError("図形が無い")
    return shapes


# ---- DXF（R12 の形。LINE と TEXT だけなので、たいていの CAD で開ける） ----
def dxf_text(spec, shapes):
    out = []

    def wr(*kv):
        for k, v in zip(kv[::2], kv[1::2]):
            out.append(f"{k}\n{v}\n")

    scale = spec.get("縮尺")
    th = 2.5 * (float(scale) if scale else 100)  # 頁の上で 2.5mm ほどの文字
    wr(0, "SECTION", 2, "HEADER", 9, "$ACADVER", 1, "AC1009", 0, "ENDSEC")
    wr(0, "SECTION", 2, "ENTITIES")
    ox = 0.0
    for k, s in enumerate(shapes):
        xs = [p[0] for p in s["pts"]]
        ys = [p[1] for p in s["pts"]]
        dx = ox - min(xs)
        dy = -min(ys)
        pp = [(x + dx, y + dy) for x, y in s["pts"]]
        layer = f"AREA_{k + 1}"
        for (x1, y1), (x2, y2) in zip(pp, pp[1:] + pp[:1]):
            if abs(x1 - x2) + abs(y1 - y2) < 0.01:
                continue
            wr(0, "LINE", 8, layer, 62, 1, 10, f"{x1:.2f}", 20, f"{y1:.2f}", 30, 0, 11, f"{x2:.2f}", 21, f"{y2:.2f}", 31, 0)
            L = math.hypot(x2 - x1, y2 - y1)
            ang = math.degrees(math.atan2(y2 - y1, x2 - x1))
            if ang > 90 or ang <= -90:
                ang -= 180 * (1 if ang > 0 else -1)
            wr(0, "TEXT", 8, "DIM", 62, 3, 10, f"{(x1 + x2) / 2:.2f}", 20, f"{(y1 + y2) / 2 + th * 0.3:.2f}", 30, 0,
               40, f"{th * 0.8:.1f}", 1, f"{L:.0f}", 50, f"{ang:.2f}")
        top = max(y for _, y in pp)
        for j, line in enumerate([s["name"], f"{m2(s['area']):.2f}㎡（CAD求積）", f"式：{s['formula']}"]):
            wr(0, "TEXT", 8, "TEXT", 62, 7, 10, f"{ox:.2f}", 20, f"{top + th * (3.5 - 1.4 * j):.2f}", 30, 0, 40, f"{th:.1f}", 1, line)
        ox += (max(xs) - min(xs)) + GAP
    note = f"実寸 mm（拾い図の縮尺 1/{scale}）" if scale else "実寸 mm"
    wr(0, "TEXT", 8, "TEXT", 62, 7, 10, "0", 20, f"{-th * 3:.2f}", 30, 0, 40, f"{th:.1f}", 1, f"{spec.get('名前', '')} {note}")
    wr(0, "ENDSEC", 0, "EOF")
    return "".join(out)


def read_back(path):
    """DXF を読み直し、AREA_n の線をつないだ多角形の面積（mm²）を返す。"""
    raw = open(path, encoding="cp932").read().splitlines()
    pairs = list(zip(raw[0::2], raw[1::2]))
    lines, cur = {}, None
    for code, val in pairs:
        code = code.strip()
        if code == "0":
            if cur and cur.get("type") == "LINE" and str(cur.get("8", "")).startswith("AREA_"):
                lines.setdefault(cur["8"], []).append(((float(cur["10"]), float(cur["20"])), (float(cur["11"]), float(cur["21"]))))
            cur = {"type": val.strip()}
        elif cur is not None:
            cur[code] = val.strip()
    areas = {}
    for layer, segs in lines.items():
        pts = [segs[0][0]]
        for a, b in segs:
            if math.dist(a, pts[-1]) > 0.05:
                raise ValueError(f"{layer}: 線がつながっていない")
            pts.append(b)
        if math.dist(pts[0], pts[-1]) > 0.05:
            raise ValueError(f"{layer}: 形が閉じていない")
        areas[int(layer.split("_")[1])] = poly_area_mm2(pts[:-1])
    return [areas[k] for k in sorted(areas)]


def main():
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    spec = load_spec(sys.argv[1])
    try:
        shapes = build(spec)
    except (ValueError, KeyError, TypeError) as e:
        sys.exit(f"形.yaml の書き方が違う：{e}")
    for s in shapes:
        print(f"{s['name']}：{m2(s['area']):.2f}㎡（CAD求積）　式：{s['formula']}　根拠：{s['basis'] or '（書いていない）'}")
    if not all(s["basis"] for s in shapes):
        print("注意：根拠（どの図面のどの寸法か）が書いていない図形がある")
    if sys.argv[2] == "--check":
        return
    if len(sys.argv) < 4:
        sys.exit(__doc__)
    name = str(spec.get("名前") or os.path.splitext(os.path.basename(sys.argv[1]))[0])
    txt = dxf_text(spec, shapes)
    outs = [os.path.join(sys.argv[2], f"{name}【人間上書き不可】.dxf"), os.path.join(sys.argv[3], f"{name}【人間測定用】.dxf")]
    for f in outs:
        os.makedirs(os.path.dirname(os.path.abspath(f)), exist_ok=True)
        open(f, "w", encoding="cp932", errors="replace", newline="\r\n").write(txt)
    bad = 0
    for f in outs:
        back = read_back(f)
        for s, a in zip(shapes, back):
            if abs(a - s["area"]) > 1.0:
                bad += 1
                print(f"NG {os.path.basename(f)} {s['name']}：DXF から出し直すと {m2(a):.4f}㎡（頁は {m2(s['area']):.4f}㎡）")
        if len(back) != len(shapes):
            bad += 1
            print(f"NG {os.path.basename(f)}：図形の数が違う")
    for f in outs:
        print("書いた：" + f)
    print("読み直しの確かめ：" + ("OK（DXF から出し直した面積が同じ）" if not bad else f"NG {bad} 件。拾い図に使わない"))
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
