# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""拾い図の見本（架空の図面）を作る。拾い図の書き方を目で確かめるための見本で、案件には使わない。

使い方:  python -I make_mihon_hiroi.py <出力フォルダ>
  拾い図_見本_書き方.pdf          外壁の頁：方位ごとの色の線・寸法は図の中・式は「凡例名 計算式＝答え」（答えだけ赤）・備考の形
  拾い図_見本_勾配の書き方.pdf    屋根：勾配の三角形・矩形の範囲は寸法だけ・CAD で求積した範囲は真ん中に面積の札
  拾い図_見本_真北と壁の向き.pdf  方位確認：方位記号に赤枠・真北の線・外向きの矢印・方位角図・方位の表・凡例

元図面の代わりに灰色の線で架空の図面を描き、その上に拾い図の注釈（PDF-XChange で動かせる形）を描く。
どの頁にも「見本の説明（案件の拾い図には書かない）」の箱がある。決まりは references/01_拾い図の作り方.md（93〜98）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品がユーザーの場所に入っていても python -I で読めるように
import math
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import pymupdf as fitz  # noqa: E402
import hiroi_lib as hl  # noqa: E402
import hiroi_kit as hk  # noqa: E402

M = 72 / 25.4 * 10          # 1/100：実寸 1m＝紙 10mm＝28.35pt
GRY = (0.6, 0.6, 0.6)
R = hl.red


def base_page(doc, caption):
    """A3 横の頁に、図面枠と表題欄（元図面の代わり）を灰色で描く。"""
    page = doc.new_page(width=1191, height=842)

    def gl(pts, closed=False, w=0.6):
        sh = page.new_shape()
        sh.draw_polyline(pts + ([pts[0]] if closed else []))
        sh.finish(color=GRY, width=w)
        sh.commit()

    def gt(x, y, s, size=7):
        page.insert_text((x, y), s, fontsize=size, color=GRY, fontname="japan")

    gl([(20, 20), (1171, 20), (1171, 822), (20, 822)], True, 1.0)
    gl([(20, 780), (1171, 780)], w=0.8)
    gt(30, 805, caption, 9)
    return page, gl, gt


# ---------------- 1. 書き方（外壁の頁） ----------------
def page_kakikata(doc, n):
    page, gl, gt = base_page(doc, "見本の図面（1階平面図　1/100・架空）")
    X, Y = 140, 190
    W, D = 9.1 * M, 7.28 * M                 # 9,100×7,280 の長方形
    gl([(X, Y), (X + W, Y), (X + W, Y + D), (X, Y + D)], True, 0.9)
    gl([(X + 3.64 * M, Y), (X + 3.64 * M, Y + D)], w=0.4)      # 間仕切り
    gt(X, Y - 30, "1階平面図　1/100", 9)
    gt(X + 40, Y + D / 2, "LDK", 9)
    gt(X + 4.2 * M, Y + D / 2, "洋室", 9)
    g = hl.open_pg(doc, n, existing=False)
    g.title(0, 0, "拾い図 外壁 1F（書き方の見本）", sub="縮尺 1/100（A3）")
    sides = [  # 名前, 始点, 終点, 色, 長さ(m), 札の位置
        ("北", (X, Y), (X + W, Y), hl.BLUE, 9.1, (X + W / 2, Y - 9), 0),
        ("東", (X + W, Y), (X + W, Y + D), hl.GRN, 7.28, (X + W + 9, Y + D / 2), 90),
        ("南", (X + W, Y + D), (X, Y + D), hl.ORG, 9.1, (X + W / 2, Y + D + 9), 0),
        ("西", (X, Y + D), (X, Y), hl.PUR, 7.28, (X - 9, Y + D / 2), 90),
    ]
    for _, p, q, col, L, (lx, ly), ang in sides:
        g.poly([p, q], col, hl.WALL_W if hasattr(hl, "WALL_W") else 2.5)
        g.dim(lx, ly, "%.3f" % L, ang=ang, bg=False)            # 図の中は寸法だけ（6pt・外側）
    hl.legend(g, 640, 200, [(col, "外壁 %s（H=2,900）" % name, None) for name, _, _, col, _, _, _ in sides])
    g.text(640, 186, "凡例", hl.BLK, 8, border=False, bg=False)
    # 算定式：1行の形「凡例名 計算式＝答え」。答えだけ赤
    lines = ["外壁 %s %.3f×2.900＝%s" % (name, L, R("%.2f" % round(L * 2.9, 2))) for name, _, _, _, L, _, _ in sides]
    g.text(640, 330, "\n".join(lines), hl.BLK, 9)
    # 備考：文にしない（何をしたかで止める）
    g.text(640, 440, "備考\n・高さ 拾い図 高さ 参照\n・天井高 2,400（矩計図参照）\n・バルコニー 未算入", hl.BLK, 9)
    g.text(140, 500, "見本の説明（案件の拾い図には書かない）\n"
           "① 壁は方位ごとの色の線\n"
           "② 凡例を方位で分けたら\n③ 図の中に方位を書かない\n"
           "④ 図の中は寸法だけ（6pt）\n"
           "⑤ 式は「凡例名 計算式＝答え」\n"
           "⑥ 赤は計算書に入れる答えだけ\n"
           "⑦ 備考は文にしない\n"
           "⑧ 位置・経緯は枠に書かない\n"
           "⑨ 枠の1行は 25 字が目安", hl.BLK, 9)
    return g


# ---------------- 2. 勾配の書き方 ----------------
def page_koubai(doc, n):
    page, gl, gt = base_page(doc, "見本の図面（屋根伏図・断面図・妻壁の立面　1/100・架空）")
    PX, PY = 90, 200
    W8, D6 = 8 * M, 6 * M
    gl([(PX, PY), (PX + W8, PY), (PX + W8, PY + D6), (PX, PY + D6)], True, 0.8)
    gl([(PX, PY + D6 / 2), (PX + W8, PY + D6 / 2)], w=0.6)      # 棟
    gt(PX, PY - 30, "屋根伏図　1/100", 9)
    SX, SY = 470, 380
    H25, R09 = 2.5 * M, 0.9 * M
    gl([(SX - 15, SY), (SX + D6 + 15, SY)], w=0.8)
    gl([(SX, SY), (SX, SY - H25), (SX + D6 / 2, SY - H25 - R09), (SX + D6, SY - H25), (SX + D6, SY)], w=0.8)
    gt(SX, SY + 18, "断面図　1/100（屋根 3/10）", 9)
    EX, EY = 820, 380
    gw = [(EX, EY), (EX, EY - H25), (EX + D6 / 2, EY - H25 - R09), (EX + D6, EY - H25), (EX + D6, EY)]
    gl(gw, True, 0.8)
    gt(EX, EY + 18, "東立面図（妻壁）　1/100", 9)

    g = hl.open_pg(doc, n, existing=False)
    g.title(0, 0, "拾い図 屋根・妻壁（勾配の書き方の見本）", sub="縮尺 1/100（A3）")
    g.poly([(PX, PY), (PX + W8, PY), (PX + W8, PY + D6), (PX, PY + D6)], hl.ORG, hl.AREA_W, closed=True, fill=(1, 0.8, 0.5),
           opacity=hl.AREA_OP, subject="範囲")
    g.area_cross(PX, PY, PX + W8, PY + D6, hl.ORG)
    g.dim(PX + W8 / 2, PY - 9, "8.000", bg=False)
    g.dim(PX - 7, PY + D6 / 2, "6.000", ang=90, bg=False)
    g.dim(PX + W8 * 0.75, PY + D6 * 0.25, "①", bg=False)
    g.arrow((PX + W8 * 0.3, PY + D6 / 2 - 8), (PX + W8 * 0.3, PY + 10), hl.BLK, both=False)
    g.arrow((PX + W8 * 0.3, PY + D6 / 2 + 8), (PX + W8 * 0.3, PY + D6 - 10), hl.BLK, both=False)
    g.dim(PX + W8 * 0.3 + 18, PY + D6 * 0.25, "3/10", bg=False)
    g.dim(PX + W8 * 0.3 + 18, PY + D6 * 0.75, "3/10", bg=False)
    # 勾配の三角形：屋根の線の上側（外側）に、横 10・縦 3 の直角三角形
    L, GAP = 60.0, 4.0
    ax = SX + 22
    ay = SY - H25 - 0.3 * 22 - GAP
    p0, p1, p2 = (ax, ay), (ax, ay - L * 0.3), (ax + L, ay - L * 0.3)
    g.poly([p0, p1, p2], hl.BLK, 0.8, closed=True)
    g.dim(ax + L / 2, ay - L * 0.3 - 8, "10", bg=False)
    g.dim(ax - 8, ay - L * 0.15, "3", bg=False)
    g.dim(ax + L / 2, ay - L * 0.3 - 22, "3/10", bg=False)
    # 屋根の水平の長さ（勾配の式に使う長さは図に寸法で書く）
    yd = SY - H25 - R09 - 44
    g.arrow((SX, yd), (SX + D6 / 2, yd), hl.BLK)
    g.arrow((SX + D6 / 2, yd), (SX + D6, yd), hl.BLK)
    g.dim(SX + D6 / 4, yd - 8, "3.000", bg=False)
    g.dim(SX + D6 * 0.75, yd - 8, "3.000", bg=False)
    # CAD で求積した範囲：真ん中に面積の札
    g.poly(gw, hl.RED, hl.AREA_W, closed=True, fill=(1, 0.6, 0.6), opacity=hl.AREA_OP, subject="範囲")
    area_gable = 6.0 * 2.5 + 0.5 * 6.0 * 0.9
    g.dim(EX + D6 / 2, EY - H25 / 2, "妻壁 %.2f㎡" % area_gable, color=hl.RED, bg=False)
    g.dim(EX + D6 / 2, EY - 9, "6.000", bg=False)
    g.dim(EX - 14, EY - H25 / 2, "2.500", ang=90, bg=False)
    g.text(EX, EY + 30, "面積 CAD求積", hl.BLK, 8, border=False, bg=False)
    k = round(math.sqrt(1 + 0.3 ** 2), 4)
    g.text(54, 89, "凡例", hl.BLK, 8, border=False, bg=False)
    hl.legend(g, 54, 105, [(hl.ORG, "屋根① 屋根断熱 C=1.0 外気（勾配 3/10）", None), (hl.RED, "妻壁 外壁 C=1.0 外気（CAD求積）", None)])
    g.text(90, 470, "屋根① 8.000×6.000×%.4f＝%s" % (k, R("%.2f" % (8.0 * 6.0 * k))), hl.BLK, 9)
    g.text(470, 470, "見本の説明（案件の拾い図には書かない）\n"
           "① 勾配は屋根の線の外側に\n　三角形（横10・縦3）\n"
           "② 屋根伏図は流れの矢印に「3/10」\n"
           "③ 矩形の範囲は図の中は寸法だけ\n"
           "④ 式の水平の長さも図に寸法で書く\n"
           "⑤ CAD 求積の範囲は真ん中に面積\n"
           "⑥ 係数 √(1＋0.3²)＝%.4f\n"
           "⑦ 係数は屋根断熱のときだけ掛ける" % k, hl.BLK, 9)
    return g


# ---------------- 3. 真北と壁の向き ----------------
def vec(az):
    r = math.radians(az)
    return math.sin(r), -math.cos(r)


NAMES8 = ["北", "北東", "東", "南東", "南", "南西", "西", "北西"]


def hoi(deg):
    return NAMES8[int(((deg + 22.5) % 360) // 45)]


def page_shinboku(doc, n):
    page, gl, gt = base_page(doc, "見本の図面（配置図　1/100・架空）")
    TN = -10.0                                  # 真北：紙の上から反時計回りに 10°
    PX, PY = 90, 200
    W, D, C = 16 * M, 10 * M, 3 * M
    bld = [(PX, PY), (PX + W - C, PY), (PX + W, PY + C), (PX + W, PY + D), (PX, PY + D)]
    gl(bld, True, 0.9)
    gl([(PX - 40, PY - 60), (PX + W + 60, PY - 60), (PX + W + 60, PY + D + 50), (PX - 40, PY + D + 50)], True, 0.5)
    gt(PX, PY - 70, "配置図　1/100", 9)
    NX, NY, NR = PX + W + 25, PY - 25, 16
    page.draw_circle((NX, NY), NR, color=GRY, width=0.6)
    vx, vy = vec(TN)
    gl([(NX - vx * NR, NY - vy * NR), (NX + vx * NR, NY + vy * NR)], w=0.8)
    gt(NX + vx * (NR + 4) - 3, NY + vy * (NR + 4) - 2, "N", 8)

    g = hl.open_pg(doc, n, existing=False)
    g.title(0, 0, "拾い図 方位確認（真北と壁の向きの見本）", sub="縮尺 1/100（A3）")
    g.mark((NX - NR - 6, NY - NR - 16, NX + NR + 6, NY + NR + 6), hl.RED)
    g.poly([(NX - vx * 45, NY - vy * 45), (NX + vx * 45, NY + vy * 45)], hl.MAG, 1.0)
    g.text(NX + vx * 45 + 4, NY + vy * 45 - 10, "真北", hl.MAG, 8, border=False, bg=False, keep_color=True)
    walls = [("北面", (PX + (W - C) / 2, PY), 0.0, hl.BLUE), ("隅切り", (PX + W - C / 2, PY + C / 2), 45.0, hl.TEAL),
             ("東面", (PX + W, PY + C + (D - C) / 2), 90.0, hl.GRN), ("南面", (PX + W / 2, PY + D), 180.0, hl.ORG),
             ("西面", (PX, PY + D / 2), 270.0, hl.PUR)]
    rows = []
    for name, (mx, my), az, col in walls:
        deg = (az - TN) % 360
        rows.append((name, deg, hoi(deg)))
        ux, uy = vec(az)
        g.arrow((mx, my), (mx + ux * 40, my + uy * 40), col, w=1.4, both=False)
        h8 = hoi(deg)
        g.text(mx + ux * 52 + (4 if ux > 0.3 else -9 * len(h8) - 4 if ux < -0.3 else -4.5 * len(h8)), my + uy * 52 - 7 + (0 if abs(ux) > 0.3 else -6 if uy < -0.3 else 4 if uy > 0.3 else 0), h8, col, 8, border=False, bg=False, keep_color=True)
    OX, OY = 880, 330
    tx, ty = vec(TN)
    g.poly([(OX, OY), (OX + tx * 150, OY + ty * 150)], hl.MAG, 1.0)
    g.text(OX + tx * 150 - 6, OY + ty * 150 - 14, "真北", hl.MAG, 8, border=False, bg=False, keep_color=True)
    for k, ((_, _, az, col), (_, deg, h)) in enumerate(zip(walls, rows)):
        ux, uy = vec(az)
        g.arrow((OX, OY), (OX + ux * 120, OY + uy * 120), col, w=1.4, both=False)
        r = 28 + 13 * k
        m = max(6, int(deg / 5) + 1)
        g.poly([(OX + vec(TN + deg * j / m)[0] * r, OY + vec(TN + deg * j / m)[1] * r) for j in range(m + 1)], col, 0.8)
        lx, ly = OX + ux * 128, OY + uy * 128
        g.text(lx - (34 if ux < -0.3 else 0), ly - (14 if uy < -0.3 else 0), "%s %.1f°" % (h, deg), col, 8,
               border=False, bg=False, keep_color=True)
    g.text(840, 488, "方位角図（真北から時計回り）", hl.BLK, 8, border=False, bg=False)
    LX, LY = 1010, 470
    g.text(LX, LY - 18, "凡例", hl.BLK, 8, border=False, bg=False)
    hl.legend(g, LX, LY, [(hl.MAG, "真北（方位記号の線）", None), (hl.BLUE, "北の外向き", None), (hl.TEAL, "北東の外向き", None),
                          (hl.GRN, "東の外向き", None), (hl.ORG, "南の外向き", None), (hl.PUR, "西の外向き", None)])
    g.mark((LX + 10, LY + 96, LX + 24, LY + 110), hl.RED, w=1.0)
    g.text(LX + 34, LY + 96, "参照数値（方位記号）", hl.RED, 8, border=False, bg=False, keep_color=True)
    tbl = ("方位の表（方位記号から測った1つの値を全部の頁で使う）\n壁　　外向きの角度　方位\n"
           + "\n".join("%s　%6.1f°　　%s" % r_ for r_ in rows))
    g.text(90, 565, tbl, hl.BLK, 9)
    g.text(420, 565, ("見本の説明（案件の拾い図には書かない）\n"
                      "① 真北の線は方位記号の線を延ばす\n"
                      "② 方位角図・凡例も同じ色で描く\n"
                      "③ 真北から時計回りに外向きまで測る\n"
                      "④ 円弧と「北 10.0°」の形で書く\n"
                      "⑤ ±22.5° の線で8方位に分ける\n"
                      "⑥ 外向きの矢印は方位ごとの色\n"
                      "⑦ 北の矢印は真北の線と違う色\n"
                      "⑧ 凡例の線は色のある色だけ\n"
                      "⑨ この頁は図と表だけ"), hl.BLK, 9)
    return g


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    out = sys.argv[1]
    os.makedirs(out, exist_ok=True)
    made = []
    for name, fn in (("拾い図_見本_書き方.pdf", page_kakikata), ("拾い図_見本_勾配の書き方.pdf", page_koubai),
                     ("拾い図_見本_真北と壁の向き.pdf", page_shinboku)):
        doc = fitz.open()
        g = fn(doc, 0)
        path = os.path.join(out, name)
        hk.finish(doc, path, [g])
        made.append(path)
    print("見本を作った：\n  " + "\n  ".join(made))


if __name__ == "__main__":
    main()
