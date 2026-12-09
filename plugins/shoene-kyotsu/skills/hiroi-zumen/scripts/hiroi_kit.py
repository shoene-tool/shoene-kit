# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""拾い図を作るスクリプトで、どの案件でも同じになる部品（hiroi_lib.py の上に乗せる）。

案件ごとのスクリプトに同じ関数（辺の取り出し・外向き・開口部の差し引き・外壁と界壁の分け・面積・凡例の置き方）を
書き写さないための部品。新しい案件でも同じ品質で作れるようにする。
見た目の数値（色・太さ・文字）は hiroi_lib.py が正。ここでは変えない。

使い方（make_hiroi_template.py が作る雛形のスクリプトから使う）：
    import hiroi_lib as hl
    import hiroi_kit as hk
    cal = hk.Calib.from_two(p_pt=(413.1, 587.5), p_mm=(0, 0), q_pt=(648.3, 587.5), q_mm=(8300, 0))
    walls = hk.split_walls(UNITS, FLOORS[1])          # 外気／界壁に分ける（共同住宅）
    hk.place_legend(g, "凡例", items, region, pref)
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import os as _os  # noqa: E402
_sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
import pymupdf as fitz  # noqa: E402

import hiroi_lib as hl  # noqa: E402


# ---------------- 座標（図面の mm ⇔ 頁の pt） ----------------
class Calib:
    """図面の mm（x は右、y は上）を頁の pt に直す。通り芯2本の位置と寸法から決める（01 の 3.4）。
    縮尺の確かめ：寸法の数字が書いてある長さを1か所計り、check() で 0.5% 以内に合うことを見る（3.2）。"""

    def __init__(self, org_pt, k_mm_per_pt):
        self.org = org_pt
        self.k = k_mm_per_pt

    @classmethod
    def from_two(cls, p_pt, p_mm, q_pt, q_mm):
        dx_pt = ((q_pt[0] - p_pt[0]) ** 2 + (q_pt[1] - p_pt[1]) ** 2) ** 0.5
        dx_mm = ((q_mm[0] - p_mm[0]) ** 2 + (q_mm[1] - p_mm[1]) ** 2) ** 0.5
        k = dx_mm / dx_pt
        org = (p_pt[0] - p_mm[0] / k, p_pt[1] + p_mm[1] / k)
        return cls(org, k)

    def P(self, x, y):
        return fitz.Point(self.org[0] + x / self.k, self.org[1] - y / self.k)

    def check(self, a_pt, b_pt, mm, tol=0.005):
        d = ((a_pt[0] - b_pt[0]) ** 2 + (a_pt[1] - b_pt[1]) ** 2) ** 0.5 * self.k
        ok = abs(d - mm) / mm <= tol
        print("縮尺の確かめ：計った %.0f mm／図面の数字 %.0f mm → %s" % (d, mm, "OK" if ok else "合わない（縮尺・通り芯を見直す）"))
        return ok


# ---------------- 直角の多角形（住戸・室の外形）の部品 ----------------
def edges(poly):
    """多角形の辺 (a, b) を順に返す（最後の点から最初の点へも）。"""
    n = len(poly)
    for i in range(n):
        yield poly[i], poly[(i + 1) % n]


def outward(a, b):
    """反時計回り（x 右・y 上）に点を並べた多角形の辺 a→b の外向き：図面の上を N とした N・E・S・W。
    実際の方位は 方位確認の頁の角度で読み替える（8方位。01 の 30・34）。"""
    if a[1] == b[1]:
        return "S" if b[0] > a[0] else "N"
    return "E" if b[1] > a[1] else "W"


def subtract(seg, cuts, tol=0.5):
    """区間 seg=(lo, hi) から cuts=[(c0, c1), ...] を差し引いた残りの区間。"""
    parts = [seg]
    for c0, c1 in cuts:
        new = []
        for p0, p1 in parts:
            if c1 <= p0 or c0 >= p1:
                new.append((p0, p1))
                continue
            if c0 > p0:
                new.append((p0, c0))
            if c1 < p1:
                new.append((c1, p1))
        parts = new
    return [p for p in parts if p[1] - p[0] > tol]


def split_walls(units, names):
    """同じ階の住戸（units[name]＝反時計回りの点の列 mm）の辺を、外気に接する所と隣の住戸に接する所（界壁）に分ける。
    戻り値：[(住戸, 外向き, 辺の位置 c, 始め, 終わり, "外気"|"界壁"), ...]。共用廊下・階段室など別の温度差係数の所は、
    その外形も units に入れて名前で見分ける（01 の 1章 4d）。"""
    res = []
    for u in names:
        for a, b in edges(units[u]):
            f = outward(a, b)
            horiz = a[1] == b[1]
            lo, hi, c = (min(a[0], b[0]), max(a[0], b[0]), a[1]) if horiz else (min(a[1], b[1]), max(a[1], b[1]), a[0])
            cuts = []
            for v in names:
                if v == u:
                    continue
                for p, q in edges(units[v]):
                    if horiz and p[1] == q[1] == c:
                        cuts.append((min(p[0], q[0]), max(p[0], q[0])))
                    if not horiz and p[0] == q[0] == c:
                        cuts.append((min(p[1], q[1]), max(p[1], q[1])))
            for s0, s1 in subtract((lo, hi), cuts):
                res.append((u, f, c, s0, s1, "外気"))
            for c0, c1 in cuts:
                o0, o1 = max(lo, c0), min(hi, c1)
                if o1 - o0 > 0.5:
                    res.append((u, f, c, o0, o1, "界壁"))
    return res


def poly_area(poly):
    """多角形の面積（㎡。点は mm）。"""
    s = 0
    for a, b in edges(poly):
        s += a[0] * b[1] - b[0] * a[1]
    return abs(s) / 2e6


def area_formula(rects):
    """長方形に分けた面積の式（拾い図に書く形）：rects=[(幅mm, 奥行mm), ...] → ("3.640×2.730＋…", 合計㎡)。
    式の数字は図面の寸法の数字から出す（3.2。計測値は書かない）。"""
    terms = ["%.3f×%.3f" % (w / 1000, d / 1000) for w, d in rects]
    total = sum(w * d for w, d in rects) / 1e6
    return "＋".join(terms), round(total, 4)


# ---------------- 凡例・説明の置き方（3.3b） ----------------
def place_legend(g, head, items, region, pref, step=14):
    """凡例：見出し 9pt＋行（線・塗り・赤枠・矢印・四角）。region の中で、図面の線・文字を一番隠さない所に置く。
    items の形：("mark", 名前)／("arrow", 名前, 色, 両矢印か)／("sq", 名前, 色)／(色, 名前, 破線 or None[, 塗りの色])。
    凡例の文字は ふち無し・地無しで、線と同じ色（3.3b）。外壁など線で描いたものは凡例も線（四角にしない）。"""
    tws = [hl.tw(it[1], 8) for it in items] + [hl.tw(head, 9) - 34]
    w = 34 + max(tws) + 8
    h = 16 + 16 * len(items)
    x0, y0, x1, y1 = region
    cands = []
    y = y0
    while y + h <= y1:
        x = x0
        while x + w <= x1:
            cands.append((x + w / 2, y + h / 2, 0.0, 0.02 * (abs(x - pref[0]) + abs(y - pref[1]))))
            x += step
        y += step
    b = hl.best(g, w, h, cands)
    x, y = b[1] - w / 2, b[2] - h / 2
    g.text(x, y, head, hl.BLK, 9, border=False, bg=False)
    for k, it in enumerate(items):
        yy = y + 16 + 16 * k
        if it[0] == "mark":
            g.mark((x, yy + 1, x + 30, yy + 13))
            g.text(x + 34, yy, it[1], hl.RED, 8, border=False, keep_color=True, bg=False)
        elif it[0] == "arrow":
            g.arrow((x, yy + 7), (x + 30, yy + 7), it[2], w=1.0, both=it[3])
            g.text(x + 34, yy, it[1], hl.BLK, 8, border=False, bg=False)
        elif it[0] == "sq":
            g.poly([(x + 12, yy + 4), (x + 18, yy + 4), (x + 18, yy + 10), (x + 12, yy + 10)], it[2], 1.2, closed=True)
            g.text(x + 34, yy, it[1], it[2], 8, border=False, keep_color=True, bg=False)
        else:
            color, label, dashes = it[:3]
            fill = it[3] if len(it) > 3 else None
            if fill is None:
                g.poly([(x, yy + 7), (x + 30, yy + 7)], color, 2.5, dashes=dashes)
            else:
                g.poly([(x, yy + 1), (x + 30, yy + 1), (x + 30, yy + 13), (x, yy + 13)], color, hl.AREA_W, closed=True,
                       fill=fill, opacity=hl.AREA_OP, subject="凡例")
            g.text(x + 34, yy, label, color, 8, border=False, bg=False, keep_color=True)
    print("凡例", head, round(x), round(y), "隠す線", round(b[0], 1))
    return (x, y, w, h)


def note(g, s, region, pref, size=8, step=14):
    """説明の箱（ふち 0.5・白地）を、region の中で図面を一番隠さない所に置く。審査機関が読む説明だけを書く
    （社内の連絡事項・日付・「要確認」は書かない：作業マニュアル 2.5 3c。check_internal_notes.py が見る）。"""
    return hl.text_free(g, s, region, pref, size=size, step=step)


def bikou(items):
    """備考の文：1行目「備考」、次から「・」の項目を1行あけて並べる（01 の 54。ほかの頁の算定式の箱と雰囲気を合わせる）。項目は短く（1〜2行）。"""
    return "備考\n" + "\n\n".join("・" + t for t in items)


def note_box(g, items, region, pref=None, w=260, step=14):
    """備考の箱（54 の形）を region の中で図面を一番隠さない所に置く。region は案件ごとに決める
    （例：図面の凡例が左の列にあるなら、それをよけて下の帯 (440, 520, FRAME_X1-4, FRAME_Y1-4)）。pref を省くと region の左下寄り。
    図面を隠すときは、詳しい説明を余白のある頁の備考に寄せ、ここには「〜は14頁の備考」と短く書く（54）。"""
    s = bikou(items)
    h = len(hl.wrap(s, 8, w - 2 * hl.PAD)) * 8 * hl.LH + 2 * hl.PAD
    if pref is None:
        pref = (region[0] + w / 2, region[3] - h / 2)
    return hl.text_free(g, s, region, pref, w=w, step=step)


def frame_regions(g=None):
    """図面枠の中（全体・左半分・右半分）。hl.FRAME_* が入っていればそれ、無ければ頁 g の図面枠（探したもの）を使う。"""
    fr = hl.frame_set()
    if fr is None:
        if g is None:
            raise SystemExit("frame_regions：hl.FRAME_X0〜Y1 を入れるか、頁を渡す（frame_regions(g)）")
        fr = hl._pg_frame(g)
    full = (fr.x0 + 4, fr.y0 + 4, fr.x1 - 4, fr.y1 - 4)
    mid = (fr.x0 + fr.x1) / 2
    return {"全体": full, "左": (full[0], full[1], mid + 10, full[3]), "右": (mid - 10, full[1], full[2], full[3])}


# ---------------- 仕上げ（毎回この順。3.4・3.6） ----------------
def finish(out, path, pages=()):
    """題名を置く → 重なりを出す → 作業用の頁を消す → 游ゴシックだけ縮める → 保存（同じ名前があれば止める）
    → 開き直して太さ・作者・拾い表・題名を確かめる。pages＝hl.Pg の一覧（重なりの報告に使う）。"""
    import os
    import sys
    hl.place_titles()
    for i, g in enumerate(pages):
        rep = hl.report(g, i)
        if rep:
            print("重なり 頁", i + 1, rep[:6])
    if os.path.exists(path):
        sys.exit("保存しない：同じ名前のファイルがある（前のものを old" + chr(92) + "<YYMMDD_HHMM>" + chr(92) + " に移してから）")
    hl.drop_tmp_page(out)
    hl.subset_yu_only(out)
    hl.merge_prev(out)     # --頁 のとき、描き直さない頁は前の版から
    out.save(path, garbage=4, deflate=True, use_objstms=1)   # 同じ元図面の中身が頁ごとに重なって膨らむのを防ぐ（17MB が 3MB ほどになる）
    hl.require_widths(path)    # 中で require_no_table・require_no_comments・require_titles
    print("保存した:", path)
    hl.check_after(path)       # 描いた直後に機械の点検（目で見るのはこのあと）
