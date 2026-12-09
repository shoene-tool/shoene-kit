# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""拾い図を作るスクリプトの雛形（案件のデータは入っていない）。

新しい案件では、このファイルを案件フォルダの .data/拾い図作業/make_hiroi.py に写し、
「ここから案件ごとに書き換える」の部分だけを、その案件の図面の寸法の数字で書き換える。
寸法はすべて図面に書いてある寸法の数字（通り芯・求積図）から出す。計測値は使わない。

使い方:
  案件で使う:  python -I make_hiroi.py <.data/参照 のグレースケール版.pdf> <【AI出力】05_拾い図/拾い図_<物件名>_<YYMMDD>.pdf> <.data/途中/拾い表.csv>
  直した頁だけ: python -I make_hiroi.py <同じ3つ> --頁 3,5 --前の版 <old に移した前の拾い図.pdf>
               頁は書き出す PDF の1枚目から数える（表紙を書き出すなら表紙が 1）。描かない頁は前の版から写す。頁を足す・減らすときは全部描き直す。
               直した値（高さ・寸法・方位・仕様の記号）を使っているほかの頁も --頁 に入れる。迷ったら全部描き直す。
  描き終わると、機械の点検（check_hiroi_all.py）が続けて流れる。NG を先に直してから目で見る。
  動作確認:    python -I make_hiroi_template.py --demo <作業フォルダ>
               架空の建物の図面（demo_元図面.pdf）を作り、それに拾い図を描く。案件のデータは使わない。
  拾い表（csv）は頭の整理用。.data/途中 に置き、提出しない・拾い図の PDF に入れない。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import csv
import math
import os
import sys

import pymupdf as fitz

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hiroi_lib as H  # noqa: E402

# =====================================================================
# ここから案件ごとに書き換える（下の数字はすべて架空の例）
# =====================================================================
CHECK = ["--no-kyuseki", "架空の例"]   # 描いた直後の点検に足す引数（--type 戸建・--kyuseki <意匠図.pdf>::頁 など。01 の 3.6）
PAGES = [1]                      # 元図面の写しから使う頁（1 始まり）。順は 方位確認 → 高さ → 各階の外壁 → 屋根 → 床面積
UP_DEG = 0.0                     # 図面の上の方位角（真北から時計回りの度）。配置図の真北から決める

# 通り芯（mm）。原点 X1/Y1、x は右向き、y は図面の下向き
X = {"X1": 0, "X2": 9100}
Y = {"Y1": 0, "Y2": 7280}

# 高さ（mm）。基準レベルは相談役の資料 2.2 の表に従う
LV = {"GL": 0, "土間床上端": 300, "基礎天端": 400, "2FL": 3300}
HGT = {"1F": 2900}               # 外壁の高さ（例：基礎天端〜軒桁上端）。下端・上端は 02 の 2.2 の表。土間床上端（床断熱は断熱した床面の上端）が GL より低いときは GL から（札に「（GL〜）」）、天井断熱ならいちばん上は天井まで（札に「（〜天井）」）

FACE = {"Y1": 0, "X2": 90, "Y2": 180, "X1": 270}   # 外向きの向き（図面の上から時計回りの度）

# 外壁の線（階ごと）：(始点, 終点, 面, 区分)。外回り（時計回り）に並べると、寸法の文字が外側に付く
WALLS = {
    "1F": [((X["X1"], Y["Y1"]), (X["X2"], Y["Y1"]), "Y1", "外気"),
           ((X["X2"], Y["Y1"]), (X["X2"], Y["Y2"]), "X2", "外気"),
           ((X["X2"], Y["Y2"]), (X["X1"], Y["Y2"]), "Y2", "外気"),
           ((X["X1"], Y["Y2"]), (X["X1"], Y["Y1"]), "X1", "外気")],
}

# 頁の上の座標：通り芯2本の位置（pt）と寸法から mm→pt を決める（図面ごとに測って書く）
PLAN = dict(x0=200.0, y0=200.0, s=(200.0 + 9100 * 72 / 25.4 / 100 - 200.0) / 9100)   # 例：1/100


def to_pt(p):
    return fitz.Point(PLAN["x0"] + p[0] * PLAN["s"], PLAN["y0"] + p[1] * PLAN["s"])


TITLE = "拾い図 外壁"   # 題名は集計表のシート名とそろえる（集計表「集計表 外壁」）。（集計表 …）は書かない
# =====================================================================
# ここまで
# =====================================================================


def make_demo_drawing(path):
    """動作確認用の架空の図面（A3 横・1/100）。頁の中身として描く＝『元図面』の代わり。"""
    doc = fitz.open()
    page = doc.new_page(width=1190.55, height=841.89)
    sh = page.new_shape()
    a, b = to_pt((0, 0)), to_pt((9100, 7280))
    sh.draw_rect(fitz.Rect(a, b))
    sh.finish(color=(0, 0, 0), width=0.8)
    sh.draw_rect(fitz.Rect(20, 20, 1170, 822))
    sh.finish(color=(0, 0, 0), width=1.2)
    sh.commit()
    page.insert_text((a.x, a.y - 30), "9100", fontsize=9)
    page.insert_text((b.x + 15, (a.y + b.y) / 2), "7280", fontsize=9)
    page.insert_text((900, 800), "DEMO PLAN 1/100 (fictional)", fontsize=10)
    doc.save(path)


def draw(src, out, csv_path):
    H.require_gray(src)               # 下絵はグレースケール版（.data/参照/<元の名前>_グレースケール.pdf）。色が残っていたら止まる
    doc = H.copy_pages(src, PAGES)
    pgs = [H.Pg(doc[i]) for i in range(len(PAGES))]   # 頁を写し終えてから Pg を作る
    H.CHECK = CHECK
    pg = pgs[0]
    rows = []
    for fl, ws in (WALLS.items() if H.want(1) else ()):   # 頁ごとに if H.want(頁): で囲む（--頁 のとき、描かない頁は前の版から）
        color = H.RED
        pts = [to_pt(ws[0][0])] + [to_pt(w[1]) for w in ws]
        pg.poly(pts, color, 2.5)
        for a, b, face, kind in ws:
            L = H.length(a, b)
            name, deg = H.hoi(UP_DEG, FACE[face])
            H.seg_label(pg, a, b, f"{H.fmt(L)}(H={HGT[fl]})", color, to_pt, off=8)
            rows.append(dict(部位="外壁", 階=fl, 面=face, 方位=name, 方位角=deg, 区分=kind,
                             長さ_mm=round(L, 2), 高さ_mm=HGT[fl]))
        H.legend(pg, 60, 700, [(color, f"外壁 W H={HGT[fl]}mm C=1.0 外気", None)])
    if H.want(1):
        pg.title(s=TITLE)   # 図面枠の内側の空いている所に、finish が自動で置く
    back = H.finish(doc, out)
    H.require_widths(out)             # 出す前の点検（線の太さ・拾い表の頁・作者とコメント・題名）。開き直して見る
    if rows and not H.ONLY:   # 直した頁だけのときは、その頁の行だけになるので拾い表は書き換えない
        with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)
    print("保存:", out, "／拾い表:", csv_path, "／元図面の側で元に戻した番号の数:", back)
    H.check_after(out)                # 描いた直後に機械の点検（目で見るのはこのあと）


if __name__ == "__main__":
    if len(sys.argv) >= 2 and sys.argv[1] == "--demo":
        wd = sys.argv[2] if len(sys.argv) > 2 else "."
        os.makedirs(wd, exist_ok=True)
        src = os.path.join(wd, "demo_元図面.pdf")
        make_demo_drawing(src)
        draw(src, os.path.join(wd, "demo_拾い図.pdf"), os.path.join(wd, "demo_拾い表.csv"))
    elif len(sys.argv) == 4:
        draw(*sys.argv[1:4])
    else:
        print(__doc__)
        sys.exit(1)
