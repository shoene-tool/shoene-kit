# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""よい拾い図の見本（架空の建物）を作る。案件のデータは使わない。

使い方:
  python -I mihon_hiroi.py <出すフォルダ>
        架空の図面（mihon_元図面.pdf。A3 横・1/100・9.100×7.280 の平屋）と、それに描いた拾い図の見本
        （mihon_拾い図.pdf：外壁・床面積の2頁）を作り、出す前の点検（check_hiroi_all.py）にかけて結果を出す。
        出すフォルダは作業フォルダの外か、作業フォルダの「練習」の下にする（案件フォルダに入れない）。

見本で分かること（01_拾い図の作り方.md の決まりの形）:
  - 外壁：方位の色の線 2.5・長さ（6pt・外側）・凡例は線（3.3b・3.3）
  - 床面積：塗りの範囲・矩形の範囲に同系色の点線の ×（82）・図の中は寸法だけ（83）・寸法は引出線で指す（86・90）・
    枠付きの算定式の箱は白地（84）・式の箱は「名前／1項ずつ改行／＝合計」（44）・計算書に入れる値は赤（41）
  - 寸法は延床の求積図（壁芯）の寸法と同じ（87。点検の --kyuseki に元図面を渡して照らす）
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import os
import subprocess
import sys

import pymupdf as fitz

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import hiroi_lib as H  # noqa: E402
import make_hiroi_template as T  # noqa: E402

W_MM, D_MM = 9100, 7280


def make_drawing(path):
    """架空の図面（求積図を兼ねる）。頁の中身として描く。"""
    doc = fitz.open()
    page = doc.new_page(width=1190.55, height=841.89)
    sh = page.new_shape()
    a, b = T.to_pt((0, 0)), T.to_pt((W_MM, D_MM))
    sh.draw_rect(fitz.Rect(a, b))
    sh.finish(color=(0, 0, 0), width=0.8)
    sh.draw_rect(fitz.Rect(20, 20, 1170, 822))
    sh.finish(color=(0, 0, 0), width=1.2)
    sh.commit()
    page.insert_text((a.x + 120, a.y - 30), "9,100", fontsize=9)
    page.insert_text((b.x + 15, (a.y + b.y) / 2), "7,280", fontsize=9)
    page.insert_text((60, 790), "AREA: 9,100 x 7,280 (wall center)", fontsize=9)
    page.insert_text((880, 800), "SAMPLE PLAN 1/100 (fictional)", fontsize=10)
    doc.save(path)


def draw(src, out):
    H.require_gray(src)
    doc = H.copy_pages(src, [1, 1])
    p1, p2 = H.Pg(doc[0]), H.Pg(doc[1])
    # 1頁目：外壁
    ws = T.WALLS["1F"]
    pts = [T.to_pt(ws[0][0])] + [T.to_pt(w[1]) for w in ws]
    p1.poly(pts, H.RED, 2.5)
    for a, b, face, kind in ws:
        H.seg_label(p1, a, b, f"{H.fmt(H.length(a, b))}(H={T.HGT['1F']})", H.RED, T.to_pt, off=8)
    H.legend(p1, 60, 700, [(H.RED, f"外壁 H={T.HGT['1F']}mm C=1.0 外気", None)])
    p1.title(s="拾い図 外壁")
    # 2頁目：床面積
    a, b = T.to_pt((0, 0)), T.to_pt((W_MM, D_MM))
    blue = H.BLUE
    p2.poly([(a.x, a.y), (b.x, a.y), (b.x, b.y), (a.x, b.y)], blue, 1.0, closed=True, fill=H.FILL["blue"], opacity=0.35)
    p2.area_cross(a.x, a.y, b.x, b.y, blue)
    p2.dim_lead(((a.x + b.x) / 2 - 60, a.y), "9.100")
    p2.dim_lead((b.x, (a.y + b.y) / 2 + 40), "7.280")
    area = round(W_MM / 1000 * D_MM / 1000, 2)
    p2.text(b.x + 70, b.y - 40, "床面積①\n9.100×7.280\n＝" + H.RS + f"{area:.2f}㎡" + H.RE, border=True, bg=True)
    p2.title(s="拾い図 床面積")
    H.finish(doc, out)
    H.require_widths(out)
    return area


def main(argv=None):
    a = list(sys.argv[1:] if argv is None else argv)
    if len(a) != 1:
        print(__doc__)
        return 2
    wd = os.path.abspath(a[0])
    os.makedirs(wd, exist_ok=True)
    src = os.path.join(wd, "mihon_元図面.pdf")
    out = os.path.join(wd, "mihon_拾い図.pdf")
    for p in (src, out):
        if os.path.exists(p):
            print(f"止めた：同じ名前のファイルがある（前のものを消すか、別のフォルダに）：{p}")
            return 2
    make_drawing(src)
    area = draw(src, out)
    print(f"見本の拾い図 → {out}（床面積 {area:.2f}㎡）")
    r = subprocess.run([sys.executable, "-I", os.path.join(HERE, "check_hiroi_all.py"), out, "--base", src,
                        "--kyuseki", src, "--no-stamp"], capture_output=True, text=True, encoding="utf-8", errors="replace")
    print(r.stdout.strip())
    return r.returncode


if __name__ == "__main__":
    sys.exit(main())
