# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""初めての方の練習用：架空の見本の案件を1つ作り、1案件の流れを通しで試せるようにする。

使い方:
  python -I mihon_anken.py <作業フォルダ> [--名前 <役割の名前>]
        <作業フォルダ>/練習_見本邸/ を作る（担当の欄は --名前。省くと空）。元資料は .system/練習_元資料/ に
        架空の平面図・立面図・建具表の PDF を作る（実在の物件ではない。数字はすべて架空）。
        練習の手順は 案件フォルダの人間⇔AI申し送り.md の「人から AI へ」に書く。練習が済んだらフォルダごと消してよい
必要な部品：pymupdf（無ければ PDF は作らず、手順だけ書く）。
"""
import argparse
import os
import site as _site
import subprocess
import sys

sys.dont_write_bytecode = True
if _site.getusersitepackages() not in sys.path:
    sys.path.append(_site.getusersitepackages())
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import hinshitsu_lib as L  # noqa: E402

CASE = "練習_見本邸"
STEPS = """
## 練習の手順（架空の見本の案件。1つずつ AI に頼んでみてください）

1. 「届いた資料を確かめて」→ 読めるか（yomeru_check）・届いた資料の一覧（anken_daicho shiryou）・足りない資料（ashiri_shiryou）
2. 「図面どうしの食い違いを見て」→ zumen_kuichigai（建具表の AW-3 が平面図に無い、を見つけられたら成功）
3. 「設計者への確かめの文を作って」→ 1通にまとめた下書き（ashiri_shiryou --文）
4. 「拾い図を作って」→ 拾い図・集計表（hiroi-zumen）。値の点検（atai_check yaml）
5. 「平面図の新しい版が来た」→ 練習_元資料 の 平面図_改2.pdf を見て、違い（zumen_sabun）と作り直しの点検（saisaku_check）
6. 「出す前の確かめをして」→ 確かめの報告（kakunin_houkoku）を見る
7. 「案件を閉じて」→ 閉じる前の点検（anken_daicho tojiru）
"""


def draw(path, title, kind, wide=10010, deep=8190):
    import pymupdf as fitz
    doc = fitz.open()
    pg = doc.new_page(width=1190.55, height=841.89)
    s = 72 / 25.4 / 100
    ox, oy = 250, 180
    pg.insert_text((60, 60), title, fontname="japan", fontsize=18)
    pg.insert_text((60, 85), "架空の見本（練習用・実在の物件ではない）　縮尺 1/100", fontname="japan", fontsize=9)
    if kind == "平面図":
        r = fitz.Rect(ox, oy, ox + wide * s, oy + deep * s)
        pg.draw_rect(r, color=(0, 0, 0), width=1.5)
        pg.insert_text((r.x0 + 40, r.y0 + 60), "LDK", fontname="japan", fontsize=11)
        pg.insert_text((r.x0 + 200, r.y0 + 60), "洋室", fontname="japan", fontsize=11)
        pg.insert_text((r.x0 + 40, r.y1 + 18), f"{wide}", fontname="japan", fontsize=8)
        for i, sym in enumerate(("AW-1", "AW-2", "AD-1")):
            pg.insert_text((r.x0 + 60 + i * 90, r.y1 - 8), sym, fontname="japan", fontsize=8)
        pg.insert_text((900, 120), "N ↑", fontname="japan", fontsize=12)
    elif kind == "立面図":
        pg.draw_rect(fitz.Rect(ox, oy, ox + wide * s, oy + 5800 * s), color=(0, 0, 0), width=1.2)
        for i, sym in enumerate(("AW-1", "AW-2")):
            pg.insert_text((ox + 60 + i * 120, oy + 80), sym, fontname="japan", fontsize=8)
    else:
        y = 140
        pg.insert_text((60, y), "記号　種別　W　H　U値　η値", fontname="japan", fontsize=10)
        for row in ("AW-1　窓　1690　1170　2.33　0.51", "AW-2　窓　780　970　2.33　0.51",
                    "AW-3　窓　1690　570　2.33　0.51", "AD-1　ドア　870　2330　2.33　—"):
            y += 18
            pg.insert_text((60, y), row, fontname="japan", fontsize=10)
    doc.save(path)


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("work")
    ap.add_argument("--名前", dest="name", default="")
    a = ap.parse_args(argv)
    work = os.path.abspath(a.work)
    if not os.path.isdir(os.path.join(work, "省エネ設定")):
        print("NG 作業フォルダ（初回設定をしたフォルダ）を渡す")
        return 2
    case = os.path.join(work, CASE)
    src = os.path.join(work, ".system", "練習_元資料")
    if os.path.exists(case):
        print(f"もうあります：{case}（作り直すときは、そのフォルダを消してから）")
        return 0
    os.makedirs(src, exist_ok=True)
    try:
        draw(os.path.join(src, "平面図_改1.pdf"), "1階 平面図", "平面図")
        draw(os.path.join(src, "立面図.pdf"), "南 立面図", "立面図")
        draw(os.path.join(src, "建具表.pdf"), "建具表", "建具表")
        draw(os.path.join(src, "平面図_改2.pdf"), "1階 平面図（改2）", "平面図", wide=10920)
        made = True
    except Exception as e:
        print(f"注意 PDF を作れませんでした（{e}）。手順だけ書きます")
        made = False
    r = subprocess.run([sys.executable, "-I", os.path.join(HERE, "case_folder.py"), "make", case, "--種類", "住宅",
                        "--元資料", src, "--リンク", src, "--作業フォルダ", work] + (["--担当", a.name] if a.name else []), capture_output=True, text=True, encoding="utf-8")
    if not os.path.isdir(case):
        print("NG 案件フォルダを作れませんでした\n" + r.stdout + r.stderr)
        return 1
    L.write_json(L.daicho(case, "基本情報.json"), {"物件名": "見本邸（練習）", "所在地": "架空の町1-2-3", "地域の区分": "6",
                                                 "用途": "一戸建ての住宅", "建て方": "一戸建て住宅", "構造": "木造", "階数": "2", "延べ面積": "99.37"})
    note = os.path.join(case, "人間⇔AI申し送り.md")
    if os.path.exists(note):
        t = open(note, encoding="utf-8").read()
        t = t.replace("## 人から AI へ", STEPS.strip() + "\n\n## 人から AI へ", 1)
        open(note, "w", encoding="utf-8", newline="\n").write(t)
    print(f"練習の案件を作りました：{case}" + ("" if made else "（PDF なし）"))
    print("人間⇔AI申し送り.md の「練習の手順」の順に、AI に頼んでみてください。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
