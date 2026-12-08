# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""図面どうしの食い違いを、作業の最初に探す（読むだけ）。

使い方:
  python -I zumen_kuichigai.py <図面.pdf>... [--記号 "AW|SD|AD|WD|SW|FIX"]

- 建具の記号（AW-1・AW01・SD2 など）が、どの頁に何回出てくるかを表にする。
- 頁の題名（建具表・平面図・立面図・断面図・矩計図）を文字から推して、
  「建具表にあるのに平面図に無い」「平面図にあるのに建具表に無い」「立面図に出てこない」記号を出す（注意）。
- 室名（LDK・洋室・和室・浴室 など）が平面図と求積・仕上表で合っているかの手がかりも出す。
文字の無い PDF（画像だけ）は探せない（yomeru_check.py で先に確かめる）。最後は目で確かめ、計算の値に関わる食い違い
（開口部の数・寸法など）だけを設計者に1通でまとめて聞く。室名の食い違いは自分の読み取りの手がかりで、
審査機関の質疑で言われない限り設計者には聞かない。
"""
import argparse
import os
import re
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", "scripts")))
import hinshitsu_lib as L  # noqa: E402

KINDS = (("建具表", r"建具表|建具リスト|キープラン"), ("平面図", r"平面図|平面詳細図"), ("立面図", r"立面図"),
         ("断面図", r"断面図|矩計図|かなばかり"), ("仕上表", r"仕上表|仕上げ表|求積"))
ROOMS = ("LDK", "リビング", "ダイニング", "キッチン", "洋室", "和室", "寝室", "子供室", "浴室", "洗面", "脱衣", "トイレ", "WC", "玄関", "ホール", "納戸", "WIC")


def norm(sym):
    m = re.match(r"([A-Z]{1,4})\s*[-－]?\s*0*(\d{1,3})", sym)
    return f"{m.group(1)}-{int(m.group(2))}" if m else sym


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("pdfs", nargs="+")
    ap.add_argument("--記号", dest="sym", default="AW|SD|AD|WD|SW|FIX|PW|DW|SSD|AG|SG|AF")
    a = ap.parse_args(argv)
    pat = re.compile(r"(?<![A-Za-z])(?:" + a.sym + r")\s*[-－]?\s*\d{1,3}(?!\d)")
    table = {}      # 記号 → {種類: 回数}
    rooms = {}
    pages = []
    for f in a.pdfs:
        try:
            text = L.read_text(f)
        except Exception as e:
            print(f"NG {os.path.basename(f)}：読めない（{e}）")
            continue
        for i, pt in enumerate(text.split("\f"), 1):
            head = pt[:400] + pt[-400:]
            kind = next((k for k, rx in KINDS if re.search(rx, head)), "その他")
            pages.append((os.path.basename(f), i, kind))
            for m in pat.finditer(pt):
                s = norm(m.group(0).replace(" ", ""))
                table.setdefault(s, {}).setdefault(kind, 0)
                table[s][kind] += 1
            for r in ROOMS:
                c = pt.count(r)
                if c:
                    rooms.setdefault(r, {}).setdefault(kind, 0)
                    rooms[r][kind] += c
    print("頁の種類：" + "・".join(f"{n} 頁{i}={k}" for n, i, k in pages))
    if not table:
        print("注意 建具の記号が見つかりません（文字の無い PDF か、記号の形が違う。--記号 で形を足す）")
        return 0
    cols = [k for k, _ in KINDS] + ["その他"]
    print("| 記号 | " + " | ".join(cols) + " |\n|---|" + "---|" * len(cols))
    for s in sorted(table, key=lambda x: (x.split("-")[0], int(x.split("-")[1]) if x.split("-")[-1].isdigit() else 0)):
        print(f"| {s} | " + " | ".join(str(table[s].get(c, "")) for c in cols) + " |")
    have = {k for _, _, k in pages}
    warn = 0
    for s, d in sorted(table.items()):
        if "建具表" in have and "平面図" in have:
            if d.get("建具表") and not d.get("平面図"):
                print(f"注意 {s}：建具表にあるのに平面図に無い"); warn += 1
            if d.get("平面図") and not d.get("建具表"):
                print(f"注意 {s}：平面図にあるのに建具表に無い（建具表の抜けか、記号の書き違い）"); warn += 1
        if "立面図" in have and d.get("平面図") and not d.get("立面図") and s.split("-")[0] in ("AW", "FIX", "PW", "AF"):
            print(f"注意 {s}：窓なのに立面図に出てこない（立面図に記号を書かない図面なら目で数える）"); warn += 1
    if "仕上表" in have and "平面図" in have:
        for r, d in rooms.items():
            if d.get("平面図") and not d.get("仕上表"):
                print(f"注意 室名「{r}」：平面図にあるのに仕上表・求積に無い（計算に関わらなければ設計者には聞かない）"); warn += 1
    if "建具表" not in have:
        print("注意 建具表の頁が見つかりません（建具表が無ければ、縮尺で測らずに設計者にお願いする：拾い図の作り方【必須】71）")
    print(f"図面どうしの食い違い：記号 {len(table)}・注意 {warn}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
