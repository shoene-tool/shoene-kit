# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""標準入力法の入力シート 様式1 で、共用の通り道（廊下・階段・通路）が階ごとにそろっているか確かめる。抜けがあれば止める（終了コード 1）。
共用の通り道は、1階だけ・一部の階だけ抜けやすい（見逃しの多い所）。

使い方:
  python -I check_floor_corridors.py <標準入力法入力シート.xlsx> [拾い図.pdf]

見ること:
  1. 「1) 室仕様」（見出しに「階」「室用途」がある様式1）の行のうち、小分類か室名に「廊下」「階段」「通路」があるものを通り道とする。
  2. 室名の終わりの階の番号（「屋外廊下-3」の「-3」、「3F」）を外した名前で、階ごとの名前の集まりを作る。
  3. ほかの階にあって、その階に無い名前を一覧にして止める（例：1F に「屋外直通階段2」が無い）。
     ピット・PH・R など通り道が1つも無い階は見ない（地上階のあいだで通り道が1つも無い階は止める）。
  4. 逃げ道：拾い図の PDF を渡すと、その階（「1F」「1階」）とその名前と「無い／なし／ない」が同じ注釈か同じ頁の文にあれば通す
     （1F・最上階だけ形が違う理由を拾い図に書いておく）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import re
import sys
from collections import defaultdict

import openpyxl

KEYS = ("廊下", "階段", "通路")


def find_sheet(wb):
    for ws in wb.worksheets:
        for r in range(1, 12):
            vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column, 30) + 1)]
            if "階" in vals and "室用途" in vals and ("室名" in vals):
                return ws, r
    return None, None


def floor_no(fl):
    m = re.fullmatch(r"\s*(\d+)\s*[FＦ階]\s*", str(fl))
    return int(m.group(1)) if m else None


def base_name(name, fl):
    n = str(name).strip()
    fno = floor_no(fl)
    n = re.sub(r"\s*[-－ー_]\s*\d+\s*$", "", n)        # 屋外廊下-3
    if fno is not None:
        n = re.sub(rf"\s*\(?{fno}\s*[FＦ階]\)?\s*", "", n)   # 3F廊下・廊下（3階）
    return n.strip() or str(name)


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    wb = openpyxl.load_workbook(sys.argv[1], data_only=True)
    ws, head = find_sheet(wb)
    if ws is None:
        sys.exit("止めた：様式1（見出しに 階・室名・室用途 がある表）が見つからない")
    hv = {ws.cell(head, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(head, c).value}
    unit = head + 1
    c_fl, c_room = hv["階"], hv["室名"]
    c_small = next((c for c in range(1, ws.max_column + 1) if ws.cell(unit, c).value == "小分類"), None)
    floors = defaultdict(set)
    allfl = set()
    for r in range(unit + 1, ws.max_row + 1):
        fl, room = ws.cell(r, c_fl).value, ws.cell(r, c_room).value
        if not fl or not room or str(fl).startswith("("):
            continue
        allfl.add(str(fl).strip())
        small = str(ws.cell(r, c_small).value or "") if c_small else ""
        if any(k in small or k in str(room) for k in KEYS):
            floors[str(fl).strip()].add(base_name(room, fl))
    nums = sorted(n for n in (floor_no(f) for f in allfl) if n is not None)
    ground = [f"{n}F" for n in range(nums[0], nums[-1] + 1)] if nums else []
    keyfl = {f: floors.get(f, set()) for f in ground}
    union = set().union(*keyfl.values()) if keyfl else set()
    miss = []
    for f in ground:
        for n in sorted(union - keyfl[f]):
            miss.append((f, n))
    texts = []
    if len(sys.argv) > 2:
        import pymupdf as fitz
        doc = fitz.open(sys.argv[2])
        for pg in doc:
            texts.append(pg.get_text())
            for a in pg.annots() or []:
                t = (a.info.get("content") or "")
                try:
                    t += a.get_text() if hasattr(a, "get_text") else ""
                except Exception:
                    pass
                texts.append(t)
    ok, bad = [], []
    for f, n in miss:
        fn = floor_no(f)
        tags = (f, f"{fn}階")
        hit = any(n in t and any(tg in t for tg in tags) and any(w in t for w in ("無い", "なし", "ない")) for t in texts)
        (ok if hit else bad).append((f, n))
    for f in ground:
        print(f, "通り道", len(keyfl[f]), "：", "・".join(sorted(keyfl[f])) or "（無し）")
    for f, n in ok:
        print("通した（拾い図に理由がある）：", f, n)
    if bad:
        for f, n in bad:
            print("抜け？：", f, "に", n, "が無い（ほかの階にはある）")
        sys.exit(f"止めた：通り道（廊下・階段・通路）が階でそろっていないところが {len(bad)} か所ある。"
                 "拾い図で確かめて行を足すか、形が違う理由を拾い図に「{階} の {名前} は無い（理由）」と書いて PDF を渡す")
    print("OK：通り道（廊下・階段・通路）は全部の地上階でそろっている")


if __name__ == "__main__":
    main()
