# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""WEBプロ 標準入力法の入力シートで、書いた値が見出しの列と合っているか確かめる。合わなければ止める（終了コード 1）。
様式ごとに列の並びが違う（例：様式2-1 は様式1 と違って「建物用途」の列が無く、C 列が室用途の大分類）ので、1列ずれて書く間違いが起きやすい。

使い方:
  python -I check_input_columns.py <標準入力法入力シート.xlsx>

見ること（室の様式：1・2-1・3-1・4・5-1・8 など、見出しの行に「階」と「室用途」がある全部のシート）:
  1. 見出しの行（「階」のある行）と単位の行（「大分類」のある行）を読んで、列の名前を決める（列の位置は決め打ちしない）。
  2. 「建物用途」「室用途 大分類」の列の値が、data シートの建物用途の一覧（BuildingTypeList）にあること。
  3. 「小分類」の列の値が、建物用途の一覧の名前（事務所等 など）になっていないこと（1列ずれの印）。大分類があるのに小分類が空も止める。
  4. 単位が [㎡] [m] [W/台] [台] [-] の列は数値であること。「階」の列が空・数値・建物用途の名前でないこと（「ピット」などの階の名前はよい）。
  5. 様式1 以外の室の様式は、同じ「階＋室名」の行が様式1 にあり、大分類・小分類・室面積・階高・天井高が様式1 と同じこと（転記の照らし合わせ）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import re
import sys

import openpyxl

NUM_UNITS = ("[㎡]", "[m]", "[W/台]", "[台]", "[-]")


def building_types(wb):
    if "data" not in wb.sheetnames:
        return set()
    ws = wb["data"]
    col = None
    for c in ws[1]:
        if c.value == "BuildingTypeList":
            col = c.column
    if not col:
        return set()
    return {ws.cell(r, col).value for r in range(2, ws.max_row + 1) if ws.cell(r, col).value}


def columns(ws):
    """見出しを読む: (データの始まりの行, {名前: 列番号})。室の様式でなければ None"""
    head = unit = None
    for r in range(1, 16):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if head is None and "階" in vals:
            head = r
        if "大分類" in vals:
            unit = r
    if head is None or unit is None:
        return None
    names = {}
    cur = None
    for c in range(1, min(ws.max_column, 40) + 1):
        h = ws.cell(head, c).value
        u = ws.cell(unit, c).value
        h = h.strip() if isinstance(h, str) else h
        if h:
            cur = h
        if u == "大分類":
            names["大分類"] = c
        elif u == "小分類":
            names["小分類"] = c
        elif h and h not in names:
            names[h] = c
        if u in NUM_UNITS and cur:
            names.setdefault("_num", []).append((c, cur, u))
    if "室用途" not in [ws.cell(head, c).value for c in range(1, ws.max_column + 1)] or "大分類" not in names:
        return None
    # 室名の列：「室名」か「名称」か「非空調ゾーン名」
    for k in ("室名", "名称", "非空調ゾーン名"):
        if k in names:
            names["_room"] = names[k]
            break
    start = unit + 1
    for r in range(unit + 1, unit + 4):
        if any(isinstance(ws.cell(r, c).value, str) and ws.cell(r, c).value.startswith("(") for c in range(1, 12)):
            start = r + 1
    return start, names


def rows(ws, start, names):
    room = names.get("_room")
    for r in range(start, ws.max_row + 1):
        fl = ws.cell(r, names["階"]).value
        rm = ws.cell(r, room).value if room else None
        if fl in (None, "") and rm in (None, ""):
            continue
        yield r, fl, rm


def same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 1e-6
    return (a if a not in ("", None) else None) == (b if b not in ("", None) else None)


def main(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    btypes = building_types(wb)
    bad = []
    base = {}
    sheets = []
    for ws in wb.worksheets:
        got = columns(ws)
        if got:
            sheets.append((ws, got))
    if not sheets:
        sys.exit("止めた：室の様式（見出しに「階」「室用途」「大分類」のあるシート）が見つからない。標準入力法の入力シートか確かめる")
    # 様式1 を先に読む
    for ws, (start, names) in sheets:
        if ws.title.startswith("1)"):
            for r, fl, rm in rows(ws, start, names):
                base[(fl, rm)] = {k: ws.cell(r, names[k]).value for k in ("大分類", "小分類", "室面積", "階高", "天井高") if k in names}
    for ws, (start, names) in sheets:
        n = 0
        for r, fl, rm in rows(ws, start, names):
            n += 1
            where = f"{ws.title} {r}行（{fl} {rm}）"
            if fl in (None, "") or isinstance(fl, (int, float)) or fl in btypes:
                bad.append(f"{where}：「階」の列（{openpyxl.utils.get_column_letter(names['階'])}）の値「{fl}」が階でない（空・数値・建物用途）")
            if "建物用途" in names:
                v = ws.cell(r, names["建物用途"]).value
                if btypes and v not in btypes:
                    bad.append(f"{where}：「建物用途」の列の値「{v}」が建物用途の一覧に無い")
            big = ws.cell(r, names["大分類"]).value
            small = ws.cell(r, names["小分類"]).value if "小分類" in names else None
            if btypes and big not in btypes:
                bad.append(f"{where}：「室用途 大分類」の列（{openpyxl.utils.get_column_letter(names['大分類'])}）の値「{big}」が建物用途の一覧に無い")
            if "小分類" in names:
                if small in btypes:
                    bad.append(f"{where}：「小分類」の列に建物用途の名前「{small}」が入っている（1列ずれ）")
                if big and small in (None, ""):
                    bad.append(f"{where}：大分類「{big}」があるのに小分類が空")
            for c, h, u in names.get("_num", []):
                v = ws.cell(r, c).value
                if v not in (None, "") and not isinstance(v, (int, float)):
                    bad.append(f"{where}：「{h} {u}」の列（{openpyxl.utils.get_column_letter(c)}）が数値でない「{v}」")
            if not ws.title.startswith("1)") and base:
                b = base.get((fl, rm))
                if b is None:
                    bad.append(f"{where}：様式1 に同じ「階＋室名」の行が無い（転記の写し間違いか列ずれ）")
                else:
                    for k, v0 in b.items():
                        if k in names and not same(ws.cell(r, names[k]).value, v0):
                            bad.append(f"{where}：「{k}」が様式1 と違う（様式1「{v0}」／この様式「{ws.cell(r, names[k]).value}」）")
        print(f"  {ws.title}：{n} 行")
    for b in bad:
        print("合わない", b)
    if bad:
        sys.exit(f"止めた：見出しの列と合わない値が {len(bad)} か所ある（様式は列の見出しで確かめてから書く）")
    print("OK：室の様式の値は、見出しの列と様式1 に合っている")


if __name__ == "__main__":
    main(sys.argv[1])
