# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""公式の入力シート（モデル建物法入力支援ツール・標準入力法）の形を読み出す（読むだけ。保存しない）。

使い方:  python -I sheet_map.py <公式入力シート.xlsx> [--rows 15]
シートごとに、名前・使っている範囲・先頭の何行か（見出し）を表示する。
入力シートは版で列の並びが変わるので、書き込む前に必ずこれで今の形を確かめ、どのセルに何を書くかを決める。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import sys

import openpyxl


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    rows = int(sys.argv[sys.argv.index("--rows") + 1]) if "--rows" in sys.argv else 15
    wb = openpyxl.load_workbook(sys.argv[1], data_only=False)  # 読むだけ（保存しない）
    for ws in wb.worksheets:
        print(f"=== {ws.title}  （範囲 {ws.dimensions}・状態 {ws.sheet_state}）")
        for r_i, row in enumerate(ws.iter_rows(max_row=rows, values_only=False), start=1):
            cells = [f"{c.coordinate}={str(c.value)[:24]}" for c in row if c.value not in (None, "")]
            if cells:
                print(f"  {r_i:>3}: " + " | ".join(cells[:14]))


if __name__ == "__main__":
    main()
