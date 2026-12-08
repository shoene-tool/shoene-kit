# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""Excel（.xlsx/.xlsm）の中身を、シート名・セル番地付きで書き出す（相談役の確かめ・整合確認の読み取り用）。

  python -I xlsx_dump.py <file.xlsx> [--sheet 名前] [--grep 語] [--formulas]

- 既定では保存されている「値」（計算式の結果）を出す。--formulas で計算式も並べて出す。
- --grep：その語を含むセル（と同じ行）だけを出す（全角半角・空白の違いは無視）。
- 元ファイルは読むだけで変更しない。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import argparse
import sys
import unicodedata


def norm(s):
    return "".join(unicodedata.normalize("NFKC", str(s)).split()).lower()


def main():
    p = argparse.ArgumentParser()
    p.add_argument("file")
    p.add_argument("--sheet")
    p.add_argument("--grep")
    p.add_argument("--formulas", action="store_true")
    a = p.parse_args()
    try:
        import openpyxl
    except ImportError:
        sys.exit("openpyxl が必要です: pip install openpyxl")
    wb_v = openpyxl.load_workbook(a.file, data_only=True, read_only=True)
    wb_f = openpyxl.load_workbook(a.file, data_only=False, read_only=True) if a.formulas else None
    key = norm(a.grep) if a.grep else None
    for ws in wb_v.worksheets:
        if a.sheet and ws.title != a.sheet:
            continue
        wf = wb_f[ws.title] if wb_f else None
        f_rows = wf.iter_rows() if wf else None
        print(f"\n=== シート: {ws.title}")
        for row in ws.iter_rows():
            frow = next(f_rows) if f_rows else None
            cells = []
            for i, c in enumerate(row):
                if c.value is None or getattr(c, "coordinate", None) is None:
                    continue
                v = c.value
                s = f"{c.coordinate}={v}"
                if frow is not None:
                    fv = frow[i].value if i < len(frow) else None
                    if isinstance(fv, str) and fv.startswith("="):
                        s += f" [{fv}]"
                cells.append(s)
            if not cells:
                continue
            line = " | ".join(cells)
            if key and key not in norm(line):
                continue
            print(line)
    if wb_f:
        wb_f.close()
    wb_v.close()


if __name__ == "__main__":
    main()
