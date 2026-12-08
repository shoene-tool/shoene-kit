# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""非住宅の入力YAML（拾い値＋仕様）から、入力シート用の下書き（Excel）を作る。

公式の入力シートに直接書く前の「何をどの様式に入れるか」の一覧。特定の計算ソフト・社内様式には依存しない。
公式の入力シートへの書き込みは、sheet_map.py で形を確かめてから excel_apply.ps1（Excel そのもの）で行う。

使い方:
  python -I hijutaku_build.py <非住宅入力.yaml> <出力.xlsx>
  python -I hijutaku_build.py <非住宅入力.yaml> <出力.xlsx> --check
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import os
import sys

import yaml

HOI = ["北", "北東", "東", "南東", "南", "南西", "西", "北西", "水平"]


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    check = "--check" in sys.argv
    if len(args) < 2:
        sys.exit(__doc__)
    d = yaml.safe_load(open(args[0], encoding="utf-8")) or {}
    err, note = [], []
    windows = {w["名称"]: w for w in d.get("開口部仕様") or []}
    insul = {w["名称"]: w for w in d.get("断熱仕様") or []}
    for i, w in enumerate(d.get("外皮") or []):
        where = f"外皮 {i + 1} 行目"
        if w.get("方位") not in HOI:
            err.append(f"{where}: 方位 {w.get('方位')!r}")
        if w.get("断熱仕様") and w["断熱仕様"] not in insul:
            err.append(f"{where}: 断熱仕様「{w['断熱仕様']}」が 断熱仕様: に無い")
        for o in w.get("開口部") or []:
            if o.get("仕様") not in windows:
                err.append(f"{where}: 開口部仕様「{o.get('仕様')}」が 開口部仕様: に無い")
    for k, w in windows.items():
        if w.get("U") in (None, "") or (w.get("種類", "窓") == "窓" and w.get("η") in (None, "")):
            note.append(f"開口部仕様 {k}: U・η が空（建具表・メーカー資料で埋めるか要確認）")
    for k, w in insul.items():
        if w.get("U") in (None, "") and not w.get("断熱材"):
            note.append(f"断熱仕様 {k}: U も断熱材も空")
    for e in err:
        print("誤り:", e)
    for n in note:
        print("要確認（自動）:", n)
    if check or err:
        print("書き方の確認:", "OK" if not err else f"誤り {len(err)} 件")
        sys.exit(1 if err else 0)
    out = args[1]
    if os.path.exists(out):
        sys.exit(f"保存先が既にある（上書きしない。_v2 を付ける）: {out}")

    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    fill, bold = PatternFill("solid", fgColor="E2EFDA"), Font(bold=True)

    def sheet(name, cols, first=False):
        ws = wb.active if first else wb.create_sheet(name)
        ws.title = name
        ws.append(cols)
        for c in ws[1]:
            c.fill, c.font = fill, bold
            ws.column_dimensions[c.column_letter].width = 14
        ws.freeze_panes = "A2"
        return ws

    ws = sheet("様式A 基本情報", ["項目", "値", "出どころ"], first=True)
    for k, v in (d.get("基本情報") or {}).items():
        v = v if isinstance(v, dict) else {"値": v}
        ws.append([k, v.get("値"), v.get("出どころ", "")])

    ws = sheet("様式B-1 開口部仕様", ["名称", "種類", "建具の種類", "ガラス", "U", "η", "出どころ"])
    for k, w in windows.items():
        ws.append([k, w.get("種類", "窓"), w.get("建具"), w.get("ガラス"), w.get("U"), w.get("η"), w.get("出どころ", "")])

    ws = sheet("様式B-2 断熱仕様", ["名称", "部位", "断熱材", "厚さmm", "U", "出どころ"])
    for k, w in insul.items():
        ws.append([k, w.get("部位"), w.get("断熱材"), w.get("厚さ"), w.get("U"), w.get("出どころ", "")])

    ws = sheet("様式B-3 外皮仕様", ["階", "方位", "部位", "断熱仕様", "外皮面積（窓を含む）", "開口部仕様", "開口部の面積", "日除け", "出どころ"])
    for w in d.get("外皮") or []:
        r = ws.max_row + 1
        L, H = w.get("長さ"), w.get("高さ")
        area = w.get("面積") if w.get("面積") not in (None, "") else (f"=ROUND({L}*{H},2)" if L and H else None)
        ops = w.get("開口部") or [{}]
        for j, o in enumerate(ops):
            oa = f"=ROUND({o['W']}*{o['H']}*{o.get('数', 1)},2)" if o.get("W") and o.get("H") else None
            ws.append([w.get("階"), w.get("方位"), w.get("部位", "外壁"), w.get("断熱仕様"), area if j == 0 else None,
                       o.get("仕様"), oa, o.get("日除け"), w.get("出どころ", "")])

    ws = sheet("面積の確かめ", ["方位", "外皮面積の合計", "開口部の面積の合計", "窓面積率"])
    n = sum(max(1, len(w.get("開口部") or [])) for w in d.get("外皮") or []) + 1
    for i, h in enumerate(HOI):
        r = i + 2
        ws.append([h, f'=SUMIF(\'様式B-3 外皮仕様\'!B2:B{n},A{r},\'様式B-3 外皮仕様\'!E2:E{n})',
                   f'=SUMIF(\'様式B-3 外皮仕様\'!B2:B{n},A{r},\'様式B-3 外皮仕様\'!G2:G{n})',
                   f'=IF(B{r}=0,"",ROUND(C{r}/B{r},3))'])

    ws = sheet("設備（様式C〜I）", ["様式", "項目", "値", "出どころ"])
    for k, items in (d.get("設備") or {}).items():
        for it in items or []:
            ws.append([k, it.get("項目"), it.get("値"), it.get("出どころ", "")])

    ws = sheet("要確認", ["番号", "内容"])
    ws.column_dimensions["B"].width = 90
    for i, s in enumerate(list(d.get("要確認") or []) + note):
        ws.append([i + 1, s])
    wb.save(out)
    print("保存:", out)


if __name__ == "__main__":
    main()
