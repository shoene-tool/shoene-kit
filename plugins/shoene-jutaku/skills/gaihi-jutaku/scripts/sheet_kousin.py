# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""申し送りシート（外皮計算・一次エネ入力）を、案件に置く・今の形に作り直す。

使い方:
  python -I sheet_kousin.py <案件フォルダ> [--見るだけ]
    無いシートは作る。前の形のシート（形の印が今と違う・印が無い）は、書いた中身を今の形へ写して作り直し、
    元は「<名前>_前の形_<日付>.xlsx」として残す（消さない）。今の形なら何もしない。
更新のあとの起動（共通プラグインの片付け）と、住宅・複合の案件を作るときに呼ばれる。
"""
import site as _site
import sys
if _site.getusersitepackages() not in sys.path:
    sys.path.append(_site.getusersitepackages())  # 部品（openpyxl）がユーザーの場所に入っていても、python -I で読めるように
import datetime
import importlib.util
import os

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
MARK = "shoene-sheet-form:"
TOOLS = [os.path.join(HERE, "moushiokuri_sheet.py"),
         os.path.join(HERE, "..", "..", "ichiji-jutaku", "scripts", "moushiokuri_ichiji.py")]


def _load(path):
    spec = importlib.util.spec_from_file_location(os.path.splitext(os.path.basename(path))[0], path)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


def form_of(path):
    """シートの形の印（無ければ空）。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        kw = wb.properties.keywords or ""
    finally:
        wb.close()
    return kw[len(MARK):] if kw.startswith(MARK) else ""


def mark(wb, form):
    wb.properties.keywords = MARK + form


def _key(ws, c):
    parts = [str(ws.cell(r, c).value or "").strip() for r in (4, 5)]
    return "|".join(parts) if any(parts) else ""


def _units(old):
    if "住戸一覧" not in old.sheetnames:
        return []
    ws = old["住戸一覧"]
    out = []
    for r in range(8, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v not in (None, ""):
            out.append(str(v).strip())
    return out


def copy_values(old, new):
    """同じ名前のシート・同じ見出し（4・5 行目）の列へ、6 行目と 8 行目からの値を写す（7 行目の記入例は写さない）。写せなかった列を返す。"""
    lost = []
    for wo in old.worksheets:
        if wo.title not in new.sheetnames:
            if any(wo.cell(r, c).value not in (None, "") for r in range(6, wo.max_row + 1) if r != 7 for c in range(1, wo.max_column + 1)):
                lost.append(f"{wo.title}（シートが今の形に無い）")
            continue
        wn = new[wo.title]
        cols = {}
        for c in range(1, wn.max_column + 1):
            k = _key(wn, c)
            if k and k not in cols:
                cols[k] = c
        for c in range(1, wo.max_column + 1):
            k = _key(wo, c)
            vals = [(r, wo.cell(r, c).value) for r in range(6, wo.max_row + 1) if r != 7]
            vals = [(r, v) for r, v in vals if v not in (None, "")]
            if not vals:
                continue
            if k not in cols:
                lost.append(f"{wo.title}の「{k.replace('|', ' ').strip()}」")
                continue
            for r, v in vals:
                wn.cell(r, cols[k]).value = v
    return lost


def tsukurinaosu(case, tool, look=False):
    """1つのシート。[知らせる文] を返す。"""
    import openpyxl
    m = _load(tool)
    form = getattr(m, "FORM", "")
    path = os.path.join(case, m.NAME)
    stem = os.path.splitext(m.NAME)[0]
    if not os.path.exists(path):
        if look:
            return [f"{stem} を置く"]
        wb = m._wb_template([])
        mark(wb, form)
        wb.save(path)
        return [f"{stem} を置いた（住戸と仕様を書いてもらう）"]
    if form_of(path) == form:
        return []
    if look:
        return [f"{stem} を今の形に作り直す"]
    old = openpyxl.load_workbook(path)
    new = m._wb_template(_units(old))
    lost = copy_values(old, new)
    mark(new, form)
    keep = os.path.join(case, f"{stem}_前の形_{datetime.date.today():%y%m%d}.xlsx")
    n = 2
    while os.path.exists(keep):
        keep = os.path.join(case, f"{stem}_前の形_{datetime.date.today():%y%m%d}_{n}.xlsx")
        n += 1
    tmp = path + ".new.xlsx"
    new.save(tmp)
    try:
        os.replace(path, keep)
    except OSError:
        os.remove(tmp)
        return [f"{stem} は開いているので作り直せなかった（閉じてから、次の起動で作り直す）"]
    os.replace(tmp, path)
    msg = f"{stem} を今の形に作り直した（書いた中身は写した。前のものは {os.path.basename(keep)} として残した）"
    if lost:
        msg += "。写せなかった所：" + "・".join(lost[:6]) + "（前のシートから手で写す）"
    return [msg]


def run(case, look=False):
    out = []
    for t in TOOLS:
        if os.path.exists(t):
            try:
                out += tsukurinaosu(case, t, look)
            except Exception as e:  # 1つのシートの失敗で、ほかを止めない
                out.append(f"{os.path.basename(t)} で止まった（{type(e).__name__}：{e}）")
    return out


def main(argv):
    if not argv:
        sys.exit(__doc__)
    msgs = run(os.path.abspath(argv[0]), "--見るだけ" in argv)
    print("\n".join(msgs) if msgs else "申し送りシートは今の形（直すものは無い）")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
