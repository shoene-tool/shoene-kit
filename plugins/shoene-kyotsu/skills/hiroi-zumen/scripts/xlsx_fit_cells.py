# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""Excel の表で、文字がセルに入りきらず切れる（はみ出して隣の値に隠れる）所を見つけ、直す道具（01 の【必須】81）。

温度差係数判定の別紙・集計表など、Excel から PDF にする表で使う。入らないときは、人が読めるぎりぎり（7pt）まで文字を小さくしてよい。

使い方：
  点検だけ： python -I xlsx_fit_cells.py <ブック.xlsx> [--sheet 名前の一部]...
  直す（このツールが作ったブック。ボタン・図の無いもの）：
            python -I xlsx_fit_cells.py <ブック.xlsx> --fix <出力.xlsx> [--sheet 名前の一部]...
  直す（ボタン・図・印刷の設定のある様式）：
            python -I xlsx_fit_cells.py <ブック.xlsx> --plan <手順.json> [--sheet 名前の一部]...
            → 非住宅プランの excel_apply.ps1 <ブック.xlsx> <手順.json> <出力.xlsx> で Excel に入れる
              （openpyxl で保存するとボタン・図が消えるため。非住宅プランが無いときは、出た一覧のとおり Excel で手で直す）
  （元のブックは変えない。直したら PDF にして目でも見る）

見方（Excel の表示と同じ考え方の見積もり）：
  - 折り返さない文字は、右の空いたセルへはみ出して表示される。右のセルに値があるとそこで切れる。
    → 自分の列＋右に続く空いた列（印刷範囲の中）の幅で足りるかを見る。
  - 折り返す文字（wrap_text）は、行の高さで足りるかを見る。
  - 幅は全角 2・半角 1 の文字数 × 文字の大きさ/11 で見積もる（Excel の列幅の単位は 11pt の半角1字）。
  - 数式のセルは結果の長さが分からないので、数字の書式の桁の数（書式なしは6字）で見る。
直し方の順：
  1. 列の幅を広げる（その列の今の幅の 1.6 倍まで・印刷範囲の全体の幅は元の 1.15 倍まで）
  2. それでも入らなければ、文字を小さくする（下限 MIN_PT＝7pt。A4・A3 に印刷して人が読める下限）
  3. それでも入らなければ、折り返しにして行を高くする
"""
import site as _site  # noqa: E402
import sys
if _site.getusersitepackages() not in sys.path:
    sys.path.append(_site.getusersitepackages())  # 部品（openpyxl）がユーザーの場所に入っていても python -I で読めるように
import argparse
import unicodedata
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import Alignment, Font

MIN_PT = 7.0          # 人が読める下限の文字の大きさ（A4・A3 に印刷した表。01 の【必須】81）
DEFAULT_W = 8.43
PAD = 0.8             # セルの左右の余白（列幅の単位）


def text_units(s, pt):
    n = 0.0
    for ch in str(s):
        n += 2.0 if unicodedata.east_asian_width(ch) in ("W", "F", "A") else 1.0
    return n * pt / 11.0


def col_w(ws, c):
    w = ws.column_dimensions[get_column_letter(c)].width
    return w if w else DEFAULT_W


def print_cols(ws):
    pa = ws.print_area
    if pa:
        rng = pa.split("!")[-1].replace("$", "")
        a, b = rng.split(":")
        c0 = column_index_from_string("".join(ch for ch in a if ch.isalpha()))
        c1 = column_index_from_string("".join(ch for ch in b if ch.isalpha()))
        return c0, c1
    return 1, ws.max_column


def merged_width(ws, cell):
    for m in ws.merged_cells.ranges:
        if cell.coordinate in m:
            if (cell.row, cell.column) != (m.min_row, m.min_col):
                return None, None          # 結合の左上以外は見ない
            return sum(col_w(ws, c) for c in range(m.min_col, m.max_col + 1)), m
    return None, False


def shown_text(cell):
    v = cell.value
    if v is None:
        return ""
    if (isinstance(v, str) and v.startswith("=")) or not isinstance(v, (str, int, float)):   # 数式（配列の数式も）
        fmt = cell.number_format or "General"
        if fmt == "General":
            return "00.000"              # 数式の結果の長さの見積もり（書式なし：6字）
        return "0" * max(1, sum(1 for ch in fmt.split(";")[0] if ch in "0#?.,"))   # 書式の桁の数
    if isinstance(v, float):
        return ("%.3f" % v).rstrip("0").rstrip(".")
    return str(v)


def problems(ws):
    c0, c1 = print_cols(ws)
    out = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.value in (None, "") or not (c0 <= cell.column <= c1):
                continue
            s = shown_text(cell)
            pt = float(cell.font.sz or 11)
            mw, m = merged_width(ws, cell)
            if mw is None and m is None:
                continue
            wrap = bool(cell.alignment.wrap_text)
            if m:
                avail = mw
                last = m.max_col
            else:
                avail = col_w(ws, cell.column)
                last = cell.column
                numeric = not isinstance(cell.value, str) or cell.value.startswith("=")   # 数字・数式ははみ出さず ### になる
                if not wrap and not numeric:
                    c = cell.column + 1
                    while c <= c1 and ws.cell(cell.row, c).value in (None, ""):
                        avail += col_w(ws, c)
                        c += 1
            lines = s.split("\n")
            need = max(text_units(l, pt) for l in lines) + PAD
            if wrap:
                import math
                inner = max(avail - PAD, 1)
                nlines = sum(max(1, math.ceil(text_units(l, pt) / inner)) for l in lines)
                h = ws.row_dimensions[cell.row].height or 15
                if nlines * pt * 1.3 > h + 0.5:
                    out.append((cell, "行の高さが足りない", nlines * pt * 1.3, h))
            elif need > avail + 0.05:
                out.append((cell, "幅が足りない", need, avail))
    return out


def fix(ws):
    c0, c1 = print_cols(ws)
    total0 = sum(col_w(ws, c) for c in range(c0, c1 + 1))
    base = {c: col_w(ws, c) for c in range(c0, c1 + 1)}
    done = []
    for _ in range(3):
        for cell, kind, need, have in problems(ws):
            if kind == "幅が足りない":
                c = cell.column
                total = sum(col_w(ws, k) for k in range(c0, c1 + 1))
                room = min(base.get(c, have) * 1.6 - col_w(ws, c), total0 * 1.15 - total)
                add = min(need - have, max(room, 0))
                if add > 0.05:
                    ws.column_dimensions[get_column_letter(c)].width = round(col_w(ws, c) + add + 0.1, 2)
                    done.append("%s 列を広げた" % get_column_letter(c))
                    continue
                import math
                pt = float(cell.font.sz or 11)
                new_pt = max(MIN_PT, math.floor(pt * (have - PAD) / (need - PAD) * 2) / 2)   # 0.5pt 刻みで切り下げ
                if new_pt < pt - 0.1:
                    f = cell.font
                    cell.font = Font(name=f.name, sz=new_pt, b=f.b, i=f.i, color=f.color, u=f.u)
                    done.append("%s を %.1fpt に" % (cell.coordinate, new_pt))
                    if text_units(shown_text(cell), new_pt) + PAD <= have + 0.05 or new_pt > MIN_PT:
                        continue                 # 下限まで下げても入らないときだけ折り返す
                al = cell.alignment
                cell.alignment = Alignment(horizontal=al.horizontal, vertical=al.vertical or "center", wrap_text=True)
                done.append("%s を折り返し" % cell.coordinate)
            else:
                ws.row_dimensions[cell.row].height = round(need + 1, 1)
                done.append("%d 行を %.1f に" % (cell.row, need + 1))
    return done


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("book")
    ap.add_argument("--sheet", action="append", default=[], help="シート名の一部（無ければ全部）")
    ap.add_argument("--fix", help="直したブックを書き出す先（元は変えない）")
    ap.add_argument("--plan", help="直し方を excel_apply.ps1 の手順 JSON に書き出す（ボタン・図のある様式はこちら。openpyxl で保存すると消える）")
    a = ap.parse_args()
    wb = openpyxl.load_workbook(a.book)
    sheets = [ws for ws in wb.worksheets if not a.sheet or any(k in ws.title for k in a.sheet)]
    bad = 0
    if a.plan:
        import json
        ops = []
        for ws in sheets:
            c0, c1 = print_cols(ws)
            w0 = {c: col_w(ws, c) for c in range(1, ws.max_column + 1)}
            h0 = {r: ws.row_dimensions[r].height for r in range(1, ws.max_row + 1)}
            f0 = {(c.row, c.column): (c.font.sz, bool(c.alignment.wrap_text)) for row in ws.iter_rows() for c in row}
            fix(ws)
            for c in range(1, ws.max_column + 1):
                if abs(col_w(ws, c) - w0[c]) > 0.01:
                    ops.append({"op": "col_width", "sheet": ws.title, "col": get_column_letter(c), "w": col_w(ws, c)})
            for r in range(1, ws.max_row + 1):
                if ws.row_dimensions[r].height != h0[r]:
                    ops.append({"op": "row_height", "sheet": ws.title, "row": r, "h": ws.row_dimensions[r].height})
            for row in ws.iter_rows():
                for c in row:
                    sz, wr = f0[(c.row, c.column)]
                    if c.font.sz != sz:
                        ops.append({"op": "font_size", "sheet": ws.title, "cell": c.coordinate, "pt": c.font.sz})
                    if bool(c.alignment.wrap_text) and not wr:
                        ops.append({"op": "wrap", "sheet": ws.title, "cell": c.coordinate})
            for cell, kind, need, have in problems(ws):
                bad += 1
                print("直しきれない", ws.title, cell.coordinate, kind, repr(shown_text(cell)[:30]))
        json.dump({"ops": ops}, open(a.plan, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        for o in ops:
            print("  直す：", o)
        print("手順を書き出した：", a.plan, "（%d 件。非住宅プランの excel_apply.ps1 <ブック> <手順> <出力> で入れる。無ければ上の一覧のとおり Excel で直す）" % len(ops))
        return 1 if bad else 0
    for ws in sheets:
        if a.fix:
            d = fix(ws)
            if d:
                print("直した", ws.title, "：", "・".join(dict.fromkeys(d)))
        for cell, kind, need, have in problems(ws):
            bad += 1
            print("NG", ws.title, cell.coordinate, kind, "（要る %.1f・今 %.1f）" % (need, have), repr(shown_text(cell)[:30]))
    if a.fix:
        wb.save(a.fix)
        print("書き出した：", a.fix)
    print("OK" if bad == 0 else "NG %d 件（列を広げる→%gpt まで小さく→折り返しの順に直す。--fix）" % (bad, MIN_PT))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
