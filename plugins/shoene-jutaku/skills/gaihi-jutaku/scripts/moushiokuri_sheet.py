# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""申し送りシート（外皮計算）を作る・読む。担当の方が住戸ごとの外皮のルート・構造・断熱材を書き、AI はそのとおりに外皮計算書を作る。

使い方:
  python -I moushiokuri_sheet.py tsukuru <案件フォルダ> [--住戸 101,102,201]   案件フォルダ直下に 申し送りシート_外皮計算.xlsx を作る（同名があれば止まる）
  python -I moushiokuri_sheet.py yomu <申し送りシート_外皮計算.xlsx>            外皮計算書の道具が読む中身を、住戸ごとに出す

シート（どれも 5 行目が見出し・6 行目が共通入力・7 行目が記入例・8 行目から住戸。住戸の行はどのシートも同じ行）:
  使い方     書き方の説明
  住戸一覧   A 住戸名・B 外皮ルート（性能／仕様）・C 仕様基準のルート（熱貫流率／断熱材の熱抵抗）・D 住戸タイプ名・E 申し送り（AI への一言）
  構造       B 個別入力（☑ の行はその行の値、☑ でなければ 6 行目の共通入力）・C 構造・D 断熱工法（壁）・E 断熱工法（屋根・天井）
  断熱仕様   B 個別入力・部位ごとに 断熱材 と 厚さ(mm) の2列（屋根・天井・外壁・外気に接する床・その他の床・基礎壁・土間床外周）
外皮計算書の道具（gaihi_keisansho.py tsukuru）は、集計表入力の yaml から上へ4段までにあるこのファイルを読む（yaml の 住戸: に書いた値が先）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（openpyxl など）がユーザーの場所に入っていても、python -I で読めるように
import argparse
import os
import sys

sys.dont_write_bytecode = True
NAME = "申し送りシート_外皮計算.xlsx"
# シートの形の版。見出し・列・シートを変えたら上げる（更新のあとの起動で、前の形のシートを中身を写して作り直す。sheet_kousin.py）
FORM = "1.7.19"
FIRST = 8
ROUTE = ("性能", "仕様")
SROUTE = ("熱貫流率", "断熱材の熱抵抗")
KOUZOU = ("木造", "RC造", "鉄骨造")
KOUHOU = ("充填断熱", "外張断熱", "内張断熱", "付加断熱（充填＋外張）", "内断熱", "外断熱", "両面断熱")
PARTS = ("屋根", "天井", "外壁", "外気に接する床", "その他の床", "基礎壁・土間床外周")
HOWTO = [
    "申し送りシート（外皮計算）の書き方",
    "",
    "このシートに書いたとおりに、AI が外皮計算書を作ります。書き直したら「申し送りシートのとおりに外皮計算書を作り直して」と頼んでください。",
    "",
    "1. 「住戸一覧」に住戸名を、8 行目から 1 住戸 1 行で書きます（戸建は 1 行）。7 行目は記入例です（読みません）。",
    "2. 外皮ルート：空のままでかまいません。AI が拾いの前に仕様基準に当てはまるかを判定し（仕様基準の下見）、仕様（告示の仕様基準で部位ごとに判定）か 性能（外皮計算書で UA・ηAC を計算）を書き入れます。ルートを決めておきたいときだけ書きます（書いた欄は AI が変えません）。BELS・ZEH・長期優良住宅・低炭素・性能表示（断熱等性能等級5以上）などで UA の値が要るときは「性能」と書いてください。共同住宅で混ざってもかまいません。",
    "3. 仕様基準のルート：これも空のままでかまいません（下見で適合したルートを AI が書きます。熱貫流率 か 断熱材の熱抵抗。1 住戸に 1 つ）。",
    "4. 住戸タイプ名・申し送り：住戸タイプ名は仕様基準のシートに入ります。申し送りの欄には、その住戸について AI に伝えたいことを書きます。",
    "5. 「構造」「断熱仕様」：6 行目（共通入力）に全部の住戸に共通の値を書きます。住戸ごとに違うときは、その住戸の行の B 列を ☑ にして、その行に書きます。",
    "6. 空の欄は、集計表入力（拾い図の数値）の値を使います。分からない欄は空のままにしてください（AI は推測で埋めません）。",
    "",
    "住戸名は、拾い図・集計表入力の住戸名と同じにします。",
]


def _wb_template(units):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    font = "游ゴシック"
    head = PatternFill("solid", fgColor="D9D9D9")
    inp = PatternFill("solid", fgColor="FFF2CC")
    ex = Font(name=font, size=10, color="808080")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "使い方"
    for i, t in enumerate(HOWTO, 1):
        ws.cell(i, 1, t).font = Font(name=font, size=14 if i == 1 else 11, bold=(i == 1))
    ws.column_dimensions["A"].width = 120
    last = FIRST + max(len(units), 1) + 19

    def sheet(title, heads, widths, example, common=True):
        sh = wb.create_sheet(title)
        sh.cell(1, 1, "申し送りシート（外皮計算）：" + title).font = Font(name=font, size=12, bold=True)
        sh.cell(2, 1, "薄い黄色の欄に書く。5 行目が見出し・6 行目が共通入力・7 行目が記入例（読まない）・8 行目から住戸。").font = Font(name=font, size=10)
        for c, (h, w) in enumerate(zip(heads, widths), 1):
            x = sh.cell(5, c, h)
            x.font, x.fill = Font(name=font, size=10, bold=True), head
            x.alignment = Alignment(wrap_text=True, vertical="center")
            sh.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
        sh.cell(6, 1, "共通入力" if common else "").font = Font(name=font, size=10)
        # 字は必ずセルの幅に収める：長い文を書く列（申し送り）は折り返し、ほかは縮小して全体を表示
        fit = [Alignment(wrap_text=True, vertical="center") if "申し送り" in h else Alignment(shrink_to_fit=True, vertical="center") for h in heads]
        for c, v in enumerate(example, 1):
            sh.cell(7, c, v).font = ex
            sh.cell(7, c).alignment = fit[c - 1]
        for r in range(6, last + 1):
            for c in range(1, len(heads) + 1):
                sh.cell(r, c).alignment = fit[c - 1]
        for r in range(6 if common else FIRST, last + 1):
            for c in range(2 if common else 1, len(heads) + 1):
                sh.cell(r, c).fill = inp
                sh.cell(r, c).font = Font(name=font, size=10)
        sh.freeze_panes = "C8" if common else "B8"
        return sh

    s1 = sheet("住戸一覧", ["住戸名", "外皮ルート", "仕様基準のルート", "住戸タイプ名", "申し送り（AI への一言）"],
               [14, 12, 18, 16, 60], ["（記入例）101", "仕様", "熱貫流率", "A タイプ", "北側の小窓は FIX 窓として扱う"], common=False)
    for i, u in enumerate(units):
        s1.cell(FIRST + i, 1, u)
    for col, vals in (("B", ROUTE), ("C", SROUTE)):
        dv = DataValidation(type="list", formula1='"%s"' % ",".join(vals), allow_blank=True)
        s1.add_data_validation(dv)
        dv.add(f"{col}{FIRST}:{col}{last}")

    def unit_names(sh):
        for r in range(FIRST, last + 1):
            sh.cell(r, 1, f"=IF(住戸一覧!A{r}=\"\",\"\",住戸一覧!A{r})").font = Font(name=font, size=10)

    s2 = sheet("構造", ["住戸名", "個別入力", "構造", "断熱工法（壁）", "断熱工法（屋根・天井）"], [14, 9, 12, 22, 22],
               ["（記入例）", "☑", "木造", "充填断熱", "充填断熱"])
    unit_names(s2)
    for col, vals in (("B", ("☑",)), ("C", KOUZOU), ("D", KOUHOU), ("E", KOUHOU)):
        dv = DataValidation(type="list", formula1='"%s"' % ",".join(vals), allow_blank=True)
        s2.add_data_validation(dv)
        dv.add(f"{col}6:{col}{last}")
    heads, widths, exm = ["住戸名", "個別入力"], [14, 9], ["（記入例）", "☑"]
    for p in PARTS:
        heads += [f"{p}：断熱材", f"{p}：厚さ(mm)"]
        widths += [20, 10]
        exm += ["高性能グラスウール16K" if p in ("天井", "外壁") else "", 105 if p == "外壁" else (200 if p == "天井" else "")]
    s3 = sheet("断熱仕様", heads, widths, exm)
    unit_names(s3)
    dv = DataValidation(type="list", formula1='"☑"', allow_blank=True)
    s3.add_data_validation(dv)
    dv.add(f"B6:B{last}")
    return wb


def tsukuru(case, units):
    if not os.path.isdir(case):
        sys.exit(f"案件フォルダが見つからない：{case}")
    out = os.path.join(case, NAME)
    if os.path.exists(out):
        sys.exit(f"もうある（上書きしない）：{out}\n書き直すときはこのファイルを開いて直す。作り直すなら前のものを old に移してから。")
    wb = _wb_template(units)
    wb.properties.keywords = "shoene-sheet-form:" + FORM
    wb.save(out)
    print(f"作った：{out}")
    print("担当の方に開いてもらい、住戸一覧・構造・断熱仕様の薄い黄色の欄を書いてもらう（書き方は「使い方」のシート）。")
    return out


def yomu(path):
    here = os.path.dirname(os.path.abspath(__file__))
    sys.path.insert(0, here)
    import gaihi_keisansho as gk
    data = gk.read_moushiokuri(path)
    if not data:
        print("住戸が書かれていない（住戸一覧の 8 行目から住戸名を書く）")
        return data
    for u, m in data.items():
        items = [f"{k}={v}" for k, v in m.items() if k != "断熱材" and v not in ("", None)]
        mats = [f"{p} {a} {b}mm".strip() for p, (a, b) in (m.get("断熱材") or {}).items()]
        print(f"住戸 {u}：" + "・".join(items) + (("・断熱材 " + "／".join(mats)) if mats else ""))
    return data


def main(argv=None):
    ap = argparse.ArgumentParser(description="申し送りシート（外皮計算）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("tsukuru")
    a.add_argument("case")
    a.add_argument("--住戸", dest="units", default="")
    b = sub.add_parser("yomu")
    b.add_argument("xlsx")
    x = ap.parse_args(argv)
    if x.cmd == "tsukuru":
        units = [u.strip() for u in x.units.replace("、", ",").split(",") if u.strip()]
        tsukuru(x.case, units)
    else:
        yomu(x.xlsx)
    return 0


if __name__ == "__main__":
    sys.exit(main())
