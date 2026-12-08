# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""国の集約版（第四面・第五面の参考様式・Excel）の「第五面」に、住戸ごとの結果を書き込む（共同住宅等・複合）。

使い方:
  python -I kaku_xlsx.py <案件フォルダ> [--様式 <集約様式.xlsx>] [--作業 <作業フォルダ>]
    様式を省くと、作業フォルダの 省エネ設定/様式/国/<取得日>/ の一番新しい 集約様式_第四面第五面.xlsx を使う（yoshiki_get.py が置く）。
    中身は <案件>/.data/計画書/中身.json の「住戸」（先に naiyou.py を動かす）。

書き出すもの（<案件>/【AI出力】01_書類/）:
  計画書_第五面集約版_<案件名>.xlsx   第五面に住戸を書いたもの（作成例のシートは消す。BEI の式はそのまま）
  計画書_確認事項_<案件名>.md に、住戸の確認事項を足す

書き方: 見出しの文字（【1.住戸の番号】・外皮平均熱貫流率 など）で列を探し、「合計」の次の行から 1 住戸 1 行で書く。
見出しが見つからなければ止まる（様式の版が変わったときに気づけるように）。マクロは動かさない（openpyxl で読むだけ）。
第四面（集約版）は書かない（Word の計画書の第四面を使う）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import glob
import json
import os
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.normpath(os.path.join(HERE, "..", "..", "..", "scripts")))
import konkyo  # noqa: E402
import naiyou  # noqa: E402

FORM_NAME = "集約様式_第四面第五面.xlsx"
OUT_SUB = "01_書類"
HEADS = {"タイプ": "計算書タイプ名", "番号": "【1.住戸の番号】", "階": "【2.住戸の存する階】", "床面積": "【3.専用部分の床面積】",
         "UA": "外皮平均", "ηAC": "冷房期の平均日射熱取得率", "判定": "判定",
         "設計一次エネMJ": "設計一次", "基準一次エネMJ": "基準一次", "その他一次エネMJ": "その他一次"}
NUMS = ("階", "床面積", "UA", "ηAC", "設計一次エネMJ", "基準一次エネMJ", "その他一次エネMJ")


def find_sheet(wb):
    for ws in wb.worksheets:
        if ws.title.strip() == "第五面":
            return ws
    return None


def find_layout(ws):
    """見出しの列と、書き始めの行。見つからない見出しの一覧も返す。"""
    cols, total_row = {}, None
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 15)):
        for c in row:
            if not isinstance(c.value, str):
                continue
            t = c.value.replace("\n", "").replace(" ", "")
            for k, h in HEADS.items():
                if k not in cols and h.replace(" ", "") in t:
                    cols[k] = c.column
            if t == "合計" and total_row is None:
                total_row = c.row
    missing = [HEADS[k] for k in HEADS if k not in cols]
    return cols, total_row, missing


def num(v):
    f = float(v)
    return int(f) if f.is_integer() and "." not in v else f


def write(form, data, out_xlsx):
    import openpyxl
    wb = openpyxl.load_workbook(form)
    ws = find_sheet(wb)
    if ws is None:
        sys.exit("集約版の様式に「第五面」のシートが無い（版が変わったかも）。")
    cols, total_row, missing = find_layout(ws)
    if missing or total_row is None:
        sys.exit("集約版の第五面の見出しが見つからない（版が変わったかも）：" + "・".join(missing or ["合計の行"]))
    first = total_row + 1
    last = first
    while ws.cell(row=last + 1, column=2).value not in (None, ""):
        last += 1
    room = last - first + 1
    notes = []
    dw = data.get("住戸") or []
    if len(dw) > room:
        notes.append(f"住戸が {len(dw)} 戸あり、集約版の行（{room} 行）に入りきらない。{room + 1} 戸目からは書いていない（行を足すか、2 枚に分ける）。")
    n = 0
    for i, d in enumerate(dw[:room]):
        r = first + i
        for k, col in cols.items():
            if k not in d:
                continue
            v = d[k]
            ws.cell(row=r, column=col).value = num(v) if k in NUMS else v
        n += 1
    for name in [s for s in wb.sheetnames if "作成例" in s]:
        del wb[name]
    notes.append("集約版の作成例のシートは消した。第四面（集約版）は書いていない（Word の計画書の第四面を使う）。")
    os.makedirs(os.path.dirname(out_xlsx), exist_ok=True)
    wb.save(out_xlsx)
    return n, notes


def latest_form(work):
    hits = sorted(glob.glob(os.path.join(work, "省エネ設定", "様式", "国", "*", FORM_NAME)))
    return hits[-1] if hits else None


def main():
    args = sys.argv[1:]
    if not args or args[0].startswith("-"):
        sys.exit(__doc__)
    case = os.path.abspath(args[0])
    work = os.path.abspath(args[args.index("--作業") + 1]) if "--作業" in args else konkyo.work_dir()
    form = os.path.abspath(args[args.index("--様式") + 1]) if "--様式" in args else latest_form(work)
    if not form or not os.path.exists(form):
        sys.exit("集約版の様式が無い。先に yoshiki_get.py --様式 集約様式_第四面第五面 で落とす。")
    src = naiyou.out_path(case)
    if not os.path.exists(src):
        sys.exit(f"{src} が無い。先に naiyou.py を動かす。")
    data = json.load(open(src, encoding="utf-8"))
    if not data.get("住戸"):
        sys.exit("中身に住戸が無い（共同住宅等・複合のときに、計画書入力.yaml の「住戸」を書く）。")
    name = konkyo.case_name(case)
    out_dir = konkyo.ai_dir(case, OUT_SUB)
    out = os.path.join(out_dir, f"計画書_第五面集約版_{name}.xlsx")
    n, notes = write(form, data, out)
    md = os.path.join(out_dir, f"計画書_確認事項_{name}.md")
    with open(md, "a", encoding="utf-8", newline="\n") as f:
        f.write(f"\n## 第五面（集約版）\n\n" + "".join(f"- {x}\n" for x in notes))
    print(f"書いた：{out}（{n} 戸）")
    for x in notes:
        print("  -", x)


if __name__ == "__main__":
    main()
