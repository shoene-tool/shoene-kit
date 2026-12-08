# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""設計内容説明書を、このツールの様式（Excel）で作る。国の様式が無いので、審査機関の様式が無いときに使う。

使い方:
  python -I setsumei_xlsx.py <案件フォルダ>
    先に naiyou.py を動かす（<案件>/.data/計画書/中身.json）。段の止めの根拠対応表（【AI出力】02_設計図書/根拠対応表.csv）も使う。

書き出すもの（<案件>/【AI出力】01_書類/）:
  設計内容説明書_自前の様式_<案件名>.xlsx   項目ごとに「設計の内容」と「記載図書（資料・ファイル・頁）」
  設計内容説明書_確認事項_<案件名>.md       空けた所と、人が見ること

決まり:
  - 建物の概要と計算の結果は、中身.json の値だけ（出どころの無い値・計算書に無い値は naiyou.py が外している）。
  - 外皮・開口部・設備の行は、根拠対応表で確かめ済み（結果が「自動OK」か「人」）の行だけ。記載図書はその行の資料・ファイル・頁。
    確かめ済みでない行は書かず、確認事項に書く。推測では埋めない。
  - 前に作ったものがあれば old/<YYMMDD_HHMM>/ に移してから書く。
  - 審査機関の様式で出すときは、この表から写す（機関の様式への書き込みはまだしない）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import datetime
import json
import os
import re
import shutil
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.normpath(os.path.join(HERE, "..", "..", "..", "scripts")))
import konkyo  # noqa: E402
import naiyou  # noqa: E402

OUT_SUB = "01_書類"
GAIHI_FIELDS = {"U", "psi", "断熱材", "厚さ"}
OPEN_FIELDS = {"η", "建具", "ガラス"}
OPEN_WORDS = re.compile(r"開口|窓|ドア|建具")
SECTIONS = ("1. 建築物の概要", "2. 外皮（部位の断熱）", "3. 外皮（開口部）", "4. 設備", "5. 計算の結果")


def readable(item):
    """「外壁[外壁A].断熱材」→「外壁 外壁A 断熱材」"""
    s = re.sub(r"\[(\d+)\]", lambda m: f" {int(m.group(1)) + 1}", item)
    s = re.sub(r"\[([^\]]+)\]", r" \1", s)
    return s.replace(".", " ").strip()


def section_of(row):
    item = row.get("項目", "")
    field = item.rsplit(".", 1)[-1]
    head = item.split(".", 1)[0]
    if row.get("入力") == "設備入力.yaml":
        return SECTIONS[3]
    if field in OPEN_FIELDS or OPEN_WORDS.search(head):
        return SECTIONS[2]
    if field in GAIHI_FIELDS:
        return SECTIONS[1]
    if row.get("入力") == "集計表入力.yaml":
        return SECTIONS[1]
    return SECTIONS[3]


def field_label(key):
    return readable(re.sub(r"^(概要|結果)\.", "", key)).replace("_", " ")


def build(case):
    p = naiyou.out_path(case)
    if not os.path.exists(p):
        sys.exit(f"{p} が無い。先に naiyou.py <案件> を動かす。")
    data = json.load(open(p, encoding="utf-8"))
    fields = data.get("欄", {})
    notes = list(data.get("確認事項", []))
    rows = {s: [] for s in SECTIONS}
    for k, v in sorted(fields.items()):
        if k.startswith("概要."):
            rows[SECTIONS[0]].append((field_label(k), v.get("値", ""), v.get("出どころ", ""), "", ""))
        elif k.startswith("結果."):
            rows[SECTIONS[4]].append((field_label(k), v.get("値", ""), v.get("出どころ", ""), "", ""))
    table = konkyo.read_table(case)
    if not table:
        notes.append("根拠対応表.csv が無い（段の止めの konkyo.py list・make・check を先に済ませる）。外皮・開口部・設備の行は空けた。")
    for r in table:
        name = f"{r.get('入力', '')}：{readable(r.get('項目', ''))}"
        if r.get("結果") not in konkyo.OK_RESULTS:
            notes.append(f"{name}：根拠対応表で確かめ済みでない（結果「{r.get('結果') or '空'}」）ため書かない。")
            continue
        doc, f, pg = (r.get("資料") or "").strip(), (r.get("ファイル") or "").strip(), (r.get("頁") or "").strip()
        if not doc or not pg:
            notes.append(f"{name}：記載図書（資料・頁）が空のため書かない。")
            continue
        rows[section_of(r)].append((readable(r.get("項目", "")), r.get("値", ""), doc, os.path.basename(f), pg))
    for s in SECTIONS[1:4]:
        if not rows[s]:
            notes.append(f"{s}：書ける行が無い（該当しない案件なら空のままでよい）。")
    return rows, notes


def move_old(path):
    if os.path.exists(path):
        d = os.path.join(os.path.dirname(path), "old", datetime.datetime.now().strftime("%y%m%d_%H%M"))
        os.makedirs(d, exist_ok=True)
        shutil.move(path, os.path.join(d, os.path.basename(path)))


def write_xlsx(path, name, rows):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "設計内容説明書"
    thin = Side(style="thin", color="000000")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    font = "游ゴシック"
    ws["A1"] = "設計内容説明書"
    ws["A1"].font = Font(name=font, size=14)
    ws["A2"] = f"建築物の名称：{name}"
    ws["A3"] = "（国の様式が無いため、このツールの様式で作成。審査機関の様式があるときは、そちらに写して提出する）"
    for c in ("A2", "A3"):
        ws[c].font = Font(name=font, size=9)
    heads = ("項目", "設計の内容", "記載図書（資料）", "ファイル", "頁")
    widths = (34, 28, 34, 30, 8)
    for i, w in enumerate(widths):
        ws.column_dimensions["ABCDE"[i]].width = w
    r = 5
    for s in SECTIONS:
        ws.cell(r, 1, s).font = Font(name=font, size=11)
        r += 1
        for i, h in enumerate(heads, 1):
            c = ws.cell(r, i, h)
            c.font = Font(name=font, size=9)
            c.fill = PatternFill("solid", fgColor="EEEEEE")
            c.border = box
        r += 1
        if not rows[s]:
            ws.cell(r, 1, "（該当なし・または確認事項を参照）").font = Font(name=font, size=9)
            r += 1
        for n, row in enumerate(rows[s], 1):
            for i, v in enumerate(row, 1):
                c = ws.cell(r, i, str(v))
                c.font = Font(name=font, size=9)
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.border = box
            if n % 10 == 0:   # 10 行ごとに太い線（行を追いやすく）
                for i in range(1, 6):
                    ws.cell(r, i).border = Border(left=thin, right=thin, top=thin, bottom=Side(style="medium"))
            r += 1
        r += 1
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0
    wb.save(path)


def main():
    args = sys.argv[1:]
    if not args or args[0].startswith("-"):
        sys.exit(__doc__)
    case = os.path.abspath(args[0])
    name = konkyo.case_name(case)
    rows, notes = build(case)
    out_dir = konkyo.ai_dir(case, OUT_SUB)
    os.makedirs(out_dir, exist_ok=True)
    x = os.path.join(out_dir, f"設計内容説明書_自前の様式_{name}.xlsx")
    m = os.path.join(out_dir, f"設計内容説明書_確認事項_{name}.md")
    move_old(x)
    move_old(m)
    write_xlsx(x, name, rows)
    with open(m, "w", encoding="utf-8", newline="\n") as f:
        f.write(f"# 設計内容説明書の確認事項（{name}）\n\n")
        f.write("- 審査機関の様式があるときは、自前の様式の表から写す（機関の様式にはまだ自動で書かない）。\n")
        f.write("- 記載図書は、段の止めの根拠対応表で確かめ済みの行だけを書いた。図面番号の書き方が機関で決まっているときは直す。\n")
        for n in notes:
            f.write(f"- {n}\n")
    total = sum(len(v) for v in rows.values())
    print(f"書いた：{x}（{total} 行）")
    print(f"確認事項：{m}（{len(notes)} 件）")
    sys.exit(3 if notes else 0)


if __name__ == "__main__":
    main()
