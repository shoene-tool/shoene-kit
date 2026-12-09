# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""記録の蓄積：学んだこと・直されたこと・指摘を、1件1メモで作業フォルダの「記録の蓄積」に貯める。
作業フォルダを Obsidian の保管庫として開くと、グラフビューの点（1件1メモ）が増え、案件・部位・決まり・種類のメモと線でつながって育つ。

使い方:
  python -I kiroku_note.py <作業フォルダ> --題 "<短い題>" --中身 "<何が分かったか・どう直したか>" [--種類 学び|直し|指摘] [--案件 <案件名>] [--部位 外壁,窓] [--決まり "<決まりの名前>"]
置き場所（隠さない）：
  記録の蓄積/記録の蓄積.md        入口（種類・部位・決まり・案件のメモへのリンク）
  記録の蓄積/記録/<日時>_<題>.md   1件1メモ（前の記録へもリンクして、点が線でつながる）
  記録の蓄積/案件・部位・決まり・種類/<名前>.md   つなぎのメモ（無ければ作る）
中身にツールの中の名前（道具・隠しフォルダ）は書かない。会話では「記録が蓄積しました。」とだけ言う。
"""
import argparse
import datetime
import glob
import os
import re
import sys

sys.dont_write_bytecode = True
TOP = "記録の蓄積"
KINDS = ("学び", "直し", "指摘")


def safe(s, n=40):
    s = re.sub(r'[\\/:*?"<>|#^\[\]\r\n\t]+', " ", str(s)).strip()
    return s[:n].strip() or "記録"


def hub(work, group, name):
    """つなぎのメモ（案件・部位・決まり・種類）。無ければ作る。リンクの名前を返す。"""
    title = f"{group} {safe(name)}"
    p = os.path.join(work, TOP, group, title + ".md")
    if not os.path.exists(p):
        os.makedirs(os.path.dirname(p), exist_ok=True)
        open(p, "w", encoding="utf-8").write(f"# {title}\n\n入口：[[{TOP}]]\n")
        _index_add(work, title)
    return title


def _index_add(work, title):
    p = os.path.join(work, TOP, TOP + ".md")
    s = open(p, encoding="utf-8").read() if os.path.exists(p) else f"# {TOP}\n\n学んだこと・直されたこと・指摘の記録。1件1メモで、つなぎのメモに線でつながる。\n\n"
    line = f"- [[{title}]]"
    if line not in s:
        s = s.rstrip("\n") + "\n" + line + "\n"
        open(p, "w", encoding="utf-8").write(s)


def last_record(work):
    fs = sorted(glob.glob(os.path.join(work, TOP, "記録", "*.md")))
    return os.path.splitext(os.path.basename(fs[-1]))[0] if fs else ""


def add(work, title, body, kind="学び", case="", parts=(), rule="", now=None):
    now = now or datetime.datetime.now()
    kind = kind if kind in KINDS else "学び"
    links = [("種類", hub(work, "種類", kind))]
    if case:
        links.append(("案件", hub(work, "案件", os.path.basename(os.path.abspath(case)) if os.path.isdir(case) else case)))
    for x in parts:
        if str(x).strip():
            links.append(("部位", hub(work, "部位", x)))
    if rule:
        links.append(("決まり", hub(work, "決まり", rule)))
    prev = last_record(work)
    name = f"{now:%y%m%d_%H%M%S}_{safe(title, 30)}"
    d = os.path.join(work, TOP, "記録")
    os.makedirs(d, exist_ok=True)
    lines = ["---", f"種類: {kind}", f"日付: {now:%Y-%m-%d}", "---", f"# {safe(title, 60)}", "", str(body).strip(), ""]
    lines += [f"- {g}：[[{t}]]" for g, t in links]
    if prev:
        lines.append(f"- 前の記録：[[{prev}]]")
    open(os.path.join(d, name + ".md"), "w", encoding="utf-8").write("\n".join(lines) + "\n")
    return name


def main(argv=None):
    ap = argparse.ArgumentParser(description="記録の蓄積（1件1メモ）")
    ap.add_argument("work")
    ap.add_argument("--題", dest="title", required=True)
    ap.add_argument("--中身", dest="body", required=True)
    ap.add_argument("--種類", dest="kind", default="学び")
    ap.add_argument("--案件", dest="case", default="")
    ap.add_argument("--部位", dest="parts", default="")
    ap.add_argument("--決まり", dest="rule", default="")
    a = ap.parse_args(argv)
    parts = [x.strip() for x in a.parts.replace("、", ",").split(",") if x.strip()]
    add(os.path.abspath(a.work), a.title, a.body, a.kind, a.case, parts, a.rule)
    print("記録が蓄積しました。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
