# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""作業フォルダの .claude/CLAUDE.md に、ツールの指示（ひな形）を入れる。

使い方:
  python -I claude_md.py <作業フォルダ> <ひな形の CLAUDE.md>

置き場所は作業フォルダの直下ではなく、隠しフォルダの .claude の中（Claude Code はここの CLAUDE.md も読む）。
直下に置くと、お客様の画面にメモのように見えるため（2026-12-09 担当の指摘）。
- 前の版が直下に作った CLAUDE.md は、消さずに .claude/CLAUDE.md へ移す。直下のお客様の CLAUDE.md に足した
  ツールの指示（区切りの印の間）は、直下から外して .claude/CLAUDE.md へ入れる（お客様の分は直下にそのまま）。
- CLAUDE.md が無い → ひな形をそのまま写す。
- ツールが作った CLAUDE.md（1行目が「# 省エネ業務の作業フォルダ」）→ 触らない。
- お客様の CLAUDE.md がもうある（Obsidian の保管庫・ほかの道具で使っているなど）→ 中身はそのままにして、
  末尾に区切りの印で囲んだツールの指示を足す。印の間がもうあれば、その間だけを今のひな形に入れかえる。
  取り外し（kousin_run.py --取り外し）では、印の間だけを消し、お客様の分は残す。
"""
import os
import sys

HEAD = "# 省エネ業務の作業フォルダ"
BEGIN = "<!-- 省エネ計算 自動ツール ここから（取り外すとこの間だけ消えます。この間は書き換えない） -->"
END = "<!-- 省エネ計算 自動ツール ここまで -->"


def say(s):
    sys.stdout.buffer.write((s + "\n").encode("utf-8"))


def block(tmpl):
    return BEGIN + "\n" + tmpl.strip("\n") + "\n" + END + "\n"


def path(work):
    """ツールの指示の置き場所（作業フォルダの .claude/CLAUDE.md）。"""
    return os.path.join(work, ".claude", "CLAUDE.md")


def strip_block(cur):
    """区切りの印の間（ツールの指示）を外した残り。"""
    a = cur.index(BEGIN)
    b = cur.index(END, a) + len(END)
    new = (cur[:a].rstrip("\n") + "\n" + cur[b:].lstrip("\n")).strip("\n")
    return new + "\n" if new else ""


def move_old(work):
    """前の版が直下に置いたツールの指示を .claude/CLAUDE.md へ移す。何をしたかを返す（何もしなければ空）。"""
    old = os.path.join(work, "CLAUDE.md")
    md = path(work)
    if not os.path.isfile(old):
        return ""
    cur = open(old, encoding="utf-8-sig").read()
    os.makedirs(os.path.dirname(md), exist_ok=True)
    if cur.lstrip().startswith(HEAD):
        if not os.path.exists(md):
            os.replace(old, md)
            return "直下の CLAUDE.md を .claude/CLAUDE.md へ移した"
        keep = os.path.join(work, ".claude", "前の場所のCLAUDE.md")
        os.replace(old, keep)  # 消さずに残す（.claude にもうあるとき）
        return ("直下の CLAUDE.md を .claude/前の場所のCLAUDE.md へ移した（.claude/CLAUDE.md はもうある）。"
                "前の場所のCLAUDE.md にお客様の書き足しがあれば、その行を .claude/CLAUDE.md へ写す（前の場所の方は Claude が読まないため）")
    if BEGIN in cur and END in cur:
        open(old, "w", encoding="utf-8", newline="\n").write(strip_block(cur))
        return "直下のお客様の CLAUDE.md からツールの指示だけを外した（お客様の分はそのまま）"
    return ""


def put(work, template):
    """.claude/CLAUDE.md にツールの指示を入れる。何をしたかを返す。"""
    moved = move_old(work)
    pre = moved + "。" if moved else ""
    md = path(work)
    os.makedirs(os.path.dirname(md), exist_ok=True)
    tmpl = open(template, encoding="utf-8").read()
    if not os.path.exists(md):
        open(md, "w", encoding="utf-8", newline="\n").write(tmpl)
        return pre + "写した"
    cur = open(md, encoding="utf-8-sig").read()
    if cur.lstrip().startswith(HEAD):
        return pre + "ツールの CLAUDE.md がもうある（触らない）"
    if BEGIN in cur and END in cur:
        a = cur.index(BEGIN)
        b = cur.index(END, a) + len(END)
        rest = cur[b:]
        new = cur[:a] + block(tmpl).rstrip("\n") + rest
        if new == cur:
            return pre + "ツールの指示はもう入っている"
        open(md, "w", encoding="utf-8", newline="\n").write(new)
        return pre + "ツールの指示を今のひな形に入れかえた（お客様の分はそのまま）"
    sep = "" if cur.endswith("\n\n") else ("\n" if cur.endswith("\n") else "\n\n")
    open(md, "w", encoding="utf-8", newline="\n").write(cur + sep + block(tmpl))
    return pre + "お客様の .claude/CLAUDE.md の末尾に、区切りの印を付けてツールの指示を足した（お客様の分はそのまま）"


def main():
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    say("CLAUDE.md：" + put(sys.argv[1], sys.argv[2]))


if __name__ == "__main__":
    main()
