# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""作業フォルダの CLAUDE.md に、ツールの指示（ひな形）を入れる。

使い方:
  python -I claude_md.py <作業フォルダ> <ひな形の CLAUDE.md>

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


def put(work, template):
    """CLAUDE.md にツールの指示を入れる。何をしたかを返す。"""
    md = os.path.join(work, "CLAUDE.md")
    tmpl = open(template, encoding="utf-8").read()
    if not os.path.exists(md):
        open(md, "w", encoding="utf-8", newline="\n").write(tmpl)
        return "写した"
    cur = open(md, encoding="utf-8-sig").read()
    if cur.lstrip().startswith(HEAD):
        return "ツールの CLAUDE.md がもうある（触らない）"
    if BEGIN in cur and END in cur:
        a = cur.index(BEGIN)
        b = cur.index(END, a) + len(END)
        rest = cur[b:]
        new = cur[:a] + block(tmpl).rstrip("\n") + rest
        if new == cur:
            return "ツールの指示はもう入っている"
        open(md, "w", encoding="utf-8", newline="\n").write(new)
        return "ツールの指示を今のひな形に入れかえた（お客様の分はそのまま）"
    sep = "" if cur.endswith("\n\n") else ("\n" if cur.endswith("\n") else "\n\n")
    open(md, "w", encoding="utf-8", newline="\n").write(cur + sep + block(tmpl))
    return "お客様の CLAUDE.md の末尾に、区切りの印を付けてツールの指示を足した（お客様の分はそのまま）"


def main():
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    say("CLAUDE.md：" + put(sys.argv[1], sys.argv[2]))


if __name__ == "__main__":
    main()
