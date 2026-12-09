#!/usr/bin/env python3
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""同じ属性の役割（作業役どうし・相談役どうし）の「今」の MD を、同じひな形でそろえる・形が違えば出す（読むだけ）。

- ひな形（TEMPLATE）は make_roles.py が .system/役割/<名前>/今_作業役.md・今_相談役.md を作るときに使う（正本はここ）。
- 形：1行目「# 絵文字 題名」→ 2行目「🕒 最終更新：」→ 凡例と件数の表「| 印 | 意味 | 件数 |」
  （🟢 進行中→⏳ 待ち→💤 休止中→🟥 担当判断→☑️ 済み→📁 合計 の6行。0 件の行も消さない）
  →「## 📋 一覧」の「| | 案件 | 状態 | 次・⏳ |」→「## 📝 案件詳細」は <details> で畳む。
- 見出し・列・並びを変えない。足したいときは配布元に言い、ひな形の方を直して全員そろえる。

使い方：
  python -I md_katachi.py <作業フォルダ>      形が違う MD を出す（終わりの番号：0＝そろっている／1＝形が違うものがある）
"""
import glob
import os
import re
import sys

LEGEND = [("🟢", "進行中"), ("⏳", "待ち"), ("💤", "休止中"), ("🟥", "担当判断"), ("☑️", "済み"), ("📁", "合計")]
LIST_HEAD = "| | 案件 | 状態 | 次・⏳ |"
NEED = ["| 印 | 意味 | 件数 |", "## 📋 一覧", LIST_HEAD, "## 📝 案件詳細", "<details><summary>開く</summary>"]
EMOJI = {"作業役": "🛠️", "相談役": "🔍"}
ROLES = ("作業役", "相談役")

TEMPLATE = """# {emoji} {title}（{name}用）の今
🕒 最終更新：{stamp}

| 印 | 意味 | 件数 |
|---|---|---|
| 🟢 | 進行中 | 0 |
| ⏳ | 待ち | 1 |
| 💤 | 休止中 | 0 |
| 🟥 | 担当判断 | 0 |
| ☑️ | 済み | 0 |
| 📁 | 合計 | 1 |

## 📋 一覧

| | 案件 | 状態 | 次・⏳ |
|---|---|---|---|
| ⏳ | 頼みごと | 頼みごと待ち | ⏳ {name}さん・受付から |

## 📝 案件詳細

<details><summary>開く</summary>

### ⏳ 頼みごと

- 📌 状態：⏳ 待ち
- 🔧 今：頼みごと待ち
- ⏳ 待ち：頼みごと（{name}さん・受付から）→ 来たら：取りかかる

</details>

<!-- この役割の会話だけが書く。形は md_katachi.py のひな形（同じ属性は同じ形：見出し・列・並びを変えない）。受付の「📡 稼働の今」は一覧のいちばん上の行を読む -->
"""


def make(role, title, name, stamp):
    return TEMPLATE.format(emoji=EMOJI.get(role, "🛠️"), title=title, name=name, stamp=stamp)


def check_text(text):
    """形が違うところの一覧（空ならそろっている）。"""
    lines = text.splitlines()
    bad = []
    if not lines or not lines[0].startswith("# "):
        bad.append("1行目が「# 題名」でない")
    if len(lines) < 2 or not lines[1].startswith("🕒 最終更新："):
        bad.append("2行目が「🕒 最終更新：」でない")
    for n in NEED:
        if n not in lines:
            bad.append(f"「{n}」が無い")
    got = []
    for l in lines:
        m = re.match(r"^\|\s*(🟢|⏳|💤|🟥|☑️|📁)\s*\|\s*([^|]+?)\s*\|\s*\d+\s*\|$", l.strip())
        if m:
            got.append((m.group(1), m.group(2)))
    if got != LEGEND:
        bad.append("凡例の6行が「🟢 進行中→⏳ 待ち→💤 休止中→🟥 担当判断→☑️ 済み→📁 合計」でない")
    order = [x for x in ("| 印 | 意味 | 件数 |", "## 📋 一覧", "## 📝 案件詳細") if x in lines]
    if order != sorted(order, key=lines.index):
        bad.append("並びが「凡例→📋 一覧→📝 案件詳細」でない")
    return bad


def targets(work):
    out = []
    for r in ROLES:
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
        import basho
        out += [os.path.join(d, f"今_{r}.md") for _n, d in basho.roles(work) if os.path.exists(os.path.join(d, f"今_{r}.md"))]
    return sorted(out)


def check_work(work):
    """[(作業フォルダからの場所, [形が違うところ])]（形が違うものだけ）。"""
    res = []
    for p in targets(work):
        try:
            bad = check_text(open(p, encoding="utf-8-sig").read())
        except OSError as e:
            bad = [f"読めない：{e}"]
        if bad:
            res.append((os.path.relpath(p, work).replace(os.sep, "/"), bad))
    return res


def read_top(text):
    """一覧のいちばん上の行と、その案件詳細から 状態・今・次・待ち を抜く（稼働の今が使う）。"""
    lines = text.splitlines()
    if LIST_HEAD not in lines:
        return None
    i = lines.index(LIST_HEAD) + 2
    if i >= len(lines) or not lines[i].startswith("|"):
        return {"状態": "", "今": "", "次": "", "待ち": ""}
    cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
    cells += [""] * (4 - len(cells))
    lamp, case, st, nxt = cells[:4]
    d = {"状態": lamp, "今": st, "次": nxt, "待ち": ""}
    if nxt.startswith("⏳"):
        d["次"], d["待ち"] = "", nxt.lstrip("⏳").strip()
    return d


def main(argv):
    if not argv:
        sys.exit(__doc__)
    work = argv[0]
    res = check_work(work)
    for rel, bad in res:
        sys.stdout.buffer.write(f"⚠️ 形が違う：{rel}｜{'・'.join(bad)}\n".encode("utf-8"))
    n = len(targets(work))
    sys.stdout.buffer.write(f"そろっている {n - len(res)}・形が違う {len(res)}\n".encode("utf-8"))
    return 1 if res else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
