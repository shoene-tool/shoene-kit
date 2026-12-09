# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""仕事の山（担当ごとの「次にやることの一覧」）と、止まる前の見直しの止め（Stop フック）。

山の場所：<作業フォルダ>/.system/役割/<名前>/仕事の山.md（前の形は 担当/<名前>/.data/仕事の山.md）
1行の形：- [ ] 急ぎ（高/中/低）｜何を → 終わったら誰へ｜今：…
  済み [x]・人を待つ [待]（「⏳ 何を待つ（誰から）→ 来たら：次に何をする」を書く）。

使い方:
  python -I shigoto_yama.py add    <作業フォルダ> <名前> "<何を → 誰へ>" [--急ぎ 高|中|低]
  python -I shigoto_yama.py list   <作業フォルダ> <名前>          行に番号を付けて出す（取れる行・待ちの行の数も）
  python -I shigoto_yama.py next   <作業フォルダ> <名前>          次に取る行（高→中→低・上から）を出す
  python -I shigoto_yama.py done   <作業フォルダ> <名前> <番号> ["結果"]
  python -I shigoto_yama.py wait   <作業フォルダ> <名前> <番号> "<何を待つ（誰から）>" "<来たら何をする>"
  python -I shigoto_yama.py resume <作業フォルダ> <名前> <番号>    待ちの行を取れる行に戻す（待っていたものが来たとき）
  python -I shigoto_yama.py --hook                                 Stop フック（下）

Stop フック：返事を終えようとしたとき、この会話で使った山（会話の記録に山の場所か名前の山のコマンドが出たもの）に
取れる行（[ ]）が残っていれば、1回だけ止めて「次の行を取るか、止まる理由を1行で伝える」よう返す。
- 1回止めたあと（stop_hook_active）は止めない。待ちの行だけなら止めない。山を使っていない会話も止めない。
- 使わないときは <作業フォルダ>/省エネ設定/止まらない仕組み_使わない.txt を置く（中身は何でもよい）。
- 外へ出すこと（送信・提出・申し込み）や許可は、この止めとは関係なく今までどおり人が決める。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import datetime
import json
import os
import re
import sys

sys.dont_write_bytecode = True
ROW = re.compile(r"^- \[( |x|待)\] (.*)$")
RANK = {"高": 0, "中": 1, "低": 2}
OFF = os.path.join("省エネ設定", "止まらない仕組み_使わない.txt")
HEAD = "# 📋 仕事の山\n\n🕒 最終更新：{stamp}\n\n<!-- 1行の形：- [ ] 急ぎ（高/中/低）｜何を → 終わったら誰へ｜今：…　済み [x]・待ち [待]（⏳ 何を待つ（誰から）→ 来たら：次に何をする） -->\n\n## 仕事\n\n"


def stamp():
    t = datetime.datetime.now()
    return "%d/%d %s" % (t.month, t.day, t.strftime("%H:%M"))


def path_of(work, name):
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import basho
    return os.path.join(basho.role_dir(work, name), "仕事の山.md")


def read(p):
    if not os.path.exists(p):
        return HEAD.format(stamp=stamp()).splitlines()
    with open(p, encoding="utf-8") as f:
        return f.read().splitlines()


def write(p, lines):
    os.makedirs(os.path.dirname(p), exist_ok=True)
    out = []
    for ln in lines:
        out.append(re.sub(r"^🕒 最終更新：.*$", "🕒 最終更新：" + stamp(), ln))
    with open(p, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(out).rstrip("\n") + "\n")


def rows(lines):
    """[(行の位置, 印, 中身)]"""
    out = []
    for i, ln in enumerate(lines):
        m = ROW.match(ln)
        if m:
            out.append((i, m.group(1), m.group(2)))
    return out


def rank(body):
    m = re.match(r"\s*(高|中|低)", body)
    return RANK[m.group(1)] if m else 1


def counts(p):
    rs = rows(read(p)) if os.path.exists(p) else []
    return sum(1 for r in rs if r[1] == " "), sum(1 for r in rs if r[1] == "待"), rs


def pick(rs):
    open_rows = [(rank(b), k, i, b) for k, (i, m, b) in enumerate(rs) if m == " "]
    return min(open_rows) if open_rows else None


def cmd(argv):
    if len(argv) < 3:
        sys.exit(__doc__)
    op, work, name = argv[0], os.path.abspath(argv[1]), argv[2]
    p = path_of(work, name)
    lines = read(p)
    rs = rows(lines)
    if op == "add":
        if len(argv) < 4:
            sys.exit("何をするかを書く")
        kyu = argv[argv.index("--急ぎ") + 1] if "--急ぎ" in argv else "中"
        if kyu not in RANK:
            sys.exit("急ぎは 高・中・低 のどれか")
        lines.append("- [ ] %s｜%s" % (kyu, argv[3].strip()))
        write(p, lines)
        print("足した：%s" % lines[-1])
        return
    if op == "list":
        n_open, n_wait, _ = counts(p)
        for k, (i, m, b) in enumerate(rs, 1):
            print("%3d [%s] %s" % (k, m, b))
        print("取れる行 %d・待ち %d（%s）" % (n_open, n_wait, p))
        return
    if op == "next":
        best = pick(rs)
        print(("次：%d %s" % (best[1] + 1, best[3])) if best else "取れる行は無い（待ちだけか、空）")
        return
    if len(argv) < 4 or not argv[3].isdigit() or not 1 <= int(argv[3]) <= len(rs):
        sys.exit("行の番号を list で確かめて渡す")
    i, m, b = rs[int(argv[3]) - 1]
    if op == "done":
        res = argv[4] if len(argv) > 4 else ""
        lines[i] = "- [x] " + b + ("｜☑️ " + res if res else "")
    elif op == "wait":
        if len(argv) < 6:
            sys.exit("「何を待つ（誰から）」と「来たら何をする」の2つを書く")
        b = re.sub(r"｜⏳ .*$", "", b)
        lines[i] = "- [待] %s｜⏳ %s → 来たら：%s（📅 %s から）" % (b, argv[4], argv[5], datetime.date.today().isoformat())
    elif op == "resume":
        lines[i] = "- [ ] " + re.sub(r"｜⏳ .*$", "", b)
    else:
        sys.exit(__doc__)
    write(p, lines)
    print("直した：%s" % lines[i])


def find_work(d):
    d = os.path.abspath(d or os.getcwd())
    while True:
        if os.path.isdir(os.path.join(d, "省エネ設定")):
            return d
        up = os.path.dirname(d)
        if up == d:
            return None
        d = up


def used_queues(work, transcript):
    """この会話で使った山：会話の記録に「<名前>/.data/仕事の山」か「shigoto_yama.py ... <名前>」が出たもの"""
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import basho
    names = basho.role_names(work)
    if not names:
        return []
    try:
        with open(transcript, "rb") as f:
            f.seek(0, 2)
            size = f.tell()
            f.seek(max(0, size - 4_000_000))
            text = f.read().decode("utf-8", "replace")
    except (OSError, TypeError):
        return []
    flat = text.replace(chr(92) * 2, "/").replace(chr(92), "/")
    out = []
    for name in names:
        p = path_of(work, name)
        if os.path.exists(p) and (name + "/.data/仕事の山" in flat or name + "/仕事の山" in flat or re.search(r"shigoto_yama\.py\S*\s+\w+\s+\S+\s+\"?" + re.escape(name), flat)):
            out.append((name, p))
    return out


def hook():
    try:
        d = json.loads(sys.stdin.read() or "{}")
    except ValueError:
        return 0
    if d.get("stop_hook_active"):
        return 0
    work = find_work(d.get("cwd"))
    if not work or os.path.exists(os.path.join(work, OFF)):
        return 0
    msgs = []
    for name, p in used_queues(work, d.get("transcript_path")):
        n_open, n_wait, rs = counts(p)
        if n_open:
            best = pick(rs)
            msgs.append("%s の山：取れる行 %d・待ち %d（次：%s）" % (name, n_open, n_wait, best[3][:60]))
    if not msgs:
        return 0
    reason = ("【止まる前の見直し】" + " ／ ".join(msgs) +
              "。待っていたものが来ている [待] の行は [ ] に戻す。取れる行があれば、止まらずに次の行を取って進める。"
              "続けられない理由（人の判断・許可が要る・プランの残りが少ない など）があれば、その理由と「残り：取れる行 〇・待ち 〇」を1行で伝えて止まる。"
              "（仕事の進め方 2。止めるのは1回だけ）")
    print(json.dumps({"decision": "block", "reason": reason}))
    return 0


if __name__ == "__main__":
    if sys.argv[1:2] == ["--hook"]:
        try:
            sys.exit(hook())
        except Exception:
            sys.exit(0)
    cmd(sys.argv[1:])
