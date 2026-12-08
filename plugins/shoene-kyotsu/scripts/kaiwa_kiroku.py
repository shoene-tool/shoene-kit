# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""役割ごとの会話（省エネ作業役・相談役 〇〇用）を、この PC で作ったか・聞かないことにしたかの記録。

記録は この PC の %USERPROFILE%/.claude/shoene-kit/役割の会話.json（作業フォルダごと）。
会話は PC ごとにデスクトップアプリの中にできるので、作業フォルダ（共有のこともある）には置かない。
起動時（session_start.py）は、役割はあるのに記録が無いとき、ボタンで「作る／今はしない／今後聞かない」を聞くよう知らせる。

使い方:
  python -I kaiwa_kiroku.py "<作業フォルダ>" 作った     … 会話を作ったあと（shoene-setup の E）
  python -I kaiwa_kiroku.py "<作業フォルダ>" 聞かない   … 「今後聞かない」を選ばれたとき
  python -I kaiwa_kiroku.py "<作業フォルダ>" --status
"""
import datetime
import json
import os
import sys

STATES = ("作った", "聞かない")


def path():
    return os.path.join(os.path.expanduser("~"), ".claude", "shoene-kit", "役割の会話.json")


def key(work):
    return os.path.normcase(os.path.realpath(os.path.abspath(work))).replace("\\", "/")


def load():
    try:
        d = json.load(open(path(), encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def status(work):
    """記録があれば「作った」か「聞かない」。無ければ空。"""
    v = load().get(key(work))
    return v.get("状態", "") if isinstance(v, dict) else ""


def record(work, state):
    if state not in STATES:
        raise ValueError(state)
    d = load()
    d[key(work)] = {"状態": state, "日": datetime.date.today().isoformat()}
    os.makedirs(os.path.dirname(path()), exist_ok=True)
    tmp = path() + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as f:
        json.dump(d, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path())


def command_line(work, state):
    return f'python -I "{os.path.abspath(__file__)}" "{work}" {state}'


def main(argv):
    if len(argv) != 2 or (argv[1] not in STATES and argv[1] != "--status"):
        sys.exit(__doc__)
    work = argv[0]
    if argv[1] == "--status":
        print(status(work) or "まだ")
        return
    record(work, argv[1])
    print(f"記録した：{argv[1]}（{path()}）")


if __name__ == "__main__":
    sys.dont_write_bytecode = True
    main(sys.argv[1:])
