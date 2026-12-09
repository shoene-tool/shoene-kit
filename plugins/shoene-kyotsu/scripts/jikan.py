# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""段の時間の記録（どの段に何分かかったか）。お客様に出す案件フォルダには入れず、作業フォルダの .system/時間/ に残す。

使い方:
  python -I jikan.py <案件フォルダ> 始 <段>     段の初めに呼ぶ（前の段は自動で終わり）。段の例：登録・資料の点検・図面を読む・型を選ぶ・描く・点検・記録・待ち
  python -I jikan.py <案件フォルダ> 終          今の段を終える（区切り・会話を終えるとき）
  python -I jikan.py <案件フォルダ> まとめ      段ごとの分・開き直し・詰め直し・更新を表で出す
起動の仕組みが、開き直し・詰め直し・更新を .system/時間/起動.jsonl に自動で書く（event）。
"""
import datetime
import json
import os
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))


def version():
    try:
        return json.load(open(os.path.join(HERE, "..", ".claude-plugin", "plugin.json"), encoding="utf-8"))["version"]
    except Exception:
        return ""


def work_of(case):
    sys.path.insert(0, HERE)
    import case_folder as cf
    return cf.find_work(case) or os.path.dirname(os.path.abspath(case))


def folder(work):
    d = os.path.join(work, ".system", "時間")
    os.makedirs(d, exist_ok=True)
    return d


def _add(path, rec):
    with open(path, "a", encoding="utf-8") as f:
        f.write(json.dumps(rec, ensure_ascii=False) + "\n")


def now():
    return f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}"


def event(work, kind):
    """起動の仕組みから：開き直し・詰め直し・再開・更新など。"""
    try:
        _add(os.path.join(folder(work), "起動.jsonl"), {"日時": now(), "出来事": kind, "版": version()})
    except OSError:
        pass


def path_of(case):
    return os.path.join(folder(work_of(case)), os.path.basename(os.path.abspath(case).rstrip("\\/")) + ".jsonl")


def hajime(case, dan, when=None):
    _add(path_of(case), {"日時": when or now(), "段": dan, "始/終": "始", "版": version()})


def owari(case, when=None):
    _add(path_of(case), {"日時": when or now(), "段": "", "始/終": "終", "版": version()})


def _t(s):
    return datetime.datetime.strptime(s, "%Y-%m-%d %H:%M:%S")


def matome(case):
    """[(段, 分)] の合計（出てきた順）と、行の一覧。"""
    p = path_of(case)
    recs = [json.loads(x) for x in open(p, encoding="utf-8")] if os.path.exists(p) else []
    rows, tot = [], {}
    for a, b in zip(recs, recs[1:] + [None]):
        if a.get("始/終") != "始":
            continue
        end = b["日時"] if b else None
        mins = round((_t(end) - _t(a["日時"])).total_seconds() / 60, 1) if end else None
        rows.append((a["日時"], a["段"], mins))
        if mins is not None:
            tot[a["段"]] = round(tot.get(a["段"], 0) + mins, 1)
    return list(tot.items()), rows


def main(argv):
    if len(argv) < 2:
        sys.exit(__doc__)
    case, cmd = argv[0], argv[1]
    if cmd == "始" and len(argv) >= 3:
        hajime(case, argv[2])
        print(f"段の始まりを書いた：{argv[2]}")
    elif cmd == "終":
        owari(case)
        print("今の段を終えた")
    elif cmd == "まとめ":
        tot, rows = matome(case)
        print("| 段 | 始まり | 分 |\n|---|---|---|")
        for t, d, m in rows:
            print(f"| {d} | {t[11:16]} | {'' if m is None else m} |")
        print("\n段ごとの合計（分）：" + "／".join(f"{d} {m}" for d, m in sorted(tot, key=lambda x: -x[1])))
        ev = os.path.join(folder(work_of(case)), "起動.jsonl")
        if os.path.exists(ev) and rows:
            first = rows[0][0]
            evs = [json.loads(x) for x in open(ev, encoding="utf-8")]
            evs = [e for e in evs if e["日時"] >= first]
            if evs:
                print("この間の起動：" + "・".join(f"{e['日時'][11:16]} {e['出来事']}" for e in evs))
    else:
        sys.exit(__doc__)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
