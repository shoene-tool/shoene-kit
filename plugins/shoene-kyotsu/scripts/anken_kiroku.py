# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""案件の記録：審査機関の指摘と答え・設計者に聞いたことと答え・数字の出どころ・決まりと違うやり方（例外）・かかった時間。
記録は 案件フォルダ/.data/台帳/<種類>.csv（1行に1つ）。

使い方:
  python -I anken_kiroku.py add  <案件フォルダ> <種類> 項目=値 ...
  python -I anken_kiroku.py list <案件フォルダ> <種類> [--まだ]
  python -I anken_kiroku.py done <案件フォルダ> <種類> <番号> [答え=...] [直したファイル=...]
  python -I anken_kiroku.py niteru <案件フォルダ> "<これから聞くこと>"
        前に同じことを聞いていないかを探す（同じことを2回聞かない）。似たものがあれば答えも出す
  python -I anken_kiroku.py kurikaeshi <作業フォルダ>
        全部の案件の指摘を「区分」でまとめ、2回以上来た区分を 省エネ設定/指摘から足す点検の候補.md に書く
        （同じ指摘を2回もらわないよう、出す前の点検に足す候補）
  python -I anken_kiroku.py jikan <案件フォルダ> start|stop [作業=拾い図]   かかった時間（stop で分を書く）
  python -I anken_kiroku.py jikan-sum <作業フォルダかケース>                 作業ごとの時間の合計（見積もりに使う）

種類と項目（日は自動で入る。状態は「まだ」から「済」へ）:
  指摘       先（審査機関）・番号・内容・区分（例：開口部・外皮・設備・書類・図面）・答え・直したファイル・状態
  聞いたこと 相手・何を・答え・状態
  出どころ   値の名前・値・資料・頁・メモ        （どの資料のどこから取った数字か）
  例外       決まり・何をしたか・理由・誰が決めた （決まりと違うやり方をしたときは必ず理由を書く）
  時間       開始・終了・作業・分
"""
import argparse
import difflib
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hinshitsu_lib as L  # noqa: E402

KINDS = {
    "指摘": ("番号", "日", "先", "審査の番号", "内容", "区分", "答え", "直したファイル", "状態"),
    "聞いたこと": ("番号", "日", "相手", "何を", "答え", "状態"),
    "出どころ": ("番号", "日", "値の名前", "値", "資料", "頁", "メモ"),
    "例外": ("番号", "日", "決まり", "何をしたか", "理由", "誰が決めた"),
    "時間": ("番号", "開始", "終了", "作業", "分"),
}
NEED = {"指摘": ("内容",), "聞いたこと": ("何を",), "出どころ": ("値の名前", "資料"), "例外": ("決まり", "理由")}
ALIAS = {"番号": "審査の番号"}


def path(case, kind):
    return os.path.join(case, L.DAICHO, kind + ".csv")


def rows(case, kind):
    return L.read_csv(path(case, kind))


def save(case, kind, rs):
    L.write_csv(L.daicho(case, kind + ".csv"), rs, KINDS[kind])


def parse_kv(items, kind):
    d = {}
    for kv in items:
        if "=" not in kv:
            raise SystemExit(f"NG 「項目=値」の形にする：{kv}")
        k, v = kv.split("=", 1)
        k = k.strip()
        if kind == "指摘":
            k = ALIAS.get(k, k)
        if k not in KINDS[kind]:
            raise SystemExit(f"NG {kind}の項目ではありません：{k}（{'・'.join(KINDS[kind][1:])}）")
        d[k] = v.strip()
    return d


def cmd_add(a):
    d = parse_kv(a.kv, a.kind)
    miss = [k for k in NEED.get(a.kind, ()) if not d.get(k)]
    if miss:
        print(f"NG {a.kind}には {'・'.join(miss)} が要ります")
        return 1
    rs = rows(a.case, a.kind)
    d["番号"] = str(max([int(r["番号"]) for r in rs if r.get("番号", "").isdigit()] + [0]) + 1)
    d.setdefault("日", L.today().isoformat())
    if a.kind in ("指摘", "聞いたこと"):
        d.setdefault("状態", "まだ")
    if a.kind == "聞いたこと":
        sim = similar(a.case, d["何を"])
        for r, s in sim[:3]:
            print(f"注意 前に似たことを聞いています（{r['日']}・{r['相手']}）：{r['何を']} → 答え：{r.get('答え') or 'まだ'}")
    rs.append(d)
    save(a.case, a.kind, rs)
    print(f"{a.kind} {d['番号']} を書いた")
    return 0


def cmd_list(a):
    rs = rows(a.case, a.kind)
    if a.まだ:
        rs = [r for r in rs if r.get("状態") not in ("済",)]
    cols = KINDS[a.kind]
    print("| " + " | ".join(cols) + " |\n|" + "---|" * len(cols))
    for r in rs:
        print("| " + " | ".join(str(r.get(c, "")).replace("|", "／") for c in cols) + " |")
    return 0


def cmd_done(a):
    rs = rows(a.case, a.kind)
    d = parse_kv(a.kv, a.kind)
    for r in rs:
        if r.get("番号") == a.no:
            r.update(d)
            if a.kind in ("指摘", "聞いたこと"):
                if not r.get("答え"):
                    print("NG 答えが無いまま済にはできません（答え=...）")
                    return 1
                r["状態"] = "済"
            save(a.case, a.kind, rs)
            print(f"{a.kind} {a.no} を済にした")
            if a.kind == "指摘":
                print("→ 直したら、ほかの書類に響いていないかを saisaku_check.py で確かめる")
            return 0
    print(f"NG 番号 {a.no} がありません")
    return 1


def similar(case, text, th=0.55):
    out = []
    for r in rows(case, "聞いたこと"):
        s = difflib.SequenceMatcher(None, text, r.get("何を", "")).ratio()
        if s >= th:
            out.append((r, s))
    return sorted(out, key=lambda x: -x[1])


def cmd_niteru(a):
    sim = similar(a.case, a.text)
    if not sim:
        print("前に似たことは聞いていません")
        return 0
    for r, s in sim[:5]:
        print(f"似ている（{s:.0%}）{r['日']}・{r['相手']}：{r['何を']} → 答え：{r.get('答え') or 'まだ'}")
    return 3


def cmd_kurikaeshi(a):
    groups = {}
    for c in L.cases_of(a.case):
        for r in rows(c, "指摘"):
            k = r.get("区分") or "（区分なし）"
            groups.setdefault(k, []).append(r.get("内容", ""))
    rep = {k: v for k, v in groups.items() if len(v) >= 2 and k != "（区分なし）"}
    out = os.path.join(a.case, "省エネ設定", "指摘から足す点検の候補.md")
    lines = ["# 🔁 指摘から足す点検の候補", f"🕒 最終更新：{L.now().strftime('%Y-%m-%d %H:%M')}", "",
             "2回以上同じ区分の指摘が来たもの。出す前の点検（references/確かめる項目.md の自分の事務所の分）に足すかを決める。", "",
             "| 区分 | 回数 | 指摘の例 |", "|---|---|---|"]
    for k, v in sorted(rep.items(), key=lambda x: -len(x[1])):
        lines.append(f"| {k} | {len(v)} | {v[-1][:60].replace('|', '／')} |")
    if not rep:
        lines.append("| なし | 0 | |")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    open(out, "w", encoding="utf-8", newline="\n").write("\n".join(lines) + "\n")
    print(f"2回以上の区分：{len(rep)} → {out}")
    return 0


def cmd_jikan(a):
    rs = rows(a.case, "時間")
    d = parse_kv(a.kv, "時間")
    if a.what == "start":
        if any(not r.get("終了") for r in rs):
            print("注意 終わっていない時間があります（先に stop）")
            return 1
        rs.append({"番号": str(len(rs) + 1), "開始": L.now().isoformat(timespec="minutes"), "作業": d.get("作業", "")})
    else:
        open_ = [r for r in rs if not r.get("終了")]
        if not open_:
            print("NG 始めた時間がありません（start）")
            return 1
        r = open_[-1]
        r["終了"] = L.now().isoformat(timespec="minutes")
        import datetime
        r["分"] = str(int((datetime.datetime.fromisoformat(r["終了"]) - datetime.datetime.fromisoformat(r["開始"])).total_seconds() // 60))
        if d.get("作業"):
            r["作業"] = d["作業"]
    save(a.case, "時間", rs)
    print("時間を書いた")
    return 0


def cmd_jikan_sum(a):
    cases = [a.case] if os.path.isdir(os.path.join(a.case, L.DAICHO)) else L.cases_of(a.case)
    tot = {}
    for c in cases:
        for r in rows(c, "時間"):
            if r.get("分", "").isdigit():
                tot[r.get("作業") or "（作業なし）"] = tot.get(r.get("作業") or "（作業なし）", 0) + int(r["分"])
    for k, v in sorted(tot.items(), key=lambda x: -x[1]):
        print(f"{k}：{v // 60} 時間 {v % 60} 分")
    print(f"合計：{sum(tot.values()) // 60} 時間 {sum(tot.values()) % 60} 分（{len(cases)} 案件）")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser()
    sp = ap.add_subparsers(dest="cmd", required=True)
    s = sp.add_parser("add"); s.add_argument("case"); s.add_argument("kind", choices=list(KINDS)); s.add_argument("kv", nargs="*")
    s = sp.add_parser("list"); s.add_argument("case"); s.add_argument("kind", choices=list(KINDS)); s.add_argument("--まだ", action="store_true")
    s = sp.add_parser("done"); s.add_argument("case"); s.add_argument("kind", choices=list(KINDS)); s.add_argument("no"); s.add_argument("kv", nargs="*")
    s = sp.add_parser("niteru"); s.add_argument("case"); s.add_argument("text")
    s = sp.add_parser("kurikaeshi"); s.add_argument("case")
    s = sp.add_parser("jikan"); s.add_argument("case"); s.add_argument("what", choices=("start", "stop")); s.add_argument("kv", nargs="*")
    s = sp.add_parser("jikan-sum"); s.add_argument("case")
    a = ap.parse_args(argv)
    a.case = os.path.abspath(a.case)
    if not os.path.isdir(a.case):
        print(f"NG フォルダがありません：{a.case}")
        return 1
    return {"add": cmd_add, "list": cmd_list, "done": cmd_done, "niteru": cmd_niteru, "kurikaeshi": cmd_kurikaeshi,
            "jikan": cmd_jikan, "jikan-sum": cmd_jikan_sum}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
