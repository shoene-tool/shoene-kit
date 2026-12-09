# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""週1回の自己点検（小さく・速く。お客様のパソコンで数秒で終わる）。読むだけ（結果の MD だけ書く）。

使い方:
  python -I jiko_tenken.py <作業フォルダ>            点検して 省エネ設定/自己点検.md に書く
  python -I jiko_tenken.py <作業フォルダ> --itsu     前の点検から7日以上たっていれば「点検の日です」と1行出す（起動のとき）
  python -I jiko_tenken.py --dougu                   ツールの道具そのものの点検だけ（更新のあと。作業フォルダは要らない）

見るもの:
  1. 止まった待ち：仕事の山の [待] の行で7日以上たったもの・日付の無いもの、期限を過ぎた案件
  2. 古い決まりの文：学びメモ・担当のメモ・CLAUDE.md に、今は使わない言い方（shoene-kihon/references/使わなくなった言い方.txt）
  3. 食い違う決まり：学びメモ・担当のメモで、同じことに「する」と「しない」の両方が書いてある組（目で確かめる候補）
  4. 道具の点検：ツールの .py が読めるか・フックの設定が読めるか・スキルの説明書があるか
"""
import datetime
import json
import os
import py_compile
import re
import sys
import tempfile

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import hinshitsu_lib as L  # noqa: E402

KYOTSU = os.path.dirname(HERE)
PLUGINS = os.path.dirname(KYOTSU)
OLD_WORDS = os.path.join(KYOTSU, "skills", "shoene-kihon", "references", "使わなくなった言い方.txt")
NEG = re.compile(r"しない|しません|禁止|使わない|入れない|書かない|測らない|置かない|やめる")
POS = re.compile(r"する。|します|使う|入れる|書く|測る|置く")
TERM = re.compile(r"[一-鿿゠-ヿA-Za-z]{3,}")
COMMON = {"ツール", "お客様", "設計者", "ファイル", "フォルダ", "確かめる", "案件", "作業"}


def memo_files(work):
    out = []
    for p in (os.path.join(work, ".claude", "CLAUDE.md"), os.path.join(work, "CLAUDE.md")):
        if os.path.exists(p):
            out.append(p)
    for d in (os.path.join(work, "省エネ設定"),):
        if os.path.isdir(d):
            out += [os.path.join(d, f) for f in os.listdir(d) if f.startswith("学び") and f.endswith(".md")]
    base = os.path.join(work, "担当")
    if os.path.isdir(base):
        for n in os.listdir(base):
            dd = os.path.join(base, n, ".data")
            if os.path.isdir(dd):
                out += [os.path.join(dd, f) for f in os.listdir(dd) if f.endswith(".md") and f not in ("仕事の山.md",)]
    return out


def waits(work):
    out = []
    today = L.today()
    base = os.path.join(work, "担当")
    for n in (os.listdir(base) if os.path.isdir(base) else []):
        p = os.path.join(base, n, ".data", "仕事の山.md")
        if not os.path.exists(p):
            continue
        for ln in open(p, encoding="utf-8"):
            if not ln.startswith("- [待]"):
                continue
            m = re.search(r"📅 (\d{4}-\d{2}-\d{2})", ln)
            body = ln[6:].split("｜⏳")[0].strip()[:40]
            if not m:
                out.append(f"{n}：待ちに日付が無い「{body}」（いつから待っているか、相手に聞き直すかを決める）")
            else:
                days = (today - datetime.date.fromisoformat(m.group(1))).days
                if days >= 7:
                    out.append(f"{n}：{days} 日待っている「{body}」（催促するか、待たずに進める道を決める）")
    try:
        import anken_daicho as D
        for days, name, k, v, _ in D.kigen_rows(work):
            if days < 0:
                out.append(f"案件 {name}：{k}の期限 {v} を {-days} 日過ぎている（閉じたなら anken_daicho.py tojiru）")
    except Exception:
        pass
    return out


def old_words(files):
    pairs = []
    if os.path.exists(OLD_WORDS):
        for ln in open(OLD_WORDS, encoding="utf-8"):
            if ln.strip() and not ln.startswith("#") and "|" in ln:
                a, b = ln.rstrip("\n").split("|", 1)
                pairs.append((a.strip(), b.strip()))
    out = []
    for f in files:
        try:
            t = open(f, encoding="utf-8").read()
        except Exception:
            continue
        for a, b in pairs:
            if a and a in t:
                out.append(f"{os.path.basename(os.path.dirname(f)) or ''}/{os.path.basename(f)}：古い言い方「{a}」→ 今は「{b}」")
    return out


def conflicts(files):
    lines = []
    for f in files:
        try:
            for ln in open(f, encoding="utf-8"):
                s = ln.strip().lstrip("-*0123456789. ")
                if 8 <= len(s) <= 200:
                    lines.append((os.path.basename(f), s))
        except Exception:
            continue
    neg = [(f, s, set(TERM.findall(s)) - COMMON) for f, s in lines if NEG.search(s)]
    pos = [(f, s, set(TERM.findall(s)) - COMMON) for f, s in lines if POS.search(s) and not NEG.search(s)]
    out = []
    for f1, s1, t1 in neg:
        for f2, s2, t2 in pos:
            if len(t1 & t2) >= 2:
                out.append(f"「{s1[:50]}」（{f1}）と「{s2[:50]}」（{f2}）")
                break
        if len(out) >= 10:
            break
    return out


def dougu():
    out = []
    tmp = tempfile.mkdtemp()
    for dp, dn, fn in os.walk(PLUGINS):
        dn[:] = [d for d in dn if d != "__pycache__"]
        for f in fn:
            p = os.path.join(dp, f)
            if f.endswith(".py"):
                try:
                    py_compile.compile(p, cfile=os.path.join(tmp, "x.pyc"), doraise=True)
                except Exception as e:
                    out.append(f"道具が読めない：{os.path.relpath(p, PLUGINS)}（{str(e)[:60]}）")
            elif f == "hooks.json":
                try:
                    json.load(open(p, encoding="utf-8"))
                except Exception:
                    out.append(f"フックの設定が読めない：{os.path.relpath(p, PLUGINS)}")
    for pl in os.listdir(PLUGINS):
        sk = os.path.join(PLUGINS, pl, "skills")
        for s in (os.listdir(sk) if os.path.isdir(sk) else []):
            if not os.path.exists(os.path.join(sk, s, "SKILL.md")):
                out.append(f"スキルの説明書が無い：{pl}/{s}")
    return out


def record_path(work):
    return os.path.join(work, "省エネ設定", "自己点検の記録.json")


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv == ["--dougu"]:
        d = dougu()
        for x in d:
            print("NG " + x)
        print(f"道具の点検：NG {len(d)}")
        return 1 if d else 0
    if not argv or not os.path.isdir(os.path.join(argv[0], "省エネ設定")):
        print("NG 作業フォルダ（初回設定をしたフォルダ）を渡す")
        return 2
    work = os.path.abspath(argv[0])
    rec = L.read_json(record_path(work))
    if "--itsu" in argv:
        last = rec.get("日")
        if not last or (L.today() - datetime.date.fromisoformat(last)).days >= 7:
            print("週1回の自己点検の日です（jiko_tenken.py を走らせ、省エネ設定/自己点検.md を担当に見せる）")
        return 0
    files = memo_files(work)
    parts = [("⏳ 止まった待ち・過ぎた期限", waits(work)), ("📜 古い決まりの文", old_words(files)),
             ("⚖️ 食い違う決まり（目で確かめる候補）", conflicts(files)), ("🔧 道具の点検", dougu())]
    lines = ["# 🩺 自己点検（週1回）", f"🕒 最終更新：{L.now().strftime('%Y-%m-%d %H:%M')}", "",
             "| 項目 | 件数 |", "|---|---|"]
    lines += [f"| {t} | {len(v)} |" for t, v in parts]
    for t, v in parts:
        lines += ["", f"## {t}", ""] + ([f"- {x}" for x in v] or ["- なし"])
    out = os.path.join(work, "省エネ設定", "自己点検.md")
    open(out, "w", encoding="utf-8", newline="\n").write("\n".join(lines) + "\n")
    L.write_json(record_path(work), {"日": L.today().isoformat(), "件数": {t: len(v) for t, v in parts}})
    for t, v in parts:
        print(f"{t}：{len(v)}")
    print(f"→ {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
