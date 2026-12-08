# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""案件の台帳：届いた資料・建物の基本情報・期限・基準の時点・出した控え・2人目の確かめ・使っている人・閉じる前の点検。
台帳は 案件フォルダ/.data/台帳/ に置く（人は見ない。見るときは AI がまとめて見せる）。

使い方:
  python -I anken_daicho.py shiryou  <案件フォルダ> [--元資料 <フォルダ>]
        届いた資料の一覧（届いた資料.csv）を作り直し、新しく届いたもの・同じ名前で中身が変わったもの（原本が書きかわった）・
        古い版（同じ図面の新しい版がある）を出す。元資料は case_folder.py 元資料 で覚えた場所（--元資料 で別の場所も）
  python -I anken_daicho.py kihon    <案件フォルダ> [--set 項目=値 ...] [--show]
        建物の基本情報（物件名・所在地・地域の区分・日射地域区分・用途・建て方・構造・階数・延べ面積・評価方法）を1か所に。
        全部の書類はここの値を使う（soroi_check.py が書類どうしを照らす）
  python -I anken_daicho.py kigen    <案件フォルダ> [--提出 YYYY-MM-DD] [--着工 YYYY-MM-DD] [--その他 名前=YYYY-MM-DD]
  python -I anken_daicho.py kigen-list <作業フォルダ>
        全部の案件の期限を近い順に。7日以内は 🟥、14日以内は 🟡、過ぎたものは ⛔
  python -I anken_daicho.py kijun    <案件フォルダ> [--告示 "..."] [--プログラム "名前 版"] [--計算日 YYYY-MM-DD] [--check]
        どの時点の基準・どの版のプログラムで計算したかの記録。--check は無い・古いを出す
  python -I anken_daicho.py dashita  <案件フォルダ> [--先 "<審査機関>"] [--メモ "..."]
        出した版の控え：全部の段の最新のファイルを .data/台帳/出した控え/<番号_日時>/ に写し、一覧（MD5）を残す
  python -I anken_daicho.py kakunin  <案件フォルダ> <段> --役 <確かめた人> [--作った <作った人>]
  python -I anken_daicho.py kakunin-check <案件フォルダ>
        2人目の確かめの記録。作った人と同じ人は確かめにならない。確かめたあとに段のファイルが変わったら NG
  python -I anken_daicho.py tsukau   <案件フォルダ> <名前> [--owari]
        いまこの案件を触っている人の印。ほかの人が3時間以内に触っていたら知らせる（同時に直して上書きしあわないため）
  python -I anken_daicho.py tojiru   <案件フォルダ>
        案件を閉じる前の点検：出した控え・聞いたことの答え・指摘の答え・2人目の確かめ・作り直し・基準の記録
段：01_書類・02_設計図書・03_外皮計算書・03_モデル建物法計算書・03_標準入力法計算書・04_イチエネ計算書・05_拾い図・06_仕様書
"""
import argparse
import datetime
import os
import re
import shutil
import socket
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hinshitsu_lib as L  # noqa: E402

KIHON_KEYS = ("物件名", "所在地", "地域の区分", "日射地域区分", "用途", "建て方", "構造", "階数", "延べ面積", "評価方法")
SHIRYOU_COLS = ("ファイル", "大きさ", "更新日時", "MD5", "初めて見た日", "状態", "版の手がかり")
VER_RE = re.compile(r"(?:[_\-\s（(]?)(?:改|rev\.?|Rev\.?|REV|ver\.?|Ver\.?|v|R|第)\s?(\d{1,3})(?:版|回)?(?=[_\-\s）)．.]|$)|(?<!\d)(\d{6}|\d{8})(?!\d)")


def ver_key(name):
    """ファイル名から（版を取りのぞいた名前, 版の手がかり）。"""
    stem = os.path.splitext(name)[0]
    hints = [m.group(0) for m in VER_RE.finditer(stem)]
    base = VER_RE.sub("", stem).strip(" _-（）()")
    return base, "・".join(h.strip(" _-（）()") for h in hints)


def cmd_shiryou(a):
    src = a.元資料 or L.src_dir(a.case)
    if not src or not os.path.isdir(src):
        print("NG 元資料の場所がわかりません（case_folder.py 元資料 で覚えさせるか、--元資料 で渡す）")
        return 1
    p = L.daicho(a.case, "届いた資料.csv")
    old = {r["ファイル"]: r for r in L.read_csv(p)}
    rows, new, changed = [], [], []
    today = L.today().isoformat()
    for dp, dn, fn in os.walk(src):
        dn[:] = [d for d in dn if not d.startswith(".")]
        for f in sorted(fn):
            if f.startswith("~$") or f.startswith("."):
                continue
            full = os.path.join(dp, f)
            rel = os.path.relpath(full, src).replace("\\", "/")
            st = os.stat(full)
            h = L.md5(full)
            o = old.pop(rel, None)
            if o is None:
                state, first = "新しい", today
                new.append(rel)
            elif o.get("MD5") != h:
                state, first = "中身が変わった", o.get("初めて見た日", today)
                changed.append(rel)
            else:
                state, first = "同じ", o.get("初めて見た日", today)
            rows.append({"ファイル": rel, "大きさ": st.st_size,
                         "更新日時": datetime.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M"),
                         "MD5": h, "初めて見た日": first, "状態": state, "版の手がかり": ver_key(f)[1]})
    gone = [r for r in old.values() if r.get("状態") != "無くなった"]
    for r in gone:
        r["状態"] = "無くなった"
        rows.append(r)
    groups = {}
    for r in rows:
        if r["状態"] == "無くなった":
            continue
        d = os.path.dirname(r["ファイル"])
        groups.setdefault((d, ver_key(os.path.basename(r["ファイル"]))[0]), []).append(r)
    olds = []
    for g in groups.values():
        if len(g) > 1:
            g.sort(key=lambda r: (r["版の手がかり"], r["更新日時"]))
            for r in g[:-1]:
                r["状態"] = (r["状態"] + "・古い版").lstrip("・")
                olds.append((r["ファイル"], g[-1]["ファイル"]))
    L.write_csv(p, rows, SHIRYOU_COLS)
    for x in new:
        print(f"新しく届いた {x}")
    for x in changed:
        print(f"注意 同じ名前で中身が変わった {x}（原本は書きかえない決まり。お客様が差し替えたのかを確かめ、作り直しの点検 saisaku_check.py をする）")
    for r in gone:
        print(f"注意 無くなった {r['ファイル']}")
    for o, n in olds:
        print(f"古い版 {o} → 新しい版 {n}（古い版で作ったものが無いか、zumen_sabun.py で違いを見る）")
    print(f"届いた資料：{len(rows) - len(gone)} ファイル（新しい {len(new)}・変わった {len(changed)}・古い版 {len(olds)}）→ {p}")
    return 0


def kihon(case):
    return L.read_json(L.daicho(case, "基本情報.json"))


def cmd_kihon(a):
    p = L.daicho(a.case, "基本情報.json")
    d = L.read_json(p)
    for kv in a.set or []:
        if "=" not in kv:
            print(f"NG 「項目=値」の形にする：{kv}")
            return 1
        k, v = kv.split("=", 1)
        k = k.strip()
        if k not in KIHON_KEYS:
            print(f"NG 決まった項目ではありません：{k}（{'・'.join(KIHON_KEYS)}）")
            return 1
        if d.get(k) not in (None, "", v.strip()):
            print(f"変えた {k}：{d.get(k)} → {v.strip()}（前の値で作った書類が無いか soroi_check.py で確かめる）")
        d[k] = v.strip()
    if a.set:
        d["更新"] = L.now().isoformat(timespec="minutes")
        L.write_json(p, d)
    for k in KIHON_KEYS:
        print(f"{k}：{d.get(k, '') or '（未確認）'}")
    miss = [k for k in KIHON_KEYS if not d.get(k)]
    if miss:
        print(f"注意 まだ決まっていない項目：{'・'.join(miss)}")
    return 0


def cmd_kigen(a):
    p = L.daicho(a.case, "期限.json")
    d = L.read_json(p)
    for k, v in (("提出", a.提出), ("着工", a.着工)):
        if v:
            datetime.date.fromisoformat(v)
            d[k] = v
    for kv in a.その他 or []:
        k, v = kv.split("=", 1)
        datetime.date.fromisoformat(v.strip())
        d[k.strip()] = v.strip()
    L.write_json(p, d)
    for k, v in d.items():
        print(f"{k}：{v}（あと {(datetime.date.fromisoformat(v) - L.today()).days} 日）")
    return 0


def mark(days):
    return "⛔" if days < 0 else "🟥" if days <= 7 else "🟡" if days <= 14 else "🟢"


def kigen_rows(work):
    rows = []
    for c in L.cases_of(work):
        d = L.read_json(os.path.join(c, L.DAICHO, "期限.json"))
        if L.read_json(os.path.join(c, L.DAICHO, "閉じた.json")):
            continue
        for k, v in d.items():
            try:
                days = (datetime.date.fromisoformat(v) - L.today()).days
            except ValueError:
                continue
            rows.append((days, os.path.basename(c), k, v, c))
    rows.sort()
    return rows


def cmd_kigen_list(a):
    rows = kigen_rows(a.case)
    if not rows:
        print("期限の書いてある案件はありません（anken_daicho.py kigen で書く）")
        return 0
    print("| 印 | あと | 案件 | 何の期限 | 日付 |\n|---|---|---|---|---|")
    for days, name, k, v, _ in rows:
        print(f"| {mark(days)} | {days} 日 | {name} | {k} | {v} |")
    return 0


def kijun_problems(case):
    d = L.read_json(os.path.join(case, L.DAICHO, "基準の時点.json"))
    out = []
    if not d.get("プログラム"):
        out.append(("NG", "計算に使ったプログラムの名前と版が書いていない（kijun --プログラム）"))
    if not d.get("計算日"):
        out.append(("NG", "計算した日が書いていない（kijun --計算日）"))
    if not d.get("告示"):
        out.append(("注意", "どの時点の基準（告示）で計算したかが書いていない（kijun --告示）"))
    if d.get("計算日"):
        days = (L.today() - datetime.date.fromisoformat(d["計算日"])).days
        if days > 180:
            out.append(("注意", f"計算から {days} 日たっている。プログラム・告示の版が変わっていないかを確かめる"))
    return out


def cmd_kijun(a):
    p = L.daicho(a.case, "基準の時点.json")
    d = L.read_json(p)
    for k, v in (("告示", a.告示), ("プログラム", a.プログラム), ("計算日", a.計算日)):
        if v:
            if k == "計算日":
                datetime.date.fromisoformat(v)
            d[k] = v
    if a.告示 or a.プログラム or a.計算日:
        L.write_json(p, d)
    for k in ("告示", "プログラム", "計算日"):
        print(f"{k}：{d.get(k, '') or '（未記入）'}")
    probs = kijun_problems(a.case)
    for k, m in probs:
        print(f"{k} {m}")
    return 1 if (a.check and any(k == "NG" for k, _ in probs)) else 0


def cmd_dashita(a):
    base = L.daicho(a.case, "出した控え")
    os.makedirs(base, exist_ok=True)
    n = len([x for x in os.listdir(base) if os.path.isdir(os.path.join(base, x))]) + 1
    dst = os.path.join(base, f"{n:02d}_{L.now().strftime('%y%m%d_%H%M')}")
    items = []
    for st in L.STAGES:
        for f in L.stage_files(a.case, st):
            os.makedirs(os.path.join(dst, st), exist_ok=True)
            shutil.copy2(f, os.path.join(dst, st, os.path.basename(f)))
            items.append({"段": st, "ファイル": os.path.basename(f), "MD5": L.md5(f)})
    if not items:
        shutil.rmtree(dst, ignore_errors=True)
        print("NG 段のフォルダにファイルがありません")
        return 1
    L.write_json(os.path.join(dst, "一覧.json"), {"日時": L.now().isoformat(timespec="minutes"), "先": a.先, "メモ": a.メモ, "ファイル": items})
    print(f"出した控え {n} 回目：{len(items)} ファイル → {dst}")
    return 0


def stage_fp(case, st):
    return {os.path.basename(f): L.md5(f) for f in L.stage_files(case, st)}


def cmd_kakunin(a):
    if a.段 not in L.STAGES:
        print(f"NG 段の名前が違います：{a.段}")
        return 1
    if a.作った and a.作った == a.役:
        print("NG 作った人と確かめた人が同じです（2人目の確かめにならない。別の役・別の人が確かめる）")
        return 1
    fp = stage_fp(a.case, a.段)
    if not fp:
        print(f"NG {a.段} にファイルがありません")
        return 1
    p = L.daicho(a.case, "確かめた.json")
    d = L.read_json(p)
    d[a.段] = {"確かめた人": a.役, "作った人": a.作った, "日時": L.now().isoformat(timespec="minutes"), "指紋": fp}
    L.write_json(p, d)
    print(f"確かめた {a.段}（{a.役}）{len(fp)} ファイル")
    return 0


def kakunin_problems(case):
    d = L.read_json(os.path.join(case, L.DAICHO, "確かめた.json"))
    out = []
    for st in L.STAGES:
        fp = stage_fp(case, st)
        if not fp:
            continue
        r = d.get(st)
        if not r:
            out.append(("NG", f"{st}：2人目の確かめがまだ（kakunin {st} --役 <確かめた人>）"))
        elif r.get("指紋") != fp:
            ch = sorted(set(fp.items()) ^ set(r.get("指紋", {}).items()))
            out.append(("NG", f"{st}：確かめたあとに変わった（{', '.join(sorted({c[0] for c in ch}))[:80]}）。もう一度確かめる"))
    return out


def cmd_kakunin_check(a):
    probs = kakunin_problems(a.case)
    for k, m in probs:
        print(f"{k} {m}")
    print(f"2人目の確かめ：NG {len(probs)}")
    return 1 if probs else 0


def cmd_tsukau(a):
    p = L.daicho(a.case, "作業中.json")
    d = L.read_json(p)
    if a.owari:
        if d.get("名前") == a.名前:
            os.remove(p)
        print("印を外した")
        return 0
    rc = 0
    if d and d.get("名前") != a.名前:
        try:
            ago = (L.now() - datetime.datetime.fromisoformat(d["時刻"])).total_seconds() / 3600
        except Exception:
            ago = 99
        if ago < 3:
            print(f"注意 {d.get('名前')} さんが {ago:.1f} 時間前からこの案件を触っています（{d.get('PC')}）。"
                  "同じファイルを同時に直すと上書きしあうので、声をかけてから進める")
            rc = 3
    L.write_json(p, {"名前": a.名前, "PC": socket.gethostname(), "時刻": L.now().isoformat(timespec="minutes")})
    if rc == 0:
        print(f"印を付けた（{a.名前}）")
    return rc


def cmd_tojiru(a):
    import anken_kiroku as K
    import saisaku_check as S
    probs = []
    base = os.path.join(a.case, L.DAICHO, "出した控え")
    if not (os.path.isdir(base) and os.listdir(base)):
        probs.append(("NG", "出した控えが無い（dashita）"))
    for kind in ("聞いたこと", "指摘"):
        rest = [r for r in K.rows(a.case, kind) if r.get("状態") != "済"]
        if rest:
            probs.append(("NG", f"{kind}で済んでいないものが {len(rest)} 件（anken_kiroku.py list {a.case} {kind}）"))
    probs += kakunin_problems(a.case)
    probs += [("NG", m) for m in S.problems(a.case)]
    probs += kijun_problems(a.case)
    for k, m in probs:
        print(f"{k} {m}")
    ng = [p for p in probs if p[0] == "NG"]
    if not ng:
        L.write_json(L.daicho(a.case, "閉じた.json"), {"日時": L.now().isoformat(timespec="minutes")})
        print("閉じる前の点検：OK（閉じた印を付けた。期限の一覧から外れる）")
        return 0
    print(f"閉じる前の点検：NG {len(ng)}")
    return 1


def main(argv=None):
    ap = argparse.ArgumentParser()
    sp = ap.add_subparsers(dest="cmd", required=True)
    s = sp.add_parser("shiryou"); s.add_argument("case"); s.add_argument("--元資料", default="")
    s = sp.add_parser("kihon"); s.add_argument("case"); s.add_argument("--set", nargs="*"); s.add_argument("--show", action="store_true")
    s = sp.add_parser("kigen"); s.add_argument("case"); s.add_argument("--提出", default=""); s.add_argument("--着工", default=""); s.add_argument("--その他", nargs="*")
    s = sp.add_parser("kigen-list"); s.add_argument("case")
    s = sp.add_parser("kijun"); s.add_argument("case"); s.add_argument("--告示", default=""); s.add_argument("--プログラム", default="")
    s.add_argument("--計算日", default=""); s.add_argument("--check", action="store_true")
    s = sp.add_parser("dashita"); s.add_argument("case"); s.add_argument("--先", default=""); s.add_argument("--メモ", default="")
    s = sp.add_parser("kakunin"); s.add_argument("case"); s.add_argument("段"); s.add_argument("--役", required=True); s.add_argument("--作った", default="")
    s = sp.add_parser("kakunin-check"); s.add_argument("case")
    s = sp.add_parser("tsukau"); s.add_argument("case"); s.add_argument("名前"); s.add_argument("--owari", action="store_true")
    s = sp.add_parser("tojiru"); s.add_argument("case")
    a = ap.parse_args(argv)
    a.case = os.path.abspath(a.case)
    if not os.path.isdir(a.case):
        print(f"NG フォルダがありません：{a.case}")
        return 1
    return {"shiryou": cmd_shiryou, "kihon": cmd_kihon, "kigen": cmd_kigen, "kigen-list": cmd_kigen_list,
            "kijun": cmd_kijun, "dashita": cmd_dashita, "kakunin": cmd_kakunin, "kakunin-check": cmd_kakunin_check,
            "tsukau": cmd_tsukau, "tojiru": cmd_tojiru}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
