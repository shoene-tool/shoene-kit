# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""今日やることの一覧（全部の案件から、期限の近い順）。読むだけ（結果の MD だけ書く）。

使い方:
  python -I kyou_yarukoto.py <作業フォルダ> [--名前 <担当の名前>]
        省エネ設定/今日やること.md（--名前 のときは .system/役割/<名前>/今日やること.md）に書く。手で書かない

並べるもの：
  1. 期限が14日以内の案件（⛔ 過ぎた・🟥 7日以内・🟡 14日以内）
  2. 済んでいない審査機関の指摘（案件ごとの件数）
  3. 仕事の山の取れる行（急ぎの高い順）
  4. 答えを待っている「聞いたこと」と、7日以上の待ち（催促の下書きは ashiri_shiryou.py --催促 7）
"""
import argparse
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hinshitsu_lib as L  # noqa: E402
import anken_daicho as D  # noqa: E402
import anken_kiroku as K  # noqa: E402

RANK = {"高": 0, "中": 1, "低": 2}


def mine(path, name):
    """その役割（name）が受け持つ案件の中のものか（name が空なら全部）。"""
    if not name:
        return True
    import basho
    d = os.path.abspath(path)
    while d and not basho.is_case(d):
        up = os.path.dirname(d)
        if up == d:
            return False
        d = up
    return basho.owner(d) == name


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("work")
    ap.add_argument("--名前", dest="name", default="")
    a = ap.parse_args(argv)
    work = os.path.abspath(a.work)
    if not os.path.isdir(os.path.join(work, "省エネ設定")):
        print("NG 作業フォルダ（初回設定をしたフォルダ）を渡す")
        return 2
    lines = ["# ☀️ 今日やること" + (f"（{a.name}）" if a.name else ""), f"🕒 最終更新：{L.now().strftime('%Y-%m-%d %H:%M')}", ""]
    kg = [r for r in D.kigen_rows(work) if r[0] <= 14 and mine(r[4], a.name)]
    lines += ["## 📅 期限が近い案件", "", "| 印 | あと | 案件 | 何の期限 | 日付 |", "|---|---|---|---|---|"]
    lines += [f"| {D.mark(d)} | {d} 日 | {n} | {k} | {v} |" for d, n, k, v, _ in kg] or ["| 🟢 | — | なし | | |"]
    sh, ki = [], []
    for c in L.cases_of(work):
        if not mine(c, a.name) or L.read_json(os.path.join(c, L.DAICHO, "閉じた.json")):
            continue
        n1 = [r for r in K.rows(c, "指摘") if r.get("状態") != "済"]
        if n1:
            sh.append(f"| {os.path.basename(c)} | {len(n1)} | {n1[0].get('内容', '')[:40]} |")
        n2 = [r for r in K.rows(c, "聞いたこと") if r.get("状態") != "済"]
        if n2:
            old = min(r.get("日", "") for r in n2)
            ki.append(f"| {os.path.basename(c)} | {len(n2)} | {old} |")
    lines += ["", "## 🔁 済んでいない指摘", "", "| 案件 | 件数 | 例 |", "|---|---|---|"] + (sh or ["| なし | 0 | |"])
    rows = []
    import basho
    for n, dd in basho.roles(work):
        if a.name and n != a.name:
            continue
        p = os.path.join(dd, "仕事の山.md")
        if os.path.exists(p):
            for ln in open(p, encoding="utf-8"):
                if ln.startswith("- [ ] "):
                    b = ln[6:].strip()
                    rows.append((RANK.get(b[:1], 1), n, b))
    rows.sort()
    lines += ["", "## 📋 仕事の山の取れる行", "", "| 急ぎ | 役割 | 何を |", "|---|---|---|"]
    lines += [f"| {b[:1]} | {n} | {b[2:].strip()[:60]} |" for _, n, b in rows[:15]] or ["| — | — | なし |"]
    lines += ["", "## ⏳ 答えを待っている聞いたこと", "", "| 案件 | 件数 | いちばん古い日 |", "|---|---|---|"] + (ki or ["| なし | 0 | |"])
    out = os.path.join(basho.role_dir(work, a.name), "今日やること.md") if a.name else os.path.join(work, "省エネ設定", "今日やること.md")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    open(out, "w", encoding="utf-8", newline="\n").write("\n".join(lines) + "\n")
    print(f"期限 {len(kg)}・指摘 {len(sh)} 案件・山 {len(rows)} 行・聞いたこと {len(ki)} 案件 → {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
