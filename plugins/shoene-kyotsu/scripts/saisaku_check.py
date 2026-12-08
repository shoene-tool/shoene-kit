# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""作り直しの点検（読むだけ）：新しい資料が来たあと・前の段を直したあとに、あとの段を作り直したか。

使い方:
  python -I saisaku_check.py <案件フォルダ>
  python -I saisaku_check.py <案件フォルダ> --要らない <段> --理由 "<なぜ作り直さなくてよいか>"
        新しい資料が来ても、その段は変わらないと確かめたとき（例：設備の資料だけが来て、拾い図は変わらない）。
        理由は台帳に残り、そのあとまた新しい資料が来たら、もう一度止まる

見るもの（NG は止める）:
  - 届いた資料（元資料）のいちばん新しいファイルより古い段（新しい資料で作り直していない）
  - 段の順：05_拾い図 → 03_計算書 → 04_イチエネ計算書 → 01_書類、02_設計図書・06_仕様書 → 01_書類。
    前の段のほうが新しければ、あとの段は古い（直したことが響いていない）
  - とくに 03_外皮計算書 が 04_イチエネ計算書 より新しいとき：外皮が変わったので一次エネを計算し直す
"""
import argparse
import datetime
import os
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hinshitsu_lib as L  # noqa: E402

CALC3 = ("03_外皮計算書", "03_モデル建物法計算書", "03_標準入力法計算書")
EDGES = [("05_拾い図", c) for c in CALC3] + [("03_外皮計算書", "04_イチエネ計算書")] + \
        [(c, "01_書類") for c in CALC3 + ("04_イチエネ計算書", "02_設計図書", "06_仕様書")]
SKIP_FILE = "作り直し不要.json"


def t(ts):
    return datetime.datetime.fromtimestamp(ts).strftime("%m/%d %H:%M")


def newest_source(case):
    src = L.src_dir(case)
    best, name = 0.0, ""
    if src:
        for dp, dn, fn in os.walk(src):
            dn[:] = [d for d in dn if not d.startswith(".")]
            for f in fn:
                if f.startswith("~$") or f.startswith("."):
                    continue
                full = os.path.join(dp, f)
                m = os.path.getmtime(full)
                if os.name == "nt":   # 写して届いた資料は更新日時が古いままなので、その PC に来た日時（作成日時）も見る
                    m = max(m, os.path.getctime(full))
                if m > best:
                    best, name = m, f
    return best, name


def problems(case):
    out = []
    times = {st: L.newest(L.stage_files(case, st)) for st in L.STAGES}
    skip = L.read_json(os.path.join(case, L.DAICHO, SKIP_FILE))
    src_t, src_name = newest_source(case)
    if src_t:
        for st, ts in times.items():
            if ts and ts < src_t:
                sk = skip.get(st, {})
                if sk.get("資料の時刻", 0) >= src_t:
                    continue
                out.append(f"{st}（{t(ts)}）が、あとから届いた資料「{src_name}」（{t(src_t)}）より古い。"
                           f"新しい資料で作り直すか、変わらないと確かめたら --要らない {st} --理由 で残す")
    for up, down in EDGES:
        if times.get(up) and times.get(down) and times[up] > times[down] + 60:
            if (up, down) == ("03_外皮計算書", "04_イチエネ計算書"):
                out.append(f"外皮が変わった（03_外皮計算書 {t(times[up])}）のに、一次エネ（04 {t(times[down])}）を計算し直していない。"
                           "外皮の結果（UA・ηAC・部位の面積）を入れ直して一次エネを計算し直す")
            else:
                out.append(f"{up}（{t(times[up])}）を直したあと、{down}（{t(times[down])}）を作り直していない")
    return out


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("case")
    ap.add_argument("--要らない", dest="skip", default="")
    ap.add_argument("--理由", dest="why", default="")
    a = ap.parse_args(argv)
    case = os.path.abspath(a.case)
    if a.skip:
        if a.skip not in L.STAGES or not a.why:
            print("NG --要らない には段の名前、--理由 には理由を書く")
            return 1
        p = L.daicho(case, SKIP_FILE)
        d = L.read_json(p)
        d[a.skip] = {"理由": a.why, "資料の時刻": newest_source(case)[0], "日時": L.now().isoformat(timespec="minutes")}
        L.write_json(p, d)
        print(f"{a.skip} は作り直さない（理由：{a.why}）")
        return 0
    probs = problems(case)
    for m in probs:
        print("NG " + m)
    print(f"作り直しの点検：NG {len(probs)}")
    return 1 if probs else 0


if __name__ == "__main__":
    sys.exit(main())
