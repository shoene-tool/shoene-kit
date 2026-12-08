# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""出す前のそろいの点検（読むだけ）：書類どうしの値・提出物のそろい・ファイル名。

使い方:
  python -I soroi_check.py <案件フォルダ> [--種類 住宅|非住宅|複合]

1. 書類どうしの値（台帳の基本情報 anken_daicho.py kihon の値が、01〜04 の最新のファイルに出てくるか）
   NG   見出し（延べ面積・所在地 など）はあるのに、台帳の値が出てこない（違う値を書いている疑い）
   注意 見出しも値も無い（その書類に書かない項目なら気にしない）
2. 提出物のそろい（決まった書類が段のフォルダにあるか）
   既定の一覧に、作業フォルダの 省エネ設定/提出物の一覧.txt（1行に「段|名前の手がかり|必須か任意か」）を足せる。
   審査機関ごとに要る書類が違うときは、その機関の一覧をここに書く
3. ファイル名（使えない文字・長すぎるパス・「コピー」「(1)」・同じ書類の版が2つ以上直下にある）
"""
import argparse
import os
import re
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", "scripts")))
import hinshitsu_lib as L  # noqa: E402

LABELS = {"物件名": r"物件名|建築物の名称", "所在地": r"所在地|敷地の地名地番|地名地番|建設地",
          "延べ面積": r"延べ面積|延床面積|延べ床面積", "地域の区分": r"地域の区分|地域区分", "構造": r"構造種別|主要構造"}
BASE_LIST = {
    "住宅": [("01_書類", "計画書", "必須"), ("01_書類", "設計内容説明書", "必須"), ("01_書類", "委任状", "任意"),
           ("02_設計図書", "", "必須"), ("03_外皮計算書", "", "必須"), ("04_イチエネ計算書", "", "必須"), ("06_仕様書", "", "任意")],
    "非住宅": [("01_書類", "計画書", "必須"), ("01_書類", "設計内容説明書", "必須"), ("01_書類", "委任状", "任意"),
            ("02_設計図書", "", "必須"), ("03_*", "", "必須"), ("06_仕様書", "", "任意")],
}
BAD_CHARS = re.compile(r'[\\/:*?"<>|]')
COPY = re.compile(r"コピー|のコピー| - Copy|\(\d\)|（\d）|最終|最新|final|FINAL", re.I)


def variants(v):
    v = str(v).strip()
    out = {v, v.replace(" ", ""), v.replace("　", "")}
    if re.fullmatch(r"\d+(\.\d+)?", v):
        f = float(v)
        out |= {f"{f:.2f}", f"{f:.1f}", f"{f:g}", f"{f:,.2f}"}
    return {x for x in out if x}


def guess_kind(case):
    if os.path.isdir(L.stage_dir(case, "03_外皮計算書")) and (os.path.isdir(L.stage_dir(case, "03_モデル建物法計算書")) or os.path.isdir(L.stage_dir(case, "03_標準入力法計算書"))):
        return "複合"
    return "住宅" if os.path.isdir(L.stage_dir(case, "03_外皮計算書")) else "非住宅"


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("case")
    ap.add_argument("--種類", dest="kind", default="")
    a = ap.parse_args(argv)
    case = os.path.abspath(a.case)
    ng, warn = [], []
    # 1. 値
    kihon = L.read_json(os.path.join(case, L.DAICHO, "基本情報.json"))
    keys = [k for k in LABELS if kihon.get(k)]
    if not keys:
        warn.append("台帳に基本情報がありません（anken_daicho.py kihon --set 物件名=... で書くと、書類どうしを照らせる）")
    for st in ("01_書類", "03_外皮計算書", "03_モデル建物法計算書", "03_標準入力法計算書", "04_イチエネ計算書"):
        for f in L.stage_files(case, st):
            if os.path.splitext(f)[1].lower() not in L.READ_EXT:
                continue
            try:
                t = L.read_text(f)
            except Exception as e:
                warn.append(f"{st}/{os.path.basename(f)}：読めない（{e}）")
                continue
            flat = t.replace(" ", "").replace("　", "")
            for k in keys:
                found = any(x.replace(" ", "") in flat for x in variants(kihon[k]))
                if k == "地域の区分" and not found:
                    found = bool(re.search(str(kihon[k]).strip() + r"\s*地域", t))
                if found:
                    continue
                if re.search(LABELS[k], t):
                    ng.append(f"{st}/{os.path.basename(f)}：「{k}」の見出しはあるのに、台帳の値「{kihon[k]}」が出てこない（違う値の疑い）")
    # 2. 提出物
    kind = a.kind or guess_kind(case)
    lst = []
    for k in (("住宅", "非住宅") if kind == "複合" else (kind,)):
        lst += BASE_LIST[k]
    work = L.work_of(case)
    extra = os.path.join(work, "省エネ設定", "提出物の一覧.txt") if work else ""
    if extra and os.path.exists(extra):
        for line in open(extra, encoding="utf-8"):
            p = [x.strip() for x in line.split("|")]
            if len(p) >= 3 and not line.startswith("#"):
                lst.append((p[0], p[1], p[2]))
    for st, hint, need in lst:
        sts = [s for s in L.STAGES if s.startswith(st[:3])] if st.endswith("*") else [st]
        files = [f for s in sts for f in L.stage_files(case, s)]
        hit = [f for f in files if hint in os.path.basename(f)] if hint else files
        if not hit:
            msg = f"提出物：{st} に「{hint or '何か'}」がありません"
            (ng if need == "必須" else warn).append(msg + ("" if need == "必須" else "（任意）"))
    # 3. ファイル名
    for st in L.STAGES:
        files = L.stage_files(case, st)
        bases = {}
        for f in files:
            n = os.path.basename(f)
            if BAD_CHARS.search(n) or n != n.strip():
                ng.append(f"ファイル名：{st}/{n} に使えない文字か前後の空白")
            if len(f) > 240:
                warn.append(f"ファイル名：{st}/{n} のパスが長い（{len(f)} 字。260 字を超えると開けない PC がある）")
            if COPY.search(n):
                warn.append(f"ファイル名：{st}/{n}（「コピー」「(1)」「最新」などは、どれが正しい版かわからなくなる）")
            b = re.sub(r"[_\-\s]?(?:\d{6,8}|改\d+|rev\d+|v\d+|R\d+|\(\d\))", "", os.path.splitext(n)[0], flags=re.I)
            bases.setdefault((b, os.path.splitext(n)[1].lower()), []).append(n)
        for (b, _), ns in bases.items():
            if len(ns) > 1:
                warn.append(f"ファイル名：{st} の直下に同じ書類の版が {len(ns)} つ（{', '.join(ns[:3])}）。前の版は old/ へ")
    for x in ng:
        print("NG " + x)
    for x in warn:
        print("注意 " + x)
    print(f"そろいの点検（{kind}）：NG {len(ng)}・注意 {len(warn)}")
    return 1 if ng else 0


if __name__ == "__main__":
    sys.exit(main())
