# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""作業フォルダの中の場所を決める部品（1.7.16 から）。

  <作業フォルダ>/<案件>/                 案件フォルダは直下に並べる（担当者で分けない）
  <作業フォルダ>/.system/役割/<名前>/     役割（作業役・相談役）ごとの記録（今_作業役.md・会話.md・仕事の山.md など。隠しフォルダ）
  案件の受け持ち                          人間⇔AI申し送り.md の「| 担当 |」の欄に役割の名前を書く

前の形（担当/<名前>/案件/<案件>・担当/<名前>/.data/）も、移すまでは同じように読む（iten.py で移す）。
"""
import os
import re

SYSTEM = ".system"
ROLES = os.path.join(SYSTEM, "役割")
NOTE = "人間⇔AI申し送り.md"
OLD_NOTES = ("申し送り.md",)   # 前の名前（更新のあとの片付けで付け替える。それまでも案件と見なす）
OLD = "担当"
NOT_CASE = {"省エネ設定", OLD}
BAD = re.compile(r'[\\/:*?"<>|]')


def role_dir(work, name, make=False):
    """役割の記録の場所。新しい場所（.system/役割/<名前>）が無く、前の場所（担当/<名前>/.data）があればそちら。"""
    new = os.path.join(work, ROLES, name)
    old = os.path.join(work, OLD, name, ".data")
    if not os.path.isdir(new) and os.path.isdir(old):
        return old
    if make:
        os.makedirs(new, exist_ok=True)
    return new


def role_names(work):
    names = set()
    for base in (os.path.join(work, ROLES),):
        if os.path.isdir(base):
            names |= {n for n in os.listdir(base) if os.path.isdir(os.path.join(base, n))}
    old = os.path.join(work, OLD)
    if os.path.isdir(old):
        names |= {n for n in os.listdir(old) if os.path.isdir(os.path.join(old, n, ".data"))}
    return sorted(names)


def roles(work):
    """[(名前, 記録の場所)]"""
    return [(n, role_dir(work, n)) for n in role_names(work)]


def is_case(d):
    return os.path.isdir(d) and (any(os.path.exists(os.path.join(d, n)) for n in (NOTE,) + OLD_NOTES) or os.path.isdir(os.path.join(d, ".data")))


def old_cases(work):
    """前の形の案件フォルダ（担当/<名前>/案件/<案件>）。[(名前, 案件フォルダ)]"""
    out = []
    base = os.path.join(work, OLD)
    for n in (sorted(os.listdir(base)) if os.path.isdir(base) else []):
        d = os.path.join(base, n, "案件")
        if os.path.isdir(d):
            out += [(n, os.path.join(d, c)) for c in sorted(os.listdir(d)) if os.path.isdir(os.path.join(d, c))]
    return out


def cases(work):
    """作業フォルダの案件フォルダ（直下に並ぶもの＋前の形のもの）。直下は人間⇔AI申し送り.md か .data がある所だけ（お客様のほかのフォルダは案件と見ない）。"""
    out = []
    if os.path.isdir(work):
        for n in sorted(os.listdir(work)):
            d = os.path.join(work, n)
            if n.startswith(".") or n in NOT_CASE:
                continue
            if is_case(d):
                out.append(d)
    return out + [c for _n, c in old_cases(work)]


def owner(case):
    """案件の受け持ちの役割の名前（人間⇔AI申し送り.md の担当の欄。空なら、前の形のフォルダの名前）。"""
    try:
        for ln in open(os.path.join(case, NOTE), encoding="utf-8"):
            m = re.match(r"\|\s*担当\s*\|([^|]*)\|", ln)
            if m and m.group(1).strip():
                return m.group(1).strip()
    except OSError:
        pass
    parts = os.path.normpath(os.path.abspath(case)).split(os.sep)
    if len(parts) >= 4 and parts[-2] == "案件" and parts[-4] == OLD:
        return parts[-3]
    return ""


def cases_of(work, name=""):
    """その役割が受け持つ案件（name が空なら全部）。"""
    return [c for c in cases(work) if not name or owner(c) == name]


def notes(work):
    return [os.path.join(c, NOTE) for c in cases(work) if os.path.exists(os.path.join(c, NOTE))]


def free_name(work, name):
    """直下に置くときに重ならない名前（重なれば _2・_3）。"""
    n, i = name, 1
    while os.path.exists(os.path.join(work, n)):
        i += 1
        n = f"{name}_{i}"
    return n


def candidates(work, k=3):
    """役割の名前の候補（まだ使っていない Assistant_作業1 の形）。"""
    used = set(role_names(work))
    try:  # 社員一覧にもう書いた名前（役割をまだ作っていなくても）も避ける
        for ln in open(os.path.join(work, "省エネ設定", "社員一覧.md"), encoding="utf-8"):
            m = re.match(r"\|([^|]*)\|", ln)
            if m:
                used.add(m.group(1).strip())
    except OSError:
        pass
    out, i = [], 1
    while len(out) < k:
        n = f"Assistant_作業{i}"
        if n not in used:
            out.append(n)
        i += 1
    return out
