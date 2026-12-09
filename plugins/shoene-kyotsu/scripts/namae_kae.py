# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""役割の名前（社員一覧の名前）を、あとから変える。

使い方:
  python -I namae_kae.py <作業フォルダ> <今の名前> <新しい名前> [--見るだけ]

変えるもの（消すものは無い）:
  1. 省エネ設定/社員一覧.md のその行の名前（英字ID はそのまま。役割のファイル名も変わらない）
  2. 役割の記録のフォルダ .system/役割/<今の名前> → .system/役割/<新しい名前>（前の形 担当/<名前>/.data なら新しい場所へ）
     記録の中の「<今の名前>用」「<今の名前>さん」も新しい名前に（会話.md・今_*.md・会話の始め.md・README.md）
  3. 全部の案件の 人間⇔AI申し送り.md の担当の欄が <今の名前> のものを <新しい名前> に
  4. 役割（作業役・相談役）を作り直す（make_roles.py。Claude Code を開き直すと新しい名前で読み込まれる）
役割ごとの会話の題名（例「省エネ作業役（<今の名前>用）」）は、アプリの会話の一覧で名前を変える（会話はそのまま使える）。
"""
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import basho  # noqa: E402

LIST = os.path.join("省エネ設定", "社員一覧.md")
TEXT_EXT = (".md", ".txt", ".json")


def check(work, old, new):
    """変えられないわけ（空なら変えてよい）"""
    p = os.path.join(work, LIST)
    if not os.path.exists(p):
        return "社員一覧が無い（初回設定をした作業フォルダか確かめる）"
    names = []
    for ln in open(p, encoding="utf-8"):
        m = re.match(r"\|([^|]*)\|", ln)
        if m:
            names.append(m.group(1).strip())
    if old not in names:
        return f"社員一覧に「{old}」が無い"
    if not new or basho.BAD.search(new) or new.startswith(".") or "ここに" in new or new in ("名前", basho.OLD):
        return f"新しい名前「{new}」は使えない（使えない字：\\ / : * ? \" < > |）"
    if new in names or os.path.exists(os.path.join(work, basho.ROLES, new)):
        return f"「{new}」はもう使っている名前"
    return ""


def plan(work, old, new):
    out = [f"社員一覧：{old} → {new}"]
    src = basho.role_dir(work, old)
    if os.path.isdir(src):
        out.append(f"記録：{os.path.relpath(src, work)} → {os.path.relpath(os.path.join(work, basho.ROLES, new), work)}")
    for c in basho.cases(work):
        if basho.owner(c) == old:
            out.append(f"案件の担当：{os.path.basename(c)}")
    return out


def replace_in(path, old, new):
    try:
        s = open(path, encoding="utf-8").read()
    except (OSError, UnicodeDecodeError):
        return
    s2 = s.replace(f"（{old}用）", f"（{new}用）").replace(f"{old}用", f"{new}用").replace(f"{old}さん", f"{new}さん")
    if s2 != s:
        open(path, "w", encoding="utf-8", newline="\n").write(s2)


def do(work, old, new, roles=True):
    msgs = []
    p = os.path.join(work, LIST)
    s = open(p, encoding="utf-8").read()
    s = re.sub(r"(?m)^\|\s*" + re.escape(old) + r"\s*\|", f"| {new} |", s, count=1)
    open(p, "w", encoding="utf-8", newline="\n").write(s)
    msgs.append(f"社員一覧の名前を変えた：{old} → {new}")
    src = basho.role_dir(work, old)
    dst = os.path.join(work, basho.ROLES, new)
    if os.path.isdir(src):
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        os.replace(src, dst)
        for root, _ds, fs in os.walk(dst):
            for f in fs:
                if f.lower().endswith(TEXT_EXT):
                    replace_in(os.path.join(root, f), old, new)
        msgs.append(f"記録のフォルダを移した：{os.path.relpath(dst, work)}")
        old_top = os.path.join(work, basho.OLD, old)
        if os.path.isdir(old_top) and not os.listdir(old_top):
            os.rmdir(old_top)
    n = 0
    for c in basho.cases(work):
        if basho.owner(c) != old:
            continue
        q = os.path.join(c, basho.NOTE)
        if os.path.exists(q):
            t = open(q, encoding="utf-8").read()
            t2 = re.sub(r"(?m)^(\|\s*担当\s*\|)\s*" + re.escape(old) + r"\s*\|", lambda m: f"{m.group(1)} {new} |", t, count=1)
            if t2 != t:
                open(q, "w", encoding="utf-8", newline="\n").write(t2)
                n += 1
    msgs.append(f"案件の担当の欄を変えた：{n} 件")
    if roles:
        msgs.append(remake(work))
    return msgs


def remake(work):
    plug = os.path.dirname(HERE)
    head = os.path.basename(plug).split("-")[0]
    mk = os.path.join(plug, "skills", head + "-setup", "scripts", "make_roles.py")
    tp = os.path.join(plug, "skills", head + "-setup", "templates")
    r = subprocess.run([sys.executable, "-I", mk, work, tp, os.path.join(HERE, "license_check.py")],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        return "役割の作り直しで止まった：" + (r.stdout + r.stderr).strip()[-300:]
    return "役割を作り直した（Claude Code を開き直すと新しい名前で読み込まれる。役割ごとの会話の題名は、アプリの会話の一覧で変える）"


def main(argv):
    if len(argv) < 3:
        sys.exit(__doc__)
    work, old, new = os.path.abspath(argv[0]), argv[1].strip(), argv[2].strip()
    why = check(work, old, new)
    if why:
        sys.exit("NG " + why)
    if "--見るだけ" in argv:
        for m in plan(work, old, new):
            print(m)
        return 0
    for m in do(work, old, new):
        print(m)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
