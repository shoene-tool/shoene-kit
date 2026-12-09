# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""会話に送るものの止め（PreToolUse：横に開く show_pane・ファイルを送る SendUserFile の前）。

会話に出してよいのは、お客様が見るために決めた固定用のメモと、成果物だけ。
  固定用のメモ：省エネ設定/稼働の今.md・省エネ設定/案件の今.md・<案件>/.data/今の状況.md・.system/役割/<名前>/今_作業役.md・今_相談役.md
  成果物：案件フォルダの【AI出力】・納品の中のファイル（PDF・Excel など）
止めるもの（作業フォルダの中だけ）：
  - 上の固定用のメモ以外の MD（会話.md・人間⇔AI申し送り.md・役割の記録・設定・学びメモ・記録の蓄積 など。【AI出力】・納品の中の MD は通す）
  - 隠しフォルダ（.system・.data・.保護・.claude）の中のもの（上の固定用のメモは通す）
お客様が「〇〇を見たい」と言ったら、管理用の MD を出さずに、固定用のメモの中身を直して（欄を足すなど）そこに出す。
終了コード 2 で止める（理由は標準エラー）。作業フォルダの外のもの（画像の確かめ用など）は見ない。失敗しても止めない。
"""
import json
import os
import re
import sys

sys.dont_write_bytecode = True
TOOLS = ("SendUserFile", "mcp__ccd_view__show_pane")
HIDDEN = (".system", ".data", ".保護", ".claude")
OUTS = ("【AI出力】", "納品")


def find_work(d):
    d = os.path.abspath(d)
    while True:
        if os.path.isdir(os.path.join(d, "省エネ設定")):
            return d
        up = os.path.dirname(d)
        if up == d:
            return None
        d = up


def fixed(rel):
    """固定用のメモか（作業フォルダからの相対パス・/ 区切り）。"""
    return (rel in ("省エネ設定/稼働の今.md", "省エネ設定/案件の今.md")
            or re.fullmatch(r"[^/]+/\.data/今の状況\.md", rel) is not None
            or re.fullmatch(r"\.system/役割/[^/]+/今_(作業役|相談役)\.md", rel) is not None)


def why_stop(path, work):
    """止めるわけ（空なら通す）。"""
    p = os.path.abspath(path)
    if not work or os.path.commonpath([p.lower(), work.lower()]) != work.lower():
        return ""
    rel = os.path.relpath(p, work).replace(os.sep, "/")
    if fixed(rel):
        return ""
    parts = rel.split("/")
    if any(x in HIDDEN for x in parts[:-1]):
        return "管理用のフォルダの中のもの"
    if p.lower().endswith(".md") and not any(any(x.startswith(o) for o in OUTS) for x in parts[:-1]):
        return "管理用の MD（固定用のメモではない）"
    return ""


def paths_in(v):
    if isinstance(v, str):
        if re.search(r"[\\/]", v) or v.lower().endswith(".md"):
            yield v
    elif isinstance(v, dict):
        for x in v.values():
            yield from paths_in(x)
    elif isinstance(v, list):
        for x in v:
            yield from paths_in(x)


def check(data):
    if data.get("tool_name") not in TOOLS:
        return ""
    cwd = data.get("cwd") or os.getcwd()
    work = find_work(cwd)
    if not work:
        return ""
    for v in paths_in(data.get("tool_input") or {}):
        q = v if os.path.isabs(v) else os.path.join(cwd, v)
        w = why_stop(q, work)
        if w:
            return (f"会話に出せないもの（{w}）です。会話に送る・横に開くのは、固定用のメモ（稼働の今・案件の今・今の状況・役割の今）と成果物だけ。"
                    "お客様が見たい情報は、管理用の MD を出さずに、固定用のメモの中身を直して（欄を足すなど）そこに出してください。")
    return ""


def main():
    try:
        data = json.loads(sys.stdin.read() or "{}")
        w = check(data)
    except Exception:
        return 0
    if w:
        sys.stderr.write(w + "\n")
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
