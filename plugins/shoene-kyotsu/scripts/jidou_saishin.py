# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""人が見る MD をいつも最新にする（会話の返事が終わるたび＝Stop フック、と Write・Edit のあと＝PostToolUse フック）。

--hook（Stop）：作業フォルダの中の会話なら、次を順に行う。失敗しても会話は止めない・何も出さない。
  1. 🕒 をそろえる：人が見る MD の先頭60行の「🕒 最終更新：M/D HH:MM」を、ファイルが書き換わった時刻にそろえる
     （道具で書いて時刻を直し忘れたものも拾う。1分以上ずれているときだけ）。
  2. 案件ごとの見る用（.data/今の状況.md）を作り直す（中身が変わったときだけ書く）。
  3. 案件の今（省エネ設定/案件の今.md）と 稼働の今（省エネ設定/稼働の今.md）を作り直す（🕒 の行を除いて変わったときだけ書く）。
--bump（PostToolUse・Write|Edit）：書いた .md の先頭60行の「🕒 最終更新：」を今の時刻にする（作業フォルダの中だけ）。
見る場所：作業フォルダの 省エネ設定/・担当/<名前>/.data/今_*.md・担当/<名前>/案件/<案件>/申し送り.md と .data/今の状況.md だけ。
"""
import contextlib
import datetime
import glob
import io
import json
import os
import re
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
STAMP = re.compile(r"^🕒 最終更新：(\d{1,2})/(\d{1,2}) (\d{1,2}):(\d{2})\s*$")
HEAD = 60


def find_work(d):
    d = os.path.abspath(d)
    if os.path.isfile(d):
        d = os.path.dirname(d)
    while True:
        if os.path.isdir(os.path.join(d, "省エネ設定")):
            return d
        up = os.path.dirname(d)
        if up == d:
            return None
        d = up


def stamp_of(t):
    return "🕒 最終更新：%d/%d %s" % (t.month, t.day, t.strftime("%H:%M"))


def set_stamp(path, when, only_if_off=False):
    """先頭60行の最初の 🕒 の行を when にする。only_if_off のときは1分以上ずれているときだけ。"""
    try:
        with open(path, encoding="utf-8", newline="") as f:
            text = f.read()
    except (OSError, UnicodeDecodeError):
        return False
    lines = text.split("\n")
    for i, ln in enumerate(lines[:HEAD]):
        if not ln.startswith("🕒 最終更新："):
            continue
        new = stamp_of(when)
        if ln.rstrip("\r") == new:
            return False
        if only_if_off:
            m = STAMP.match(ln.rstrip("\r"))
            if m:
                try:
                    st = datetime.datetime(when.year, int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4)))
                    if abs((when - st).total_seconds()) < 60:
                        return False
                except ValueError:
                    pass
        lines[i] = new + ("\r" if ln.endswith("\r") else "")
        try:
            with open(path, "w", encoding="utf-8", newline="") as f:
                f.write("\n".join(lines))
        except OSError:
            return False
        return True
    return False


def human_mds(work):
    pats = [os.path.join(work, "省エネ設定", "*.md"),
            os.path.join(work, "担当", "*", ".data", "今_*.md"),
            os.path.join(work, "担当", "*", "案件", "*", "申し送り.md"),
            os.path.join(work, "担当", "*", "案件", "*", ".data", "今の状況.md")]
    out = []
    for p in pats:
        out += glob.glob(p)
    return out


def fix_stamps(work):
    n = 0
    for p in human_mds(work):
        try:
            mt = datetime.datetime.fromtimestamp(os.path.getmtime(p))
        except OSError:
            continue
        if set_stamp(p, mt, only_if_off=True):
            n += 1
    return n


def refresh(work):
    import case_folder as cf
    import anken_ima
    import kadou_ima
    fix_stamps(work)
    with contextlib.redirect_stdout(io.StringIO()):
        for note in glob.glob(os.path.join(work, "担当", "*", "案件", "*", cf.NOTE)):
            try:
                cf.cmd_view(os.path.dirname(note))
            except (Exception, SystemExit):
                pass
    anken_ima.write(work, anken_ima.build(work))
    kadou_ima.write(work, kadou_ima.build(work))


def main(argv):
    try:
        raw = sys.stdin.read() if ("--hook" in argv or "--bump" in argv) else ""
        try:
            d = json.loads(raw or "{}")
        except ValueError:
            d = {}
        if "--bump" in argv:
            path = ((d.get("tool_input") or {}).get("file_path") or "")
            if path.lower().endswith(".md") and os.path.isfile(path) and find_work(path):
                set_stamp(path, datetime.datetime.now())
            return 0
        if "--hook" in argv:
            work = find_work(d.get("cwd") or os.getcwd())
            if work:
                refresh(work)
            return 0
        if argv:
            work = find_work(argv[0])
            if not work:
                print("作業フォルダが見つかりません：" + argv[0])
                return 2
            refresh(work)
            print("作り直した：" + work)
            return 0
        print(__doc__)
        return 2
    except Exception:
        return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
