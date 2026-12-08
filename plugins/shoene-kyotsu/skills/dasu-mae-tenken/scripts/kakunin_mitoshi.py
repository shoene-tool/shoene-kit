# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""相談役の確認の記録で、× の行に「見直し: <ファイル名> <頁>」が無いものを見つける。

相談役が図面・表を読み違えて誤った指摘を出し、あとで取り下げることを防ぐため、× を付ける行には、
もう一度見たファイルと頁を「見直し: 平面図.pdf 3頁」の形で書く（見直してから × にする）。

使い方:
  python -I kakunin_mitoshi.py <確認の記録.md> ...      見つけたら NG を出して終了コード 1
  python -I kakunin_mitoshi.py --案件 <案件フォルダ>      案件の .data の下の「確認」の入った .md を全部見る
見るのは表の行（「|」で始まる）で、セルのどれかがちょうど「×」のものだけ。
"""
import glob
import os
import re
import sys

MARK = re.compile(r"見直し\s*[:：]\s*\S+\.\w+\s*\S*頁|見直し\s*[:：]\s*\S+")


def check_file(path):
    out = []
    try:
        lines = open(path, encoding="utf-8").read().splitlines()
    except (OSError, UnicodeDecodeError):
        return ["読めない"]
    for i, ln in enumerate(lines, 1):
        s = ln.strip()
        if not s.startswith("|"):
            continue
        cells = [c.strip() for c in s.strip("|").split("|")]
        if "×" not in cells:
            continue
        if not MARK.search(s):
            out.append("%d行：× の行に「見直し: <ファイル名> <頁>」が無い（%s）" % (i, s[:60]))
    return out


def main(argv=None):
    a = list(sys.argv[1:] if argv is None else argv)
    if not a:
        print(__doc__)
        return 2
    if a[0] == "--案件":
        if len(a) < 2 or not os.path.isdir(a[1]):
            print("NG 案件フォルダが見つからない")
            return 2
        files = [p for p in glob.glob(os.path.join(a[1], ".data", "**", "*.md"), recursive=True) if "確認" in os.path.basename(p)]
    else:
        files = a
    bad = 0
    for p in files:
        prs = check_file(p)
        if prs:
            bad += 1
            print("NG " + os.path.basename(p))
            for pr in prs:
                print("   " + pr)
    print("点検 %d 件・直すもの %d 件" % (len(files), bad))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
