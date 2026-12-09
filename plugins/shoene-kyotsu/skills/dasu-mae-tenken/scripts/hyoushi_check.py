# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""出す PDF（計算書・根拠資料・拾い図など）の1枚目に、設計者の氏名と建築士の登録番号の表紙（または表紙の欄）があるかを見る。
審査機関は、どの図書にも設計者と建築士番号が分かる表紙を求める。表紙の無い PDF を出すと質疑になる。

使い方:
  python -I hyoushi_check.py <PDF か 案件フォルダ> [...] [--all]
  - PDF を渡すと、その PDF を見る。
  - 案件フォルダ（中に【AI出力】で始まるフォルダがある）を渡すと、【AI出力】のフォルダの直下の「出す PDF」だけを見る。
    【AI出力】でないフォルダ（元データなど）と、【AI出力】の中の下のフォルダ（一式の部品を入れたフォルダ・old）は見ない。
  - それ以外のフォルダ（更新中の PDF を置いたフォルダなど）を渡すと、そのフォルダの直下の「出す PDF」だけを見る。
  - 「出す PDF」：名前に「一式」がある PDF と、名前が出す順の番号（01_・01-1_・06_ など）で始まる PDF。
    ただし番号で始まっても、名前に「仕様書」「カタログ」があるものは見ない（仕様書は一式の1枚目で見る）。
    審査機関の様式（「01-」で始まるもの・名前に「計画書」「委任状」「設計内容説明書」があるもの）も見ない（表紙を付ける図書でない）。
    一式の部品（住戸ごとの計算書・図面1枚ずつ・カタログなど）は、表紙が無くて当たり前なので見ない。
    全部の PDF を見るときは --all。
  - 1枚目に「建築士」と「第…号」（登録番号）が無ければ NG（終了コード 1）。
  - 登録番号が伏せ字（第＊＊＊号）なら「目で見る」と出す（番号の入れ忘れの仮の表紙かもしれない。NG には数えない）。
  - 1枚目の文字が読めない PDF（画像だけ）も「目で見る」。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import os
import re
import sys

import pymupdf as fitz

NUM = re.compile(r"第\s*[0-9０-９]+\s*号")
MASK = re.compile(r"第\s*[0-9０-９*＊]*[*＊][0-9０-９*＊]*\s*号")
YOUSHIKI = ("計画書", "委任状", "設計内容説明書")
DASU = re.compile(r"^(?:0[1-9]|[1-9][0-9])(?:-[0-9]+)?[_＿ 　]")


def dasu_pdf(name):
    """名前から「出す PDF」か：一式か、出す順の番号で始まる（仕様書・カタログは除く）。"""
    if "一式" in name:
        return True
    if name.startswith("01-") or any(w in name for w in YOUSHIKI):
        return False                         # 審査機関の様式（計画書・委任状・設計内容説明書）は表紙を付ける図書でない
    return bool(DASU.match(name)) and not any(w in name for w in ("仕様書", "カタログ"))


def direct(folder, every):
    """フォルダの直下の PDF（下のフォルダは一式の部品・old とみなして見ない）。"""
    return [os.path.join(folder, f) for f in sorted(os.listdir(folder))
            if f.lower().endswith(".pdf") and os.path.isfile(os.path.join(folder, f)) and (every or dasu_pdf(f))]


def pdfs(target, every=False):
    if os.path.isfile(target):
        return [target]
    ai = [os.path.join(target, x) for x in sorted(os.listdir(target))
          if x.startswith("【AI出力】") and os.path.isdir(os.path.join(target, x))]
    if ai:                                   # 案件フォルダ：【AI出力】の直下だけ
        return [f for a in ai for f in direct(a, every)]
    return direct(target, every)


def judge(path):
    """("OK"|"NG"|"目で見る", 理由)。"""
    with fitz.open(path) as d:
        if d.page_count == 0:
            return "NG", "頁が無い"
        t = d[0].get_text()
        for a in d[0].annots() or []:
            t += (a.info.get("content") or "")
    t = re.sub(r"\s+", "", t)
    if not t:
        return "目で見る", "1枚目に読める文字が無い（画像だけ）"
    if "建築士" in t and not NUM.search(t) and MASK.search(t):
        return "目で見る", "登録番号が伏せ字（番号の入れ忘れでないか）"
    miss = [w for w, ok in (("建築士", "建築士" in t), ("登録番号（第…号）", bool(NUM.search(t)))) if not ok]
    if miss:
        return "NG", "1枚目に%sが無い（設計者の氏名と建築士の登録番号の表紙を付ける）" % "・".join(miss)
    return "OK", ""


def main(args):
    every = "--all" in args
    args = [a for a in args if a != "--all"]
    if not args:
        sys.exit(__doc__)
    files = [f for a in args for f in pdfs(a, every)]
    if not files:
        sys.exit("見る PDF が無い（名前に「一式」か出す順の番号 01_ などがある PDF。全部見るときは --all）")
    ng = 0
    for f in files:
        kind, why = judge(f)
        print("%-4s %s%s" % (kind, f, "　" + why if why else ""))
        ng += kind == "NG"
    if ng:
        print("まとめ：表紙の無い PDF が %d 個（出す前に表紙を付ける）" % ng)
        return 1
    print("まとめ：%d 個とも1枚目に設計者と建築士の登録番号がある" % len(files))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
