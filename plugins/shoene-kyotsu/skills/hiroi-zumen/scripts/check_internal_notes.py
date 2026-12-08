# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""審査機関・取引先へ出す PDF（拾い図など）に、事務所の中の連絡事項（注釈の文・頁の文字）が入っていないか確かめる（01 の【必須】53）。

使い方：
  python -I check_internal_notes.py <pdf> [<pdf> ...]
  当たりがあれば頁・文・当たった言葉を出して、終了コード 1。無ければ OK と出して 0。
  当たりが事務所の中の連絡事項でない（審査機関が読む説明として正しい）ときは、文を言い換える。
  どうしても要る言葉は --allow <言葉> で外せる（作業記録に理由を書く）。

頁の文字も見る（Excel の表を PDF にしたときの備考のメモなど）。
  設計図書・様式・計算書の文字に当たらないよう、頁の文字は言葉を絞る（PAGE_WORDS）。
  日付は括弧つき「（12/6）」「(2026-12-06)」だけ（S=1/10・天井高さの1/2 は当たらない）。
  AI は前後が英字・カタカナでないときだけ（製品名の一部には当たらない）。
  --no-text で頁の文字を見ないようにできる（作業記録に理由を書く）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import re
import sys

import pymupdf as fitz

# 社内の連絡事項に出る言葉（審査機関が読む説明には出ないもの）
WORDS = [
    "社長", "所長", "社内", "事務所内", "作業役", "相談役", "メール作成役", "AI", "Claude", "クロード",
    "要確認", "未確認", "確認中", "確認待ち", "返事待ち", "届いてから", "届いたら", "おそらく", "たぶん", "仮に",
    "TODO", "メモ", "の直し", "を直す", "直した値", "直しました", "外した", "差し替える", "あとで", "後で",
    "決まり", "判断で", "聞く", "聞いた", "設計者に",
    "確かめるまで", "決まるまで", "分かるまで", "わかるまで", "仮置き",
    "改善の案", "改善案", "直す点", "答え待ち",   # 直しの相談のメモ（「改善の案1 …（30→60）」が出す PDF に残った例から）
]
# 頁の文字で見る言葉（注釈より絞る。設計図書・様式・計算書に普通に出る言葉は入れない）
PAGE_WORDS = [
    "社長", "作業役", "相談役", "メール作成役", "Claude",
    "要確認", "未確認", "確認中", "確認待ち", "返事待ち", "届いてから", "届いたら", "おそらく", "たぶん",
    "TODO", "仮置き", "確かめるまで", "決まるまで", "分かるまで", "直した値", "直しました",
    "設計者に聞いて", "設計者の返事",   # 「設計者に確認を行い」は特記仕様に出るので入れない（メモは括弧つきの日付で当たる）
    "改善の案", "改善案", "直す点", "答え待ち",
]
# 役の「受付」：部屋の名前の「受付」（天井高の表・室名）と分けるため、役として使う形だけを当てる
UKETSUKE = re.compile(r"受付(?:の会話|から|へ|に聞|に知らせ|が聞|さん|役)")
# 頁の文字の AI：前がカタカナ・英字の製品名の一部は当てない（カタカナ＋数字の後ろ「〇〇フォーム50AI」も製品名）
PAGE_AI = re.compile(r"(?<![A-Za-zＡ-Ｚａ-ｚァ-ヶー0-9])(?<![ァ-ヶー][0-9])(?<![ァ-ヶー][0-9][0-9])(?<![ァ-ヶー][0-9][0-9][0-9])AI(?![A-Za-zＡ-Ｚａ-ｚ])")
# 直した経緯の形（「（30→60）」「(t30→t50)」）：かっこの中の 数字→数字 だけ（丸めの「0.041 → 0.05」・「→付録A」は当てない）
FIX_ARROW = re.compile(r"[（(][^）)]*?(?<![0-9A-Za-z.])t?[0-9]+(?:[.][0-9]+)?\s*→\s*t?[0-9]+[^）)]*[）)]")
PAGE_DATE = re.compile(r"[（(]\s*(?:20\d\d[-/.](?:1[0-2]|0?[1-9])[-/.](?:3[01]|[12]\d|0?[1-9])|(?:1[0-2]|[1-9])[/／](?:3[01]|[12]\d|[1-9]))\s*[)）]")
# 日付：2026-12-05 の形と、12/5 の形（式の割り算 1.7/2 や勾配 (6/10) は外す）
DATE = re.compile(r"(20\d\d-\d{1,2}-\d{1,2}(?![\d\-])|(?<![\d.(（*×+\-/])(?:1[0-2]|[1-9])/(?:3[01]|[12]\d|[1-9])(?![\d)）=*×㎡m./]))")


def check(path, allow, text_pages=True):
    words = [w for w in WORDS if w not in allow]
    pwords = [w for w in PAGE_WORDS if w not in allow]
    hits = []
    doc = fitz.open(path)
    for i, page in enumerate(doc):
        if text_pages:
            for line in page.get_text().splitlines():
                line = line.strip()
                if not line:
                    continue
                found = [w for w in pwords if w in line]
                if "AI" not in allow and PAGE_AI.search(line):
                    found.append("AI")
                if "→" not in allow and FIX_ARROW.search(line):
                    found.append("直した経緯 " + FIX_ARROW.search(line).group(0))
                if "日付" not in allow:
                    dm = PAGE_DATE.search(line)
                    if dm:
                        found.append("日付 " + dm.group(0))
                if found:
                    hits.append((i + 1, "頁の文字", line[:160], found))
        for a in page.annots() or []:
            text = (a.info.get("content") or "") + " " + (a.info.get("subject") or "")
            text = text.replace("\r", " ").replace("\n", " ").strip()
            if not text:
                continue
            # 「前後で」の「後で」はメモでない
            found = [w for w in words if w in text.replace("前後で", "前後")]
            if "受付" not in allow and UKETSUKE.search(text):
                found.append("受付")
            if "→" not in allow and FIX_ARROW.search(text):
                found.append("直した経緯 " + FIX_ARROW.search(text).group(0))
            if "日付" not in allow:
                for dm in DATE.finditer(text):
                    if "勾配" in text[max(0, dm.start() - 4):dm.start()]:
                        continue  # 勾配 6/10 は日付でない
                    if dm.group(0).endswith("/10") and (text.split(" ")[0] == dm.group(0) or "勾配" in text
                                                         or text[max(0, dm.start() - 1):dm.start()] == "「"):
                        continue  # 勾配の札「3/10」だけの箱・勾配の説明の中の「3/10」は日付でない（勾配の三角形の見本）
                    found.append("日付 " + dm.group(0))
                    break
            if found:
                hits.append((i + 1, a.type[1], text[:160], found))
    return hits


def targets(args):
    """PDF はそのまま。フォルダは、その中の【AI出力】*/ の PDF を全部（old の中は除く）。"""
    from pathlib import Path
    for a in args:
        if not Path(a).is_dir():
            yield a
            continue
        for d in sorted(Path(a).glob("【AI出力】*")):
            for f in sorted(d.rglob("*.pdf")):
                if "old" not in [x.lower() for x in f.relative_to(d).parts[:-1]]:
                    yield str(f)


def main():
    args = sys.argv[1:]
    allow = []
    text_pages = True
    if "--no-text" in args:
        args.remove("--no-text")
        text_pages = False
    while "--allow" in args:
        k = args.index("--allow")
        allow.append(args[k + 1])
        del args[k:k + 2]
    if not args:
        print(__doc__)
        return 2
    bad = 0
    for p in targets(args):
        try:
            hits = check(p, allow, text_pages)
        except Exception as e:
            bad += 1
            print("NG", p, "開けない（%s）" % str(e)[:40])
            continue
        if hits:
            bad += 1
            print("NG", p)
            for pg, kind, text, found in hits:
                print("  p%d [%s] %s  ← %s" % (pg, kind, text, "・".join(found)))
        else:
            print("OK", p)
    if bad:
        print("事務所の中の連絡事項・直した経緯（改善の案・（30→60）など）らしい文があります。作業記録に移して、"
              "PDF からは外すか、審査機関が読む説明に言い換えてください（PDF には図番・資料名だけを書く）。")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
