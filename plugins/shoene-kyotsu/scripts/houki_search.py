# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""法令・告示の本文（相談役の根拠のデータベースの一部）：データベース（公開の法令・告示の本文）を探し、出典（資料名・条か頁・URL）つきで当たりを出す。

使い方:
  python -I houki_search.py <語> [<語> ...] [--any] [--max N]     … 語を全部含む条・頁を探す（--any はどれか1つ）
  python -I houki_search.py --show <ファイル名> "<見出し>"          … その条・頁の本文を全部出す（例：--show 基準省令.md "第一条"）
語は全角半角・空白の違いを無視し、漢数字と算用数字の両方で探す（第1条＝第一条）。
"""
import os
import re
import sys
import unicodedata

DB = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "skills", "shoene-kihon", "references", "houki")
KAN = "〇一二三四五六七八九"


def norm(s):
    return "".join(unicodedata.normalize("NFKC", s).split()).lower()


def to_kan(n):
    n = int(n)
    if n == 0:
        return KAN[0]
    if n >= 10000:
        return str(n)
    out = ""
    for unit, name in ((1000, "千"), (100, "百"), (10, "十")):
        q, n = divmod(n, unit)
        if q:
            out += ("" if q == 1 else KAN[q]) + name
    return out + (KAN[n] if n else "")


def variants(w):
    v = {norm(w)}
    v.add(norm(re.sub(r"\d+", lambda m: to_kan(m.group()), w)))
    return v


def sections():
    for fn in sorted(os.listdir(DB)):
        if not fn.endswith(".md") or fn.startswith("00_"):
            continue
        lines = open(os.path.join(DB, fn), encoding="utf-8").read().splitlines()
        title = lines[0].lstrip("# ").strip()
        src = next((l for l in lines[:5] if l.startswith("出どころ")), "")
        m = re.search(r"https?://[A-Za-z0-9./_\-]+", src)
        url = m.group() if m else ""
        d = re.search(r"（(\d{4}-\d{2}-\d{2}) 時点", src)
        if d:
            url += "・%s 時点" % d.group(1)
        head, buf = "(はじめ)", []
        for ln in lines[1:]:
            if ln.startswith("## "):
                if buf:
                    yield fn, title, url, head, "\n".join(buf)
                head, buf = ln[3:].strip(), []
            elif not ln.startswith("# "):
                buf.append(ln)
        if buf:
            yield fn, title, url, head, "\n".join(buf)


def search(words, any_, mx):
    groups = [variants(w) for w in words]
    hits = []
    for fn, title, url, head, body in sections():
        n = norm(head + body)
        cnt = [sum(n.count(v) for v in g) for g in groups]
        if not (any(cnt) if any_ else all(cnt)):
            continue
        pos = min((n.find(v) for g in groups for v in g if n.find(v) >= 0), default=0)
        hits.append((-(sum(1 for c in cnt if c) * 100 + sum(cnt)), fn, title, url, head, n[max(0, pos - 60):pos + 140]))
    hits.sort()
    if not hits:
        print("データベースに見つからない。語を減らすか言いかえる。見つからなければ「データベースに無い」と答える。")
        return
    print("%d 件（上から %d 件）" % (len(hits), min(mx, len(hits))))
    for _, fn, title, url, head, snip in hits[:mx]:
        print("\n■ 出典：%s %s（%s）\n  ファイル：%s\n  …%s…" % (title, head, url, fn, snip))


def show(fn, head):
    for f, title, url, h, body in sections():
        if f == fn and norm(h).startswith(norm(head)):
            print("出典：%s %s（%s）\n" % (title, h, url))
            print(body.strip())
            return
    sys.exit("見つからない：%s %s" % (fn, head))


def main():
    a = sys.argv[1:]
    if not a:
        sys.exit(__doc__)
    if a[0] == "--show" and len(a) == 3:
        show(a[1], a[2])
        return
    mx = int(a[a.index("--max") + 1]) if "--max" in a else 8
    words = [w for i, w in enumerate(a) if not w.startswith("--") and (i == 0 or a[i - 1] != "--max")]
    search(words, "--any" in a, mx)


if __name__ == "__main__":
    main()
