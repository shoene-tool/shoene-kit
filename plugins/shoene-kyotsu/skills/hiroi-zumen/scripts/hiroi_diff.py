# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""拾い図の「AI が出した版」と「人が手直しした版」を比べ、何をどう直したかを一覧にする。

使い方:
  python -I hiroi_diff.py <AIの版.pdf> <手直しした版.pdf> [--out <報告.md>] [--tol 1.5]

- 注釈（文字の箱・線・矢印・多角形）を頁ごとに組にして、足した／消した／動かした／文を変えた／色・太さを変えた を出す。
- 頁の数・頁の順・下絵（注釈を除いた絵）の違いも出す。頁は題名（「拾い図 …」）で組にするので、頁を足した・消したときも後ろがずれない。
- 頁の番号は表紙込み（拾い図の「N頁」と同じ数え方。表紙は check_hiroi_all.py と同じ見分け方で外して読む）。
- 報告の最後に「直しの種類ごとの数」を出す。なぜ直したかを決めて事務所の直しの記録に足すのは人と AI の仕事
  （references/01_拾い図の作り方.md 93 の前書き）。手直しした版は読むだけ（上書きしない）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品がユーザーの場所に入っていても python -I で読めるように
import argparse
import difflib
import hashlib
import os
import re
import sys
from collections import Counter

import pymupdf as fitz

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import check_hiroi_all as cha  # noqa: E402  表紙の見分け方と頁の数え方をそろえる


def md5(p):
    h = hashlib.md5()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def norm_text(s):
    """改行と空白は比べない（改行の位置だけの違いは raw で「改行の位置だけ変えた」と出す）。"""
    return "".join((s or "").split())


def font_of(doc, a):
    """文字の箱のフォント名と大きさ（/DA の「/名前 大きさ Tf」）。"""
    try:
        da = doc.xref_get_key(a.xref, "DA")[1] or ""
    except Exception:
        return None
    m = re.search(r"/([^ /]+)\s+([0-9.]+)\s+Tf", da)
    return (m.group(1), round(float(m.group(2)), 1)) if m else None


def annots(page):
    rm = page.rotation_matrix
    doc = page.parent
    out = []
    for a in page.annots() or []:
        t = a.type[1]
        if t == "Popup":
            continue
        R = a.rect * rm
        R.normalize()
        vs = a.vertices or []
        v = [fitz.Point(x) * rm for x in vs] if t in ("Line", "PolyLine", "Polygon", "Ink") and vs and not isinstance(vs[0], list) else []
        col = a.colors.get("stroke") or a.colors.get("fill")
        raw = (a.info.get("content") or "").replace(chr(13) + chr(10), chr(10)).replace(chr(13), chr(10)).strip()
        out.append({
            "type": t,
            "subject": a.info.get("subject") or "",
            "text": norm_text(raw),
            "raw": raw,
            "rect": R,
            "c": fitz.Point((R.x0 + R.x1) / 2, (R.y0 + R.y1) / 2),
            "v": v,
            "color": tuple(round(x, 2) for x in col) if col else None,
            "width": round((a.border or {}).get("width") or 0, 2),
            "font": font_of(doc, a) if t == "FreeText" else None,
        })
    return out


def text_change(a, b, ctx=8):
    """文の違った所だけを前後 ctx 字つきで出す（長い備考で頭が同じでも、違う所が見えるように）。"""
    out = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op == "equal":
            continue
        pre = a[max(0, i1 - ctx):i1]
        out.append("「…%s[%s]…」→「…%s[%s]…」" % (pre, a[i1:i2], pre, b[j1:j2]))
        if len(out) >= 3:
            break
    return "・".join(out) or "「%s」→「%s」" % (a[:30], b[:30])


def label(x):
    s = x["text"] or x["subject"] or x["type"]
    return "%s「%s」" % (x["type"], s[:24])


def match(A, B, tol):
    """A（AI）と B（手直し）の注釈を組にする。近いもの・同じ文・同じ形の順に組み、残りは消した／足した。"""
    pairs, ua, ub = [], set(range(len(A))), set(range(len(B)))

    def take(cond):
        for i in sorted(ua):
            best = None
            for j in ub:
                if cond(A[i], B[j]):
                    d = abs(A[i]["c"] - B[j]["c"])
                    if best is None or d < best[0]:
                        best = (d, j)
            if best:
                pairs.append((i, best[1]))
                ua.discard(i)
                ub.discard(best[1])

    same = lambda a, b: a["type"] == b["type"] and a["text"] == b["text"] and a["subject"] == b["subject"]
    shape = lambda a, b: (len(a["v"]) == len(b["v"]) and abs(a["rect"].width - b["rect"].width) <= 10
                          and abs(a["rect"].height - b["rect"].height) <= 10)
    style = lambda a, b: a["color"] == b["color"] and a["width"] == b["width"]
    take(lambda a, b: same(a, b) and style(a, b) and abs(a["c"] - b["c"]) <= tol)
    take(lambda a, b: same(a, b) and style(a, b) and (a["text"] != "" or shape(a, b)) and abs(a["c"] - b["c"]) <= 40)
    take(lambda a, b: same(a, b) and abs(a["c"] - b["c"]) <= tol)
    # 文のある注釈は、同じ文なら離れていても同じもの（動かした）と見る
    take(lambda a, b: same(a, b) and a["text"] != "" and abs(a["c"] - b["c"]) <= 80)
    # 文の無い線・多角形は、形（頂点の数・大きさ）が同じで 40pt 以内なら同じもの
    take(lambda a, b: same(a, b) and a["text"] == "" and shape(a, b) and abs(a["c"] - b["c"]) <= 40)
    # 同じ文の札・題名は、大きく動かしても同じもの（消した＋足したにしない）
    take(lambda a, b: same(a, b) and a["text"] != "")
    take(lambda a, b: a["type"] == b["type"] and abs(a["c"] - b["c"]) <= tol + 2 and abs(a["rect"].width - b["rect"].width) <= 8)
    # 同じ所で頭の数が同じ札は、文を変えたもの（「1.450」→「1.450（4.580−3.130）」）
    head = lambda t: (re.match(r"[0-9]+[.,][0-9]+", t) or re.match(r"[①-⑳ⓐ-ⓩA-Za-z0-9]+", t))
    take(lambda a, b: a["type"] == "FreeText" == b["type"] and abs(a["c"] - b["c"]) <= 30 and head(a["text"]) and head(b["text"])
         and head(a["text"]).group(0) == head(b["text"]).group(0))
    return pairs, sorted(ua), sorted(ub)


def page_title(page):
    for a in page.annots() or []:
        if a.type[1] == "FreeText":
            t = norm_text(a.info.get("content"))
            if t.startswith("拾い図") or t.startswith("集計表") or "温度差係数" in t:
                return t[:40]
    return ""


def pair_pages(da, db):
    """頁を題名で組にする。返り値：[(AIの頁番号 or None, 手直しの頁番号 or None)]（0始まり。表紙を外した数え方）。"""
    ta = [page_title(p) or ("#%d" % i) for i, p in enumerate(da)]
    tb = [page_title(p) or ("#%d" % i) for i, p in enumerate(db)]
    out = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ta, tb, autojunk=False).get_opcodes():
        if op == "equal" or (op == "replace" and i2 - i1 == j2 - j1):
            out += list(zip(range(i1, i2), range(j1, j2)))
        else:
            out += [(i, None) for i in range(i1, i2)] + [(None, j) for j in range(j1, j2)]
    return out


def base_diff(pa, pb):
    """注釈を除いた絵（下絵）が違うか（低い解像度で比べる）。"""
    a = pa.get_pixmap(dpi=24, annots=False)
    b = pb.get_pixmap(dpi=24, annots=False)
    if (a.width, a.height) != (b.width, b.height):
        return True
    sa, sb = a.samples, b.samples
    diff = sum(1 for k in range(0, len(sa), 7) if abs(sa[k] - sb[k]) > 40)
    return diff > len(sa) / 7 * 0.002


def open_doc(path):
    """表紙を外して開き、その PDF の頁の番号のずれ（表紙があれば 1）を返す。"""
    doc = cha.skip_cover(fitz.open(path), set_offset=True)
    return doc, cha.PAGE_OFFSET


def compare(ai, human, tol=1.5):
    """2つの PDF を比べ、(報告の行, 種類ごとの数) を返す。"""
    da, oa = open_doc(ai)
    db, ob = open_doc(human)
    L = ["# 拾い図の手直しの比べ", "",
         "- AI の版：`%s`（MD5 %s）" % (os.path.basename(ai), md5(ai)),
         "- 手直しした版：`%s`（MD5 %s）" % (os.path.basename(human), md5(human)),
         "- 頁の数（表紙を除く）：AI %d／手直し %d。下の頁の番号は表紙込み（拾い図の「N頁」と同じ数え方）" % (len(da), len(db)), ""]
    kinds = Counter()
    if md5(ai) == md5(human):
        L.append("同じファイル（手直しなし）。")
    if len(da) != len(db):
        L.append("- ⚠️ 頁の数が違う（足した・消した頁がある。頁は題名で組にして比べた）")
    for ia, ib in pair_pages(da, db):
        if ib is None:
            L += ["## AI の %d頁 %s" % (ia + 1 + oa, page_title(da[ia])), "  - 頁を消した", ""]
            kinds["頁を消した"] += 1
            continue
        if ia is None:
            L += ["## 手直しの %d頁 %s" % (ib + 1 + ob, page_title(db[ib])), "  - 頁を足した", ""]
            kinds["頁を足した"] += 1
            continue
        pa, pb = da[ia], db[ib]
        A, B = annots(pa), annots(pb)
        pairs, ua, ub = match(A, B, tol)
        rows = []
        for x, y in pairs:
            p, q = A[x], B[y]
            ch = []
            d = abs(p["c"] - q["c"])
            if d > tol:
                ch.append("動かした %.1fpt（%+.1f, %+.1f）" % (d, q["c"].x - p["c"].x, q["c"].y - p["c"].y))
                kinds["動かした（%s）" % p["type"]] += 1
            if p["text"] != q["text"]:
                ch.append("文を変えた %s" % text_change(p["text"], q["text"]))
                kinds["文を変えた"] += 1
            elif p["raw"] != q["raw"]:
                ch.append("改行の位置だけ変えた")
                kinds["改行の位置を変えた"] += 1
            if p["type"] == "FreeText" and (abs(p["rect"].width - q["rect"].width) > 2 or abs(p["rect"].height - q["rect"].height) > 2):
                ch.append("箱の大きさ %.0f×%.0f→%.0f×%.0f" % (p["rect"].width, p["rect"].height, q["rect"].width, q["rect"].height))
                kinds["箱の大きさを変えた"] += 1
            if p["font"] != q["font"] and p["font"] and q["font"]:
                ch.append("文字 %s %spt→%s %spt" % (p["font"][0], p["font"][1], q["font"][0], q["font"][1]))
                kinds["文字の大きさ・フォントを変えた"] += 1
            if p["color"] != q["color"]:
                ch.append("色 %s→%s" % (p["color"], q["color"]))
                kinds["色を変えた"] += 1
            if p["width"] != q["width"]:
                ch.append("線の太さ %s→%s" % (p["width"], q["width"]))
                kinds["線の太さを変えた"] += 1
            if p["v"] and q["v"] and len(p["v"]) == len(q["v"]) and d <= tol:
                mv = max(abs(s - t) for s, t in zip(p["v"], q["v"]))
                if mv > tol:
                    ch.append("線の端・頂点を動かした %.1fpt" % mv)
                    kinds["線の端・頂点を動かした"] += 1
            if ch:
                rows.append("  - %s：%s" % (label(p), "・".join(ch)))
        for x in ua:
            rows.append("  - 消した：%s（%.0f, %.0f）" % (label(A[x]), A[x]["c"].x, A[x]["c"].y))
            kinds["消した（%s）" % A[x]["type"]] += 1
        for y in ub:
            rows.append("  - 足した：%s（%.0f, %.0f）" % (label(B[y]), B[y]["c"].x, B[y]["c"].y))
            kinds["足した（%s）" % B[y]["type"]] += 1
        if base_diff(pa, pb):
            rows.append("  - 下絵（注釈でない絵）が違う（元図面を差し替えた・描き込んだ）")
            kinds["下絵を変えた"] += 1
        if rows:
            na, nb = ia + 1 + oa, ib + 1 + ob
            num = "%d頁" % nb if na == nb else "%d頁（AI では %d頁）" % (nb, na)
            L.append("## %s %s" % (num, page_title(pb) or page_title(pa)))
            L.extend(rows)
            L.append("")
    L.append("## 直しの種類ごとの数")
    if kinds:
        for k, v in kinds.most_common():
            L.append("- %s：%d" % (k, v))
        L.append("")
        L.append("次にすること：上の頁ごとの直しを見て、なぜ直したか（決まりのどれか・新しい好みか）を1つずつ決め、"
                 "事務所の直しの記録に足す。2回目のものは点検に入れる（事務所の点検は check_hiroi_all.py の --追加の点検。"
                 "どの事務所にも当てはまるものは配布元への改善メモで知らせる）。")
    else:
        L.append("- 違いなし")
    return L, kinds


def main():
    ap = argparse.ArgumentParser(description="拾い図の AI の版と手直しした版を比べる")
    ap.add_argument("ai")
    ap.add_argument("human")
    ap.add_argument("--out")
    ap.add_argument("--tol", type=float, default=1.5)
    a = ap.parse_args()
    L, kinds = compare(a.ai, a.human, a.tol)
    txt = chr(10).join(L) + chr(10)
    if a.out:
        with open(a.out, "w", encoding="utf-8", newline=chr(10)) as f:
            f.write(txt)
        print("書いた：%s（違い %d 件）" % (a.out, sum(kinds.values())))
    else:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stdout.write(txt)


if __name__ == "__main__":
    main()
