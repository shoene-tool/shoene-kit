# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""できた拾い図の自己確認（references/01_拾い図の作り方.md 3.6）。整合確認ではない。

確かめること:
  1. 注釈を外すと元図面と同じになるか（各頁を画像にして画素を比べる）
  2. 各頁に題名があるか：いちばん大きい文字（12pt 以上）が「拾い図」で始まるか、「様式」「共通」を含むか。
     題名に「（集計表 …）」計算ソフトの名前が入っていないか。熱橋の頁は「見下げ」「見上げ」があるか
  3. テキストボックスの書式：游ゴシック Medium（太字なし）・8pt 以上（図面の中の寸法＝ふち無しの 6pt の箱は 6pt でよい。3.3b）
  4. 注釈が図面枠（頁でいちばん大きい四角形の線）の内側にあるか
  5. 出す前の点検（hiroi_lib.require_widths と同じ）：3.3b の線の太さ・拾い表の頁・注釈の作者／コメント／ポップアップ・題名が四隅にあるか
  6. 下絵がグレースケールか（注釈を除いた頁に色が残っていないか）
  7. 見た目の決まり（01 の【必須】59〜70。hiroi_lib.checkback_59_70）：高さの名前は「3F高さ」の形・高さの札は枠無し・
     矢印と文字の箱を重ねない・熱橋の題名に見下げ／見上げ・温度差係数の頁は「温度差係数判定」・備考は1項目ずつ改行（NG）、
     備考の項目が多い・壁の頁の開口部番号の札（注意）

使い方:
  python -I check_hiroi.py <拾い図.pdf> <元図面の写し.pdf> --pages 5,15,6
    --pages  拾い図の各頁が元図面の何頁目を写したものか（1 始まり、拾い図の頁の順に）
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import argparse
import os
import re
import sys
import tempfile

import pymupdf as fitz

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hiroi_lib as HL  # noqa: E402
from hiroi_lib import find_frame  # noqa: E402


def strip_annots(path, tmpdir):
    d = fitz.open(path)
    for pg in d:
        for a in list(pg.annots() or []):
            pg.delete_annot(a)
    p = os.path.join(tmpdir, "no_annots.pdf")
    d.save(p)
    d.close()
    return fitz.open(p)   # 保存して開き直してから画像にする（乗算の四角形が残ることがあるため）


def same_pixels(p1, p2, dpi=100):
    a = p1.get_pixmap(dpi=dpi, annots=False)
    b = p2.get_pixmap(dpi=dpi, annots=False)
    return (a.width, a.height) == (b.width, b.height) and a.samples == b.samples


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("hiroi")
    ap.add_argument("src")
    ap.add_argument("--pages", required=True)
    ap.add_argument("--dpi", type=int, default=100)
    a = ap.parse_args()
    pages = [int(x) for x in a.pages.split(",")]
    ng = 0
    with tempfile.TemporaryDirectory() as td:
        h = strip_annots(a.hiroi, td)
        s = fitz.open(a.src)
        if h.page_count != len(pages):
            print(f"NG 頁の数が違う：拾い図 {h.page_count} 頁、--pages {len(pages)} 個")
            ng += 1
        for i, sp in enumerate(pages[: h.page_count]):
            ok = same_pixels(h[i], s[sp - 1], a.dpi)
            print(f"{'OK' if ok else 'NG'} 頁{i + 1}（元図面 {sp} 頁）：注釈を外すと元図面と{'同じ' if ok else '違う（注釈でない描き込みがある）'}")
            ng += 0 if ok else 1
        h.close()
    d = fitz.open(a.hiroi)
    for pg in d:
        texts, bad, outside = [], [], []
        frame = find_frame(pg)
        M = pg.rotation_matrix
        for an in pg.annots() or []:
            r = an.rect * M
            if not frame.contains(fitz.Rect(r.x0 + 1, r.y0 + 1, r.x1 - 1, r.y1 - 1)):
                outside.append(an.type[1])
            if an.type[1] != "FreeText":
                continue
            t = (an.info.get("content") or "")
            ds = d.xref_get_key(an.xref, "DS")[1]
            m = re.search(r"font-size:([\d.]+)pt", ds)
            size = float(m.group(1)) if m else 0
            texts.append((size, t))
            bw = (an.border or {}).get("width") or 0
            small_ok = abs(size - HL.DIM_SIZE) < 0.01 and bw <= 0   # 図面の中の寸法（ふち無し 6pt）
            if "游ゴシック Medium" not in ds or (size < 8 and not small_ok):
                bad.append(t[:20])
        n = pg.number + 1
        title = max(texts)[1] if texts and max(texts)[0] >= 12 else ""
        ok = bool(title) and (title.startswith("拾い図") or "様式" in title or "共通" in title or "温度差係数判定" in title)
        print(f"{'OK' if ok else 'NG'} 頁{n}：題名 {title!r}" if title else f"NG 頁{n}：題名（12pt 以上の文字）が見つからない")
        ng += 0 if ok else 1
        if "（集計表" in title:
            print(f"NG 頁{n}：題名に「（集計表 …）」が入っている（名前を集計表のシート名とそろえるだけにする）")
            ng += 1
        if "熱橋" in title and not ("見下げ" in title or "見上げ" in title):
            print(f"NG 頁{n}：熱橋の頁の題名に「見下げ」「見上げ」が無い")
            ng += 1
        if bad:
            print(f"NG 頁{n}：游ゴシック Medium 8pt 以上でない文字 {len(bad)} 個（例 {bad[:3]}）")
            ng += 1
        if outside:
            print(f"NG 頁{n}：図面枠の外に出ている注釈 {len(outside)} 個（{sorted(set(outside))}）")
            ng += 1
    for name, got in (("3.3b に無い線の太さ", HL.check_widths(d)), ("拾い表の頁", HL.table_pages(d)),
                      ("注釈の作者・コメント・ポップアップ", HL.check_comments(d)), ("題名が四隅に無い頁", HL.title_missing(d)),
                      ("下絵に色が残る頁", HL.color_pages(d))):
        print(f"{'NG' if got else 'OK'} {name}：{got[:8] if got else 'なし'}")
        ng += 1 if got else 0
    cng, cwarn = HL.checkback_59_70(d)
    c2, w2 = HL.checkback_72_80(d)
    cng, cwarn = cng + c2, cwarn + w2
    for m in cng:
        print("NG", m)
    for m in cwarn:
        print("注意", m)
    print(f"{'NG' if cng else 'OK'} 見た目の決まり 59〜70（高さの名前・札の枠・矢印と文字の重なり・熱橋と温度差係数判定の題名・備考の改行）・72〜76（CAD求積の説明の枠・床の種類の札・説明の箱の数）"
          + (f"：注意 {len(cwarn)} 件" if cwarn else ""))
    print("目で見る：方位の円弧（60）・台形の CAD 求積の別紙（64）・計算書に入れる数値の赤文字と矩形の対角線（65）・"
          "垂直の熱橋の丸（66）・式と拾い図が同じ頁（69）")
    ng += len(cng)
    print("結果:", "すべて OK" if ng == 0 else f"NG {ng} 件")
    sys.exit(1 if ng else 0)


if __name__ == "__main__":
    main()
