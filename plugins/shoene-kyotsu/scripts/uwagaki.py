# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""上書きの守り：お客様が直したファイルを AI が上書きしない・作り直す前に前の版を取っておく・原本を書きかえない。

使い方:
  python -I uwagaki.py mae <ファイル>... [--上書きしてよい]
        AI が段のフォルダのファイルを作り直す前に必ず通す。
        - AI が最後に書いたときから中身が変わっていたら（＝お客様か人が直した）止める（終わりの番号 2）。
          直したところを読んで、それを生かして作り直す。お客様が「上書きしてよい」と言ったときだけ --上書きしてよい
        - 通ったら、前の版を同じ段の old/<YYMMDD_HHMM>/ に写す（もとに戻せる）
  python -I uwagaki.py ato <ファイル>...
        AI が書き終えたら通す（AI が書いた中身の指紋を残す。次の mae で、人が直したかがわかる）
  python -I uwagaki.py modosu <ファイル> [--版 <YYMMDD_HHMM>]
        old/ に取っておいた前の版に戻す（版を省くと一覧だけ）。今の中身も old/ に写してから戻す
  python -I uwagaki.py genshiryou <案件フォルダ>
        届いた資料（原本）が、台帳（anken_daicho.py shiryou）に書いたときから書きかわっていないか（読むだけ）
原本（元資料）は読むだけ。直すときは写しを .data/途中/ に作って直す。
"""
import argparse
import datetime
import os
import shutil
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hinshitsu_lib as L  # noqa: E402

FP = "AIが書いた指紋.json"


def case_of(path):
    p = os.path.dirname(os.path.abspath(path))
    for _ in range(6):
        if os.path.basename(p).startswith(L.AI):
            return os.path.dirname(p)
        if os.path.isdir(os.path.join(p, ".data")) and any(x.startswith(L.AI) for x in os.listdir(p)):
            return p
        q = os.path.dirname(p)
        if q == p:
            break
        p = q
    return ""


def key(case, path):
    return os.path.relpath(os.path.abspath(path), case).replace("\\", "/")


def backup(path):
    stamp = datetime.datetime.now().strftime("%y%m%d_%H%M")
    d = os.path.join(os.path.dirname(path), "old", stamp)
    os.makedirs(d, exist_ok=True)
    dst = os.path.join(d, os.path.basename(path))
    shutil.copy2(path, dst)
    return dst


def cmd_mae(a):
    rc = 0
    for f in a.files:
        if not os.path.exists(f):
            print(f"OK {os.path.basename(f)}：まだ無い（新しく作る）")
            continue
        case = case_of(f)
        rec = L.read_json(os.path.join(case, L.DAICHO, FP)) if case else {}
        k = key(case, f) if case else f
        was = rec.get(k, {}).get("MD5")
        now = L.md5(f)
        if was and was != now and not a.ok:
            print(f"NG {os.path.basename(f)}：AI が書いたあとに、お客様か人が直しています（上書きしない）。"
                  "直したところを読み、それを生かして作り直す。上書きしてよいかはお客様に聞く")
            rc = 2
            continue
        if not was and not a.ok:
            print(f"注意 {os.path.basename(f)}：AI が書いた記録が無いファイル（人が作ったものかもしれない）。"
                  "前の版は取っておくので、作り直す前にお客様に確かめる")
        dst = backup(f)
        print(f"OK {os.path.basename(f)}：前の版を取っておいた → {os.path.relpath(dst, os.path.dirname(f))}")
    return rc


def cmd_ato(a):
    for f in a.files:
        case = case_of(f)
        if not case:
            print(f"注意 {f}：案件フォルダの中ではない（記録しない）")
            continue
        p = L.daicho(case, FP)
        rec = L.read_json(p)
        rec[key(case, f)] = {"MD5": L.md5(f), "日時": L.now().isoformat(timespec="minutes")}
        L.write_json(p, rec)
        print(f"記録した {os.path.basename(f)}")
    return 0


def cmd_modosu(a):
    f = os.path.abspath(a.files[0])
    od = os.path.join(os.path.dirname(f), "old")
    vers = sorted(v for v in (os.listdir(od) if os.path.isdir(od) else []) if os.path.exists(os.path.join(od, v, os.path.basename(f))))
    if not a.版:
        for v in vers:
            print(f"版 {v}")
        if not vers:
            print("取っておいた前の版はありません")
        return 0
    if a.版 not in vers:
        print(f"NG 版 {a.版} がありません")
        return 1
    if os.path.exists(f):
        backup(f)
    shutil.copy2(os.path.join(od, a.版, os.path.basename(f)), f)
    print(f"{a.版} の版に戻した（今の中身は old/ に取っておいた）")
    return 0


def cmd_genshiryou(a):
    case = os.path.abspath(a.files[0])
    src = L.src_dir(case)
    rows = L.read_csv(os.path.join(case, L.DAICHO, "届いた資料.csv"))
    if not src or not rows:
        print("注意 届いた資料の台帳が無い（anken_daicho.py shiryou を先に）")
        return 0
    bad = 0
    for r in rows:
        p = os.path.join(src, r["ファイル"])
        if r.get("状態") == "無くなった" or not os.path.exists(p):
            continue
        if L.md5(p) != r["MD5"]:
            print(f"NG 原本が書きかわった：{r['ファイル']}（お客様が差し替えたのかを確かめる。AI は原本に書かない）")
            bad += 1
    print(f"原本の点検：{len(rows)} ファイル・書きかわった {bad}")
    return 1 if bad else 0


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", choices=("mae", "ato", "modosu", "genshiryou"))
    ap.add_argument("files", nargs="+")
    ap.add_argument("--上書きしてよい", dest="ok", action="store_true")
    ap.add_argument("--版", default="")
    a = ap.parse_args(argv)
    return {"mae": cmd_mae, "ato": cmd_ato, "modosu": cmd_modosu, "genshiryou": cmd_genshiryou}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
