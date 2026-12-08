# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""書いたあとの機械の点検（読むだけ）。AI が書いた文・書類・表を、出す前・人に見せる前に通す。

使い方:
  python -I kakiage_check.py <ファイルかフォルダ>... [--今日 YYYY-MM-DD] [--作業フォルダ <作業フォルダ>]

見るもの（NG は止める・注意は目で確かめる）:
  NG  文字化け（�・「縺」「繧」などの化けた並び・「ã」「â€」などの化けた並び）
  NG  円記号（\）のパス・パソコンの場所（C:\… ・\\サーバー\…・/Users/…）。人に出すものに作業の場所を残さない
  NG  未来の日付（今日より後の日付。期日・予定の行は注意だけ）
  注意 表記ゆれ（「1F」と「1階」、「㎡」と「m2」、全角と半角の数字、「です・ます」と「だ・である」が1つのファイルに混ざる）
  注意 単位の取り違えの疑い（1000 以上の数に m・㎡ が付く、cm²・㎠ が出てくる）
  注意 直しの形（お客様が前に直した言い方。--作業フォルダ を付けたとき、2回以上直された形だけ）
読める種類：md・txt・csv・json・yaml・docx・xlsx・pdf。
"""
import argparse
import datetime
import json
import os
import re
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", "scripts")))
import hinshitsu_lib as L  # noqa: E402

MOJIBAKE = re.compile(r"\ufffd|[縺繧繝]{2,}|[縺繧繝][\u3041-\u30ff]?[縺繧繝]|Ã.|ã[\u0080-\u00bf€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ]|â€")
PATH = re.compile(r"(?<![A-Za-z0-9])[A-Za-z]:\\[^\s「」（）()、。]*|\\\\[A-Za-z0-9_.$-]+\\[^\s]*|(?<![A-Za-z0-9])/(?:Users|home)/[^\s]+|[A-Za-z]:/(?:Users|ProgramData)/[^\s]*")
YOTEI = re.compile(r"期日|期限|予定|まで|提出日|着工|完了|締切|有効|〆")
FLOOR_F = re.compile(r"(?<![A-Za-z0-9])[1-9B]\s?F(?![A-Za-z])")
FLOOR_K = re.compile(r"[1-9１-９]\s?階")
SQM_A = re.compile(r"㎡|m²")
SQM_B = re.compile(r"(?<![A-Za-z])m2(?![0-9A-Za-z])")
ZEN_NUM = re.compile(r"[０-９]")
HAN_NUM = re.compile(r"[0-9]")
DESU = re.compile(r"(です|ます|ません|ください|でした|ました)[。」]")
DEARU = re.compile(r"(である|だ|ない|する|した)。")
UNIT_BIG = re.compile(r"(?<![0-9.,])(\d{4,}(?:\.\d+)?)\s*(m|㎡|m²|m2)(?![m0-9A-Za-z])")
UNIT_CM = re.compile(r"cm²|cm2|㎠")


def naoshi_forms(work):
    p = os.path.join(work, "省エネ設定", "改善メモ", "直しの形.jsonl")
    out = []
    try:
        for line in open(p, encoding="utf-8"):
            r = json.loads(line)
            if int(r.get("回数", 1)) >= 2 and len(r.get("前", "")) >= 2:
                out.append(r)
    except Exception:
        pass
    return out


def check_text(text, name, today, forms=()):
    ng, warn = [], []
    lines = text.splitlines()
    for i, ln in enumerate(lines, 1):
        if MOJIBAKE.search(ln):
            ng.append(f"{name} {i}行：文字化け「{MOJIBAKE.search(ln).group(0)}」")
        m = PATH.search(ln)
        if m:
            ng.append(f"{name} {i}行：パソコンの場所が残っている「{m.group(0)[:40]}」")
        for raw, d in L.find_dates(ln):
            if d > today:
                (warn if YOTEI.search(ln) else ng).append(
                    f"{name} {i}行：未来の日付「{raw}」" + ("（期日・予定なら目で確かめる）" if YOTEI.search(ln) else "（今日は " + today.isoformat() + "）"))
        for m in UNIT_BIG.finditer(ln):
            v = float(m.group(1))
            if not (1900 <= v <= 2100):   # 年は除く
                warn.append(f"{name} {i}行：{m.group(0)}（mm を m・㎡ と書いていないか）")
        if UNIT_CM.search(ln):
            warn.append(f"{name} {i}行：cm²（㎡ の取り違えでないか）")
        for f in forms:
            if f["前"] in ln:
                warn.append(f"{name} {i}行：前にお客様が「{f['前']}」→「{f['後']}」と直した言い方（{f.get('回数')}回）")
    yure = []
    if FLOOR_F.search(text) and FLOOR_K.search(text):
        yure.append("「1F」と「1階」")
    if SQM_A.search(text) and SQM_B.search(text):
        yure.append("「㎡」と「m2」")
    if ZEN_NUM.search(text) and len(ZEN_NUM.findall(text)) >= 3 and len(HAN_NUM.findall(text)) >= 3:
        yure.append("全角と半角の数字")
    if len(DESU.findall(text)) >= 2 and len(DEARU.findall(text)) >= 2:
        yure.append("「です・ます」と「だ・である」")
    if yure:
        warn.append(f"{name}：表記ゆれ（{'・'.join(yure)}）。どちらかにそろえる")
    return ng, warn


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("paths", nargs="+")
    ap.add_argument("--今日", dest="today", default="")
    ap.add_argument("--作業フォルダ", dest="work", default="")
    a = ap.parse_args(argv)
    today = datetime.date.fromisoformat(a.today) if a.today else L.today()
    forms = naoshi_forms(a.work) if a.work else []
    files = L.files_under(a.paths)
    if not files:
        print("NG 見るファイルがありません")
        return 1
    ng, warn = [], []
    for f in files:
        name = os.path.basename(f)
        try:
            t = L.read_text(f)
        except Exception as e:
            ng.append(f"{name}：読めない（{e}）")
            continue
        n, w = check_text(t, name, today, forms)
        ng += n
        warn += w
    for x in ng:
        print("NG " + x)
    for x in warn:
        print("注意 " + x)
    print(f"書いたあとの点検：{len(files)} ファイル・NG {len(ng)}・注意 {len(warn)}")
    return 1 if ng else 0


if __name__ == "__main__":
    sys.exit(main())
