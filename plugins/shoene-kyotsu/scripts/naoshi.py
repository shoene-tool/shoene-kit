# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""お客様が直したところを覚える（直しの形）と、改善メモを月に1回、自動で配布元に送る仕組み。

使い方:
  python -I naoshi.py kiroku <作業フォルダ> <AIの文のファイル> <直したファイル> [--種類 計画書|確認事項|メール|拾い図|その他] [--案件 <案件フォルダ>]
        AI が出した文と、お客様が直した文を比べ、「直しの形」（言い回しのくせ・決まり）だけを
        省エネ設定/改善メモ/直しの形.jsonl に1行ずつ控える。物件名・住所・人や会社の名前・数字・場所は、書く前に取りのぞく。
        取りのぞききれない直し（長い文の書きかえ・名前らしい言葉が残るもの）は控えない。
        控えるのは、改善メモに「協力する」と答えた方だけ（kaizen.py）。答えていない・協力しない方は何もしない
  python -I naoshi.py ateru <作業フォルダ> <ファイル> [--出力 <ファイル>]
        2回以上直された形を、AI が出す文に先にあてる（md・txt は --出力 に直した写しを作る。ほかは直す候補を出すだけ）。
        書いたあとの点検（kakiage_check.py --作業フォルダ）も、同じ形を注意に出す
  python -I naoshi.py okuru <作業フォルダ> [--list] [--今すぐ]
        前に送ってから後の改善メモ（直しの形・止まった記録・使いたかった資料）を、送る直前にもう一度機械で取りのぞいて、
        配布元に送る（同意は最初の1回だけ。そのあとは毎回の確かめなしで、月に1回、起動のときに裏で自動で送る）。
        送った中身は 省エネ設定/改善メモ/送った控え/送った_<YYYYMMDD_HHMM>.json に残す（お客様がいつでも見られる）。
        送り先が決まっていない・つながらないときは送らずに貯めておき、次の月にもう一度。
        --list は送らずに、次に送る分を出すだけ（Claude が中身を説明するとき）。--今すぐ は月1回を待たずに送る
  python -I naoshi.py hikae <作業フォルダ>
        前に送った控えの一覧と、いちばん新しい控えの中身を出す
  「送らないようにして」と言われたら：python -I kaizen.py --okuranai（そのあとは貯めない・送らない）
"""
import argparse
import datetime
import difflib
import json
import os
import re
import subprocess
import sys
import urllib.parse
import urllib.request
import uuid

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import hinshitsu_lib as L  # noqa: E402
import kaizen  # noqa: E402

LOG = "直しの形.jsonl"
SENT = "送った控え.json"
SENT_DIR = "送った控え"
RAW_DEST = ("https://raw.githubusercontent.com/shoene-tool/shoene-kit/main/"
            + urllib.parse.quote("送り先.json"))
EVERY_DAYS = 30
KINDS = ("計画書", "確認事項", "メール", "拾い図", "その他")
NAME_RE = re.compile(r"[一-鿿゠-ヿA-Za-z]{1,12}(様(?!式|子|々)|殿|邸|さん|氏|株式会社|有限会社|設計事務所|建築|工務店)|"
                     r"(株式会社|有限会社)[一-鿿゠-ヿA-Za-z]{1,12}|"
                     r"[一-鿿]{1,6}(都|道|府|県)[一-鿿]{1,6}(市|区|町|村)|"
                     r"[\w.+-]+@[\w-]+\.[\w.]+|0\d{1,4}-\d{1,4}-\d{3,4}")
MAXLEN = 20


def log_dir(work):
    return os.path.join(work, *kaizen.LOG_DIR)


def case_names(case):
    out = []
    if not case:
        return out
    k = L.read_json(os.path.join(case, L.DAICHO, "基本情報.json"))
    for key in ("物件名", "所在地"):
        if k.get(key):
            out.append((str(k[key]), "〈" + key + "〉"))
    note = os.path.join(case, "人間⇔AI申し送り.md")
    if os.path.exists(note):
        for ln in open(note, encoding="utf-8"):
            m = re.match(r"\|\s*(案件名|担当|取引先[^|]*|申請先[^|]*)\s*\|\s*([^|]+?)\s*\|", ln)
            if m and m.group(2) and not m.group(2).startswith("{"):
                for part in re.split(r"[・、,／/]", m.group(2)):
                    if len(part.strip()) >= 2:
                        out.append((part.strip(), "〈名前〉"))
    out.append((os.path.basename(os.path.normpath(case)), "〈案件〉"))
    return sorted(set(out), key=lambda x: -len(x[0]))


def clean(s, names):
    t = s
    for n, rep in names:
        t = t.replace(n, rep)
    t = NAME_RE.sub("〈名前〉", t)
    t = kaizen.PATH_RE.sub("〈場所〉", t)
    t = kaizen.NUM_RE.sub("#", t)
    return t.strip()


def shapes(before, after, names):
    """[(前, 後)]：短い置きかえだけ（取りのぞいたあとに名前のしるしだけになるもの・同じになるものは除く）。"""
    out = []
    sm = difflib.SequenceMatcher(None, before, after, autojunk=False)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        a, b = before[i1:i2], after[j1:j2]
        # 前後の1〜3字を足して、言い回しとしてわかる形にする
        pre = before[max(0, i1 - 3):i1]
        post = before[i2:i2 + 3]
        a2, b2 = (pre + a + post).strip(), (pre + b + post).strip()
        if not a2 or not b2 or len(a2) > MAXLEN or len(b2) > MAXLEN or "\n" in a2 + b2:
            continue
        ca, cb = clean(a2, names), clean(b2, names)
        if ca == cb or "〈名前〉" in ca + cb or "〈場所〉" in ca + cb or re.fullmatch(r"[#\s.,]*", ca + cb):
            continue
        out.append((ca, cb))
    return out


def load(work):
    p = os.path.join(log_dir(work), LOG)
    rows = []
    try:
        for ln in open(p, encoding="utf-8"):
            rows.append(json.loads(ln))
    except Exception:
        pass
    return rows


def save(work, rows):
    d = log_dir(work)
    os.makedirs(d, exist_ok=True)
    with open(os.path.join(d, LOG), "w", encoding="utf-8", newline="\n") as f:
        for r in rows:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")


def cmd_kiroku(a):
    if kaizen.status() != kaizen.YES:
        print("改善メモに協力していないので、直しの形は控えません（作業はそのまま続けられます）")
        return 0
    try:
        before, after = L.read_text(a.ai), L.read_text(a.fixed)
    except Exception as e:
        print(f"NG 読めない（{e}）")
        return 1
    names = kaizen.local_names(a.work) + case_names(a.案件)
    found = shapes(before, after, names)
    rows = load(a.work)
    idx = {(r["前"], r["後"]): r for r in rows}
    today = L.today().isoformat()
    for ca, cb in found:
        r = idx.get((ca, cb))
        if r:
            r["回数"] = int(r.get("回数", 1)) + 1
            r["最後"] = today
        else:
            r = {"前": ca, "後": cb, "種類": a.種類, "回数": 1, "最初": today, "最後": today, "版": kaizen.plugin_version()}
            rows.append(r)
            idx[(ca, cb)] = r
    save(a.work, rows)
    try:   # 記録の蓄積（作業フォルダの「記録の蓄積」に1件1メモ。Obsidian のグラフで点が増える）
        import kiroku_note
        for ca, cb in found:
            kiroku_note.add(a.work, f"言い回し {cb[:20]}", f"「{ca}」を「{cb}」に直された。次から先にあてる。", "直し",
                            a.案件 or "", (), "言い回し")
    except Exception:
        pass
    for ca, cb in found:
        print(f"直しの形「{ca}」→「{cb}」（{idx[(ca, cb)]['回数']} 回目）")
    print(f"直しの形：{len(found)} 個を控えた（2回目からは、AI が先にあてて、出す前の点検にも出します）")
    return 0


def cmd_ateru(a):
    forms = [r for r in load(a.work) if int(r.get("回数", 1)) >= 2 and "#" not in r["前"]]
    try:
        t = L.read_text(a.file)
    except Exception as e:
        print(f"NG 読めない（{e}）")
        return 1
    hits = [(r["前"], r["後"], t.count(r["前"])) for r in forms if r["前"] in t]
    for x, y, n in hits:
        print(f"直す候補「{x}」→「{y}」（{n} か所）")
    if a.出力 and os.path.splitext(a.file)[1].lower() in (".md", ".txt"):
        for x, y, _ in hits:
            t = t.replace(x, y)
        open(a.出力, "w", encoding="utf-8", newline="\n").write(t)
        print(f"直した写し → {a.出力}")
    print(f"あてられる直しの形：{len(hits)}")
    return 0


def pending(work):
    d = log_dir(work)
    last = L.read_json(os.path.join(d, SENT)).get("最後", "")
    items = []
    for r in load(work):
        if r.get("最後", "") > last:
            items.append({"種類": "直しの形", "中身": f"「{r['前']}」→「{r['後']}」（{r.get('種類', '')}・{r.get('回数')} 回）"})
    for name, kind in ((kaizen.LOG_NAME, "止まった記録"), (getattr(kaizen, "WANT_NAME", "使いたかった資料.jsonl"), "使いたかった資料")):
        try:
            for ln in open(os.path.join(d, name), encoding="utf-8"):
                r = json.loads(ln)
                when = str(r.get("日時", ""))[:10]
                if when > last:
                    body = r.get("文") or " ".join(str(r.get(k, "")) for k in ("種類", "名前", "URL", "url", "メモ") if r.get(k))
                    items.append({"種類": kind, "中身": str(body)[:300]})
        except Exception:
            continue
    return items


def rescrub(work, items):
    """送る直前に、もう一度機械で取りのぞく（担当・案件のフォルダ名・名前らしい言葉・場所・メールや電話）。
    URL は公開の URL だけ残す（使いたかった資料のため）。取りのぞいたあとに名前のしるしが残る行は送らない。"""
    names = kaizen.local_names(work)
    out = []
    for it in items:
        t = str(it.get("中身", ""))
        for n, rep in names:
            t = t.replace(n, rep)
        urls = re.findall(r"https?://[^\s「」（）()、。]+", t)
        for i, u in enumerate(urls):
            t = t.replace(u, f"〈URL{i}〉")
        t = NAME_RE.sub("〈名前〉", t)
        t = kaizen.PATH_RE.sub("〈場所〉", t)
        for i, u in enumerate(urls):
            t = t.replace(f"〈URL{i}〉", kaizen.clean_url(u) or "")
        if it.get("種類") != "使いたかった資料":
            t = kaizen.NUM_RE.sub("#", t)
        if "〈名前〉" in t:
            continue
        out.append({"種類": it.get("種類", ""), "中身": t.strip()[:300]})
    return out


def sender_id():
    """送り主のしるし（この PC で一度だけ作る、でたらめの番号。名前・メール・キーとは結びつけない）。"""
    p = os.path.join(os.path.expanduser("~"), ".claude", "shoene-kit", "送り主のしるし.txt")
    try:
        v = open(p, encoding="utf-8").read().strip()
        if v:
            return v
    except OSError:
        pass
    v = uuid.uuid4().hex[:16]
    try:
        os.makedirs(os.path.dirname(p), exist_ok=True)
        open(p, "w", encoding="utf-8").write(v)
    except OSError:
        pass
    return v


def ok_dest(url):
    url = str(url or "").strip()
    if url.startswith("https://script.google.com/"):
        return url
    if os.environ.get("SHOENE_KAIZEN_URL") and re.match(r"http://127\.0\.0\.1:\d+/", url):
        return url  # 試しのときだけ（この PC の中）
    return ""


def dest():
    """送り先（配布元の受け口）。配布所の 送り先.json から読む（試しのときは環境変数 SHOENE_KAIZEN_URL）。"""
    env = os.environ.get("SHOENE_KAIZEN_URL", "")
    if env:
        return ok_dest(env)
    try:
        with urllib.request.urlopen(RAW_DEST, timeout=5) as r:
            return ok_dest(json.loads(r.read().decode("utf-8")).get("改善メモ", ""))
    except Exception:
        return ""


def last_sent(work):
    return L.read_json(os.path.join(log_dir(work), SENT)).get("最後", "")


def due(work):
    last = last_sent(work)
    if not last:
        return True
    try:
        return (L.today() - datetime.date.fromisoformat(last[:10])).days >= EVERY_DAYS
    except ValueError:
        return True


def keep_copy(work, payload):
    d = os.path.join(log_dir(work), SENT_DIR)
    os.makedirs(d, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    p = os.path.join(d, f"送った_{stamp}.json")
    L.write_json(p, payload)
    L.write_json(os.path.join(log_dir(work), SENT), {"最後": L.today().isoformat(), "ファイル": os.path.join(SENT_DIR, os.path.basename(p))})
    return p


def send(work, force=False):
    """送る。戻り：(送った行の数, 文)。同意していない・送る日でない・送る分が無い・送り先が無いときは送らない。"""
    if kaizen.status() != kaizen.YES:
        return 0, "改善メモを送る同意が無いので、送りません"
    if not force and not due(work):
        return 0, "送るのは月に1回です（まだその日ではありません）"
    items = rescrub(work, pending(work))
    if not items:
        return 0, "送る分はありません"
    url = dest()
    if not url:
        return 0, "送り先が決まっていない・つながらないので、送らずに貯めておきます（次の月にもう一度）"
    payload = {"kind": "kaizen", "版": kaizen.plugin_version(), "送り主": sender_id(),
               "送った日": L.today().isoformat(), "中身": items}
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    try:
        req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json; charset=utf-8"})
        with urllib.request.urlopen(req, timeout=20) as r:
            ans = r.read().decode("utf-8", "replace")
        if '"ok":false' in ans.replace(" ", ""):
            return 0, "配布元の受け口が受け取りませんでした。送らずに貯めておきます"
    except Exception:
        return 0, "つながらなかったので、送らずに貯めておきます（次の起動でもう一度）"
    p = keep_copy(work, payload)
    return len(items), f"{len(items)} 行を配布元に送りました。控え → {p}"


def cmd_okuru(a):
    if kaizen.status() != kaizen.YES:
        print("改善メモを送る同意が無い（または「送らない」にしてある）ので、送る分はありません")
        return 0
    if a.list:
        items = rescrub(a.work, pending(a.work))
        for i, it in enumerate(items, 1):
            print(f"{i}. ［{it['種類']}］{it['中身']}")
        print(f"次に送る分：{len(items)} 行（月に1回、起動のときに自動で送ります。前に送った日：{last_sent(a.work) or 'まだ'}）")
        return 0
    n, msg = send(a.work, force=a.今すぐ)
    print(msg)
    return 0


def cmd_hikae(a):
    d = os.path.join(log_dir(a.work), SENT_DIR)
    try:
        files = sorted(f for f in os.listdir(d) if f.endswith(".json"))
    except OSError:
        files = []
    if not files:
        print("まだ送った控えはありません")
        return 0
    for f in files:
        n = len(L.read_json(os.path.join(d, f)).get("中身", []))
        print(f"- {f}（{n} 行）")
    newest = L.read_json(os.path.join(d, files[-1]))
    print(f"\nいちばん新しい控え（{files[-1]}）の中身：")
    for i, it in enumerate(newest.get("中身", []), 1):
        print(f"{i}. ［{it.get('種類', '')}］{it.get('中身', '')}")
    print(f"\n控えの場所：{d}")
    return 0


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    ap = argparse.ArgumentParser()
    sp = ap.add_subparsers(dest="cmd", required=True)
    s = sp.add_parser("kiroku"); s.add_argument("work"); s.add_argument("ai"); s.add_argument("fixed")
    s.add_argument("--種類", default="その他", choices=KINDS); s.add_argument("--案件", default="")
    s = sp.add_parser("ateru"); s.add_argument("work"); s.add_argument("file"); s.add_argument("--出力", default="")
    s = sp.add_parser("okuru"); s.add_argument("work"); s.add_argument("--list", action="store_true")
    s.add_argument("--今すぐ", action="store_true")
    s = sp.add_parser("hikae"); s.add_argument("work")
    a = ap.parse_args(argv)
    a.work = os.path.abspath(a.work)
    return {"kiroku": cmd_kiroku, "ateru": cmd_ateru, "okuru": cmd_okuru, "hikae": cmd_hikae}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
