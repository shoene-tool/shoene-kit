# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""稼働の今：この作業フォルダの作業役・相談役の会話が、いま動いているかの一覧を作る（Information・省エネホームの行は書かない）。

受付の会話の横（サイド）に開いて固定しておく MD（省エネ設定/稼働の今.md）。手で書かない（この道具だけが書く）。
- 動き：会話の記録（Claude Code の会話の .jsonl）の最後の時刻と、ファイルの更新時刻の新しい方で決める。
  3分以内＝🟢 進行中・30分未満＝⏸️ 停止 N分・30分以上＝💤 休止中 N分。
  記載（申し送りの状態）が待ちなのに動いていれば ⚠️ 不一致。
- 今・次・⏳：会話ごとの申し送りの「👀 今の状況」から1行ずつ（手で書かない）。
  案件の会話＝その案件フォルダの 人間⇔AI申し送り.md。役割の会話＝.system/役割/<名前>/今_<役割>.md（無ければ、作業役はその人のいちばん新しい案件の人間⇔AI申し送り.md）。
- 人が見る MD の決まり（短く・1行・時点なし・番号なし・属性なし）に合わせる。
使い方:
  python -I kadou_ima.py <作業フォルダ>          作り直す（中身が同じなら書かない）
  python -I kadou_ima.py <作業フォルダ> --show   書かずに出す
  python -I kadou_ima.py <作業フォルダ> --会話の名前 "省エネ相談役（太郎用）"   その会話の今の題名（お客様が付けた名前）を出す。
                                                 省エネホーム・Information は .system/会話の名前.md の ID から。取れなければ渡した名前のまま
  python -I kadou_ima.py --hook                  会話が終わるたび（Stop フック）。作業フォルダの外では何もしない。失敗しても会話は止めない
"""
import datetime
import glob
import json
import os
import re
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join("省エネ設定", "稼働の今.md")
BUSY_SEC = 180
DAYS = 3
TAIL = 262144
IMA_LEN = 20
FRAME = "## 👀 今の状況"
sys.path.insert(0, HERE)
import md_katachi  # noqa: E402

ROLE = re.compile(r"^(省エネ作業役|省エネ相談役)（(.+?)用）$")
CASE_NO = None


def shown(name):
    global CASE_NO
    try:
        if CASE_NO is None:
            sys.path.insert(0, HERE)
            import case_folder
            CASE_NO = case_folder.shown_name
        return CASE_NO(name)
    except Exception:
        return name


def find_work(d):
    d = os.path.abspath(d)
    while True:
        if os.path.isfile(os.path.join(d, "省エネ設定", "環境設定.md")):
            return d
        up = os.path.dirname(d)
        if up == d:
            return None
        d = up


def proj_dir(work):
    base = os.environ.get("CLAUDE_CONFIG_DIR") or os.path.join(os.path.expanduser("~"), ".claude")
    return os.path.join(base, "projects", re.sub(r"[^A-Za-z0-9]", "-", os.path.abspath(work)))


CACHE = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "shoene-kit", "kadou_titles.json")


def title_of(f, cache):
    """会話の題名（custom-title の最後の値）。大きさが同じなら控えを使い、増えた所だけ読む。"""
    return titles_of(f, cache)[0]


def titles_of(f, cache):
    """(今の題名, 役割の題名)。今の題名＝お客様がアプリで付けた（付け替えた）最後の題名。
    役割の題名＝題名の履歴の中の「省エネ作業役（〇〇用）」の形のもの（作るときにツールが付けた名前。付け替えても役割の会話と分かる）。"""
    size = os.path.getsize(f)
    c = cache.get(f)
    if c and len(c) < 3:
        c = None                 # 前の形の控え（役割の題名が無い）は読み直す
    if c and c[1] == size:
        return c[0], c[2]
    title = c[0] if c else ""
    role = c[2] if c else ""
    start = c[1] if (c and c[1] < size) else 0
    try:
        with open(f, "rb") as fh:
            fh.seek(start)
            for raw in fh:
                if b"custom-title" not in raw:
                    continue
                try:
                    d = json.loads(raw.decode("utf-8", "replace"))
                except ValueError:
                    continue
                if d.get("type") == "custom-title" and d.get("customTitle"):
                    title = d["customTitle"]
                    if ROLE.match(title.strip()):
                        role = title.strip()
    except OSError:
        pass
    cache[f] = [title, size, role]
    return title, role


def last_time(f):
    """終わりの 256KB から最後の user/assistant の時刻と、ファイルの更新時刻の新しい方。"""
    mt = datetime.datetime.fromtimestamp(os.path.getmtime(f))
    try:
        with open(f, "rb") as fh:
            fh.seek(0, 2)
            n = fh.tell()
            fh.seek(max(0, n - TAIL))
            tail = fh.read().decode("utf-8", "replace").split("\n")
    except OSError:
        return mt
    for line in reversed(tail):
        if '"timestamp"' not in line:
            continue
        try:
            d = json.loads(line)
        except ValueError:
            continue
        if d.get("type") in ("user", "assistant") and d.get("timestamp"):
            try:
                x = datetime.datetime.fromisoformat(d["timestamp"].replace("Z", "+00:00")).astimezone().replace(tzinfo=None)
            except ValueError:
                break
            return max(x, mt)
    return mt


def sessions(work, now):
    """会話ごと（役割の会話は役割ごと）に、いちばん新しい動きの時刻と、出す題名。{鍵: (時刻, 出す題名, 役割の題名)}"""
    since = (now - datetime.timedelta(days=DAYS)).timestamp()
    try:
        cache = json.load(open(CACHE, encoding="utf-8"))
    except (OSError, ValueError):
        cache = {}
    out = {}
    for f in glob.glob(os.path.join(proj_dir(work), "*.jsonl")):
        try:
            if os.path.getmtime(f) < since:
                continue
            t, role = titles_of(f, cache)
            t = t.strip()
        except OSError:
            continue
        if not t:
            continue
        x = last_time(f)
        key = role or t
        if key not in out or x > out[key][0]:
            out[key] = (x, t, role)
    try:
        os.makedirs(os.path.dirname(CACHE), exist_ok=True)
        json.dump({k: v for k, v in cache.items() if os.path.exists(k)}, open(CACHE, "w", encoding="utf-8"), ensure_ascii=False)
    except OSError:
        pass
    return out


def read(p):
    try:
        return open(p, encoding="utf-8-sig").read()
    except OSError:
        return ""


def frame(text):
    """「👀 今の状況」から 状態・今・次・待ち（最初の1件）を抜く。"""
    lines = text.splitlines()
    if FRAME not in lines:
        return None
    st = ima = tsugi = wait = ""
    in_wait = False
    for l in lines[lines.index(FRAME) + 1:]:
        s = l.strip()
        if s == "---" or (l.startswith("## ") and l != FRAME):
            break
        m = re.match(r"^\|\s*(📌\s*状態|🔧\s*今|➡️\s*次)\s*\|\s*(.*?)\s*\|$", s)
        if m:
            k, v = m.group(1), m.group(2)
            if "状態" in k:
                st = v
            elif "今" in k:
                ima = v
            else:
                tsugi = v
            continue
        if s.startswith("- ") and "**" in s:
            in_wait = "⏳" in s
            continue
        if in_wait and s.startswith("- ") and not wait:
            v = s[2:].strip()
            if v and v != "なし":
                wait = v
    return {"状態": st, "今": ima, "次": tsugi, "待ち": wait}


def newest_note(work, person):
    import basho
    notes = [os.path.join(c, "人間⇔AI申し送り.md") for c in basho.cases_of(work, person) if os.path.exists(os.path.join(c, "人間⇔AI申し送り.md"))]
    return max(notes, key=os.path.getmtime) if notes else None


def case_notes(work):
    """案件名（そのまま・番号を外した名）→ 人間⇔AI申し送り.md。"""
    out = {}
    import basho
    for p in basho.notes(work):
        n = os.path.basename(os.path.dirname(p))
        out.setdefault(n, p)
        out.setdefault(shown(n), p)
    return out


def info_for(work, title, cases):
    m = ROLE.match(title)
    if m:
        role = "作業役" if "作業役" in m.group(1) else "相談役"
        import basho
        p = os.path.join(basho.role_dir(work, m.group(2)), f"今_{role}.md")
        t = read(p) if os.path.exists(p) else ""
        f = (frame(t) or md_katachi.read_top(t)) if t else None  # 今はひな形の一覧のいちばん上の行（古い形は 👀 の枠）
        if f is None and role == "作業役":
            q = newest_note(work, m.group(2))
            f = frame(read(q)) if q else None
        return f
    p = cases.get(title) or cases.get(shown(title))
    return frame(read(p)) if p else None


def cut(s, n=IMA_LEN):
    s = re.sub(r"\s*\|\s*", "／", (s or "").replace("**", "").strip())
    return s if len(s) <= n else s[:n] + "…"


def row(title, x, now, f):
    sec = max(0, (now - x).total_seconds())
    mins = int(sec // 60)
    busy = sec <= BUSY_SEC
    if busy:
        lamp, ugoki = "🟢", "進行中 " + x.strftime("%H:%M")
    else:
        lamp = "💤" if mins >= 30 else "⏸️"
        ugoki = f"休止中 {mins}分" if mins >= 30 else f"停止 {mins}分"
    ima = tsugi = "－"
    if f:
        ima = cut(f["今"]) or "－"
        tsugi = ("⏳ " + cut(f["待ち"])) if f["待ち"] else (cut(f["次"]) or "－")
        waiting = "⏳" in f["状態"] or "待ち" in f["状態"]
        if busy and waiting:
            lamp, ugoki = "⚠️", ugoki + "・記載は待ち"
    return lamp, mins, f"| {lamp} | {shown(title)} | {ugoki} | {ima} | {tsugi} |"


def build(work, now=None):
    now = now or datetime.datetime.now()
    acts = sessions(work, now)
    cases = case_notes(work)
    # 作業役・相談役の会話だけを書く（Information・省エネホーム・案件の会話の行は書かない）
    # 出す名前は、お客様がアプリで付けた会話の題名（付け替えたら新しい題名）。題名が取れないときだけ役割の名前
    rows = [row(disp or role, x, now, info_for(work, role, cases)) for _k, (x, disp, role) in acts.items() if role]
    order = {"🟢": 0, "⚠️": 1, "⏸️": 2, "💤": 3}
    rows.sort(key=lambda r: (order.get(r[0], 9), r[1]))
    counts = {k: sum(1 for r in rows if r[0] == k) for k in ("🟢", "⚠️", "⏸️", "💤")}
    names = {"🟢": "進行中", "⚠️": "不一致", "⏸️": "停止", "💤": "休止中"}
    lines = ["# 📡 稼働の今", f"🕒 最終更新：{now.month}/{now.day} {now:%H:%M}", "",
             "| 印 | 意味 | 件数 |", "|---|---|---|"]     # 凡例と件数は1つの表（会社の形にそろえる：| 印 | 意味 | 件数 |）
    lines += [f"| {k} | {names[k]} | {counts[k]} |" for k in counts]
    lines += [f"| 📁 | 合計 | {len(rows)} |"]
    lines += ["", "---", "", "| | 会話 | 動き | 今 | 次・⏳ |", "|---|---|---|---|---|"]
    lines += [r[2] for r in rows] or ["| | （この3日に動いた会話はありません） | | | |"]
    lines += ["", f"<!-- この道具が書く（手で直さない）：会話の記録の時刻から。🟢＝{BUSY_SEC // 60}分以内・⏸️＝30分未満・💤＝30分以上 -->"]
    return "\n".join(lines) + "\n"


def write(work, text):
    p = os.path.join(work, OUT)
    old = read(p)
    strip = lambda t: re.sub(r"^🕒.*$", "", t, flags=re.M)
    if strip(old) == strip(text):
        return p, False
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    return p, True


def kaiwa_mei(work, name):
    """お客様に見せる会話の名前：その会話の今の題名（アプリで付けた・付け替えた名前）。取れなければ name のまま。
    役割の会話は題名の履歴で、省エネホーム・Information は .system/会話の名前.md の ID（会話の記録のファイル名）で見つける。"""
    name = (name or "").strip()
    try:
        cache = json.load(open(CACHE, encoding="utf-8"))
    except (OSError, ValueError):
        cache = {}
    best = None
    files = glob.glob(os.path.join(proj_dir(work), "*.jsonl"))
    if ROLE.match(name):
        for f in files:
            try:
                t, role = titles_of(f, cache)
                if role == name and t.strip():
                    x = os.path.getmtime(f)
                    if best is None or x > best[0]:
                        best = (x, t.strip())
            except OSError:
                continue
    else:
        sid = ""
        try:
            for ln in open(os.path.join(work, ".system", "会話の名前.md"), encoding="utf-8"):
                cells = [c.strip() for c in ln.strip().strip("|").split("|")]
                if len(cells) >= 3 and cells[0] == name:
                    sid = cells[2]
        except OSError:
            pass
        f = os.path.join(proj_dir(work), sid + ".jsonl") if sid else ""
        if f and os.path.exists(f):
            t = titles_of(f, cache)[0].strip()
            if t:
                best = (0, t)
    return best[1] if best else name


def main(argv):
    if "--会話の名前" in argv:
        i = argv.index("--会話の名前")
        w = find_work(argv[0] if argv and not argv[0].startswith("--") else os.getcwd()) or os.getcwd()
        print(kaiwa_mei(w, argv[i + 1] if i + 1 < len(argv) else ""))
        return 0
    if "--hook" in argv:
        try:
            try:
                d = json.loads(sys.stdin.read() or "{}")
            except ValueError:
                d = {}
            work = find_work(d.get("cwd") or os.getcwd())
            if work:
                write(work, build(work))
        except Exception:
            pass
        return 0
    if not argv:
        print(__doc__)
        return 2
    work = find_work(argv[0])
    if not work:
        print("作業フォルダ（初回設定をした所）が見つかりません：" + argv[0])
        return 2
    text = build(work)
    if "--show" in argv:
        sys.stdout.buffer.write(text.encode("utf-8"))
        return 0
    p, changed = write(work, text)
    print(("書き直した（出し直す）→ " if changed else "変わっていません（出し直さない）→ ") + p)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
