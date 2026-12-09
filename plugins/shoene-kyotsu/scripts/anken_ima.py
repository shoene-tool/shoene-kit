# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""案件の今：作業フォルダのすべての案件を1行ずつ並べた一覧（省エネ設定/案件の今.md）。手で書かない（この道具だけが書く）。

- 元：各案件フォルダの 人間⇔AI申し送り.md の「👀 今の状況」（📌 状態・🔧 今・⏳ 待ち・🟥 担当判断）と「📨 連絡の記録」。
- 左の印（1か所だけ）：🟥 担当判断 ＞ ☑️ 済み ＞ 💤 連絡なし（取引先からの最後の 📥 から7日以上）＞ 🟡 回答待ち ＞ ⏸️ 停止 ＞ 🟢 進行中。
- 凡例は表「| 印 | 意味 | 件数 |」（並び：進行中→回答待ち→連絡なし→担当判断→合計）。
- 一覧の列は「| | 案件 | 状態 | ⏳ |」（状態は1行・20字ほど・時点なし、⏳ は待ちの件数）。案件名は管理番号を外して物件名だけ。
- 下の「📝 案件詳細」は <details> で畳む（情報は消さない）。
- 並びは、よく動いている順（申し送りの中の日時つきの行のいちばん新しいものが上）。一覧も案件詳細も同じ順。
使い方:
  python -I anken_ima.py <作業フォルダ>          作り直す（🕒 の行を除いて中身が同じなら書かない）
  python -I anken_ima.py <作業フォルダ> --show   書かずに出す
"""
import datetime
import glob
import os
import re
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import case_folder as cf  # noqa: E402

OUT = os.path.join("省エネ設定", "案件の今.md")
NOTE = "人間⇔AI申し送り.md"
QUIET_DAYS = 7
STATE_LEN = 20
SQ, ZZZ, RED = chr(0x1F7E5), chr(0x1F4A4), chr(0x1F534)
ORDER = ["🟢", "🟡", ZZZ, SQ, "⏸️", "☑️"]
MEAN = {"🟢": "進行中", "🟡": "回答待ち", ZZZ: "連絡なし（7日以上）", SQ: "担当判断", "⏸️": "停止", "☑️": "済み"}


def read(p):
    try:
        return open(p, encoding="utf-8-sig").read()
    except OSError:
        return ""


def section_items(lines, start, head_word):
    """枠の中の「- 印 **見出し**」の下の項目（なし を除く）。"""
    out, on = [], False
    for l in lines[start:]:
        s = l.strip()
        if s == "---" or (l.startswith("## ") and l.strip() != cf.FRAME):
            break
        if s.startswith("- ") and "**" in s:
            on = head_word in s
            continue
        if on and s.startswith("- "):
            v = s[2:].strip()
            if v and v != "なし":
                out.append(v)
    return out


def parse(text):
    text = cf.strip_front(text)
    lines = text.splitlines()
    d = {"状態": "", "今": "", "次": "", "期日": "", "待ち": [], "判断": [], "注意": [], "frame": [], "受けた": None}
    if cf.FRAME in lines:
        i = lines.index(cf.FRAME)
        for l in lines[i + 1:]:
            s = l.strip()
            if s == "---" or (l.startswith("## ") and l != cf.FRAME):
                break
            d["frame"].append(l)
            m = re.match(r"^\|\s*(📌\s*状態|🔧\s*今|➡️\s*次|📅\s*(?:期日|納期))\s*\|\s*(.*?)\s*\|$", s)
            if m:
                k = m.group(1)
                key = "状態" if "状態" in k else "今" if "今" in k else "次" if "次" in k else "期日"
                d[key] = m.group(2)
        d["待ち"] = section_items(lines, i + 1, "待ち")
        d["判断"] = section_items(lines, i + 1, "判断")
        d["注意"] = section_items(lines, i + 1, "気をつけ")
    # 連絡の記録：取引先からの最後の 📥
    on = False
    for l in lines:
        if l.startswith("## "):
            on = "連絡の記録" in l
            continue
        if on and l.strip().startswith("|") and "📥" in l:
            m = re.search(r"(?:(\d{4})[-/年])?(\d{1,2})[-/月](\d{1,2})", l)
            if m:
                d["受けた"] = (int(m.group(1)) if m.group(1) else None, int(m.group(2)), int(m.group(3)))
    return d


def last_in(d, now):
    if not d["受けた"]:
        return None
    y, mo, da = d["受けた"]
    try:
        t = datetime.date(y or now.year, mo, da)
    except ValueError:
        return None
    if not y and t > now.date():  # 年の無い日付が先の日なら去年
        t = t.replace(year=t.year - 1)
    return (now.date() - t).days


def lamp(d, now):
    st = d["状態"]
    if d["判断"] or SQ in st or "判断" in st:
        return SQ
    if "☑️" in st or "✅" in st or "済み" in st:
        return "☑️"
    days = last_in(d, now)
    if days is not None and days >= QUIET_DAYS:
        return ZZZ
    if "⏳" in st or "🟡" in st or "待ち" in st:
        return "🟡"
    if "⏸️" in st or "停止" in st:
        return "⏸️"
    return "🟢"


def short(s, n=STATE_LEN):
    s = cf.JITEN_PAREN.sub("", s or "")
    s = cf.JITEN.sub("", s).replace("**", "").strip()
    return s if len(s) <= n else s[:n] + "…"


DATED = re.compile(r"(?:(\d{4})[-/年])?(\d{1,2})[-/月](\d{1,2})日?(?:\s+(\d{1,2}):(\d{2}))?")


def last_dated(text, now, fallback):
    """申し送りの中の日時つきの行（最終更新・連絡の記録・AI から人へ など）のいちばん新しい時刻。無ければ fallback。"""
    best = None
    for l in text.splitlines():
        if not (l.startswith("🕒") or l.lstrip().startswith(("|", "- "))):
            continue
        for m in DATED.finditer(l):
            y, mo, da, hh, mm = m.groups()
            try:
                t = datetime.datetime(int(y) if y else now.year, int(mo), int(da), int(hh or 0), int(mm or 0))
            except ValueError:
                continue
            if not y and t > now + datetime.timedelta(days=1):  # 年の無い日付が先の日なら去年
                t = t.replace(year=t.year - 1)
            if t <= now + datetime.timedelta(days=1) and (best is None or t > best):
                best = t
    return best or fallback


def cases(work):
    out = []
    import basho
    for p in sorted(basho.notes(work), key=lambda q: os.path.basename(os.path.dirname(q))):
        case = os.path.dirname(p)
        person = basho.owner(case) or "－"
        text = read(p)
        d = parse(text)
        d["動いた"] = last_dated(text, datetime.datetime.now(), datetime.datetime.fromtimestamp(os.path.getmtime(p)))
        out.append((cf.shown_name(os.path.basename(case)), person, d))
    return out


def build(work, now=None):
    now = now or datetime.datetime.now()
    rows = []
    for name, person, d in cases(work):
        lp = lamp(d, now)
        state = short(d["今"]) or short(re.sub(r"^\W+", "", d["状態"])) or "－"
        days = last_in(d, now)
        if lp == ZZZ and days is not None:
            state = short(f"連絡なし {days}日・" + state)
        rows.append((lp, name, person, state, d))
    rows.sort(key=lambda r: (r[4]["動いた"], r[1]), reverse=True)  # よく動いている順（日時つきの行のいちばん新しいものが上）
    cnt = {k: sum(1 for r in rows if r[0] == k) for k in ORDER}
    L = ["# 📋 案件の今", f"🕒 最終更新：{now.month}/{now.day} {now:%H:%M}", "",
         "| 印 | 意味 | 件数 |", "|---|---|---|"]
    for k in ["🟢", "🟡", ZZZ, SQ]:
        L.append(f"| {k} | {MEAN[k]} | {cnt[k]} |")
    for k in ["⏸️", "☑️"]:
        if cnt[k]:
            L.append(f"| {k} | {MEAN[k]} | {cnt[k]} |")
    L += [f"| 📁 | 合計 | {len(rows)} |", "", "---", "", "| | 案件 | 状態 | ⏳ |", "|---|---|---|---|"]
    L += [f"| {lp} | {name} | {state} | {len(d['待ち']) or ''} |" for lp, name, person, state, d in rows] \
        or ["| | （案件はまだありません） | | |"]
    L += ["", "---", "", "## 📝 案件詳細", "", "<details><summary>開く</summary>", ""]
    for lp, name, person, state, d in rows:
        L += [f"### {lp} {name}（{person}）", ""]
        body = [l for l in d["frame"] if not l.startswith("🕒")]
        txt = "\n".join(body).strip()
        txt = cf.tidy(txt)[0].strip() if txt else ""  # 見る用と同じ決まり（🔴→🟥・💤、✅→☑️、時点を外す）
        L += [txt or "（「👀 今の状況」がありません）", ""]
    L += ["</details>", "", "<!-- この道具（anken_ima.py）が書く。手で直さない。元は各案件の 人間⇔AI申し送り.md -->"]
    return "\n".join(L) + "\n"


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


def main(argv):
    if not argv:
        print(__doc__)
        return 2
    work = cf.find_work(argv[0])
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
