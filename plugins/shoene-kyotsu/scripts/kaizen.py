# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""品質向上のための情報提供（改善メモ）への協力の同意と、止まった場面の記録（ベータ版）。

使い方:
  python -I "<このファイルの場所>" "<作業フォルダ>"           同意の画面を開いてすぐ戻る（Claude が実行してよい。答えるのはご本人）
  python -I "<このファイルの場所>" --status                   答えを表示する（協力する／協力しない／まだ）
  python -I "<このファイルの場所>" --okuranai                 送らない設定に変える（ご本人が「送らないようにして」「やめる」と言ったときに Claude が実行してよい。--yameru も同じ）
  python -I "<このファイルの場所>" --hikae "<作業フォルダ>" --種類 根拠|メーカー|その他 --名前 "<資料の名前>" [--url "<公開のURL>"] [--メモ "<何に使いたかったか>"]
        使いたかったのにツールに入っていなかった資料（引用したかった根拠・メーカーの公式ページなど）を控える（Claude が実行する）

- 協力は任意。協力しなくても、ツールはそのまま使える（作業は止めない）。
- 答えは この PC の %USERPROFILE%/.claude/shoene-kit/情報提供の同意.json（人ごと・PC ごと）。Claude は作る・書き換えることができない
  （license_guard.py が止める）。「協力する」を選べるのはご本人だけ（画面のボタン）。「送らない」に変えるのは --okuranai（--yameru）でもできる。
- 協力するを選んだ人の分だけ、ツールが作業を止めたとき（段の止め・導入確認・人数など）に、
  いつ・どの止め・ツールの文（パスと数字は取りのぞく）を 作業フォルダ/省エネ設定/改善メモ/止まった記録.jsonl に貯める。
- 同じく協力するの人だけ、使いたかったのにツールに入っていなかった資料（資料の名前・公開の URL・何に使いたかったか）を
  作業フォルダ/省エネ設定/改善メモ/使いたかった資料.jsonl に貯める（配布元がアップデートで足すため。送るときは必ず含める）。
- 同意は最初の1回だけ。同意した方の分は、月に1回、起動のときに naoshi.py okuru が裏で自動で配布元に送る（毎回の確かめはしない）。
  送る直前にもう一度機械で取りのぞき、送った中身は 省エネ設定/改善メモ/送った控え/ に残す（naoshi.py hikae で見られる）。
- 直しの形（お客様が AI の文を直したときの言い回しのくせ）は naoshi.py kiroku が 直しの形.jsonl に控える（協力するの人だけ）。
"""
import datetime
import hashlib
import json
import os
import re
import socket
import subprocess
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))

AGREE_VERSION = "2026-12-08b"  # 同意は1回・そのあとは月に1回自動で送る・いつでも「送らない」に変えられる・送った控えを残す（答え直してもらう）
AGREE_TEXT = [
    "配布元は、ベータ版をお使いの皆さまに、ツールを良くするための情報（改善メモ）のご提供をお願いしています。"
    "ご協力は任意です。ご協力いただかなくても、ツールはそのままお使いいただけます。",
    "1．ご提供いただくもの：ツールが止まった・間違えた場面（ツールが出した文）、"
    "AI が作った文をお客様が直したときの直し方の形（言い回しのくせや決まり。例：「です・ます」にそろえる。次からは AI が先にあてます）、"
    "引用したかったのにツールに入っていなかった根拠やメーカーの公式ページなど（資料の名前・公開されている URL・何に使いたかったか。アップデートで足すためです）、"
    "ツールの版と、送り主のしるし（PC ごとに作るでたらめの番号。お名前・メールとは結びつけません）。",
    "2．ご提供いただかないもの：図面・PDF・画面の写真などのファイル、物件名・住所、施主・設計者・取引先などのお名前や連絡先、"
    "面積・寸法・計算結果などの案件の数値、作業フォルダの場所、ライセンスキー。",
    "3．送り方：「協力する」を押すと、本日から上の 1 の情報を作業フォルダに貯め、月に 1 回、ツールが自動で配布元に送ります（毎回の確かめはありません。お伺いするのはこの 1 回だけです）。"
    "貯める前と送る直前に、ツールが 2 のものを機械で探して取りのぞき、取りのぞけない行は貯めません・送りません。"
    "送った中身は、作業フォルダの「省エネ設定／改善メモ／送った控え」に残し、いつでもご覧いただけます（Claude に「送った改善メモを見せて」と頼んでも見られます）。",
    "4．秘密の扱い：配布元は、いただいた情報を秘密として扱い、ツールを良くするためだけに使います。第三者には渡しません。"
    "公表するときは、どの事務所からかが分からない形にします。いただいた情報は、ベータ版が終わってから 1 年以内に消します。",
    "5．送らないに変える・消す：あとからいつでも、Claude に「改善メモを送らないようにして」と頼めば、送らない設定に変わります（そのあとは貯めません・送りません。ツールはそのまま使えます）。"
    "前に送ったものを消してほしいときは、配布元のお問い合わせ先にご連絡ください。",
    "6．いただいた情報をもとにツールに入れた手順は、新しい版として、ツールをお使いの皆さまにお届けします。",
]
YES, NO = "協力する", "協力しない"
LOG_DIR = ("省エネ設定", "改善メモ")
LOG_NAME = "止まった記録.jsonl"
_NP = r"[^\s「」（）()、。:：→<>]"
PATH_RE = re.compile(r"[A-Za-z]:[\\/]" + _NP + "*|" + _NP + "*[\\/]" + _NP + "*")
NUM_RE = re.compile(r"\d+(?:[.,]\d+)?")


def record_path():
    return os.path.join(os.path.expanduser("~"), ".claude", "shoene-kit", "情報提供の同意.json")


def text_hash():
    return hashlib.sha256("\n".join(AGREE_TEXT).encode("utf-8")).hexdigest()[:16]


def status():
    """"協力する"／"協力しない"／""（まだ答えていない・お願いの文が新しくなった・記録が読めない）。"""
    try:
        r = json.load(open(record_path(), encoding="utf-8"))
    except Exception:
        return ""
    if r.get("版") != AGREE_VERSION or r.get("中身") != text_hash():
        return ""
    a = r.get("答え")
    return a if a in (YES, NO) else ""


def save(answer, how):
    rec = {"版": AGREE_VERSION, "中身": text_hash(), "お願いの文": AGREE_TEXT, "答え": answer,
           "日時": datetime.datetime.now().isoformat(timespec="seconds"), "PC": socket.gethostname(), "答え方": how}
    p = record_path()
    os.makedirs(os.path.dirname(p), exist_ok=True)
    json.dump(rec, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def command_line(work):
    return f'python -I "{os.path.abspath(__file__)}" "{os.path.abspath(work)}"'


def local_names(work):
    """この作業フォルダの担当者のフォルダ名と案件フォルダ名（記録から取りのぞくため）。[(名前, 置きかえ)]"""
    out = []
    try:
        sys.path.insert(0, HERE)
        import basho
        out += [(n, "〈担当〉") for n in basho.role_names(work)]
        out += [(os.path.basename(c), "〈案件〉") for c in basho.cases(work)]
        for n, c in basho.old_cases(work):
            out.append((n, "〈担当〉"))
    except Exception:
        pass
    return sorted({x for x in out if len(x[0]) >= 2}, key=lambda x: -len(x[0]))


def scrub(text, names=()):
    """案件名・担当者名・パス・数字を取りのぞき、長さを切る（送る前には次の版でもう一度取りのぞく）。"""
    t = str(text)
    for n, rep in names:
        t = t.replace(n, rep)
    t = PATH_RE.sub("〈場所〉", t)
    t = NUM_RE.sub("#", t)
    return re.sub(r"\s+", " ", t).strip()[:300]


def log_stop(work, kind, text, tool=""):
    """協力するの人だけ、止まった場面を手元に 1 行貯める。どんな失敗でも何もせずに戻る（作業を止めない）。"""
    try:
        if status() != YES:
            return
        d = os.path.join(work, *LOG_DIR)
        os.makedirs(d, exist_ok=True)
        p = os.path.join(d, LOG_NAME)
        body = scrub(text, local_names(work))
        try:
            with open(p, encoding="utf-8") as f:
                last = f.readlines()[-1:]
            if last and json.loads(last[0]).get("文") == body:
                return  # 同じ止めが続いたときは 1 回だけ
        except Exception:
            pass
        ver = plugin_version()
        rec = {"日時": datetime.datetime.now().isoformat(timespec="minutes"), "止め": kind, "道具": re.sub(r"[^A-Za-z_]", "", tool)[:40],
               "版": ver, "文": body}
        with open(p, "a", encoding="utf-8", newline="\n") as f:
            f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except Exception:
        return


WANT_NAME = "使いたかった資料.jsonl"
WANT_KINDS = ("根拠", "メーカー", "その他")
URL_RE = re.compile(r"^https?://([A-Za-z0-9.-]+\.[A-Za-z]{2,})(?::\d+)?(/[^\s?#]*)?", re.I)
LOCAL_HOST = re.compile(r"(^|\.)(localhost|local|lan|internal|intra|corp)$|^\d+(\.\d+){3}$", re.I)


def clean_url(url):
    """公開の http(s) の URL だけ。? と # のうしろ（人や案件の情報が入ることがある）は捨てる。社内・手元の URL は ""。"""
    m = URL_RE.match(str(url or "").strip())
    if not m or LOCAL_HOST.search(m.group(1)):
        return ""
    return ("https://" if url.strip().lower().startswith("https") else "http://") + m.group(1).lower() + (m.group(2) or "/")


def scrub_name(text, names=()):
    """資料の名前：案件名・担当者名・パスは取りのぞく。資料の名前の数字（告示の号・版の年）は残す。"""
    t = str(text)
    for n, rep in names:
        t = t.replace(n, rep)
    t = PATH_RE.sub("〈場所〉", t)
    return re.sub(r"\s+", " ", t).strip()[:120]


def log_want(work, kind, name, url="", memo=""):
    """協力するの人だけ、使いたかった資料を手元に 1 行貯める。戻り値：控えた／協力しない人なので控えない／… の文。"""
    if status() != YES:
        return "控えていません（品質向上の情報提供に協力していないため。協力しなくてもツールはそのまま使えます）。"
    names = local_names(work)
    rec = {"日時": datetime.datetime.now().isoformat(timespec="minutes"),
           "種類": kind if kind in WANT_KINDS else "その他",
           "名前": scrub_name(name, names), "URL": clean_url(url), "メモ": scrub(memo, names)[:200], "版": plugin_version()}
    if not rec["名前"] and not rec["URL"]:
        return "控えていません（資料の名前か URL が要ります）。"
    d = os.path.join(work, *LOG_DIR)
    os.makedirs(d, exist_ok=True)
    p = os.path.join(d, WANT_NAME)
    try:
        for line in open(p, encoding="utf-8"):
            r = json.loads(line)
            if (r.get("名前"), r.get("URL")) == (rec["名前"], rec["URL"]):
                return "もう控えてあります（同じ資料）。"
    except Exception:
        pass
    with open(p, "a", encoding="utf-8", newline="\n") as f:
        f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    return "控えました（使い始めてから 1 か月後に配布元に送り、アップデートで足すかを決めます）：" + (rec["名前"] or rec["URL"])


def plugin_version():
    try:
        return json.load(open(os.path.join(os.path.dirname(HERE), ".claude-plugin", "plugin.json"), encoding="utf-8"))["version"]
    except Exception:
        return ""


# ---- 画面 ----
def run_gui():
    import tkinter as tk
    from tkinter import messagebox, ttk

    root = tk.Tk()
    root.title("省エネ計算 自動ツール（ベータ版）　品質向上のための情報提供のお願い")
    font = ("Yu Gothic UI", 11)
    bold = ("Yu Gothic UI", 12, "bold")
    root.geometry("820x640")
    root.attributes("-topmost", True)
    root.after(1500, lambda: root.attributes("-topmost", False))
    body = ttk.Frame(root, padding=16)
    body.pack(fill="both", expand=True)
    tk.Label(body, text="品質向上のための情報提供についてのお願い（この PC を使う方ご本人が答えてください）", font=bold,
             justify="left", anchor="w", wraplength=780).pack(fill="x", pady=(0, 8))
    for t in AGREE_TEXT:
        tk.Label(body, text=t, font=font, justify="left", anchor="w", wraplength=780).pack(fill="x", pady=(0, 6))
    now = status()
    if now:
        tk.Label(body, text=f"今の答え：{now}（選び直せます）", font=font, fg="#1565c0", anchor="w").pack(fill="x", pady=(4, 0))

    def answer(a):
        q = ("上の内容に同意し、情報のご提供に協力します。よろしいですか？" if a == YES
             else "協力しないを選びます。ツールはそのまま使えます。よろしいですか？")
        if not messagebox.askyesno("情報提供", q, parent=root):
            return
        save(a, "画面")
        messagebox.showinfo("情報提供", ("ご協力ありがとうございます。" if a == YES else "承りました。") +
                            "\nClaude の画面に戻って「情報提供に答えた」と伝えてください。", parent=root)
        root.destroy()

    foot = ttk.Frame(root, padding=10)
    foot.pack(fill="x")
    tk.Button(foot, text="今は答えない", font=font, width=12, command=root.destroy).pack(side="right", padx=(8, 0))
    tk.Button(foot, text="今は協力しない（ツールはそのまま使えます）", font=font, command=lambda: answer(NO)).pack(side="right", padx=(8, 0))
    tk.Button(foot, text="同意して協力する", font=bold, bg="#1565c0", fg="white", command=lambda: answer(YES)).pack(side="right")
    root.app = {"answer": answer}
    return root


def open_window():
    exe = sys.executable
    w = os.path.join(os.path.dirname(exe), "pythonw.exe")
    if os.name == "nt" and os.path.exists(w):
        exe = w
    flags = 0x00000008 | 0x00000200 if os.name == "nt" else 0
    subprocess.Popen([exe, "-I", os.path.abspath(__file__), "--gui"], creationflags=flags, close_fds=True)


def main():
    a = sys.argv[1:]
    if "--status" in a:
        print("【情報提供】" + (status() or "まだ答えていない"))
        return
    if "--yameru" in a or "--okuranai" in a:
        save(NO, "送らないに変える（Claude がご本人の言葉で実行）")
        print("【情報提供】送らない設定に変えました。これからは貯めません・送りません（ツールはそのまま使えます）。"
              "前に貯めた記録と送った控えは 省エネ設定/改善メモ/ にあります（消してかまいません）。もう一度協力するときは、同意の画面から選び直せます。")
        return
    if "--hikae" in a:
        def opt(k):
            return a[a.index(k) + 1] if k in a and a.index(k) + 1 < len(a) else ""
        work = opt("--hikae")
        if not work or not os.path.isdir(work):
            sys.exit("【控え】作業フォルダが見つかりません：--hikae のあとに作業フォルダを書いてください。")
        print("【控え】" + log_want(work, opt("--種類"), opt("--名前"), opt("--url"), opt("--メモ")))
        return
    if "--gui" in a:
        root = run_gui()
        root.mainloop()
        return
    if not a:
        sys.exit(__doc__)
    try:
        import tkinter  # noqa: F401
    except Exception:
        sys.exit("この PC では画面を開けません。協力するかは、配布元にメールでお知らせください（協力しなくてもツールは使えます）。")
    open_window()
    print("情報提供のお願いの画面を開きました。ご本人に、画面のボタンで答えてもらってください（Claude は代わりに答えない。協力は任意）。")


if __name__ == "__main__":
    main()
