# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""導入確認：使う道具がそろっているかの確認と、同意事項への回答（利用者ご本人が画面のボタンで答える）。

使い方:
  python -I "<このファイルの場所>" "<作業フォルダ>"
      導入確認の画面（ウィンドウ）を開いてすぐ戻る（Claude が実行してよい）。答えるのは利用者ご本人で、
      「はい／いいえ」「同意する／同意しない」をボタンで選ぶ。全部そろって全部に同意したときだけ記録する。
  python -I "<このファイルの場所>" --status "<作業フォルダ>"  終わっているかを表示する（Claude も使う）
  python "<このファイルの場所>" --console "<作業フォルダ>"  画面が開けない PC 向け。ご本人が PowerShell で数字を入力して答える

記録は この PC の %USERPROFILE%/.claude/shoene-kit/導入確認.json（作業フォルダには置かない。人ごと・PC ごと）。
同意事項が変わったとき（同意の版が上がったとき）は、もう一度答えてもらう。
Claude（AI）は画面のボタンを押さない・代わりに答えない（ご本人の確認と同意が要るため）。
表示名（事務所名など）も、まだ決まっていなければこの画面で決める（作業フォルダごとに 1 回。あとからツールの中では変えられない。hyoujimei.py）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import datetime
import hashlib
import importlib.util
import json
import os
import shutil
import socket
import subprocess
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import license_check  # noqa: E402
import hyoujimei  # noqa: E402

CONSENT_VERSION = "2026-12-08b"
CONSENT = [
    "このツールはベータ版（試しに使っていただく版）です。思わぬ誤りや、途中で止まることがあると分かったうえで使います。AI が作ったもの（拾い図・集計表・根拠資料・計算結果）は、必ず人が確かめてから使います。",
    "拾い図・集計表・計算結果・提出する書類は、最後に担当者ご本人が確かめ、責任を持ちます。AI の結果を確かめずにそのまま提出しません。",
    "Claude のアカウントは 1 人に 1 つです。アカウントを人と共有しません。",
    "契約の人数を超えて、担当者（省エネ作業役・省エネ相談役）を登録しません。",
    "ツールのファイル・設定・役割のファイルを書き換えません。止まる仕組みを外したり、くぐり抜けたりしません。",
    "PC の日付を変えて、お試しや契約の期限を延ばしません。",
    "ご契約で使う権利を、事務所の外の人に使わせません。ツールを写して、事務所の外で使わせたり配ったりしません。",
    "案件の情報（図面・物件名・施主・寸法・計算結果など）は、計算プログラム（建築研究所の WEBプログラム）と、事務所がふだん使っているサービスのほかには入れません。",
    "改善メモは、最初の同意の画面で協力すると決めたときだけ、月に1回ツールが自動で配布元に送ります（いつでも「送らない」に変えられます）。案件名・人名・案件の数値・図面は送りません。",
    "Claude の利用料は、このツールの料金とは別に、Anthropic 社との契約でかかります。",
    "配布元が定める利用規約に従います。分からない点は、使う前に配布元に問い合わせます。",
]
ASK_TOOLS = [
    ("Claude の有料プラン（Pro 以上。Team の席でもよい）に入っていますか？", "Claude の有料プランに入る"),
    ("Google Chrome に Claude in Chrome（拡張機能）を入れて、Claude デスクトップアプリとつなぎましたか？", "Claude in Chrome を入れて、Claude デスクトップアプリとつなぐ"),
    ("DXF を開ける CAD（Jw_cad など。今お使いの CAD でよい）が、この PC で使えますか？", "DXF を開ける CAD を用意する（Jw_cad など）"),
]
HOWTO = "入れ方は、Claude に「必要な道具の入れ方を教えて」と頼むと案内します。そろってから、もう一度導入確認をしてください。"
PDFX = [r"C:\Program Files\Tracker Software\PDF Editor\PDFXEdit.exe",
        r"C:\Program Files (x86)\Tracker Software\PDF Editor\PDFXEdit.exe",
        r"C:\Program Files\Tracker Software\PDF Editor\PDFXEdit10.exe"]


def pdfx_registry():
    """好きな場所に入れた PDF-XChange Editor の場所を、Windows の登録（App Paths）から探す（無ければ ""）。"""
    if os.name != "nt":
        return ""
    import winreg
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for name in ("PDFXEdit.exe", "PDFXEdit10.exe", "PDFXEdit9.exe"):
            try:
                with winreg.OpenKey(root, "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\" + name) as k:
                    p = str(winreg.QueryValue(k, None) or "").strip().strip('"')
                if p and os.path.exists(p):
                    return p
            except OSError:
                pass
    return ""


def pdfx_store():
    """Microsoft Store 版の PDF-XChange Editor が入っていれば、そのパッケージの名前（無ければ ""）。
    Store 版は WindowsApps の中に入り、場所を開けないので、Windows の「入っているアプリの一覧」で確かめる。Lite は数えない。"""
    if os.name != "nt":
        return ""
    ps = ("Get-AppxPackage | Where-Object { ($_.Name + ' ' + $_.Publisher) -match 'PDF-?XChange|Tracker ?Software' "
          "-and $_.Name -notmatch 'Lite' } | Select-Object -First 1 -ExpandProperty Name")
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                           capture_output=True, timeout=30)
        return r.stdout.decode("cp932", "replace").strip()
    except (OSError, subprocess.SubprocessError):
        return ""


# ---- 記録 ----
def record_path():
    return os.path.join(os.path.expanduser("~"), ".claude", "shoene-kit", "導入確認.json")


def consent_hash():
    return hashlib.sha256("\n".join(CONSENT).encode("utf-8")).hexdigest()[:16]


def status(work=None):
    """終わっていれば ""、まだなら理由を返す。work を渡すと、表示名が決まっているかも見る。"""
    why = pc_status()
    if why or not work:
        return why
    lic, _ = license_check.read_license(work)
    return hyoujimei.status(work, lic) if lic else ""


def pc_status():
    """この PC・この人の導入確認（道具と同意）が終わっていれば ""。"""
    p = record_path()
    if not os.path.exists(p):
        return "この PC の導入確認（道具の確認と同意事項への回答）がまだ"
    try:
        r = json.load(open(p, encoding="utf-8"))
    except Exception:
        return "導入確認の記録が読めない（もう一度、導入確認をする）"
    if r.get("同意の版") != CONSENT_VERSION or r.get("同意の中身") != consent_hash():
        return "同意事項が新しくなったので、もう一度答えてもらう必要がある"
    return ""


def save_record(name, lic, how):
    rec = {"同意の版": CONSENT_VERSION, "同意の中身": consent_hash(), "同意事項": CONSENT, "名前": name,
           "日時": datetime.datetime.now().isoformat(timespec="seconds"), "PC": socket.gethostname(),
           "顧客": lic.get("顧客", ""), "道具": "そろっている", "答え方": how}
    p = record_path()
    os.makedirs(os.path.dirname(p), exist_ok=True)
    json.dump(rec, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def command_line(work):
    """Claude が実行する 1 行（画面を開くだけ。答えるのはご本人）。"""
    return f'python -I "{os.path.abspath(__file__)}" "{os.path.abspath(work)}"'


# ---- 道具の確認（自動で調べるもの） ----
def env_value(work, key):
    p = os.path.join(work, "省エネ設定", "環境設定.md")
    if not os.path.exists(p):
        return ""
    for line in open(p, encoding="utf-8"):
        if key in line and "`" in line:
            v = line.split("`")[1]
            return "" if "ここに" in v else v
    return ""


PARTS = (("fitz", "pymupdf"), ("yaml", "pyyaml"), ("openpyxl", "openpyxl"), ("docx", "python-docx"))


def pre_checks(work):
    """導入確認の画面を開く前にそろえるもの（Claude がそろえられるもの）。足りないものの案内の文のリスト（無ければ空）。"""
    out = []
    miss = [n for m, n in PARTS if importlib.util.find_spec(m) is None]
    if miss:
        out.append("Python の部品が足りない（" + "・".join(miss) + "）。利用者に「ツールが使う Python の部品を入れます。インターネットから公式の部品を落として入れるだけで、ほかは変えません」と説明してから、"
                   f"次の 1 行を実行する（利用者が「許可」を押す）：python -m pip install {' '.join(miss)}")
    pdfx = env_value(work, "PDF-XChange")
    if not ((pdfx and os.path.exists(pdfx)) or any(os.path.exists(x) for x in PDFX) or pdfx_store()):
        reg = pdfx_registry()
        if reg:
            out.append(f"PDF-XChange Editor はふつうと違う場所に入っている：{reg}。省エネ設定/環境設定.md の PDF-XChange Editor の欄にこの場所を書く")
        else:
            out.append("PDF-XChange Editor が見つからない。利用者に、入っているか（入れた場所か Microsoft Store 版か）を聞き、入っていれば 省エネ設定/環境設定.md に場所（Store 版は `ストア版`）を書く。"
                       "入っていなければ、shoene-setup の references/必要な道具と入れ方.md の手順で入れ方を案内する")
    return out


def auto_checks(work, plans):
    """[(OK か, 名前, 入れ方)]"""
    res = []
    res.append((sys.version_info >= (3, 9), f"Python 3.9 以上（今は {sys.version.split()[0]}）", "python.org から Python を入れ直す"))
    miss = [n for m, n in (("fitz", "pymupdf"), ("yaml", "pyyaml"), ("openpyxl", "openpyxl"), ("docx", "python-docx")) if importlib.util.find_spec(m) is None]
    res.append((not miss, "Python の部品（pymupdf・pyyaml・openpyxl・python-docx）", "Claude に「部品を入れて」と頼む（Claude が説明してから入れます。「許可」を押すだけ）"))
    res.append((shutil.which("git") is not None, "Git for Windows", "git-scm.com から入れる"))
    fonts = os.environ.get("HIROI_FONT_DIR", r"C:\Windows\Fonts")
    res.append((os.path.exists(os.path.join(fonts, "YuGothM.ttc")), "游ゴシック（Windows に入っている文字）", "Windows の設定 → フォント で游ゴシックを確かめる"))
    pdfx = env_value(work, "PDF-XChange")
    found = (pdfx and os.path.exists(pdfx)) or any(os.path.exists(x) for x in PDFX) or bool(pdfx_registry()) or bool(pdfx_store())
    res.append((bool(found), "PDF-XChange Editor（Lite ではなく Editor。Microsoft Store 版でもよい）",
                "開発元の公式サイトか Microsoft Store から入れる。別の場所に入れたときは 環境設定.md に場所を書く（Store 版は `ストア版` と書く）"))
    if "非住宅" in plans:
        ok = False
        if os.name == "nt":
            try:
                import winreg
                winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application"))
                ok = True
            except OSError:
                ok = False
        res.append((ok, "Excel（非住宅プランで使う）", "Microsoft 365 の Excel を入れる"))
    return res


def judge(autos, tool_answers, consent_answers, name):
    """答えを確かめる。(記録してよいか, 利用者に見せる文) を返す。
    tool_answers・consent_answers は "はい"/"いいえ"/"同意する"/"同意しない"/""（まだ）。"""
    lack = [f"・{n} → {h}" for ok, n, h in autos if not ok]
    lack += [f"・{todo}" for (q, todo), a in zip(ASK_TOOLS, tool_answers) if a == "いいえ"]
    left = sum(1 for a in tool_answers if not a) + sum(1 for a in consent_answers if not a)
    if left:
        return False, f"まだ答えていない質問が {left} 個あります。"
    if lack:
        return False, "足りない道具があります。\n" + "\n".join(lack) + "\n\n" + HOWTO
    if any(a == "同意しない" for a in consent_answers):
        return False, "同意いただけない項目があるため、このツールはお使いいただけません。\n分からない点は、配布元にお問い合わせください。"
    if not name.strip():
        return False, "最後に、この PC を使う方のお名前を入れてください。"
    return True, ""


# ---- 画面（ボタンで答える） ----
def run_gui(work):
    import tkinter as tk
    from tkinter import messagebox, ttk

    lic, why = license_check.read_license(work)
    root = tk.Tk()
    root.title("省エネ計算 自動ツール（ベータ版）　導入確認")
    if not lic:
        root.withdraw()
        messagebox.showerror("導入確認", f"先にライセンスキーを置いてください。\n（{why}）")
        root.destroy()
        return
    office, nst = hyoujimei.get(work, lic)
    need_pc = bool(pc_status())
    need_name = nst == "まだ"
    if nst == "書き換え" or not (need_pc or need_name):
        root.withdraw()
        messagebox.showinfo("導入確認", hyoujimei.status(work, lic) or "導入確認は済んでいます。Claude の画面に戻ってください。")
        root.destroy()
        return
    autos = auto_checks(work, lic.get("プラン", [])) if need_pc else []
    font = ("Yu Gothic UI", 11)
    bold = ("Yu Gothic UI", 12, "bold")
    root.geometry("820x760")
    root.attributes("-topmost", True)
    root.after(1500, lambda: root.attributes("-topmost", False))

    outer = ttk.Frame(root)
    outer.pack(fill="both", expand=True)
    canvas = tk.Canvas(outer, highlightthickness=0)
    bar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    body = ttk.Frame(canvas, padding=16)
    body.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0, 0), window=body, anchor="nw")
    canvas.configure(yscrollcommand=bar.set)
    canvas.pack(side="left", fill="both", expand=True)
    bar.pack(side="right", fill="y")
    root.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))

    def label(parent, text, f=font, fg=None, pady=(0, 2)):
        w = tk.Label(parent, text=text, font=f, justify="left", anchor="w", wraplength=740, fg=fg or "black")
        w.pack(fill="x", pady=pady)
        return w

    label(body, "省エネ計算 自動ツールを使い始める前に、次の質問にお答えください（この PC を使う方ご本人が答えてください）。", font, pady=(0, 4))
    label(body, "この版はベータ版です。AI が作ったもの（拾い図・集計表・根拠資料・計算結果）は、必ず人が確かめてから使ってください。", font, fg="#c62828", pady=(0, 10))
    tool_vars, consent_vars, name_var = [], [], tk.StringVar()
    sec = iter("123456")
    if need_pc:
        label(body, f"【{next(sec)}】使う道具の確認", bold, pady=(4, 4))
    for ok, n, h in autos:
        label(body, ("　✔ そろっています　" if ok else "　✖ 足りません　　") + n + ("" if ok else f"\n　　　→ {h}"),
              font, fg=("#1a7f37" if ok else "#c62828"))
    for q, _ in (ASK_TOOLS if need_pc else []):
        fr = ttk.Frame(body)
        fr.pack(fill="x", pady=(8, 0))
        label(fr, "・" + q)
        v = tk.StringVar(value="")
        row = ttk.Frame(fr)
        row.pack(anchor="w", padx=24)
        for t in ("はい", "いいえ"):
            tk.Radiobutton(row, text=t, value=t, variable=v, font=font, tristatevalue="（まだ）").pack(side="left", padx=(0, 20))
        tool_vars.append(v)

    if need_pc:
        label(body, f"【{next(sec)}】同意事項（1 つずつ読んで、選んでください）", bold, pady=(18, 4))
    for i, c in enumerate(CONSENT if need_pc else [], 1):
        fr = ttk.Frame(body)
        fr.pack(fill="x", pady=(8, 0))
        label(fr, f"{i}．{c}")
        v = tk.StringVar(value="")
        row = ttk.Frame(fr)
        row.pack(anchor="w", padx=24)
        for t in ("同意する", "同意しない"):
            tk.Radiobutton(row, text=t, value=t, variable=v, font=font, tristatevalue="（まだ）").pack(side="left", padx=(0, 20))
        consent_vars.append(v)

    if need_pc:
        label(body, f"【{next(sec)}】この PC を使う方のお名前", bold, pady=(18, 4))
        tk.Entry(body, textvariable=name_var, font=font, width=30).pack(anchor="w", padx=24)
    office_var, fix_var = tk.StringVar(), tk.StringVar(value="")
    label(body, f"【{next(sec)}】表示名（事務所名など）", bold, pady=(18, 4))
    if need_name:
        label(body, "ツールの中で、この事務所を表す名前です（例：〇〇設計事務所）。事務所で 1 つ、最初に決めます。")
        label(body, "※ 表示名は、あとからツールの中では変えられません。変えるには、再度のご購入が必要です。", font, fg="#c62828")
        tk.Entry(body, textvariable=office_var, font=font, width=30).pack(anchor="w", padx=24, pady=(4, 4))
        row = ttk.Frame(body)
        row.pack(anchor="w", padx=24)
        tk.Radiobutton(row, text="この表示名で決める（あとから変えるには再度のご購入が必要なことを分かっています）", value="決める",
                       variable=fix_var, font=font, tristatevalue="（まだ）").pack(side="left")
    else:
        label(body, f"　{office}　（決まっています。変えるには再度のご購入が必要です）")

    foot = ttk.Frame(root, padding=10)
    foot.pack(fill="x")
    msg = tk.Label(foot, text="", font=font, fg="#c62828", justify="left", anchor="w", wraplength=780)
    msg.pack(fill="x")

    def submit():
        ok, text = judge(autos, [v.get() for v in tool_vars], [v.get() for v in consent_vars], name_var.get()) if need_pc else (True, "")
        if ok and need_name:
            n, text = hyoujimei.check_name(office_var.get())
            if not text and fix_var.get() != "決める":
                text = "表示名の下の「この表示名で決める」を選んでください。"
            ok = not text
            if ok and not messagebox.askyesno("表示名の確認", f"表示名を「{n}」に決めます。\nあとからツールの中では変えられません（変えるには再度のご購入が必要です）。\nよろしいですか？", parent=root):
                return
        if not ok:
            msg.config(text=text)
            messagebox.showinfo("導入確認", text, parent=root)
            return
        if need_name:
            hyoujimei.decide(work, lic, office_var.get())
        if need_pc:
            save_record(name_var.get().strip(), lic, "画面")
        messagebox.showinfo("導入確認", "導入確認が終わりました。ありがとうございます。\nClaude の画面に戻って「導入確認が終わった」と伝えてください。", parent=root)
        root.destroy()

    btns = ttk.Frame(foot)
    btns.pack(anchor="e", pady=(6, 0))
    tk.Button(btns, text="やめる", font=font, width=10, command=root.destroy).pack(side="right", padx=(8, 0))
    tk.Button(btns, text="答え終わったので確定する", font=bold, bg="#1565c0", fg="white", command=submit).pack(side="right")
    root.app = {"tool_vars": tool_vars, "consent_vars": consent_vars, "name_var": name_var, "office_var": office_var,
                "fix_var": fix_var, "submit": submit, "msg": msg, "need_pc": need_pc, "need_name": need_name}
    return root


def open_window(work):
    """画面を別のプロセスで開いて、すぐ戻る（Claude の操作が画面を待って止まらないように）。"""
    exe = sys.executable
    w = os.path.join(os.path.dirname(exe), "pythonw.exe")
    if os.name == "nt" and os.path.exists(w):
        exe = w
    flags = 0x00000008 | 0x00000200 if os.name == "nt" else 0  # DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP
    subprocess.Popen([exe, "-I", os.path.abspath(__file__), "--gui", work], creationflags=flags, close_fds=True)


# ---- 数字で答える（画面が開けない PC 向け） ----
def run_console(work):
    if not (sys.stdin.isatty() and sys.stdout.isatty()):
        sys.exit("この答え方は、ご本人が PowerShell で実行してください（Claude からは実行できません）。")
    lic, why = license_check.read_license(work)
    if not lic:
        sys.exit(f"先にライセンスキーを置いてください（{why}）。")

    def ask(q, a, b):
        while True:
            x = input(f"{q}\n    1：{a}　2：{b}　> ").strip().translate(str.maketrans("１２", "12"))
            if x in ("1", "2"):
                return a if x == "1" else b
            print("  1 か 2 を入力して Enter を押してください。")

    office, nst = hyoujimei.get(work, lic)
    if nst == "書き換え":
        sys.exit(hyoujimei.status(work, lic))
    if not pc_status():
        if nst == "決まっている":
            print(f"導入確認は済んでいます（表示名：{office}）。")
            return
        office_ask(work, lic, ask)
        return
    autos = auto_checks(work, lic.get("プラン", []))
    print("【1】使う道具の確認")
    for ok, n, h in autos:
        print(f"  {'OK' if ok else 'NG'}  {n}")
    tools = [ask("  " + q, "はい", "いいえ") for q, _ in ASK_TOOLS]
    print("\n【2】同意事項")
    consents = []
    for i, c in enumerate(CONSENT, 1):
        consents.append(ask(f"\n  {i}/{len(CONSENT)}  {c}", "同意する", "同意しない"))
        if consents[-1] == "同意しない":
            consents += ["同意しない"] * (len(CONSENT) - i)
            break
    name = "" if "同意しない" in consents else input("\n最後に、この PC を使う方のお名前を入力して Enter　> ")
    ok, text = judge(autos, tools, consents, "-" if "同意しない" in consents else name)
    if not ok:
        sys.exit("\n" + text)
    if nst == "まだ":
        office_ask(work, lic, ask)
    save_record(name.strip(), lic, "数字の入力")
    print("\n導入確認が終わりました。ありがとうございます。Claude の画面に戻って「導入確認が終わった」と伝えてください。")


def office_ask(work, lic, ask):
    print("\n【表示名（事務所名など）】ツールの中で、この事務所を表す名前です。事務所で 1 つ、最初に決めます。")
    print("※ あとからツールの中では変えられません。変えるには、再度のご購入が必要です。")
    while True:
        n, why = hyoujimei.check_name(input("表示名を入力して Enter　> "))
        if why:
            print("  " + why)
            continue
        if ask(f"  表示名を「{n}」に決めます。あとからは変えられません。よろしいですか？", "決める", "入れ直す") == "決める":
            hyoujimei.decide(work, lic, n)
            return


def main():
    a = sys.argv[1:]
    if "--status" in a:
        i = a.index("--status")
        why = status(a[i + 1] if len(a) > i + 1 else None)
        print("【導入確認】" + ("済み" if not why else why))
        sys.exit(0)  # まだのときも 0（画面に「失敗」と出さない。済みかどうかは出した文で見る）
    if "--gui" in a:
        root = run_gui(a[a.index("--gui") + 1])
        if root:
            root.mainloop()
        return
    if "--console" in a:
        run_console(a[a.index("--console") + 1])
        return
    if not a:
        sys.exit(__doc__)
    work = a[0]
    lic, why = license_check.read_license(work)
    if not lic:
        sys.exit(f"先にライセンスキーを置いてください（{why}）。")
    # 画面を開く前に、Claude が先にそろえられるもの（Python の部品・PDF-XChange の場所）を確かめる
    # （画面で全部答えてから「足りない」で確定できない、ということを防ぐ）
    pre = pre_checks(work)
    if pre:
        print("【導入確認の前に】画面を開く前に、次をそろえる（画面はまだ開いていない）：")
        for line in pre:
            print("  - " + line)
        print("そろえたら、もう一度この 1 行を実行する（足りないものが無ければ画面が開く）。")
        sys.exit(0)
    if importlib.util.find_spec("tkinter") is None:
        print("この PC では画面を開けないので、ご本人に PowerShell で次の 1 行を実行してもらってください（数字で答える形）。"
              "shoene-setup スキルの references/コマンドの案内.md の「基本の4つ」を 1 つずつ案内し、先に「導入確認の質問に答える画面を出すだけで、ほかは変えません」と伝える：")
        print(f'python "{os.path.abspath(__file__)}" --console "{os.path.abspath(work)}"')
        sys.exit(1)
    open_window(work)
    print("導入確認の画面を開きました。ご本人に、画面の質問にボタンで答えてもらってください（Claude は代わりに答えない）。"
          "画面が見当たらないときは、タスクバーの Python のアイコンを押してもらう。終わったら --status で確かめる。")


if __name__ == "__main__":
    main()
