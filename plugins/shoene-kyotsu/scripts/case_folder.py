# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""案件フォルダを決まった形で作る・点検する・前の形から移す。

案件フォルダの直下に置くのは次のものだけ：
  人間⇔AI申し送り.md                     人と AI が申し送りしあうメモ（案件名・担当・取引先・ちょっとしたメモ）。人が読み書きする
  <ショートカット>.lnk            お客様が指定した場所（パス）へのショートカット（無くてもよい）
  【AI出力】01_書類               計画書・委任状・設計内容説明書など
  【AI出力】02_設計図書           設計図書の根拠の頁（赤枠の PDF）と根拠対応表.csv
  【AI出力】03_外皮計算書         住宅：外皮計算書と入力データ
  【AI出力】03_モデル建物法計算書 非住宅（モデル建物法）：入力シートと計算書
  【AI出力】03_標準入力法計算書   非住宅（標準入力法）：入力シートと計算書
  【AI出力】04_イチエネ計算書     住宅：一次エネ計算書（共同住宅は住戸ごとの結果と集計も直下に）
  【AI出力】05_拾い図             拾い図の PDF と集計表の xlsx（CAD\ に DXF）
  【AI出力】06_仕様書             赤枠を付けた仕様書・カタログ
  【回答記入】<YYMMDD>_<物件名>_質疑回答書_<N>回目.<元の拡張子>
                                  審査機関の質疑回答書（質疑が来たときだけ。申し送りを兼ね、終わった項目から回答を書く）
  .data\                          作業用（カルテ・作業記録・参照・途中。人は見ない）
03 は使う道だけ作る（住宅＝外皮、非住宅＝モデル建物法か標準入力法、複合建築物＝両方）。
各段のフォルダの中は、直下に最新の1つ、前のものは old\<YYMMDD_HHMM>\。

使い方:
  python -I case_folder.py make  <案件フォルダ> --種類 住宅|非住宅|複合 [--非住宅 モデル|標準|両方]
                                 [--元資料 <パス>] [--リンク <パス>] [--リンク名 <名前>] [--作業フォルダ <作業フォルダ>] [--担当 <役割の名前>] [--納品 <パス>]
        案件フォルダは作業フォルダの直下に置く（<作業フォルダ>/<案件名>。担当者で分けない）。--担当 は人間⇔AI申し送り.md の担当の欄に書く役割の名前
        --元資料 は案件を始めるときにお客様に聞く（元の図面・受信資料のフォルダ）。--リンク を省くと、ショートカットも元資料の場所に作る
        --納品 は案件を始めるときにお客様に聞く（できたもの＝計算書・拾い図などを出すフォルダ）
  python -I case_folder.py 納品 <案件フォルダ> [<パス>]        納品用フォルダを覚える（パスを省くと見せるだけ）
  python -I case_folder.py 納品 <案件フォルダ> --出す <ファイル> ...   できたものを納品用フォルダに写す（上書きしない。お客様の「出してよい」のあと）
  python -I case_folder.py link  <案件フォルダ> <パス> [--リンク名 <名前>]
  python -I case_folder.py 元資料 <案件フォルダ> [<パス>] [--読む許可]
        元の資料（受信した図面・仕様書など。オリジナル）のフォルダを案件に覚えさせ、AI が読めるかを確かめる。
        パスを省くと、覚えている場所を読み直して確かめるだけ。--読む許可 は、作業フォルダの .claude/settings.json の
        additionalDirectories にその場所を足す（お客様が「よい」と言ったときだけ。Claude Code がそのフォルダを読めるようにする）
  python -I case_folder.py check <案件フォルダ>
  python -I case_folder.py 見る用 <案件フォルダ>|<MDファイル> [--出力 <パス>]
        人に見せる用のファイルを書き出す。案件フォルダなら 人間⇔AI申し送り.md の「👀 今の状況」の枠だけを .data\今の状況.md に。
        MD ファイルなら先頭の --- の属性（AI 用の控え）を除き、枠があれば枠だけを「<名前>（見る用）.md」に。
        中身が変わらなければ書かない（出し直さない）。長い行・括弧の入れ子は【短く】と出す
  python -I case_folder.py move  <案件フォルダ> [--実行]     前の形（【AI出力】/00_拾い図 など）から移す。--実行 が無ければ見るだけ
  python -I case_folder.py 質疑 <案件フォルダ> <受け取った質疑回答書>
        審査機関から来た質疑回答書（Word・Excel・PDF）を、案件フォルダの直下に
        「【回答記入】<YYMMDD>_<物件名>_質疑回答書_<N>回目」の名前で写す（N は 1 から順に。元のファイルは変えない）。
        この1つのファイルが申し送りを兼ねる：終わった項目から回答を書き、まだの項目は空のまま（途中で人に代わっても続きが分かる）。
        元の名前は .data\参照\質疑回答書の元の名前.txt に残す
  python -I case_folder.py 質疑 <案件フォルダ> --出す <N> <出し先フォルダ>
        回答を書き終えた N 回目を、審査機関から来たときの元の名前で出し先に写す（出し先に同じ名前があれば止まる）

ショートカットの行き先はパスで受け取る（お客様が決める）。ローカルのドライブ（C:\…）、ネットワークの共有（\\サーバー\…）、
Google ドライブ（パソコン版の Google ドライブの中。共有ドライブ・共有アイテムも）、Dropbox（…\Dropbox\…）など、
エクスプローラーで開ける場所ならどれでもよい。--リンク を省くと、環境設定.md の「ショートカットの行き先の親フォルダ」の中から
案件名を含むフォルダを探す（1つに決まらなければ候補を出して止まる → お客様にパスを聞く）。
"""
import datetime
import os
import re
import shutil
import subprocess
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import konkyo  # noqa: E402

AI = konkyo.AI
DATA_SUBS = ("作業記録", "参照", "途中")
SETTING_PARENT = "ショートカットの行き先の親フォルダ"
SETTING_NAME = "ショートカットの名前"
DEFAULT_NAME = "{行き先の名前}"   # ショートカット先のフォルダの名前
OLD_DEFAULT = "共有_{案件名}"     # 前の既定（環境設定にこのまま書いてあれば、今の既定として扱う）
NOTE = "人間⇔AI申し送り.md"
OLD_NOTES = ("申し送り.md",)   # 前の名前（seiri が付け替える）
SRC_FILE = os.path.join(".data", "参照", "元資料の場所.txt")   # 1行目に元資料のパス（AI が読む所）
OUT_FILE = os.path.join(".data", "参照", "納品用フォルダ.txt")  # 1行目に納品用フォルダのパス（できたものを出す所）
OUT_ROW = "納品用フォルダ（できたものを出す場所）"
READ_EXT = (".pdf", ".jww", ".dxf", ".xlsx", ".xls", ".docx", ".doc", ".jpg", ".png", ".tif", ".tiff")
NOTE_TEMPLATE = """# 📝 申し送り（{表示名}）
🕒 最終更新：{時刻}

## 👀 今の状況

| 項目 | 中身 |
|---|---|
| 📌 状態 | 🟢 進行中 |
| 🔧 今 | 案件フォルダを作った |
| ➡️ 次 | 拾い図を作る |
| 📅 納期 | 未確認 |

- ⏳ **待ち**
  - なし

- 🟥 **担当判断**
  - なし

- ⚠️ **気をつけること**
  - なし

---

人と AI（Claude）が申し送りしあうメモです。人も自由に書き足してください。
AI は、この案件の作業を始めるたびに最初にここを読み、終わるときに「AI から人へ」に短く書き、「👀 今の状況」を今の中身に直します（書き方はツールの「人が見る MD の作り方」）。

## 案件のこと

| 項目 | 内容 |
|---|---|
| 案件名 | {案件名} |
| 担当 |  |
| 取引先（依頼元・設計者） |  |
| 申請先（審査機関・所管行政庁） |  |
| 用途・評価方法 | {種類} |
| 期日 |  |
| 元の資料（受信した図面など）の場所 | {元資料} |
| ショートカットの行き先 | {リンク} |
| 納品用フォルダ（できたものを出す場所） | {納品} |

## 📨 連絡の記録

取引先（依頼元・設計者）とのやり取りを1行ずつ足します（新しいものを下に）。取引先からの最後の 📥 から7日以上たつと、案件の今で 💤（連絡なし）になります。

| 日付 | 向き | 相手 | 中身 |
|---|---|---|---|

## 人から AI へ

- （例）設計者への連絡は担当を通す／〇日までに初回の拾い図　など

## AI から人へ

- {日付} 案件フォルダを作った
"""
SAFE = re.compile(r'[\\/:*?"<>|]')


def stages_for(kind, nonres):
    calc = []
    if kind in ("住宅", "複合"):
        calc += ["03_外皮計算書"]
    if kind in ("非住宅", "複合"):
        calc += {"モデル": ["03_モデル建物法計算書"], "標準": ["03_標準入力法計算書"],
                 "両方": ["03_モデル建物法計算書", "03_標準入力法計算書"]}[nonres]
    if kind in ("住宅", "複合"):
        calc += ["04_イチエネ計算書"]
    return ["01_書類", "02_設計図書"] + calc + ["05_拾い図", "06_仕様書"]


def find_work(case):
    """案件フォルダの上にある作業フォルダ（省エネ設定/ がある所）。"""
    d = os.path.abspath(case)
    while True:
        if os.path.isdir(os.path.join(d, "省エネ設定")):
            return d
        up = os.path.dirname(d)
        if up == d:
            return None
        d = up


def read_setting(work, key):
    """環境設定.md の表の「| key | 値 |」の値（` で囲んでいれば中だけ）。書いていない・ここに… のままなら ""。"""
    if not work:
        return ""
    p = os.path.join(work, "省エネ設定", "環境設定.md")
    if not os.path.exists(p):
        return ""
    for line in open(p, encoding="utf-8"):
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cells) >= 2 and cells[0] == key:
            v = cells[1]
            m = re.search(r"`([^`]*)`", v)
            v = (m.group(1) if m else v).strip()
            return "" if (not v or v.startswith("ここに")) else v
    return ""


def norm_target(t):
    """パスの形をそろえる（引用符・前後の空白を取り、/ を \\ に。環境変数・~ を広げる）。URL は受け付けない。"""
    t = t.strip().strip('"').strip("'").strip()
    if re.match(r"^[a-z][a-z0-9+.-]*://", t, re.I):
        raise SystemExit(f"行き先はパスで指定してください（URL は使えません）：{t}\n"
                         "  エクスプローラーのアドレス欄の文字をそのまま貼る（ドライブ名から始まる形か、ネットワークの共有の形）")
    t = os.path.expandvars(os.path.expanduser(t)).replace("/", "\\")
    if re.match(r"^\\[^\\]", t):
        raise SystemExit(f"パスの先頭の \\ が1つです：{t}\n  ネットワークの共有は \\\\サーバー\\共有\\… の形。"
                         "Git Bash から渡すと \\\\ が1つに減ることがあるので、PowerShell から実行してください。")
    return t


def kind_of(t):
    low = t.lower()
    if t.startswith("\\\\"):
        return "ネットワークの共有"
    if "dropbox" in low:
        return "Dropbox"
    if "共有ドライブ" in t or "my drive" in low or "shared drives" in low \
            or ".shortcut-targets-by-id" in low or "共有アイテム" in t or "google drive" in low:
        return "Google ドライブ"
    if "onedrive" in low:
        return "OneDrive"
    return "ローカルのドライブ"


def link_label(fmt, case, target):
    """ショートカットの名前。{行き先の名前}＝行き先のフォルダの名前・{案件名}＝案件フォルダの名前。"""
    fmt = fmt or DEFAULT_NAME
    if fmt == OLD_DEFAULT:
        fmt = DEFAULT_NAME
    base = os.path.basename(target.rstrip("\\/")) if target else ""
    if not base or base.endswith(":"):
        base = konkyo.case_name(case)
    name = fmt.replace("{行き先の名前}", base).replace("{案件名}", konkyo.case_name(case))
    return SAFE.sub("_", name).strip() or "元資料"


def long_path(p):
    """8.3 の短い名前（例 YAMADA~1）を長い名前にする（ショートカットの行き先と比べるため）。見えなければそのまま。"""
    if os.name != "nt" or "~" not in p:
        return p
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(32768)
        n = ctypes.windll.kernel32.GetLongPathNameW(p, buf, 32768)
        return buf.value if 0 < n < 32768 else p
    except Exception:
        return p


def make_link(case, target, name):
    """案件フォルダの直下に .lnk を作る（Windows のショートカット）。行き先はどの種類のパスでもよい。"""
    target = norm_target(target)
    name = link_label(name, case, target)
    base = os.path.join(os.path.abspath(case), name)
    exists = os.path.exists(target)
    if os.name != "nt":
        raise SystemExit("ショートカット（.lnk）は Windows でだけ作れます。")
    # 同じ名前で行き先が違うショートカットがあれば、上書きせずに「_2」「_3」を付ける（同じ行き先なら作り直す）
    ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8;$sh=New-Object -ComObject WScript.Shell;"
          "$t=$env:CF_TARGET.TrimEnd('\\');$i=1;$lnk=$env:CF_BASE+'.lnk';"
          "while((Test-Path -LiteralPath $lnk) -and ($sh.CreateShortcut($lnk).TargetPath.TrimEnd('\\') -ne $t)){$i++;$lnk=$env:CF_BASE+'_'+$i+'.lnk'};"
          "$s=$sh.CreateShortcut($lnk);$s.TargetPath=$env:CF_TARGET;"
          "if(Test-Path -LiteralPath $env:CF_TARGET -PathType Container){$s.WorkingDirectory=$env:CF_TARGET};"
          "$s.Save();Write-Output $lnk")
    env = dict(os.environ, CF_BASE=base, CF_TARGET=long_path(target))
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", ps],
                       env=env, capture_output=True, text=True, encoding="utf-8", errors="replace")
    lnk = (r.stdout or "").strip().splitlines()[-1].strip() if (r.stdout or "").strip() else base + ".lnk"
    if r.returncode != 0 or not os.path.exists(lnk):
        raise SystemExit(f"ショートカットを作れませんでした：{(r.stderr or r.stdout).strip()[:300]}")
    name = os.path.basename(lnk)[:-4]
    print(f"ショートカット：{name}.lnk → {target}（{kind_of(target)}）")
    if not exists:
        print("  ※ 今この PC からは行き先が見えません（つながっていない・同期の前・パスの書き間違い）。"
              "パスが正しいかお客様に確かめてください。つながれば、このショートカットのまま開けます。")
    return lnk


def guess_target(work, case):
    parent = read_setting(work, SETTING_PARENT)
    if not parent:
        return None, "環境設定.md に「" + SETTING_PARENT + "」が書いてありません"
    if parent in ("作らない", "なし"):
        return "", "ショートカットは作らない設定"
    parent = norm_target(parent)
    if not os.path.isdir(parent):
        return None, f"親フォルダが今この PC から見えません：{parent}"
    name = konkyo.case_name(case)
    hits = [d for d in os.listdir(parent) if os.path.isdir(os.path.join(parent, d)) and name in d]
    if len(hits) == 1:
        return os.path.join(parent, hits[0]), ""
    if not hits:
        return None, f"{parent} の中に「{name}」を含むフォルダがありません"
    return None, "候補が2つ以上あります：\n    " + "\n    ".join(os.path.join(parent, h) for h in hits[:10])


def source_of(case):
    """覚えている元資料のパス（無ければ ""）。"""
    p = os.path.join(case, SRC_FILE)
    if os.path.exists(p):
        for line in open(p, encoding="utf-8"):
            if line.strip():
                return line.strip()
    return ""


def probe(path):
    """AI が読めるか：(OK か, 説明)。フォルダの中を数え、ファイルを1つ実際に開いて先頭を読む
    （Dropbox の「オンラインのみ」・Google ドライブのストリーミングでも、読めば取ってくる）。"""
    if not os.path.exists(path):
        return False, "この PC から見えません（つながっていない・同期の前・パスの書き間違い）"
    if os.path.isfile(path):
        files = [path]
    else:
        files = []
        for root, dirs, fs in os.walk(path):
            files += [os.path.join(root, f) for f in fs if f.lower().endswith(READ_EXT)]
            if len(files) > 2000:
                break
    if not files:
        return False, "読む資料（PDF・CAD・Excel・画像）が1つもありません（場所がちがうかも）"
    pdfs = [f for f in files if f.lower().endswith(".pdf")]
    test = (pdfs or files)[0]
    try:
        with open(test, "rb") as f:
            head = f.read(1024)
    except OSError as e:
        return False, f"ファイルを開けません（{os.path.basename(test)}：{e.strerror}）。権限か同期を確かめる"
    if test.lower().endswith(".pdf") and not head.startswith(b"%PDF"):
        return False, f"{os.path.basename(test)} が PDF として読めません（同期の途中かも）"
    return True, f"読めます：資料 {len(files)} 個（PDF {len(pdfs)} 個）。試しに開いた：{os.path.basename(test)}"


def allow_read(work, path):
    """作業フォルダの .claude/settings.json の permissions.additionalDirectories に path を足す（ほかの設定は変えない）。"""
    import json
    if not work:
        raise SystemExit("作業フォルダ（省エネ設定/ がある所）が見つかりません。")
    p = os.path.join(work, ".claude", "settings.json")
    data = {}
    if os.path.exists(p):
        try:
            data = json.load(open(p, encoding="utf-8"))
        except ValueError:
            raise SystemExit(f"{p} が JSON として読めないので、書き換えませんでした（人が直す）。")
    dirs = data.setdefault("permissions", {}).setdefault("additionalDirectories", [])
    if path in dirs:
        print("読む許可：もう入っています")
        return
    dirs.append(path)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    json.dump(data, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print(f"読む許可：{p} の additionalDirectories に足しました（Claude Code を開き直すと効く）")


def set_note_row(case, key, value):
    p = os.path.join(case, NOTE)
    if not os.path.exists(p):
        return
    lines = open(p, encoding="utf-8").read().split("\n")
    for i, ln in enumerate(lines):
        cells = [c.strip() for c in ln.strip().strip("|").split("|")]
        if len(cells) >= 2 and cells[0] == key:
            lines[i] = f"| {key} | {value} |"
            open(p, "w", encoding="utf-8").write("\n".join(lines))
            return


def deliver_of(case):
    try:
        return open(os.path.join(case, OUT_FILE), encoding="utf-8").readline().strip()
    except OSError:
        return ""


def cmd_deliver(case, path=""):
    """納品用フォルダを覚える（path を省くと、覚えている場所を見せるだけ）。"""
    case = os.path.abspath(case)
    if path:
        path = norm_target(path)
        os.makedirs(os.path.dirname(os.path.join(case, OUT_FILE)), exist_ok=True)
        open(os.path.join(case, OUT_FILE), "w", encoding="utf-8").write(path + "\n")
        set_note_row(case, OUT_ROW, path)
        print(f"納品用フォルダを覚えました：{path}（{kind_of(path)}）" + ("" if os.path.isdir(path) else "　※ 今この PC からは見えません（パスの書き間違い・つながっていない・同期の前）。お客様に確かめてください。"))
        return 0
    path = deliver_of(case)
    if not path:
        print("納品用フォルダはまだ決まっていません → お客様に「できたもの（計算書・拾い図など）を出すフォルダ」のパスを聞き、case_folder.py 納品 <案件フォルダ> <パス> で覚える。")
        return 3
    print(f"納品用フォルダ：{path}（{kind_of(path)}）" + ("" if os.path.isdir(path) else "　※ 今この PC からは見えません"))
    return 0


def cmd_deliver_out(case, files):
    """できたものを納品用フォルダに写す（上書きしない。同じ名前は _2）。お客様の「出してよい」を得てから。"""
    case = os.path.abspath(case)
    dest = deliver_of(case)
    if not dest:
        return cmd_deliver(case)
    if not os.path.isdir(dest):
        raise SystemExit(f"納品用フォルダが見えません：{dest}（つながっているか・パスが合っているかを確かめる）")
    for f in files:
        if not os.path.isfile(f):
            raise SystemExit(f"ファイルがありません：{f}")
        base, ext = os.path.splitext(os.path.basename(f))
        d, i = os.path.join(dest, base + ext), 1
        while os.path.exists(d):
            i += 1
            d = os.path.join(dest, f"{base}_{i}{ext}")
        shutil.copy2(f, d)
        print(f"納品用フォルダに写した：{os.path.basename(d)}")
    return 0


def cmd_source(case, path, allow):
    case = os.path.abspath(case)
    if path:
        path = norm_target(path)
        os.makedirs(os.path.dirname(os.path.join(case, SRC_FILE)), exist_ok=True)
        open(os.path.join(case, SRC_FILE), "w", encoding="utf-8").write(path + "\n")
        set_note_row(case, "元の資料（受信した図面など）の場所", path)
        print(f"元資料の場所を覚えました：{path}（{kind_of(path)}）")
    else:
        path = source_of(case)
        if not path:
            print("元資料の場所はまだ決まっていません → お客様に「元の図面（受信資料）が入っているフォルダ」のパスを聞く。")
            return 3
    ok, msg = probe(path)
    print(("【元資料 OK】" if ok else "【元資料 NG】") + msg)
    if allow:
        allow_read(find_work(case), path)
    elif ok:
        print("  ※ Claude Code が作業フォルダの外を読むときに確認が出るなら、お客様の「よい」を得て --読む許可 を付けてもう一度。")
    return 0 if ok else 1


def cmd_make(case, kind, nonres, link, link_name, work, src=None, owner="", out=None):
    case = os.path.abspath(case)
    os.makedirs(case, exist_ok=True)
    made = []
    for st in stages_for(kind, nonres):
        d = os.path.join(case, AI + st)
        if not os.path.isdir(d):
            os.makedirs(d)
            made.append(AI + st)
    for sub in DATA_SUBS:
        os.makedirs(os.path.join(case, ".data", sub), exist_ok=True)
    if os.name == "nt":
        subprocess.run(["attrib", "+h", os.path.join(case, ".data")], capture_output=True)
    print(f"案件フォルダ：{case}")
    print("作った段のフォルダ：" + ("・".join(made) if made else "（全部ありました）"))
    work = work or find_work(case)
    name = link_name or read_setting(work, SETTING_NAME) or DEFAULT_NAME   # 名前は make_link で行き先から決める
    rc, target = 0, ""
    if src:
        src = norm_target(src)
        os.makedirs(os.path.join(case, ".data", "参照"), exist_ok=True)
        open(os.path.join(case, SRC_FILE), "w", encoding="utf-8").write(src + "\n")
        ok, msg = probe(src)
        print(f"元資料の場所：{src}（{kind_of(src)}）")
        print(("【元資料 OK】" if ok else "【元資料 NG】") + msg)
        if not ok:
            rc = 1
        link = link or src
    else:
        print("元資料の場所：まだ（お客様に元の図面・受信資料のフォルダのパスを聞き、case_folder.py 元資料 で覚えさせる）")
        rc = 3
    if any(f.lower().endswith(".lnk") for f in os.listdir(case)) and not link:
        print("ショートカット：もうあります（作り直すときは link を使う）")
    elif link:
        make_link(case, link, name)
        target = norm_target(link)
    else:
        t, why = guess_target(work, case)
        if t:
            make_link(case, t, name)
            target = t
        elif t == "":
            print("ショートカット：" + why)
        else:
            print("ショートカット：まだ作っていません（" + why + "）。")
            print("  → お客様に行き先のパスを聞き、python -I case_folder.py link <案件フォルダ> <パス> で作る。")
            rc = rc or 3
    if out:
        out = norm_target(out)
        os.makedirs(os.path.join(case, ".data", "参照"), exist_ok=True)
        open(os.path.join(case, OUT_FILE), "w", encoding="utf-8").write(out + "\n")
        print(f"納品用フォルダ：{out}（{kind_of(out)}）" + ("" if os.path.isdir(out) else "　※ 今この PC からは見えません。お客様に確かめてください"))
    else:
        print("納品用フォルダ：まだ（お客様に「できたものを出すフォルダ」のパスを聞き、case_folder.py 納品 で覚える）")
    note = os.path.join(case, NOTE)
    if os.path.exists(note):
        print(f"{NOTE}：もうあります（そのまま）")
        if out:
            set_note_row(case, OUT_ROW, out)
    else:
        nr = {"モデル": "モデル建物法", "標準": "標準入力法", "両方": "モデル建物法・標準入力法"}[nonres]
        label = {"住宅": "住宅", "非住宅": f"非住宅（{nr}）", "複合": f"複合建築物（住宅＋非住宅：{nr}）"}[kind]
        body = (NOTE_TEMPLATE.replace("{表示名}", shown_name(konkyo.case_name(case))).replace("{案件名}", konkyo.case_name(case)).replace("{種類}", label)
                .replace("{リンク}", target or "（まだ）").replace("{元資料}", src or "（まだ）").replace("{納品}", out or "（まだ）").replace("{日付}", datetime.date.today().isoformat())
                .replace("{時刻}", (lambda n: f"{n.month}/{n.day} {n:%H:%M}")(datetime.datetime.now())))
        if owner:
            body = re.sub(r"(?m)^\|\s*担当\s*\|\s*\|", lambda m: f"| 担当 | {owner} |", body, count=1)
        open(note, "w", encoding="utf-8").write(body)
        print(f"{NOTE}：作った（" + (f"担当 {owner}・" if owner else "担当・") + "取引先などは人が書き足す）")
        cmd_view(case)  # 見る用（枠だけ・属性なし）もすぐ作る。案件の会話は最初の返事の前にこれを横に開く
    if kind in ("住宅", "複合"):   # 申し送りシート（外皮計算・一次エネ入力）もすぐ置く（住宅プラグインがあれば）
        try:
            import seiri
            for m in seiri.sheets(case):
                print("申し送りシート：" + m)
        except Exception as e:
            print(f"申し送りシート：置けなかった（{type(e).__name__}）。あとで住宅プラグインの道具で作る")
    return rc


QA = "【回答記入】"                                                # 案件フォルダ直下の質疑回答書（申し送りを兼ねる）
QA_RE = re.compile(r"^【回答記入】\d{6}_.+_質疑回答書_(\d+)回目\.[^.]+$")
QA_NAMES = os.path.join(".data", "参照", "質疑回答書の元の名前.txt")   # 1行に「N<TAB>元の名前」


def allowed_root(name):
    if name in (".data", NOTE) or name.lower().endswith((".lnk", ".url")):
        return True
    if QA_RE.match(name):
        return True
    if name.startswith("申し送りシート_") and name.lower().endswith(".xlsx"):   # 外皮計算・一次エネ入力（前の形も）
        return True
    return name.startswith(AI) and name[len(AI):] in konkyo.STAGES


def cmd_check(case):
    case = os.path.abspath(case)
    if not os.path.isdir(case):
        print(f"案件フォルダがありません：{case}")
        return 2
    ng = []
    names = os.listdir(case)
    for n in sorted(names):
        if not allowed_root(n):
            ng.append(f"直下に決まっていないもの：{n}")
    for n in names:
        if n.startswith(AI) and os.path.isdir(os.path.join(case, n)):
            for m in os.listdir(os.path.join(case, n)):
                if re.search(r"_v\d+$", m) and os.path.isdir(os.path.join(case, n, m)):
                    ng.append(f"{n} の中に版ごとのフォルダ：{m}（直下に最新1つ、前のものは old\\）")
    for st in ("01_書類", "02_設計図書", "05_拾い図", "06_仕様書"):
        if AI + st not in names:
            ng.append(f"{AI}{st} がありません（make で作る）")
    if not any(AI + st in names for st in ("03_外皮計算書", "03_モデル建物法計算書", "03_標準入力法計算書")):
        ng.append("03 の計算書のフォルダがありません（make --種類 で作る）")
    if not os.path.isdir(os.path.join(case, ".data")):
        ng.append(".data がありません")
    if NOTE not in names:
        ng.append(f"{NOTE} がありません（make で作る。あるものは上書きしない）")
    src = source_of(case)
    if not src:
        ng.append("元資料（元の図面・受信資料）の場所が決まっていません（case_folder.py 元資料 <案件> <パス>）")
    else:
        ok, msg = probe(src)
        if not ok:
            ng.append(f"元資料が読めません：{src}：{msg}")
    if not any(n.lower().endswith(".lnk") for n in names):
        print("お知らせ：ショートカットがありません（お客様が行き先を決めていれば link で作る）")
    if ng:
        print("【案件フォルダ NG】" + konkyo.case_name(case))
        for x in ng:
            print("  " + x)
        return 1
    print("【案件フォルダ OK】" + konkyo.case_name(case))
    return 0


OLD_MAP = {"00_拾い図": "05_拾い図", "01_集計表": "05_拾い図", "03_根拠資料": "02_設計図書",
           "04_仕様書": "06_仕様書", "05_申請書類": "01_書類"}


def calc_dest(fname):
    if fname.startswith(("外皮", "仕様基準判定書")):
        return "03_外皮計算書"
    if fname.startswith(("一次エネ", "イチエネ")):
        return "04_イチエネ計算書"
    if "モデル建物" in fname:
        return "03_モデル建物法計算書"
    if "標準入力" in fname or fname.startswith("非住宅"):
        return "03_標準入力法計算書"
    return None


def plan_moves(case):
    moves, left = [], []
    srcs = []
    old_ai = os.path.join(case, AI)
    if os.path.isdir(old_ai):
        srcs += [(os.path.join(old_ai, d), d) for d in os.listdir(old_ai)]
    for d in os.listdir(case):
        if d.startswith("【格納】"):
            srcs.append((os.path.join(case, d), d[len("【格納】"):]))
    for path, sub in srcs:
        if not os.path.isdir(path):
            continue
        for f in os.listdir(path):
            src = os.path.join(path, f)
            if sub == "02_計算結果":
                st = calc_dest(f)
            else:
                st = OLD_MAP.get(sub)
            if f == "AI用DXF" or f.lower().endswith(".dxf"):
                st = "05_拾い図"
                moves.append((src, os.path.join(case, AI + st, "CAD", f)))
                continue
            if st:
                moves.append((src, os.path.join(case, AI + st, f)))
            else:
                left.append(src)
    gen = os.path.join(case, "00_元図面")
    if os.path.isdir(gen):
        moves.append((gen, os.path.join(case, ".data", "参照", "元図面の写し")))
    return moves, left


def cmd_move(case, do):
    case = os.path.abspath(case)
    moves, left = plan_moves(case)
    if not moves and not left:
        print("前の形のフォルダはありません。")
        return 0
    for s, d in moves:
        print(f"{'移す' if do else '移す予定'}：{os.path.relpath(s, case)} → {os.path.relpath(d, case)}")
    for s in left:
        print(f"行き先が決まらない（人が決める）：{os.path.relpath(s, case)}")
    if not do:
        print("見るだけでした。よければ --実行 を付けてもう一度。")
        return 0
    stamp = datetime.datetime.now().strftime("%y%m%d_%H%M")
    for s, d in moves:
        os.makedirs(os.path.dirname(d), exist_ok=True)
        if os.path.exists(d):
            d = os.path.join(os.path.dirname(d), "old", stamp, os.path.basename(d))
            os.makedirs(os.path.dirname(d), exist_ok=True)
        shutil.move(s, d)
    for p in [os.path.join(case, AI)] + [os.path.join(case, x) for x in os.listdir(case) if x.startswith("【格納】")]:
        if os.path.isdir(p):
            for root, dirs, files in os.walk(p, topdown=False):
                if not os.listdir(root):
                    os.rmdir(root)
    print("移しました。残ったものは上の「行き先が決まらない」を人が決める。")
    return 0


VIEW = os.path.join(".data", "今の状況.md")
FRAME = "## 👀 今の状況"
SHORT = 30  # 人が見る MD の1行の目安（字）
OPEN = "（(「『【［"
CLOSE = "）)」』】］"


def strip_front(text):
    """先頭の --- で囲んだ属性（AI 用の控え）を除く。"""
    t = text.lstrip("﻿")
    if t.startswith("---\n") or t.startswith("---\r\n"):
        m = re.search(r"\r?\n---[ \t]*\r?\n", t[3:])
        if m:
            return t[3 + m.end():].lstrip("\r\n")
    return t


def frame_of(text):
    """「# 題名」と「## 👀 今の状況」の枠だけを抜く（枠は次の --- か ## まで）。枠が無ければ None。"""
    lines = strip_front(text).splitlines()
    title = next((l for l in lines if l.startswith("# ")), "")
    if FRAME not in lines:
        return None
    i = lines.index(FRAME)
    out = []
    for l in lines[i:]:
        if out and (l.strip() == "---" or (l.startswith("## ") and l != FRAME)):
            break
        out.append(l)
    stamp = next((l for l in lines if l.startswith("🕒 ")), "")
    head = [title] + ([stamp] if stamp and stamp not in out else []) + [""]
    return "\n".join(head + out).rstrip() + "\n"


CASE_NO = re.compile(r"^\s*(?:[\[［(（【]\s*)?(?:No\.?\s*|NO\.?\s*|№\s*)?(?=\S*?[0-9０-９]\S*?[0-9０-９])[A-Za-zＡ-Ｚａ-ｚ]{0,4}[-‐ー－]?[0-9０-９]+(?:[-‐ー－_][0-9０-９]+)*(?:\s*[\]］)）】][\s_　\-‐－・:：]*|[\s_　\-‐－・:：]+)")


def shown_name(name):
    """人に見せる案件名：先頭の管理番号（例 2026-012_・S-123 ・No.45 ）を外して物件名だけ。番号はファイル名と記録にだけ残す。"""
    s = CASE_NO.sub("", name, count=1).strip()
    return s or name


def tidy_title(line):
    """「# 絵文字 題名（案件名）」の案件名から管理番号を外す。"""
    m = re.match(r"^(#\s.*?[（(])([^（）()]+)([）)].*)$", line)
    if m:
        return m.group(1) + shown_name(m.group(2)) + m.group(3)
    return line


_DAY = r"(?:\d{4}[-/年])?\d{1,2}[-/月]\d{1,2}日?(?:\s*\d{1,2}:\d{2})?"
JITEN_PAREN = re.compile(r"\s*[（(]\s*" + _DAY + r"\s*時点\s*[）)]")   # 「（12/5時点）」
JITEN = re.compile(_DAY + r"\s*時点\s*[：:、]?\s*")                  # 「12/8 時点：」
IMA_LEN = 20  # 「今」の1行の目安（字）
IMA = re.compile(r"^\s*(?:\|\s*🔧\s*今\s*\|\s*(.*?)\s*\|\s*$|[-*]\s*🔧\s*今[：:]\s*(.*)$)")


STAMP_TIME = re.compile(r"(?:(\d{4})[-/年])?(\d{1,2})[-/月](\d{1,2})日?\s*(?:[T ]\s*)?(\d{1,2}):(\d{2})")


def tidy(text):
    """見る用の決まりにそろえる：済みの印は ☑️（緑の ✅ は使わない）・時刻の行は「🕒 最終更新：M/D HH:MM」だけ。"""
    notes = []
    # 🟥 の言葉は「担当判断」にそろえる（古い言い方「判断が要る」や、担当でない人の名を入れた「…判断」も）
    t2 = text.replace(chr(0x793E) + chr(0x9577) + "判断", "担当判断")
    t2 = re.sub(r"(🟥\s*(?:\*\*)?\s*|\*\*|\|\s*)判断が要る", r"\1担当判断", t2)
    if t2 != text:
        text = t2
        notes.append("🟥 の言葉を「担当判断」にそろえた（元も直す）")
    if re.search(r"🔴\s*(\*\*)?\s*(?:担当)?判断", text):
        text = re.sub(r"🔴(\s*(?:\*\*)?\s*(?:担当)?判断)", "🟥" + chr(92) + "1", text)
        notes.append("担当判断の印 🔴 を 🟥 にした（🔴 はもう使わない。元も 🟥 に直す）")
    if chr(0x1F534) in text:  # 判断でない 🔴 は休止中（30分以上の停止）：💤 にそろえる
        text = text.replace(chr(0x1F534), chr(0x1F4A4))
        notes.append("休止中の印 🔴 を 💤 にした（元も 💤 に直す）")
    if "✅" in text:
        text = text.replace("✅", "☑️")
        notes.append("済みの印 ✅ を ☑️ にした（元も ☑️ に直す）")
    out = []
    for l in text.splitlines():
        if not l.startswith("🕒"):
            t = JITEN_PAREN.sub("", l)
            t = JITEN.sub("", t)
            if t != l:
                notes.append(f"「時点」の書き方を消した：{t.strip()}（見る用だけ。元の行はそのまま）")
                l = t
        if l.startswith("# "):
            t = tidy_title(l)
            if t != l:
                notes.append(f"題名の案件名から管理番号を外した：{t}（見る用だけ。番号は元の記録に残す）")
            l = t
        if l.startswith("🕒"):
            m = STAMP_TIME.search(l)
            if m:
                new = f"🕒 最終更新：{int(m.group(2))}/{int(m.group(3))} {int(m.group(4)):02d}:{m.group(5)}"
                if new != l.strip():
                    notes.append(f"時刻の行をそろえた：{l.strip()} → {new}（元も直す）")
                l = new
            else:
                notes.append(f"時刻の行に時刻がありません：{l.strip()}")
        out.append(l)
    return "\n".join(out).rstrip() + "\n", notes


def nest_depth(s):
    d = m = 0
    for ch in s:
        if ch in OPEN:
            d += 1
            m = max(m, d)
        elif ch in CLOSE:
            d = max(0, d - 1)
    return m


HIDDEN = re.compile(r"<details>.*?</details>|<!--.*?-->", re.S)


def visible(text):
    """人の目に入る所だけ（たたんだ「くわしく」と <!-- --> の中は、短くする点検から外す。中身は消さない）。"""
    return HIDDEN.sub("", text)


def long_lines(text, limit=SHORT):
    """さっと見る前提の目安に合わない行（長い・括弧の入れ子）。"""
    bad = []
    fence = False
    for l in text.splitlines():
        if l.startswith("```"):
            fence = not fence
            continue
        s = l.strip()
        m = None if fence else IMA.match(l)
        if m:
            v = (m.group(1) or m.group(2) or "").replace("**", "").strip()
            if len(v) > IMA_LEN:
                bad.append(f"「今」が長い（{len(v)}字・1行20字ほどに）：{v[:30]}…")
            continue
        if fence or not s or s.startswith(("#", "<!--", "|---", "---", "🕒")):
            continue
        cells = [c.strip() for c in s.strip("|").split("|")] if s.startswith("|") else [re.sub(r"^[-*]\s+|^\d+\.\s+", "", s)]
        for c in cells:
            c = c.replace("**", "")
            if len(c) > limit:
                bad.append(f"長い（{len(c)}字）：{c[:40]}…")
            elif nest_depth(c) > 1:
                bad.append(f"括弧の入れ子：{c}")
    return bad


LAMPS = ("🟥", "💤", "⏳", "🟡", "🟢", "☑️", "⏸️", "⚠️", "✅")


def lamp_dup(text):
    """一覧の表で、一番左の印（ランプ）と同じことを別の列に出していないか（担当判断・状態 の列）。"""
    bad = []
    rows = []

    def check(rows):
        if len(rows) < 3:
            return
        head = rows[0]
        body = [r for r in rows[2:] if r]
        if not any(r[0].startswith(LAMPS) for r in body):
            return
        cols = [c for c in head[1:] if re.search(r"判断|状態|ランプ", c)]
        if cols:
            bad.append("左の印と同じことの列：" + "・".join(cols) + "（列をやめて、左の印だけにする）")

    for l in text.splitlines() + [""]:
        s = l.strip()
        if s.startswith("|"):
            rows.append([c.strip() for c in s.strip("|").split("|")])
        else:
            check(rows)
            rows = []
    return bad


def cmd_view(target, out=None):
    """人に見せる用のファイルを書き出す。案件フォルダなら人間⇔AI申し送り.md の「👀 今の状況」だけを .data/今の状況.md に。
    MD ファイルなら、先頭の属性を除き、枠があれば枠だけを書き出す。"""
    target = os.path.abspath(target)
    if os.path.isdir(target):
        src = os.path.join(target, NOTE)
        dst = out or os.path.join(target, VIEW)
    else:
        src = target
        stem = os.path.splitext(os.path.basename(target))[0]
        dst = out or os.path.join(os.path.dirname(target), f"{stem}（見る用）.md")
    if not os.path.exists(src):
        print(f"ありません：{src}")
        return 2
    text = open(src, encoding="utf-8-sig").read()
    body = frame_of(text)
    if body is None:
        if os.path.isdir(target):
            print(f"{NOTE} に「{FRAME}」の枠がありません。題名のすぐ下に枠を足してから、もう一度。")
            return 3
        body = strip_front(text)
    body, notes = tidy(body)
    if os.path.normcase(os.path.abspath(dst)) == os.path.normcase(src):
        raise SystemExit("見る用のファイルを元と同じ名前にはできません")
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    old = open(dst, encoding="utf-8").read() if os.path.exists(dst) else None
    if old == body:
        print(f"見る用：変わっていません（出し直さない）→ {dst}")
    else:
        open(dst, "w", encoding="utf-8", newline="\n").write(body)
        print(f"見る用：書き出した（出し直す）→ {dst}")
    for n in notes:
        print("  【そろえた】" + n)
    for b in long_lines(visible(body)):
        print("  【短く】" + b)
    for b in lamp_dup(visible(body)):
        print("  【一本に】" + b)
    return 0


def opt(a, key, default=None):
    if key in a:
        i = a.index(key)
        if i + 1 < len(a):
            v = a[i + 1]
            del a[i:i + 2]
            return v
        raise SystemExit(f"{key} の後ろに値がありません")
    return default


def qa_rows(case):
    f = os.path.join(case, QA_NAMES)
    if not os.path.exists(f):
        return []
    rows = []
    for ln in open(f, encoding="utf-8").read().splitlines():
        if "\t" in ln:
            n, nm = ln.split("\t", 1)
            if n.isdigit():
                rows.append((int(n), nm))
    return rows


def cmd_qa(case, src):
    """受け取った質疑回答書を、案件フォルダの直下に【回答記入】の名前で写す（申し送りを兼ねる）。"""
    case = os.path.abspath(case)
    if not os.path.isdir(case):
        print(f"案件フォルダがありません：{case}")
        return 2
    if not os.path.isfile(src):
        print(f"質疑回答書がありません：{src}")
        return 2
    rows = qa_rows(case)
    done = [int(m.group(1)) for x in os.listdir(case) for m in [QA_RE.match(x)] if m]
    n = max([r[0] for r in rows] + done + [0]) + 1
    ext = os.path.splitext(src)[1]
    name = f"{QA}{datetime.date.today():%y%m%d}_{shown_name(konkyo.case_name(case))}_質疑回答書_{n}回目{ext}"
    shutil.copy2(src, os.path.join(case, name))
    os.makedirs(os.path.dirname(os.path.join(case, QA_NAMES)), exist_ok=True)
    with open(os.path.join(case, QA_NAMES), "a", encoding="utf-8") as f:
        f.write(f"{n}\t{os.path.basename(src)}\n")
    print(f"写した：{name}")
    print("終わった項目から、このファイルに回答を書く（まだの項目は空のまま。申し送りを兼ねる）。")
    print(f"出すとき：python -I case_folder.py 質疑 <案件フォルダ> --出す {n} <出し先フォルダ>（審査機関から来た元の名前で写す）")
    return 0


def cmd_qa_out(case, n, dest):
    """N 回目の質疑回答書を、元の名前で出し先に写す。"""
    case = os.path.abspath(case)
    names = dict(qa_rows(case))
    if n not in names:
        print(f"{n} 回目の元の名前が記録にありません（{QA_NAMES}）")
        return 2
    hit = [x for x in os.listdir(case) for m in [QA_RE.match(x)] if m and int(m.group(1)) == n]
    if len(hit) != 1:
        print(f"案件フォルダの直下に {n} 回目の質疑回答書（{QA}…_質疑回答書_{n}回目）が {len(hit)} 個あります（1つにする）")
        return 2
    if not os.path.isdir(dest):
        print(f"出し先のフォルダがありません：{dest}")
        return 2
    out = os.path.join(dest, names[n])
    if os.path.exists(out):
        print(f"出し先に同じ名前があります（上書きしない）：{out}")
        return 2
    shutil.copy2(os.path.join(case, hit[0]), out)
    print(f"写した：{out}（{hit[0]} を元の名前で）")
    return 0


def main(argv):
    a = list(argv)
    if len(a) < 2 or a[0] not in ("make", "link", "check", "move", "元資料", "見る用", "質疑", "納品"):
        print(__doc__)
        return 2
    cmd = a.pop(0)
    if cmd == "見る用":
        out = opt(a, "--出力")
        return cmd_view(a[0], out)
    if cmd == "make":
        kind = opt(a, "--種類", "住宅")
        nonres = opt(a, "--非住宅", "モデル")
        link = opt(a, "--リンク")
        name = opt(a, "--リンク名")
        work = opt(a, "--作業フォルダ")
        src = opt(a, "--元資料")
        owner = opt(a, "--担当")
        out = opt(a, "--納品")
        if kind not in ("住宅", "非住宅", "複合") or nonres not in ("モデル", "標準", "両方"):
            raise SystemExit("--種類 は 住宅・非住宅・複合、--非住宅 は モデル・標準・両方")
        return cmd_make(a[0], kind, nonres, link, name, work, src, owner, out)
    if cmd == "納品":
        if "--出す" in a:
            i = a.index("--出す")
            return cmd_deliver_out(a[0], a[i + 1:])
        return cmd_deliver(a[0], a[1] if len(a) > 1 else "")
    if cmd == "元資料":
        allow = "--読む許可" in a
        a = [x for x in a if x != "--読む許可"]
        return cmd_source(a[0], a[1] if len(a) > 1 else "", allow)
    if cmd == "link":
        name = opt(a, "--リンク名")
        if len(a) < 2:
            raise SystemExit("link <案件フォルダ> <パス>")
        case = os.path.abspath(a[0])
        work = find_work(case)
        name = name or read_setting(work, SETTING_NAME) or DEFAULT_NAME
        make_link(case, a[1], name)
        return 0
    if cmd == "check":
        return cmd_check(a[0])
    if cmd == "質疑":
        if "--出す" in a:
            i = a.index("--出す")
            if len(a) < i + 3 or not a[i + 1].isdigit():
                raise SystemExit("質疑 <案件フォルダ> --出す <N> <出し先フォルダ>")
            return cmd_qa_out(a[0], int(a[i + 1]), a[i + 2])
        if len(a) < 2:
            raise SystemExit("質疑 <案件フォルダ> <受け取った質疑回答書>")
        return cmd_qa(a[0], a[1])
    do = "--実行" in a
    a = [x for x in a if x != "--実行"]
    return cmd_move(a[0], do)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
