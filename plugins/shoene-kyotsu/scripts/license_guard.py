# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""道具を使う前に毎回動く（hooks/hooks.json の PreToolUse）。

契約人数を超えている・ライセンスキーが無い／合わないときは、すべての道具（ファイルの書き込み・コマンド・ブラウザなど）を止める。
段の止め：拾い図 → 設計図書の根拠の頁 → 赤枠の仕様書 がそろい、計算に使う値すべてに根拠の頁がある（konkyo.py check の通行証）までは、
計算の段（ブラウザでの WEBプログラムの操作・公式入力シートへの書き込み・計算書のフォルダ（【AI出力】03_・04_）への保存）に進ませない。
止めている間にできるのは、読むことと、人数を減らすための操作（役割ファイルの削除、社員一覧・ライセンスキーの書き換え）だけ。
省エネの作業フォルダ（省エネ設定/ がある所）でだけ働く。

終了コード 2 で止める（Claude Code の決まり）。理由は標準エラーに書く。
"""
import json
import os
import re
import subprocess
import sys

sys.dont_write_bytecode = True  # プラグインのフォルダに何も書かない
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import license_check  # noqa: E402
import dounyu_kakunin  # noqa: E402
import konkyo  # noqa: E402

READ_ONLY = {"Read", "Glob", "Grep", "LS", "TodoWrite", "TaskCreate", "TaskUpdate", "TaskList", "TaskGet", "ToolSearch",
             "Skill", "AskUserQuestion"}  # 手順を読む・利用者に聞くことは、止まっている間もできる



def norm(p):
    # realpath：Windows の短い名前（YAMADA~1 など）と長い名前を同じに扱う
    return os.path.normcase(os.path.realpath(os.path.abspath(p))).replace("\\", "/")


def allowed_fix(tool, inp, work):
    """人数を減らすための操作なら許す。"""
    agents = norm(os.path.join(work, ".claude", "agents")) + "/"
    fixfiles = {norm(os.path.join(work, "省エネ設定", "社員一覧.md")), norm(license_check.license_path(work)), norm(os.path.join(work, "省エネ設定", ".保護", "ライセンス.txt"))}
    if tool in ("Write", "Edit", "MultiEdit"):
        f = norm(inp.get("file_path", ""))
        return f in fixfiles or f.startswith(agents)
    if tool in ("Bash", "PowerShell"):
        cmd = inp.get("command", "")
        # 役割ファイルの削除・移動、または役割の作り直し（make_roles.py）だけ
        if re.search(r"[;&|`$<>\n]", cmd):
            return False  # つなげたコマンドは許さない
        if "make_roles.py" in cmd:
            return True
        if re.search(r"\b(rm|del|Remove-Item|mv|move|Move-Item)\b", cmd) and "agents" in cmd:
            return True
    return False


BROWSER = ("mcp__claude-in-chrome__", "mcp__Claude_Browser__", "mcp__remote-devices__Claude_Browser__")
BROWSER_OK = {"computer", "find", "form_input", "read_page", "get_page_text", "navigate", "preview_start", "browser_batch",
              "tabs_context", "tabs_context_mcp", "tabs_create", "tabs_create_mcp", "tabs_select", "tabs_close", "tabs_close_mcp",
              "request_access"}
KEY_PAGE = re.compile(r"https?://[^\s）)」>\]]+/pricing/(?:license-key|tool-start)/")   # HP の URL を tool-start に変えても読む


def key_page():
    """ライセンスキー発行ページの URL。配布所の写し（plugins/marketplaces/shoene-kit/はじめに読む.md）から読む
    （URL は配布するときに入る。プラグインの中には書かない）。見つからなければ空。"""
    root = os.path.dirname(HERE)  # .../plugins/cache/shoene-kit/shoene-kyotsu/<版>
    plugins = os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(root))))
    for f in (os.path.join(plugins, "marketplaces", "shoene-kit", "はじめに読む.md"),
              os.path.join(os.path.expanduser("~"), ".claude", "plugins", "marketplaces", "shoene-kit", "はじめに読む.md")):
        try:
            m = KEY_PAGE.search(open(f, encoding="utf-8").read())
            if m:
                return m.group(0)
        except OSError:
            pass
    return ""


def host(url):
    m = re.match(r"https?://([^/\s?#]+)", str(url or ""))
    return m.group(1).lower() if m else ""


def allowed_key_apply(tool, inp, page=None):
    """ライセンスキーがまだ無い（期限切れも）ときに、ライセンスキー発行ページでの申し込みを Claude が補助する
    ブラウザの操作だけ許す。開く先（url）は発行ページと同じサイトだけ。ページ内の操作（読む・欄に打つ・押す）は許す。"""
    name = next((tool[len(p):] for p in BROWSER if tool.startswith(p)), None)
    if name not in BROWSER_OK:
        return False
    if name == "browser_batch":
        acts = inp.get("actions") or []
        return isinstance(acts, list) and all(
            isinstance(a, dict) and allowed_key_apply(BROWSER[0] + str(a.get("name", "")), a.get("input") or {}, page) for a in acts)
    if "url" in inp:
        page = key_page() if page is None else page
        return bool(page) and host(inp.get("url")) == host(page)
    return name != "preview_start"  # preview_start は url つきだけ


UNINSTALL = re.compile(r'(&\s*)?("[^"<>|;&`$\n]*claude(\.exe)?"|\'[^\'<>|;&`$\n]*claude(\.exe)?\'|[^\s"\'<>|;&`$]*claude(\.exe)?)\s+plugin\s+'
                       r'(uninstall\s+shoene-(kyotsu|jutaku|hijutaku)@shoene-kit(\s+--scope\s+(user|project|local))?|marketplace\s+remove\s+shoene-kit|list)\s*',
                       re.IGNORECASE)


def allowed_uninstall(tool, inp):
    """取り外し（アンインストール）の 1 行なら、止まっている間も許す。
    claude plugin uninstall shoene-…@shoene-kit・claude plugin marketplace remove shoene-kit・claude plugin list だけ（つなげたコマンドは許さない）。"""
    if tool not in ("Bash", "PowerShell"):
        return False
    cmd = str(inp.get("command", "")).strip()
    if re.search(r"[;|`<>\n]|&&", cmd):
        return False
    return bool(UNINSTALL.fullmatch(cmd))


KOUSIN = re.compile(r'(python|py)(\.exe)?\s+(-I\s+)?("([^"]+)"|\'([^\']+)\'|(\S+))(\s+--(入れ直し|見るだけ)|\s+--取り外し(\s+("[^"]*"|\'[^\']*\'|[^\s"\']+))?(\s+--実行)?)?\s*')


def allowed_update(tool, inp):
    """更新・入れ直し・取り外し（kousin_run.py）の 1 行なら、止まっている間も許す。
    このガードと同じプラグインの kousin_run.py を指していて、そのファイルが配布元の版のままのときだけ。"""
    if tool not in ("Bash", "PowerShell"):
        return False
    cmd = str(inp.get("command", "")).strip()
    if re.search(r"[;&|`<>\n]", cmd):
        return False  # つなげたコマンドは許さない
    m = KOUSIN.fullmatch(cmd)
    if not m:
        return False
    path = m.group(5) or m.group(6) or m.group(7)
    root = os.path.dirname(HERE)
    mine = os.path.join(root, "scripts", "kousin_run.py")
    path = path.replace("${CLAUDE_PLUGIN_ROOT}", root).replace("$CLAUDE_PLUGIN_ROOT", root)
    if "$" in path:
        return False
    if norm(path) != norm(mine):
        return False
    return license_check.file_intact(root, "scripts/kousin_run.py")


SETUP_PY = ("dounyu_kakunin.py", "check_env.py", "license_check.py", "make_roles.py", "session_start.py", "claude_md.py")


PLUGIN_READ = re.compile(r'(cat|type|Get-Content|gc|head|more)(\s+-(Raw|Encoding\s+\S+|n\s*\d+|TotalCount\s+\d+))*\s+("([^"]+)"|\'([^\']+)\'|(\S+))(\s+-(Raw|Encoding\s+\S+))*\s*', re.IGNORECASE)


def plugin_file_read(cmd):
    """このプラグインの中のファイル（手順書・ひな形など）を読むだけのコマンドか。書き込み・つなげたコマンドは数えない。"""
    m = PLUGIN_READ.fullmatch(cmd.strip())
    if not m:
        return False
    root = os.path.dirname(HERE)
    path = (m.group(5) or m.group(6) or m.group(7)).replace("PLUGIN_ROOT", root)
    return norm(path).startswith(norm(root) + "/")


def allowed_setup(tool, inp, work):
    """導入確認が済むまでに許す操作：初回設定（省エネ設定/ と CLAUDE.md の書き込み、ひな形の写し）、
    道具の確認、部品の入れ方、ライセンス・役割の操作。省エネの作業そのもの（案件・拾い図・ブラウザ）は止める。"""
    if allowed_fix(tool, inp, work):
        return True
    setdir = norm(os.path.join(work, "省エネ設定")) + "/"
    if tool in ("Write", "Edit", "MultiEdit"):
        f = norm(inp.get("file_path", ""))
        return f.startswith(setdir) or f in (norm(os.path.join(work, "CLAUDE.md")), norm(os.path.join(work, ".claude", "CLAUDE.md")))
    if tool in ("Bash", "PowerShell"):
        cmd = inp.get("command", "").strip().replace("${CLAUDE_PLUGIN_ROOT}", "PLUGIN_ROOT")
        if re.search(r"[;&|`$<>\n]", cmd):
            return False  # つなげたコマンドは許さない
        if re.fullmatch(r"(python|py|git)(\.exe)?\s+--version", cmd):
            return True
        if re.fullmatch(r"(python|py)(\.exe)?\s+-m\s+pip\s+install(\s+--user)?(\s+(pymupdf|pyyaml|openpyxl|python-docx))+", cmd):
            return True
        if plugin_file_read(cmd):
            return True  # このプラグインの手順書などを読むだけ
        if re.match(r"python(\.exe)?\s+(-I\s+)?\S*", cmd) and any(x in cmd for x in SETUP_PY) and ("shoene-kyotsu" in cmd or "PLUGIN_ROOT" in cmd):
            return True
        if re.match(r"(cp|copy|Copy-Item)\b", cmd) and "templates" in cmd and ("shoene-kyotsu" in cmd or "PLUGIN_ROOT" in cmd):
            return True
        if re.fullmatch(r"(mkdir|New-Item)\b.*", cmd) and "省エネ設定" in cmd:
            return True
    return False


RECORDS = ("表示名.json", "導入確認.json", "通行証.json", "根拠資料の指紋.json", "情報提供の同意.json", "最新図の確認.json")


def record_touch(tool, inp):
    """表示名・導入確認の記録を Claude が作る・書き換える・消す操作なら True（読むことはできる）。"""
    if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
        path = str(inp.get("file_path", "")) + str(inp.get("notebook_path", ""))
        return any(path.replace("\\", "/").endswith("/" + r) or path == r for r in RECORDS)
    if tool in ("Bash", "PowerShell"):
        return any(r in str(inp.get("command", "")) for r in RECORDS)
    return False


BROWSER_ACT = ("navigate", "computer", "form_input", "javascript_tool", "javascript_exec", "browser_batch", "file_upload")
READ_CMD = re.compile(r"\s*(ls|dir|Get-ChildItem|gci|cat|type|Get-Content|gc|Test-Path)\b")
GATE_HOW = ("段の順番：①拾い図（【AI出力】05_拾い図）→ ②設計図書の根拠の頁（【AI出力】02_設計図書）→ ③赤枠の仕様書（【AI出力】06_仕様書）"
            "→ ④計算（【AI出力】03_外皮計算書・03_モデル建物法計算書・03_標準入力法計算書・04_イチエネ計算書）→ ⑤書類（【AI出力】01_書類）。"
            "konkyo.py で list（根拠が要る値の一覧）→ 根拠対応表に資料・頁を埋める → make（根拠の頁の PDF）→ check（照らす）を行い、"
            "「段がそろった」と出てから計算に進む：python -I ${CLAUDE_PLUGIN_ROOT}/scripts/konkyo.py check <案件フォルダ>")


def is_browser_act(tool):
    if "claude-in-chrome__" not in tool and "Claude_Browser__" not in tool:
        return False
    return tool.rsplit("__", 1)[-1] in BROWSER_ACT


def tokens(cmd):
    """コマンドの中の場所らしい語（引用符の中はひとまとまり）。"""
    out = re.findall(r'"([^"]*)"', cmd) + re.findall(r"'([^']*)'", cmd)
    rest = re.sub(r'"[^"]*"|\'[^\']*\'', " ", cmd)
    return out + rest.split()


CALC_WORDS = tuple(konkyo.CALC_STAGES)


def stage_of(t):
    """場所の中の「【AI出力】<段>」の段の名前（無ければ None、決まっていない名前は ""）。"""
    t = t.replace("\\", "/")
    if konkyo.AI not in t:
        return None
    after = t.split(konkyo.AI, 1)[1]
    first = after.split("/")[0]
    return first if first in konkyo.STAGES else ("" if first or after else None)


def calc_cases(tool, inp, work):
    """計算書のフォルダ（【AI出力】03_〜・04_イチエネ計算書）を書く・移す操作なら、その案件フォルダの一覧を返す。None は関係なし。
    案件の分からない（場所の書き方が足りない）ときは [""]。"""
    if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
        toks = [str(inp.get("file_path", "")) + str(inp.get("notebook_path", ""))]
    elif tool in ("Bash", "PowerShell"):
        cmd = str(inp.get("command", ""))
        if not any(w in cmd for w in CALC_WORDS):
            return None
        if READ_CMD.match(cmd) and not re.search(r"[;&|`<>\n]", cmd):
            return None  # 中を見るだけ
        toks = tokens(cmd)
    else:
        return None
    cases = []
    for t in toks:
        if not any(w in t for w in CALC_WORDS):
            continue
        t = t.replace("\\", "/")
        if stage_of(t) not in CALC_WORDS:
            cases.append("")
            continue
        c = t.split(konkyo.AI)[0].rstrip("/")
        cases.append(os.path.normcase(os.path.realpath(os.path.join(work, c))) if c else "")
    return cases or None


AI_SUBS = konkyo.STAGES
NAMES = "・".join(konkyo.AI + x for x in AI_SUBS)


def bad_stage_msg(name):
    return (f"案件フォルダの直下に置ける段のフォルダは {NAMES} だけです（「{konkyo.AI}{name}」は決まった名前ではありません。"
            "「【AI出力】/05_拾い図」のように間に / を入れる形も使いません）。")


def folder_gate(tool, inp):
    """段のフォルダは案件フォルダの直下の「【AI出力】<番号_名前>」だけ（case_folder.py が案件を作るときに作る）。
    決まっていない名前（【AI出力】質疑回答・版ごとのフォルダなど）には書かせない。【格納】は使わない。止めるときは理由を返す。"""
    if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
        p = (str(inp.get("file_path", "")) + str(inp.get("notebook_path", ""))).replace("\\", "/")
        toks = [p]
    elif tool in ("Bash", "PowerShell"):
        cmd = str(inp.get("command", ""))
        if READ_CMD.match(cmd) and not re.search(r"[;&|`<>\n]", cmd):
            return ""
        toks = [t.replace("\\", "/") for t in tokens(cmd)]
    else:
        return ""
    for t in toks:
        if "【格納】" in t and not (tool in ("Bash", "PowerShell") and READ_CMD.match(str(inp.get("command", "")))):
            return "【格納】のフォルダは使いません。作ったものは案件フォルダ直下の【AI出力】<番号_名前> に置いたままにします。"
        st = stage_of(t)
        if st == "":
            after = t.split(konkyo.AI, 1)[1]
            return bad_stage_msg(after.split("/")[0] or "/" + after.lstrip("/").split("/")[0])
    return ""


def step_gate(tool, inp, work):
    """段の止め。止めるときはその理由を返す。"""
    why = folder_gate(tool, inp)
    if why:
        return why
    if is_browser_act(tool):
        url = str(inp.get("url", ""))
        if tool.endswith("__navigate") and url and "lowenergy" not in url:
            return ""  # WEBプログラム以外のページを開くだけ
        if konkyo.valid_passes(work):
            return ""
        return "計算の段（ブラウザでの WEBプログラムの操作）に進める案件がありません（通行証が無いか、入力の値・根拠対応表があとで変わった）。"
    if tool in ("Bash", "PowerShell") and "excel_apply.ps1" in str(inp.get("command", "")):
        ok = konkyo.valid_passes(work)
        for t in tokens(str(inp.get("command", ""))):
            p = os.path.normcase(os.path.realpath(os.path.join(work, t)))
            if any(p.startswith(c + os.sep) for c in ok):
                return ""
        return "公式の入力シートへの書き込み（excel_apply.ps1）は計算の段です。この案件は段がそろっていません（案件フォルダの場所を省かずに書いてください）。"
    cases = calc_cases(tool, inp, work)
    if cases is None:
        return ""
    if "" in cases:
        return "計算書のフォルダ（【AI出力】03_・04_）への書き込みは、案件フォルダから省かずに場所を書いてください（どの案件か照らせないため止めました）。"
    ok = konkyo.valid_passes(work)
    bad = [c for c in cases if c not in ok]
    if bad:
        return f"{os.path.basename(bad[0])} は段がそろっていないため、計算書のフォルダ（【AI出力】03_・04_。計算の段）に書けません。"
    return ""


DB_WORDS = ("拾い方の決まり", "決まりと根拠", "根拠のデータベース", "根拠一覧", "根拠データベース")


def database_copy(tool, inp):
    """相談役の根拠のデータベースを作業フォルダに作る・写す操作なら、その理由を返す。"""
    if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
        path = str(inp.get("file_path", "")) + str(inp.get("notebook_path", ""))
        if any(w in path for w in DB_WORDS):
            return "根拠の文書の名前のファイルへの書き込み"
        body = str(inp.get("content", "")) + str(inp.get("new_string", ""))
        if "【技3-" in body or ("【住2024" in body and "【RCQA" in body):
            return "根拠の文書の書き方（資料の略号つき）での書き込み"
    if tool in ("Bash", "PowerShell"):
        cmd = str(inp.get("command", ""))
        if any(w in cmd for w in DB_WORDS) and re.search(r"\b(cp|copy|Copy-Item|mv|move|Move-Item|cat|type|Get-Content|tee|Out-File|Set-Content)\b", cmd):
            return "根拠の文書の写し"
    return ""


# プラグインの中身を丸ごと写す操作（担当の考え「入口は広くても、オリジナルはここだけ」）。
# 読んで動くこと（手順書を読む・スクリプトを動かす）は止めない。写して使う決まりのもの（ひな形・入力の例・拾い図のスクリプトの雛形）は 1 つずつなら通す。
ORIGINAL_MARK = "SHOENE-ORIGINAL"   # 手順書・スキル・スクリプトの頭の著作権の1行の印（tools/copyright_stamp.py）
PLUGIN_LOC = re.compile(r"PLUGIN_ROOT|CLAUDE_PLUGIN_ROOT|plugins[\\/]+(cache|marketplaces)[\\/]+shoene-kit", re.IGNORECASE)
COPY_VERB = re.compile(r"(?<![\w.-])(cp|copy|Copy-Item|cpi|xcopy|robocopy|mv|move|Move-Item|mi|tar|zip|7z|Compress-Archive|rsync|scp|ditto)(?![\w.-])", re.IGNORECASE)
READ_TO_FILE = re.compile(r"(?<![\w.-])(cat|type|Get-Content|gc|more)(?![\w.-]).*(>|Out-File|Set-Content|Add-Content|Tee-Object|\btee\b)", re.IGNORECASE)
PY_COPY = re.compile(r"shutil\.(copy|copy2|copyfile|copytree|move|make_archive)|zipfile|tarfile", re.IGNORECASE)
COPY_OK = re.compile(r"(templates[\\/][^\\/]+\.md|_例\.yaml|make_hiroi_template\.py)$", re.IGNORECASE)
RECURSIVE = re.compile(r"(?<![\w-])(-r|-R|-a|--recursive|-Recurse|/s|/e|/mir)(?![\w-])", re.IGNORECASE)


def _tokens(cmd):
    return [a or b or c for a, b, c in re.findall(r'"([^"]*)"|\'([^\']*)\'|(\S+)', cmd)]


# プラグインのファイルを書き換える・消す操作（著作権の1行を消す・書き換えるのを含む。担当「著作権の一行を消せないように」）。
# 書き換えられても改ざん検知（license_check.verify_all）で作業は止まるが、その前にここで止める。
EDIT_VERB = re.compile(r"(?<![\w.-])(sed\s+(-[a-zA-Z]*i|--in-place)|perl\s+-[a-zA-Z]*i|Set-Content|sc|Add-Content|ac|Out-File|Clear-Content|clc|"
                       r"Remove-Item|ri|rm|del|erase|rmdir|rd|truncate|Rename-Item|rni|ren|mv|move|Move-Item|mi|attrib|icacls|tee|Tee-Object)(?![\w.-])",
                       re.IGNORECASE)
PY_WRITE = re.compile(r"write_text|write_bytes|\.write\(|open\([^)]*['\"](w|a|r\+|wb|ab)['\"]|os\.(remove|unlink|rename|replace)|shutil\.(rmtree|move)",
                      re.IGNORECASE)
REDIRECT = re.compile(r"(?<![0-9])>{1,2}\s*(\"[^\"]+\"|'[^']+'|\S+)")


def _in_plugin(path, root):
    p = path.replace("${CLAUDE_PLUGIN_ROOT}", "PLUGIN_ROOT").replace("$env:CLAUDE_PLUGIN_ROOT", "PLUGIN_ROOT")
    return bool(PLUGIN_LOC.search(p)) or (bool(root) and root in os.path.abspath(p).replace("\\", "/").lower()) \
        or (bool(root) and root in p.replace("\\", "/").lower())


def plugin_edit(tool, inp):
    """プラグインのファイル（手順書・スキル・スクリプト。頭に著作権の1行）を書き換える・消す操作なら、その理由を返す（止める）。"""
    root = os.path.dirname(HERE).replace("\\", "/").lower()
    if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
        path = str(inp.get("file_path", "")) + str(inp.get("notebook_path", ""))
        if path and _in_plugin(path, root):
            return "プラグインのファイルを書き換える（著作権の1行を消す・書き換えるのを含む）"
        return ""
    if tool not in ("Bash", "PowerShell"):
        return ""
    cmd = str(inp.get("command", "")).replace("${CLAUDE_PLUGIN_ROOT}", "PLUGIN_ROOT").replace("$env:CLAUDE_PLUGIN_ROOT", "PLUGIN_ROOT")
    for m in REDIRECT.finditer(cmd):
        if _in_plugin(m.group(1).strip("\"'"), root):
            return "プラグインのファイルに書き込む"
    toks = [t for t in _tokens(cmd) if _in_plugin(t, root)]
    if toks and (EDIT_VERB.search(cmd) or PY_WRITE.search(cmd)):
        return "プラグインのファイルを書き換える・消す（著作権の1行を消す・書き換えるのを含む）"
    return ""


def plugin_copy(tool, inp):
    """プラグインの中身を丸ごと写す・まとめる操作なら、その理由を返す（止める）。"""
    if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
        path = str(inp.get("file_path", "")) + str(inp.get("notebook_path", ""))
        body = str(inp.get("content", "")) + str(inp.get("new_string", "")) + str(inp.get("new_source", ""))
        for e in inp.get("edits") or []:
            body += str((e or {}).get("new_string", ""))
        name = os.path.basename(path.replace("\\", "/"))
        if ORIGINAL_MARK in body and not (name.startswith("make_hiroi") and name.endswith(".py")):
            return "プラグインの手順書・スクリプトの中身（著作権の1行つき）をほかのファイルに書く"
        return ""
    if tool not in ("Bash", "PowerShell"):
        return ""
    cmd = str(inp.get("command", "")).replace("${CLAUDE_PLUGIN_ROOT}", "PLUGIN_ROOT").replace("$env:CLAUDE_PLUGIN_ROOT", "PLUGIN_ROOT")
    root = os.path.dirname(HERE).replace("\\", "/").lower()
    flat = cmd.replace("\\", "/").lower()
    if not (PLUGIN_LOC.search(cmd) or root in flat):
        return ""
    if not (COPY_VERB.search(cmd) or READ_TO_FILE.search(cmd) or PY_COPY.search(cmd)):
        return ""
    srcs = [t for t in _tokens(cmd) if PLUGIN_LOC.search(t) or root in t.replace("\\", "/").lower()]
    if srcs and all(COPY_OK.search(t.rstrip("/\\")) and "*" not in t for t in srcs) and not RECURSIVE.search(cmd) \
            and not PY_COPY.search(cmd) and not re.search(r"(?<![\w.-])(tar|zip|7z|Compress-Archive)(?![\w.-])", cmd, re.IGNORECASE):
        return ""   # ひな形・入力の例・雛形を 1 つずつ写す（決まりの使い方）
    return "プラグインのフォルダ・ファイルを写す・まとめる"


def main():
    try:
        ev = json.load(sys.stdin)
    except Exception:
        ev = {}
    work = os.environ.get("CLAUDE_PROJECT_DIR") or ev.get("cwd") or os.getcwd()
    tool = ev.get("tool_name", "")
    pe = plugin_edit(tool, ev.get("tool_input") or {})   # 作業フォルダの外でも止める
    if pe:
        sys.stderr.buffer.write(("【止めました】省エネ計算 自動ツールのファイル（手順書・スキル・スクリプト）は書き換え・削除ができません（" + pe + "）。"
                                 "頭の著作権の1行（SHOENE-ORIGINAL）を消す・書き換えることは利用規約で禁止しています。"
                                 "書き換えられたファイルは改ざん検知で見つかり、入れ直すまですべての作業が止まります。"
                                 "直したいところがあるときは、配布元にお問い合わせくださいと伝えてください。").encode("utf-8"))
        sys.exit(2)
    pc = plugin_copy(tool, ev.get("tool_input") or {})   # 作業フォルダの外でも止める
    if pc:
        sys.stderr.buffer.write(("【止めました】省エネ計算 自動ツールの中身（手順書・スキル・スクリプト）を写す・まとめることはできません（" + pc + "）。"
                                 "オリジナルは正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけで、写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは利用規約で禁止しています。"
                                 "ツールの使い方を知りたいときは、手順書を読みながら作業を進めるか、配布元にお問い合わせくださいと伝えてください。"
                                 "ひな形・入力の例・拾い図のスクリプトの雛形は、決まりどおり 1 つずつなら写せます。").encode("utf-8"))
        sys.exit(2)
    if not os.path.exists(os.path.join(work, "省エネ設定")):
        sys.exit(0)
    if tool in READ_ONLY:
        sys.exit(0)
    if record_touch(tool, ev.get("tool_input") or {}):
        sys.stderr.buffer.write(("【止めました】表示名と導入確認の記録は、利用者ご本人が導入確認の画面で決めるものです。Claude は作る・書き換える・消すことができません。"
                                 "表示名を変えたいときは「表示名は、ツールの中では変えられません。変えるには再度のご購入（配布元から新しいライセンスキー）が必要です」と伝えてください。").encode("utf-8"))
        sys.exit(2)
    db = database_copy(tool, ev.get("tool_input") or {})
    if db:
        sys.stderr.buffer.write(("【止めました】相談役の根拠のデータベースは配布元だけが更新します。作業フォルダに根拠の文書を作る・写す操作はできません（" + db + "）。"
                                 "新しい資料は「配布元の更新をお待ちください」と担当者に伝えてください。").encode("utf-8"))
        sys.exit(2)
    if allowed_update(tool, ev.get("tool_input") or {}):
        sys.exit(0)  # 更新・入れ直しは、ライセンス・改ざん検知・導入確認で止まっている間もできる
    if allowed_uninstall(tool, ev.get("tool_input") or {}):
        sys.exit(0)  # 取り外し（アンインストール）も、止まっている間もできる
    lic, why = license_check.read_license(work)
    people = license_check.count_roles(work)
    tamper = license_check.verify_all()
    if not tamper and lic and len(people) <= license_check.seats(lic):
        why_d = dounyu_kakunin.status(work)
        if not why_d:
            gate = step_gate(tool, ev.get("tool_input") or {}, work)
            if gate:
                sys.stderr.buffer.write(("【段の止め】" + gate + GATE_HOW).encode("utf-8"))
                sys.exit(2)
            sys.exit(0)
        if allowed_setup(tool, ev.get("tool_input") or {}, work):
            sys.exit(0)
        msg = (f"【導入確認がまだ】{why_d}。終わるまで省エネの作業はできません（初回設定・道具の確認はできます）。"
               f"Claude が次の 1 行を実行すると導入確認の画面が開くので、利用者ご本人にボタンで答えてもらってください（Claude は代わりに答えられません）："
               f"{dounyu_kakunin.command_line(work)}")
        sys.stderr.buffer.write(msg.encode("utf-8"))
        sys.exit(2)
    if tamper:
        msg = ("【停止中】プラグインの改ざんを検知したため、すべての作業を止めています（" + "／".join(tamper) + "）。"
               "プラグインを入れ直すまで作業はできません。利用者の「入れ直す」のあと、次の 1 行で入れ直す："
               f'python -I "{os.path.join(os.path.dirname(HERE), "scripts", "kousin_run.py")}" --入れ直し'
               "（kousin スキルの「改ざんを検知したとき」）。")
        sys.stderr.buffer.write(msg.encode("utf-8"))
        sys.exit(2)
    if allowed_fix(tool, ev.get("tool_input") or {}, work):
        sys.exit(0)
    if not lic and allowed_key_apply(tool, ev.get("tool_input") or {}):
        sys.exit(0)  # キーの申し込みの補助（発行ページだけ）
    if lic:
        msg = (f"【停止中】契約人数 {lic.get('人数')} 名に対して役割が {len(people)} 名分あるため、すべての作業を止めています。"
               f"役割を契約人数まで減らすまで、ほかの作業はできません。外す人を Claude に伝えてください（Claude が社員の一覧から外し、"
               f"初回設定の「役割を作り直す」で作り直します）。人数を増やすときは配布元へお申し込みください。")
    else:
        msg = f"【停止中】{why}。すべての作業を止めています。配布元から受け取ったキーを、この会話に貼ってください（Claude が決まった場所に置きます）。" \
              "キーがまだ無いときは、Claude がライセンスキー発行ページでの申し込みを手伝えます（初回設定の「キーの申し込みの補助」。ブラウザは発行ページでだけ使えます）。"
    sys.stderr.buffer.write(msg.encode("utf-8"))
    sys.exit(2)


class _Copy:
    """止めた文を、画面にはそのまま出しながら写しておく（止まった場面の記録のため）。"""

    def __init__(self, real):
        self.real, self.data = real, b""

    def write(self, b):
        self.data += b
        return self.real.write(b)

    def flush(self):
        self.real.flush()


class _Err:
    def __init__(self, real):
        self._r, self.buffer = real, _Copy(real.buffer)

    def write(self, t):
        return self._r.write(t)

    def flush(self):
        self._r.flush()


def run():
    """main を動かし、止めたとき（終了コード 2）だけ、協力するの人の分を kaizen.log_stop で手元に記録する。
    記録の準備や記録に失敗しても、止める・通すの結果は変わらない。"""
    try:
        import io
        raw = sys.stdin.buffer.read()
        sys.stdin = io.TextIOWrapper(io.BytesIO(raw), encoding="utf-8")
        err = _Err(sys.stderr)
        sys.stderr = err
    except Exception:
        main()
        return
    try:
        main()
    except SystemExit as e:
        if e.code == 2:
            try:
                import kaizen
                ev = json.loads(raw.decode("utf-8") or "{}")
                work = os.environ.get("CLAUDE_PROJECT_DIR") or ev.get("cwd") or os.getcwd()
                msg = err.buffer.data.decode("utf-8", "replace")
                m = re.match(r"【(.+?)】", msg)
                kaizen.log_stop(work, m.group(1) if m else "止め", msg, ev.get("tool_name", ""))
            except Exception:
                pass
        raise


if __name__ == "__main__":
    run()
