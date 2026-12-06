# -*- coding: utf-8 -*-
"""道具を使う前に毎回動く（hooks/hooks.json の PreToolUse）。

契約人数を超えている・ライセンスキーが無い／合わないときは、すべての道具（ファイルの書き込み・コマンド・ブラウザなど）を止める。
段の止め：拾い図 → 設計図書の根拠の頁 → 赤枠の仕様書 がそろい、計算に使う値すべてに根拠の頁がある（konkyo.py check の通行証）までは、
計算の段（ブラウザでの WEBプログラムの操作・公式入力シートへの書き込み・02_計算結果 への保存）に進ませない。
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
    # realpath：Windows の短い名前（RINME_~1 など）と長い名前を同じに扱う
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


SETUP_PY = ("dounyu_kakunin.py", "check_env.py", "license_check.py", "make_roles.py", "session_start.py")


def allowed_setup(tool, inp, work):
    """導入確認が済むまでに許す操作：初回設定（省エネ設定/ と CLAUDE.md の書き込み、ひな形の写し）、
    道具の確認、部品の入れ方、ライセンス・役割の操作。省エネの作業そのもの（案件・拾い図・ブラウザ）は止める。"""
    if allowed_fix(tool, inp, work):
        return True
    setdir = norm(os.path.join(work, "省エネ設定")) + "/"
    if tool in ("Write", "Edit", "MultiEdit"):
        f = norm(inp.get("file_path", ""))
        return f.startswith(setdir) or f == norm(os.path.join(work, "CLAUDE.md"))
    if tool in ("Bash", "PowerShell"):
        cmd = inp.get("command", "").strip().replace("${CLAUDE_PLUGIN_ROOT}", "PLUGIN_ROOT")
        if re.search(r"[;&|`$<>\n]", cmd):
            return False  # つなげたコマンドは許さない
        if re.fullmatch(r"(python|py|git)(\.exe)?\s+--version", cmd):
            return True
        if re.fullmatch(r"python(\.exe)?\s+-m\s+pip\s+install(\s+(pymupdf|pyyaml|openpyxl))+", cmd):
            return True
        if re.match(r"python(\.exe)?\s+(-I\s+)?\S*", cmd) and any(x in cmd for x in SETUP_PY) and ("shoene-kyotsu" in cmd or "PLUGIN_ROOT" in cmd):
            return True
        if re.match(r"(cp|copy|Copy-Item)\b", cmd) and "templates" in cmd and ("shoene-kyotsu" in cmd or "PLUGIN_ROOT" in cmd):
            return True
        if re.fullmatch(r"(mkdir|New-Item)\b.*", cmd) and "省エネ設定" in cmd:
            return True
    return False


RECORDS = ("表示名.json", "導入確認.json", "通行証.json", "根拠資料の指紋.json", "情報提供の同意.json")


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
GATE_HOW = ("段の順番：①拾い図（【AI出力】/00_拾い図）→ ②設計図書の根拠の頁（【AI出力】/03_根拠資料）→ ③赤枠の仕様書（【AI出力】/04_仕様書）→ ④計算。"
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


def calc_cases(tool, inp, work):
    """02_計算結果（【AI出力】・【格納】）を書く・移す操作なら、その案件フォルダの一覧を返す。None は関係なし。
    案件の分からない（場所の書き方が足りない）ときは [""]。"""
    if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
        toks = [str(inp.get("file_path", "")) + str(inp.get("notebook_path", ""))]
    elif tool in ("Bash", "PowerShell"):
        cmd = str(inp.get("command", ""))
        if "02_計算結果" not in cmd:
            return None
        if READ_CMD.match(cmd) and not re.search(r"[;&|`<>\n]", cmd):
            return None  # 中を見るだけ
        toks = tokens(cmd)
    else:
        return None
    cases = []
    for t in toks:
        if "02_計算結果" not in t:
            continue
        t = t.replace("\\", "/")
        if "【AI出力】" in t:
            c = t.split("【AI出力】")[0]
        elif "【格納】02_計算結果" in t:
            c = t.split("【格納】02_計算結果")[0]
        else:
            cases.append("")
            continue
        c = c.rstrip("/")
        cases.append(os.path.normcase(os.path.realpath(os.path.join(work, c))) if c else "")
    return cases or None


AI_SUBS = ("00_拾い図", "01_集計表", "02_計算結果", "03_根拠資料", "04_仕様書")
MKDIR = re.compile(r"(^|[\s;&|(])(mkdir|md|New-Item|ni)\b|makedirs|\.mkdir\(", re.I)


def folder_gate(tool, inp):
    """段のフォルダは、その段の資料を置くときに作る。まだ来ていない段のフォルダ（空のフォルダ）を先に作らせない。
    【AI出力】の中は決まった名前（AI_SUBS）だけ。【格納】は人が確かめて移す所なので Claude は書かない。止めるときは理由を返す。"""
    if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
        p = (str(inp.get("file_path", "")) + str(inp.get("notebook_path", ""))).replace("\\", "/")
        if "【格納】" in p:
            return "【格納】のフォルダは、人が確かめて移す所です。Claude は書きません（作ったものは【AI出力】に置く）。"
        if "【AI出力】" in p:
            rest = p.split("【AI出力】", 1)[1].strip("/").split("/")
            if len(rest) < 2 or rest[0] not in AI_SUBS:
                return f"【AI出力】の中に置けるのは {'・'.join(AI_SUBS)} だけです（「{rest[0]}」は決まった段のフォルダではありません）。"
        return ""
    if tool in ("Bash", "PowerShell"):
        cmd = str(inp.get("command", ""))
        if ("【AI出力】" in cmd or "【格納】" in cmd) and MKDIR.search(cmd):
            return ("段のフォルダを先に作らないでください。フォルダは、その段の資料を置くときに（資料を書くと同時に）できます。"
                    "まだ来ていない段（質疑回答・提出など）のフォルダは作りません。")
        for t in tokens(cmd):
            t = t.replace("\\", "/")
            if "【AI出力】" in t and not READ_CMD.match(cmd):
                sub = t.split("【AI出力】", 1)[1].strip("/").split("/")[0]
                if sub and sub not in AI_SUBS:
                    return f"【AI出力】の中に置けるのは {'・'.join(AI_SUBS)} だけです（「{sub}」は決まった段のフォルダではありません）。"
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
        return "02_計算結果 への書き込みは、案件フォルダから省かずに場所を書いてください（どの案件か照らせないため止めました）。"
    ok = konkyo.valid_passes(work)
    bad = [c for c in cases if c not in ok]
    if bad:
        return f"{os.path.basename(bad[0])} は段がそろっていないため、02_計算結果（計算の段）に書けません。"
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


def main():
    try:
        ev = json.load(sys.stdin)
    except Exception:
        ev = {}
    work = os.environ.get("CLAUDE_PROJECT_DIR") or ev.get("cwd") or os.getcwd()
    if not os.path.exists(os.path.join(work, "省エネ設定")):
        sys.exit(0)
    tool = ev.get("tool_name", "")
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
               "プラグインを入れ直すまで作業はできません。手順：/plugin で省エネのプラグインを削除してから入れ直す"
               "（kousin スキルの「改ざんを検知したとき」）。")
        sys.stderr.buffer.write(msg.encode("utf-8"))
        sys.exit(2)
    if allowed_fix(tool, ev.get("tool_input") or {}, work):
        sys.exit(0)
    if lic:
        msg = (f"【停止中】契約人数 {lic.get('人数')} 名に対して役割が {len(people)} 名分あるため、すべての作業を止めています。"
               f"役割を契約人数まで減らすまで、ほかの作業はできません。社員一覧.md から外す人を消し、"
               f"shoene-setup の「役割を作り直す」（make_roles.py）を実行してください。人数を増やすときは配布元へお申し込みください。")
    else:
        msg = f"【停止中】{why}。すべての作業を止めています。配布元から受け取ったキーを 省エネ設定/.保護/ライセンス.txt に置いてください。"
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
