# -*- coding: utf-8 -*-
"""道具を使う前に毎回動く（hooks/hooks.json の PreToolUse）。

契約人数を超えている・ライセンスキーが無い／合わないときは、すべての道具（ファイルの書き込み・コマンド・ブラウザなど）を止める。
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

READ_ONLY = {"Read", "Glob", "Grep", "LS", "TodoWrite", "TaskCreate", "TaskUpdate", "TaskList", "TaskGet", "ToolSearch"}


def norm(p):
    return os.path.normcase(os.path.abspath(p)).replace("\\", "/")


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
    db = database_copy(tool, ev.get("tool_input") or {})
    if db:
        sys.stderr.buffer.write(("【止めました】相談役の根拠のデータベースは配布元だけが更新します。作業フォルダに根拠の文書を作る・写す操作はできません（" + db + "）。"
                                 "新しい資料は「配布元の更新をお待ちください」と担当者に伝えてください。").encode("utf-8"))
        sys.exit(2)
    lic, why = license_check.read_license(work)
    people = license_check.count_roles(work)
    tamper = license_check.verify_all()
    if not tamper and lic and len(people) <= license_check.seats(lic):
        sys.exit(0)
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


if __name__ == "__main__":
    main()
