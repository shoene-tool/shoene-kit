# -*- coding: utf-8 -*-
"""省エネのプラグインを、1 回の実行で最新の版にする（または入れ直す）。

使い方:
  python -I kousin_run.py              配布所の最新を読み、入っている省エネのプラグインを新しい版にする
  python -I kousin_run.py --入れ直し   入っている省エネのプラグインを消して入れ直す（改ざん検知で止まったとき）
  python -I kousin_run.py --見るだけ   使う claude コマンドの場所と、入っているプラグインを見せるだけ

利用者が起動時の【更新のお知らせ】のボタン「更新する」を押したときに、Claude が実行する。
ライセンスや改ざん検知で止まっている間も、ガードはこの 1 行だけは通す（このファイルが配布元の版のままのときだけ）。
変えるのは Claude Code のプラグインだけ。作業フォルダ（設定・社員一覧・記憶・案件）には触らない。
"""
import glob
import json
import os
import shutil
import subprocess
import sys

MARKET = "shoene-kit"
PLUGINS = ["shoene-kyotsu", "shoene-jutaku", "shoene-hijutaku"]
REPO = "shoene-tool/shoene-kit"


def say(s):
    sys.stdout.buffer.write((s + "\n").encode("utf-8"))
    sys.stdout.flush()


def find_claude():
    """claude コマンドの場所。PATH に無ければ、ふつうの入れ場所と Claude デスクトップアプリの中を探す（いちばん新しい版）。"""
    p = shutil.which("claude")
    if p:
        return p
    home = os.path.expanduser("~")
    local = os.environ.get("LOCALAPPDATA", os.path.join(home, "AppData", "Local"))
    roaming = os.environ.get("APPDATA", os.path.join(home, "AppData", "Roaming"))
    cands = [os.path.join(home, ".local", "bin", "claude.exe")]
    for pat in (os.path.join(local, "Claude-Data", "*", "claude-code", "*", "*", "claude.exe"),
                os.path.join(local, "Claude-Data", "*", "claude-code", "*", "claude.exe"),
                os.path.join(roaming, "Claude", "claude-code", "*", "claude.exe"),
                os.path.join(local, "AnthropicClaude", "*", "claude.exe")):
        cands += sorted(glob.glob(pat), key=os.path.getmtime, reverse=True)
    for c in cands:
        if os.path.isfile(c):
            return c
    return None


def installed():
    """入っている省エネのプラグイン（Claude Code の記録 installed_plugins.json から）。"""
    cfg = os.environ.get("CLAUDE_CONFIG_DIR") or os.path.join(os.path.expanduser("~"), ".claude")
    f = os.path.join(cfg, "plugins", "installed_plugins.json")
    names = []
    try:
        data = json.load(open(f, encoding="utf-8"))
        keys = (data.get("plugins") or data).keys()
        for k in keys:
            n, _, m = k.partition("@")
            if m == MARKET and n in PLUGINS:
                names.append(n)
    except Exception:
        pass
    if "shoene-kyotsu" not in names:
        names.insert(0, "shoene-kyotsu")  # このプラグイン自身は入っている
    return [p for p in PLUGINS if p in names]


def run(exe, args):
    r = subprocess.run([exe] + args, capture_output=True, timeout=300)
    out = (r.stdout + r.stderr).decode("utf-8", "replace").strip()
    last = out.splitlines()[-1] if out else ""
    return r.returncode, last


def main():
    mode = "update"
    if "--入れ直し" in sys.argv:
        mode = "reinstall"
    if "--見るだけ" in sys.argv:
        mode = "look"
    exe = find_claude()
    if not exe:
        say("【更新できない】claude コマンドが見つからない。Claude デスクトップアプリを入れ直すか、配布元に問い合わせるよう伝える。")
        sys.exit(1)
    names = installed()
    if mode == "look":
        say(f"claude コマンド：{exe}")
        say("入っている省エネのプラグイン：" + "・".join(names))
        sys.exit(0)
    ng = []
    code, last = run(exe, ["plugin", "marketplace", "update", MARKET])
    if code != 0:
        code, last = run(exe, ["plugin", "marketplace", "add", REPO])
    say(("OK" if code == 0 else "NG") + f" 配布所の最新を読む：{last}")
    if code != 0:
        say("【更新できない】配布所が読めない（インターネットにつながっているか確かめる）。作業はこのままの版で続けられる。")
        sys.exit(1)
    for n in names:
        if mode == "reinstall":
            run(exe, ["plugin", "uninstall", f"{n}@{MARKET}"])
            code, last = run(exe, ["plugin", "install", f"{n}@{MARKET}"])
        else:
            code, last = run(exe, ["plugin", "update", f"{n}@{MARKET}"])
        say(("OK" if code == 0 else "NG") + f" {n}：{last}")
        if code != 0:
            ng.append(n)
    if ng:
        say("【更新できなかったもの】" + "・".join(ng) + "。出た文をそのまま配布元に伝えるよう利用者に案内する。")
        sys.exit(1)
    say("【更新が終わった】Claude のアプリを閉じて開き直すと、新しい版が使えます（開き直すまでは前の版のまま）。")


if __name__ == "__main__":
    main()
