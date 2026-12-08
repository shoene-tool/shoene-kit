# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""省エネのプラグインを、1 回の実行で最新の版にする（または入れ直す）。

使い方:
  python -I kousin_run.py              配布所の最新を読み、入っている省エネのプラグインを新しい版にする
  python -I kousin_run.py --入れ直し   入っている省エネのプラグインを消して入れ直す（改ざん検知で止まったとき）
  python -I kousin_run.py --見るだけ   使う claude コマンドの場所と、入っているプラグインを見せるだけ
  python -I kousin_run.py --取り外し "<作業フォルダ>"         取り外すときに消すもの・残すものの一覧
  python -I kousin_run.py --取り外し "<作業フォルダ>" --実行  ツールが作った設定・記録をごみ箱へ移し、プラグインを外す
                                                              （案件フォルダ＝成果物とお客様の資料は残す）

利用者が起動時の【更新のお知らせ】のボタン「更新する」を押したときに、Claude が実行する。
ライセンスや改ざん検知で止まっている間も、ガードはこの 1 行だけは通す（このファイルが配布元の版のままのときだけ）。
更新・入れ直しで変えるのは Claude Code のプラグインだけ。作業フォルダ（設定・社員一覧・記憶・案件）には触らない。
取り外しは、ツールが作った設定・記録だけをごみ箱へ移す（案件フォルダは触らない）。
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


CLAUDE_MD_HEAD = "# 省エネ業務の作業フォルダ"
# お客様の CLAUDE.md に足したツールの指示の区切り（claude_md.py と同じ。このファイルだけで動くよう、ここにも書く）
MD_BEGIN = "<!-- 省エネ計算 自動ツール ここから（取り外すとこの間だけ消えます。この間は書き換えない） -->"
MD_END = "<!-- 省エネ計算 自動ツール ここまで -->"


def md_strip(md):
    """CLAUDE.md の区切りの印の間（ツールの指示）だけを消す。消したら True。お客様の分はそのまま残す。"""
    try:
        cur = open(md, encoding="utf-8-sig").read()
    except OSError:
        return False
    if MD_BEGIN not in cur or MD_END not in cur:
        return False
    a = cur.index(MD_BEGIN)
    b = cur.index(MD_END, a) + len(MD_END)
    new = (cur[:a].rstrip("\n") + "\n" + cur[b:].lstrip("\n")).strip("\n")
    open(md, "w", encoding="utf-8", newline="\n").write(new + "\n" if new else "")
    return True


def removal_plan(work):
    """取り外すときに消す（ごみ箱へ移す）もの：ツールが作った設定・記録・役割・記憶。
    残すもの：案件フォルダ（成果物）・お客様の資料・ツールが作っていないファイル。"""
    home = os.path.expanduser("~")
    cfg = os.environ.get("CLAUDE_CONFIG_DIR") or os.path.join(home, ".claude")
    go, keep = [], []
    if work and os.path.isdir(os.path.join(work, "省エネ設定")):
        go.append(os.path.join(work, "省エネ設定"))  # 設定・社員一覧・ライセンスキー・改善メモ
        md = os.path.join(work, "CLAUDE.md")
        try:
            if open(md, encoding="utf-8-sig").readline().strip() == CLAUDE_MD_HEAD:
                go.append(md)
        except OSError:
            pass
        go += sorted(glob.glob(os.path.join(work, ".claude", "agents", "shoene-*.md")))
        tanto = os.path.join(work, "担当")
        for name in (sorted(os.listdir(tanto)) if os.path.isdir(tanto) else []):
            d = os.path.join(tanto, name, ".data")
            if os.path.isdir(d):
                go.append(d)  # 役割の記憶・会話の控え
            if os.path.isdir(os.path.join(tanto, name, "案件")):
                keep.append(os.path.join(tanto, name, "案件"))
    for d in (os.path.join(home, ".claude", "shoene-kit"), os.path.join(cfg, "shoene-kit")):
        if os.path.isdir(d) and d not in go:
            go.append(d)  # 導入確認・表示名・役割の会話の記録
    go += sorted(glob.glob(os.path.join(home, ".claude", "agents", "shoene-*.md")))
    return go, keep


def to_recycle(path):
    """ごみ箱へ移す（あとで戻せる）。ごみ箱が使えない場所（ネットワークなど）は消さずに NG を返す。"""
    kind = "DeleteDirectory" if os.path.isdir(path) else "DeleteFile"
    ps = ("Add-Type -AssemblyName Microsoft.VisualBasic; "
          f"[Microsoft.VisualBasic.FileIO.FileSystem]::{kind}($env:SHOENE_TARGET, 'OnlyErrorDialogs', 'SendToRecycleBin')")
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, timeout=120,
                       env=dict(os.environ, SHOENE_TARGET=path))
    return r.returncode == 0 and not os.path.exists(path)


def remove_all(argv):
    """取り外し：--取り外し "<作業フォルダ>" で一覧だけ、最後に --実行 を付けると、ごみ箱へ移してプラグインを外す。"""
    rest = [a for a in argv if a not in ("--取り外し", "--実行")]
    work = rest[0] if rest else ""
    go, keep = removal_plan(work)
    if "--実行" not in argv:
        say("【取り外しの一覧】次をごみ箱へ移し（あとで戻せます）、省エネのプラグインと配布所の登録を外す：")
        for p in go:
            say("  消す：" + p)
        md = os.path.join(work, "CLAUDE.md") if work else ""
        if md and md not in go and os.path.exists(md) and MD_BEGIN in open(md, encoding="utf-8-sig").read():
            say("  消す：" + md + " の中の、区切りの印で囲んだ省エネの部分だけ（お客様が書いた分は残す）")
        for p in keep:
            say("  残す：" + p + "（案件フォルダ＝成果物）")
        say("  残す：作業フォルダのほかのファイル（お客様の資料）・Python の部品（ほかのソフトでも使うため）")
        say("この一覧を利用者に見せ、選択肢のポップアップで「取り外す／やめる」と聞く。「取り外す」なら、同じ 1 行の最後に --実行 を付けて実行する。")
        return 0
    ng = []
    md = os.path.join(work, "CLAUDE.md") if work else ""
    if md and md not in go and md_strip(md):
        say("OK CLAUDE.md の省エネの部分だけ消した（お客様が書いた分は残した）：" + md)
    for p in go:
        ok = to_recycle(p)
        say(("OK" if ok else "NG") + " ごみ箱へ：" + p)
        if not ok:
            ng.append(p)
    exe = find_claude()
    if not exe:
        say("【外せない】claude コマンドが見つからない。設定画面のプラグインの一覧から外すか、配布元に問い合わせるよう伝える。")
        return 1
    for n in [p for p in reversed(PLUGINS) if p in installed()]:
        code, last = run(exe, ["plugin", "uninstall", f"{n}@{MARKET}"])
        say(("OK" if code == 0 else "NG") + f" 外す {n}：{last}")
        if code != 0:
            ng.append(n)
    code, last = run(exe, ["plugin", "marketplace", "remove", MARKET])
    say(("OK" if code == 0 else "NG") + f" 配布所の登録を消す：{last}")
    if ng:
        say("【取り外せなかったもの】" + "・".join(ng) + "。そのまま残っている（消してはいない）。出た文を利用者に伝える。")
        return 1
    say("【取り外しが終わった】Claude のアプリを閉じて開き直すと、ツールは出てこなくなります。案件フォルダ（成果物）とお客様の資料はそのままです。"
        "消したものは、ごみ箱から戻せます。古いプラグインの写しは Claude Code があとで自動で片付けます。")
    return 0


def main():
    if "--取り外し" in sys.argv:
        sys.exit(remove_all(sys.argv[1:]))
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
