# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""セッションの始めに自動で動く（hooks/hooks.json の SessionStart）。

1. ライセンス（契約人数）を確かめる。
2. 配布所に新しい版が出ていないかを確かめる（git で配布所を読み、手元の版と比べる）。
出力は Claude への知らせとして会話に入る。失敗しても作業は止めない（ネットにつながらない時など）。
"""
import glob
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PLUGIN_ROOT = os.environ.get("CLAUDE_PLUGIN_ROOT") or os.path.dirname(HERE)
WORK = os.environ.get("CLAUDE_PROJECT_DIR") or os.getcwd()
MARKET = "shoene-kit"
PLUGINS = ["shoene-kyotsu", "shoene-jutaku", "shoene-hijutaku"]


def say(s):
    sys.stdout.buffer.write((s + "\n").encode("utf-8"))


def is_work_folder():
    return os.path.exists(os.path.join(WORK, "省エネ設定"))


def license_part():
    if not is_work_folder():
        say("【省エネ】この場所は省エネの作業フォルダではない（省エネ設定/ が無い）。初回なら shoene-setup スキルで設定する。")
        return
    r = subprocess.run([sys.executable, "-I", os.path.join(HERE, "license_check.py"), WORK], capture_output=True, timeout=30)
    say(r.stdout.decode("utf-8", "replace").strip())
    if r.returncode == 0:
        sys.path.insert(0, HERE)
        import dounyu_kakunin
        why = dounyu_kakunin.status(WORK)
        if why:
            say(f"【導入確認がまだ】{why}。終わるまで省エネの作業はできない（初回設定・道具の確認はできる）。"
                "最初の返事で利用者に伝え、shoene-setup スキルの「C. 導入確認」の手順で、次の 1 行を実行して画面を開き、利用者ご本人にボタンで答えてもらう："
                + dounyu_kakunin.command_line(WORK))
        else:
            kaizen_part()
            kaiwa_part()
            hinshitsu_part()


def kaiwa_part():
    """役割はあるのに、この PC で役割ごとの会話を作ったか・聞かないかの記録が無ければ（更新のあとなど）、ボタンで聞くよう知らせる。
    Claude デスクトップアプリのときだけ（黒い画面（CLI）には会話を作る道具が無く、利用者の手作業になってしまうため）。"""
    if os.environ.get("CLAUDE_CODE_ENTRYPOINT") != "claude-desktop":
        return
    try:
        import license_check
        import kaiwa_kiroku
        if not license_check.count_roles(WORK) or kaiwa_kiroku.status(WORK):
            return
        tanto = os.path.join(WORK, "担当")
        have = [n for n in (sorted(os.listdir(tanto)) if os.path.isdir(tanto) else [])
                if os.path.exists(os.path.join(tanto, n, ".data", "会話.md"))]
        say("【役割ごとの会話】この PC では、まだ役割ごとの会話（省エネ作業役（〇〇用）・省エネ相談役（〇〇用））を作っていない。"
            "最初の返事で、選択肢のポップアップ（AskUserQuestion）で「担当ごとに、作業役と相談役の会話を作りますか？"
            "（会話を開けば役割どうしのやり取りが見え、直接話しかけられます）」と聞く（ボタンは「作る」＝説明「ツールに担当ごとの専用 AI が付き、その会話を開いて言葉で直接頼めます（役割どうしのやり取りも見えます）。」／「今はしない」＝説明「次に起動したときにまた聞きます。」／「今後聞かない」＝説明「このパソコンでは聞きません（あとで「役割ごとの会話を作って」と頼めば作れます）。」）。\n"
            "「作る」なら shoene-setup スキルの「E. 役割ごとの会話を作る」の 0・2〜5 を行い（分けるかはもう聞かない）、最後に次の 1 行で記録する：\n"
            + kaiwa_kiroku.command_line(WORK, "作った") + "\n"
            "「今後聞かない」なら次の 1 行で記録する：\n" + kaiwa_kiroku.command_line(WORK, "聞かない") + "\n"
            "「今はしない」なら何も記録せず、そのまま作業してよい（次に起動したときにまた聞く）。"
            + (f"\n会話の控え（会話.md）がすでにある人：{'・'.join(have)}。この PC で作った会話なら（会話の一覧で題名が見つかれば）、聞かずに「作った」と記録するだけでよい。" if have else ""))
    except Exception:
        pass


def katachi_part():
    """同じ属性の役割（作業役どうし・相談役どうし）の「今」の MD の形が、ひな形と違えば知らせる（読むだけ・作業は止めない）。"""
    if not is_work_folder():
        return
    try:
        sys.path.insert(0, HERE)
        import md_katachi
        for rel, bad in md_katachi.check_work(WORK):
            say(f"【MDの形】{rel} がひな形と違う（{'・'.join(bad)}）。その役割の会話で、中身は消さずにひな形の形へ直す"
                "（ひな形は plugins の scripts/md_katachi.py の TEMPLATE。shoene-kihon の「人が見る MD の作り方」の「同じ属性は同じ形」）。")
    except Exception:
        pass


def kaizen_part():
    """品質向上のための情報提供（任意）にまだ答えていなければ、画面で答えてもらうよう知らせる（作業は止めない）。"""
    try:
        import kaizen
        if kaizen.status():
            return
        say("【品質向上の情報提供（任意）】この PC の方は、まだ答えていない。最初の返事で利用者に「ツールを良くするための情報提供のお願いがあります。"
            "協力は任意で、協力しなくてもツールはそのまま使えます」と伝え、次の 1 行を実行して画面を開き、ご本人にボタンで答えてもらう"
            "（Claude は代わりに答えない。今は答えたくないと言われたら、そのまま作業してよい）：" + kaizen.command_line(WORK))
    except Exception:
        pass


def hinshitsu_part():
    """週1回の自己点検の日を知らせ、月1回の改善メモの自動の送信を裏で始める（作業は止めない）。"""
    try:
        import jiko_tenken
        import io
        from contextlib import redirect_stdout
        buf = io.StringIO()
        with redirect_stdout(buf):
            jiko_tenken.main([WORK, "--itsu"])
        if buf.getvalue().strip():
            say("【自己点検】" + buf.getvalue().strip())
        # 更新のあと（版が変わった最初の起動）は、道具そのものの点検をする
        import kaizen
        ver = kaizen.plugin_version()
        vp = os.path.join(os.path.expanduser("~"), ".claude", "shoene-kit", "道具の点検をした版.txt")
        try:
            done = open(vp, encoding="utf-8").read().strip()
        except OSError:
            done = ""
        if ver and ver != done:
            bad = jiko_tenken.dougu()
            if bad:
                say("【更新のあとの道具の点検 NG】" + "／".join(bad[:5]) + "。利用者に伝え、kousin_run.py --入れ直し で入れ直す")
            else:
                os.makedirs(os.path.dirname(vp), exist_ok=True)
                open(vp, "w", encoding="utf-8").write(ver)
    except Exception:
        pass
    try:
        import kaizen
        import naoshi
        import datetime
        if kaizen.status() != kaizen.YES:
            return
        if naoshi.due(WORK) and naoshi.pending(WORK):
            # 月に1回、裏で自動で送る（同意した方だけ。作業は待たせない。送った中身は 送った控え に残る）
            exe = sys.executable
            w = os.path.join(os.path.dirname(exe), "pythonw.exe")
            if os.name == "nt" and os.path.exists(w):
                exe = w
            flags = 0x00000008 | 0x00000200 if os.name == "nt" else 0
            subprocess.Popen([exe, "-I", os.path.join(HERE, "naoshi.py"), "okuru", WORK],
                             creationflags=flags, close_fds=True,
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, stdin=subprocess.DEVNULL)
            say("【改善メモ】月に1回の自動の送信を裏で始めた（同意した方だけ）。利用者には聞かれたときだけ伝える。"
                "送った中身は 省エネ設定/改善メモ/送った控え/。「送らないようにして」と言われたら "
                f'python -I "{os.path.join(HERE, "kaizen.py")}" --okuranai')
    except Exception:
        pass


def installed_versions():
    """手元に入っている各プラグインの版（~/.claude/plugins/cache/<market>/<plugin>/<版>/ の plugin.json）。"""
    out = {}
    home = os.path.expanduser("~")
    for pl in PLUGINS:
        best = None
        for f in glob.glob(os.path.join(home, ".claude", "plugins", "cache", MARKET, pl, "*", ".claude-plugin", "plugin.json")):
            try:
                v = json.load(open(f, encoding="utf-8")).get("version")
                if v and (best is None or ver(v) > ver(best)):
                    best = v
            except Exception:
                pass
        if best:
            out[pl] = best
    # このプラグイン自身は確実に分かる
    try:
        out["shoene-kyotsu"] = json.load(open(os.path.join(PLUGIN_ROOT, ".claude-plugin", "plugin.json"), encoding="utf-8"))["version"]
    except Exception:
        pass
    return out


def ver(v):
    return tuple(int(x) if x.isdigit() else 0 for x in str(v).split("."))


def market_dir():
    home = os.path.expanduser("~")
    for f in glob.glob(os.path.join(home, ".claude", "plugins", "marketplaces", "*", ".claude-plugin", "marketplace.json")):
        try:
            if json.load(open(f, encoding="utf-8")).get("name") == MARKET:
                return os.path.dirname(os.path.dirname(f))
        except Exception:
            pass
    return None


def update_part():
    md = market_dir()
    if not md or not os.path.isdir(os.path.join(md, ".git")):
        return
    git = ["git", "-C", md]
    try:
        subprocess.run(git + ["fetch", "--quiet", "origin"], capture_output=True, timeout=20)
        ref = subprocess.run(git + ["rev-parse", "--abbrev-ref", "origin/HEAD"], capture_output=True, timeout=10).stdout.decode().strip() or "origin/main"
    except Exception:
        return
    have = installed_versions()
    news = []
    for pl in PLUGINS:
        if pl not in have:
            continue
        r = subprocess.run(git + ["show", f"{ref}:plugins/{pl}/.claude-plugin/plugin.json"], capture_output=True, timeout=10)
        if r.returncode != 0:
            continue
        try:
            latest = json.loads(r.stdout.decode("utf-8")).get("version")
        except Exception:
            continue
        if latest and ver(latest) > ver(have[pl]):
            news.append(f"{pl}：{have[pl]} → {latest}")
    if news:
        log = subprocess.run(git + ["show", f"{ref}:更新履歴.md"], capture_output=True, timeout=10).stdout.decode("utf-8", "replace")
        head = "\n".join(log.splitlines()[:15])
        say("【更新のお知らせ】省エネのプラグインに新しい版がある：" + "、".join(news) + "。\n"
            "最初の返事で、選択肢のポップアップ（AskUserQuestion）で「新しい版があります。更新しますか？」と聞く"
            "（ボタンは「更新する」「あとで」。説明に、変わることを更新履歴から 1〜2 行で）。"
            "「更新する」なら、ほかの作業の前に次の 1 行を実行する（これだけで配布所の最新を読み、入っている省エネのプラグインを全部新しくする）：\n"
            f'python -I "{os.path.join(HERE, "kousin_run.py")}"\n'
            "終わったら「Claude のアプリを閉じて開き直してください」と伝える。「あとで」なら、そのまま作業してよい。\n"
            "更新履歴（先頭）:\n" + head)


def hide_protected():
    """作業フォルダの中の、書き換えると作業が止まるもの（ライセンスキー・役割ファイル）の入ったフォルダと、
    人が開かなくてよいフォルダ（.obsidian・担当/<名前>/.data）を、
    Windows の隠しフォルダにする（誤って触らないように）。中身は変えないので、改ざん検知には影響しない。
    ファイルではなくフォルダに印を付ける（隠しファイルは上書きできないことがあるため）。"""
    if os.name != "nt":
        return
    # プラグインの置き場（.claude/plugins の中）は隠さない（お客様が「ツールのフォルダが隠れた」と驚くため。改ざんは検知で止まる）。
    # 前の版で隠したものは、印を外して元に戻す。
    home = os.path.expanduser("~")
    for t in (os.path.join(home, ".claude", "plugins", "cache", MARKET), market_dir()):
        if t and os.path.isdir(t) and getattr(os.stat(t), "st_file_attributes", 0) & 2:
            subprocess.run(["attrib", "-h", t], capture_output=True, timeout=10, creationflags=0x08000000)
    targets = []
    if is_work_folder():
        prot = os.path.join(WORK, "省エネ設定", ".保護")
        os.makedirs(prot, exist_ok=True)
        old = os.path.join(WORK, "省エネ設定", "ライセンス.txt")
        new = os.path.join(prot, "ライセンス.txt")
        if os.path.exists(old) and not os.path.exists(new):
            os.replace(old, new)  # 前の場所にあれば隠しフォルダへ移す
        targets += [prot, os.path.join(WORK, ".claude"), os.path.join(WORK, ".obsidian")]
        tanto = os.path.join(WORK, "担当")
        for name in (os.listdir(tanto) if os.path.isdir(tanto) else []):
            old = os.path.join(tanto, name, "記憶")
            new = os.path.join(tanto, name, ".data")
            if os.path.isdir(old) and not os.path.exists(new):
                try:
                    os.replace(old, new)  # 前の形の「記憶」を .data に移す（中身はそのまま）
                except OSError:
                    pass
            targets.append(new)
    for t in targets:
        if os.path.isdir(t):
            subprocess.run(["attrib", "+h", t], capture_output=True, timeout=10, creationflags=0x08000000)


def allow_plugin_read():
    """このプラグインの手順書などを読むたびに「作業フォルダの外を読む許可」を聞かれないよう、
    作業フォルダの .claude/settings.json の permissions.additionalDirectories に、省エネのプラグインの置き場を足す
    （読むためだけ。プラグインを書き換えると改ざん検知で止まる。ほかの設定は変えない）。"""
    if not is_work_folder():
        return
    plug = os.path.dirname(os.path.dirname(PLUGIN_ROOT))  # .../plugins/cache/shoene-kit
    if os.path.basename(plug) != MARKET:
        return  # 開発用のフォルダなどから動かしているとき
    p = os.path.join(WORK, ".claude", "settings.json")
    data = {}
    if os.path.exists(p):
        try:
            data = json.load(open(p, encoding="utf-8"))
        except ValueError:
            return  # 読めない設定は書き換えない
    dirs = data.setdefault("permissions", {}).setdefault("additionalDirectories", [])
    if plug in dirs:
        return
    dirs.append(plug)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    tmp = p + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, p)


def main():
    try:
        hide_protected()
    except Exception:
        pass
    try:
        allow_plugin_read()
    except Exception:
        pass
    try:
        license_part()
    except Exception as e:
        say(f"【ライセンス】確かめられなかった（{e}）。kousin スキルの「困ったとき」を見る。")
    try:
        update_part()
    except Exception:
        pass
    katachi_part()


if __name__ == "__main__":
    main()
