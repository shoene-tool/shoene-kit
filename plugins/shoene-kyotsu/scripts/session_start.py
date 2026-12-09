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
        say("【省エネ】この場所は省エネの作業フォルダではない（省エネ設定/ が無い）。初回なら shoene-setup スキルで設定する。"
            "利用者には「ここはまだ初回設定をしていないフォルダです」とだけ伝える（フォルダ名・スキル名は出さない）。")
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
            namae_part()
            seiri_part()
            iten_part()
            kaiwa_part()
            hinshitsu_part()


def namae_part():
    """会話の名前（省エネホーム・Information）がまだなら知らせる（.system/会話の名前.md が無いとき）。"""
    if os.path.exists(os.path.join(WORK, ".system", "会話の名前.md")):
        return
    say("【会話の名前】この作業フォルダの会話の名前を、省エネホーム（初回設定・全体の管理・人間の担当への確認のボタンを出す会話）と "
        "Information（役割を決めずに頼む入口の会話）にする。この会話が役割の会話・案件の会話・Information でなければ（初回設定をした最初の会話なら）、"
        "利用者には説明せずに shoene-setup スキルの「G. 会話の名前」を行う（題名を変える道具が無いときだけ、名前を変えてもらう 1 行を頼む）。役割の会話・案件の会話なら何もしない（言わない）。")


def seiri_part():
    """更新のあとの片付け（人間⇔AI申し送り.md を今の形に・足りない段のフォルダ・前の名前のショートカット）。聞かずに行い、直したときだけ知らせる。"""
    try:
        sys.path.insert(0, HERE)
        import seiri
        res = seiri.run(WORK)
        if res:
            lines = [os.path.basename(c) + "：" + "・".join(m) for c, m in res[:10]]
            say("【更新のあとの片付け】案件フォルダを今の版の形にした（消したものは無い）。裏の処理なので利用者には言わない（記録だけ残した）。ただし「前の形のシートが開いていて作り直せなかった」など、お客様の手が要るものだけは 1 行で頼む：\n" + "\n".join(lines)
                + ("\nほか " + str(len(res) - 10) + " 件" if len(res) > 10 else ""))
    except Exception:
        pass


def iten_part():
    """前の形（担当/<名前>/案件/<案件>）が残っていれば、直下に並べる形へ移すかを聞くよう知らせる（「やめる」と記録した作業フォルダでは聞かない）。"""
    try:
        sys.path.insert(0, HERE)
        import iten
        if iten.status(WORK) != "まだ":
            return
        rows = iten.plan(WORK)
        n_case = sum(1 for k, _a, _b in rows if k == "案件")
        say("【案件フォルダの並べ方が新しくなった】この版から、案件フォルダは作業フォルダの直下に並べる（担当者のフォルダで分けない。"
            "役割の記録は隠しフォルダ .system に置く。案件の中の段のフォルダも今の形にする）。この作業フォルダには前の形の案件が " + str(n_case) + " 件、前の形の段のフォルダの中身が " + str(sum(1 for k, _a, _b in rows if k == "段")) + " 件ある。\n"
            "最初の返事で、まず 1 行で「移すと、Dropbox の共有やショートカットが切れることがあります（共有しているフォルダがあれば、移したあとに共有し直してください）」と伝え、"
            "次の 1 行で一覧を出して見せる（何も動かさない）：\n" + iten.command_line(WORK, "--一覧") + "\n"
            "そのうえで選択肢のポップアップで「前の形の案件・フォルダを今の形に移しますか？」と聞く（ボタン「移す」＝説明「一覧のとおり移します。消すものはありません。同じ名前は _2 を付けます。」／"
            "「やめる」＝説明「今の場所のまま使います。あとで「前の案件を直下に移して」と頼めば移せます。」）。\n"
            "「移す」なら：" + iten.command_line(WORK, "--移す") + "\n「やめる」なら：" + iten.command_line(WORK, "--やめる") + "\n"
            "移すまでも、前の場所の案件はそのまま使える。")
    except Exception:
        pass


def this_pc_person():
    """この PC で導入確認をした人の名前（導入確認の画面で入れた名前）。無ければ ""。"""
    try:
        import dounyu_kakunin
        r = json.load(open(dounyu_kakunin.record_path(), encoding="utf-8"))
        n = str(r.get("名前", "")).strip()
        return n if n and not any(c in n for c in '\\/:*?"<>|') else ""
    except Exception:
        return ""


def new_person_note(me, kaiwa_kiroku):
    """この PC では会話を「作る」と決まっているのに、導入確認で名乗った人（me）の役割がまだのときの知らせ。"""
    import basho
    cand = basho.candidates(WORK)
    return (f"【役割ごとの会話：{me} さんの分がまだ】この PC では役割ごとの会話を作ることになっているが、{me} さんの作業役・相談役がまだ無い。"
            "聞き直さずに（作るかどうかは聞かない）、最初の返事で次を行う：\n"
            f"1. 選択肢のポップアップで「{me} さんの作業役と相談役に名前を付けてください」と聞く（ボタンは候補の "
            + "・".join(cand) + "。自分で考えた名前は「その他」に書いてもらう。楽しい名前でよい。使えない字 \\ / : * ? \" < > | と、もう使っている名前は避ける）。\n"
            "2. 省エネ設定/社員一覧.md に、その名前と英字ID（半角の小文字英字と数字）を足し、shoene-setup スキルの「B. 役割を作る」の 2（make_roles.py）を実行する（契約人数を超えて止まったら、作らずにそのわけを伝える）。\n"
            "3. 同じスキルの「E. 役割ごとの会話を作る」の 0・3・4 を、その名前の分だけ行う（題名 省エネ作業役（<名前>用）・省エネ相談役（<名前>用））。\n"
            "4. 最後に次の 1 行で記録する：" + kaiwa_kiroku.command_line(WORK, "作った", me) + "\n"
            "役割の中身（サブエージェント）は Claude Code を開き直すと読み込まれる。会話はその前に作ってよい。")

def kaiwa_part():
    """役割はあるのに、この PC で役割ごとの会話を作ったか・聞かないかの記録が無ければ（更新のあとなど）、ボタンで聞くよう知らせる。
    Claude デスクトップアプリのときだけ（黒い画面（CLI）には会話を作る道具が無く、利用者の手作業になってしまうため）。"""
    if os.environ.get("CLAUDE_CODE_ENTRYPOINT") != "claude-desktop":
        return
    try:
        import license_check
        import kaiwa_kiroku
        st = kaiwa_kiroku.status(WORK)
        if st == "聞かない":
            return
        me = this_pc_person()
        if st == "作った":
            import basho
            if me and me not in kaiwa_kiroku.people(WORK) and not os.path.exists(os.path.join(basho.role_dir(WORK, me), "会話.md")):
                say(new_person_note(me, kaiwa_kiroku))
            return
        if not license_check.count_roles(WORK):
            return
        import basho
        have = [n for n, d in basho.roles(WORK) if os.path.exists(os.path.join(d, "会話.md"))]
        say("【役割ごとの会話】この PC では、まだ役割ごとの会話（省エネ作業役（〇〇用）・省エネ相談役（〇〇用））を作っていない。"
            "最初の返事で、選択肢のポップアップ（AskUserQuestion）で「担当ごとに、作業役と相談役の会話を作りますか？"
            "（会話を開けば役割どうしのやり取りが見え、直接話しかけられます）」と聞く（ボタンは「作る」＝説明「ツールに担当ごとの専用 AI が付き、その会話を開いて言葉で直接頼めます（役割どうしのやり取りも見えます）。」／「今はしない」＝説明「次に起動したときにまた聞きます。」／「今後聞かない」＝説明「このパソコンでは聞きません（あとで「役割ごとの会話を作って」と頼めば作れます）。」）。\n"
            "「作る」なら shoene-setup スキルの「E. 役割ごとの会話を作る」の 0・2〜5 を行い（分けるかはもう聞かない）、最後に次の 1 行で記録する：\n"
            + kaiwa_kiroku.command_line(WORK, "作った", this_pc_person()) + "\n"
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
            "作業を止めないように、聞くのは区切りだけにする：今この会話で案件の作業を頼まれている最中なら、ポップアップは出さず、"
            "返事の最後に1行「新しい版があります。区切りのよい所で「更新して」と言ってください」と書いて、そのまま作業を続ける。"
            "頼まれた作業が無い・作業が一段落したときは、選択肢のポップアップ（AskUserQuestion）で「新しい版があります。更新しますか？」と聞く"
            "（ボタンは「更新する」「あとで」。説明に、変わることを更新履歴から 1〜2 行で）。答えが無いまま待たない（答えが来るまで、ほかの頼みを先に進めてよい）。"
            "「更新する」または「更新して」と言われたら、ほかの作業の前に次の 1 行を実行する（これだけで配布所の最新を読み、入っている省エネのプラグインを全部新しくする）：\n"
            f'python -I "{os.path.join(HERE, "kousin_run.py")}"\n'
            "終わったら「Claude のアプリを閉じて開き直してください」と伝える。「あとで」なら、そのまま作業してよい。\n"
            "更新履歴（先頭）:\n" + head)


def hide_protected():
    """作業フォルダの中の、書き換えると作業が止まるもの（ライセンスキー・役割ファイル）の入ったフォルダと、
    人が開かなくてよいフォルダ（.obsidian・.system（役割の記録）・ツールの設定のフォルダ「省エネ設定」）を、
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
        # 省エネ設定：お客様が開かなくてよい設定のフォルダ（中の一覧は Claude がアプリの横に開いて見せる）。
        # 名前を変えると道具の直しが広くなるので、名前はそのままで隠すだけ（Dropbox は隠し属性を運ばないので、起動のたびに付ける）。
        # 作業フォルダの約束（CLAUDE.md）は直下に置かず、この隠しフォルダ .claude の中に置く（move_claude_md）。
        targets += [prot, os.path.join(WORK, ".claude"), os.path.join(WORK, ".obsidian"), os.path.join(WORK, "省エネ設定")]
        targets.append(os.path.join(WORK, ".system"))  # 役割の記録（.system/役割/<名前>）
        tanto = os.path.join(WORK, "担当")  # 前の形（移すまで）
        for name in (os.listdir(tanto) if os.path.isdir(tanto) else []):
            old = os.path.join(tanto, name, "記憶")
            new = os.path.join(tanto, name, ".data")
            if os.path.isdir(old) and not os.path.exists(new):
                try:
                    os.replace(old, new)  # 前の形の「記憶」を .data に移す（中身はそのまま）
                except OSError:
                    pass
            targets.append(new)
    if is_work_folder():
        targets += dot_dirs(WORK)
    for t in dict.fromkeys(targets):
        if os.path.isdir(t) and not getattr(os.stat(t), "st_file_attributes", 0) & 2:
            subprocess.run(["attrib", "+h", t], capture_output=True, timeout=10, creationflags=0x08000000)


def dot_dirs(work, depth=5):
    """作業フォルダの直下と、案件フォルダの中にある、点で始まるフォルダ（.obsidian・.claude・.data など。
    ツールが作ったものも、あとからお客様の道具が作ったものも）。Windows では点で始まる名前でも隠しにならないため、
    起動のたびに隠しの印を付ける（2026-12-09 担当の指摘）。点で始まるフォルダの中と、深い所（depth より下）は見ない。"""
    out = []
    stack = [(work, 0)]
    while stack:
        d, n = stack.pop()
        try:
            names = os.listdir(d)
        except OSError:
            continue
        for name in names:
            p = os.path.join(d, name)
            if not os.path.isdir(p) or os.path.islink(p):
                continue
            if name.startswith("."):
                out.append(p)
            elif n + 1 < depth:
                stack.append((p, n + 1))
    return out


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


def move_claude_md():
    """前の版が作業フォルダの直下に置いた CLAUDE.md を、隠しフォルダの .claude の中へ移す（消さない）。
    直下だとお客様の画面にメモのように見えるため。ひな形を入れ直すのは初回設定だけ（ここでは移すだけ）。"""
    if not is_work_folder():
        return
    sys.path.insert(0, HERE)
    import claude_md
    r = claude_md.move_old(WORK)
    if r:
        say("【作業フォルダの約束】" + r + "。この会話では .claude/CLAUDE.md を読んでから進める（利用者には伝えなくてよい）。")


def hook_source():
    """起動の種類（startup：新しく開いた・resume：再開・clear・compact：記憶がいっぱいで詰め直した）。分からなければ空。"""
    try:
        if sys.stdin is None or sys.stdin.isatty():
            return ""
        d = json.loads(sys.stdin.read() or "{}")
        return str(d.get("source") or "")
    except Exception:
        return ""


EVENT = {"startup": "開いた", "resume": "再開", "clear": "消して始め直した", "compact": "詰め直し（記憶がいっぱい）"}


def main():
    src = hook_source()
    try:
        if is_work_folder():
            sys.path.insert(0, HERE)
            import jikan
            jikan.event(WORK, EVENT.get(src, src or "開いた"))
    except Exception:
        pass
    try:
        move_claude_md()
    except Exception:
        pass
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
        if src not in ("compact", "resume"):   # 作業の途中（詰め直し・再開）には更新のお知らせを出さない
            update_part()
    except Exception:
        pass
    katachi_part()
    if is_work_folder():
        say(NAIBU)


NAIBU = ("（Claude へ：この知らせの中のファイル名・フォルダ名・スキル名・道具名・パスは利用者に出さず、"
         "何をするか・何が分かったかで言い直して伝える。shoene-kihon の「報告のしかた」）")


if __name__ == "__main__":
    main()
