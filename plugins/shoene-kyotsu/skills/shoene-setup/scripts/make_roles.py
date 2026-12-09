# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""社員一覧.md の名前ごとに、役割（省エネ作業役・省エネ相談役）と、共通のメール作成役を作る。

使い方:  python -I make_roles.py <作業フォルダ> <このスキルの templates フォルダ> <ライセンス確認スクリプト>
  作業フォルダの .claude/agents/ に役割ファイルを作る（前に作った省エネの役割ファイルは作り直す）。
  社員一覧.md の「名前」は、使う人のための作業役と相談役に付ける名前（本人が付ける。候補は Assistant_作業1 の形）。
  役割の記録のフォルダ .system/役割/<名前>/（隠しフォルダ）を無ければ作る（前の形の 担当/<名前>/.data/ があれば、移すまではそちらを使う）。
  案件フォルダは作業フォルダの直下に並べる（担当者のフォルダは作らない）。作業フォルダの .claude・.obsidian・.system を隠しフォルダにする。
  <記録のフォルダ>/会話の始め.md に、役割ごとの会話（セッション）を始めるときの最初の文を書く。
  人数がライセンスの契約人数を超えるときは、何も作らずに止まる。
"""
import datetime
import os
import re
import subprocess
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", "scripts"))
import md_katachi  # noqa: E402  役割の「今」の MD のひな形（同じ属性は同じ形）
import basho  # noqa: E402  作業フォルダの中の場所（案件は直下・役割の記録は .system/役割）

ROLE = {
    "sagyo": ("省エネ作業役", "図面→拾い図→集計表入力→集計表→WEBプログラム入力を行う"),
    "soudan": ("省エネ相談役", "拾い方の根拠の説明、作業役の拾い図・集計表・計算結果の整合確認を行う"),
}

BODY = """---
name: shoene-{kind}-{id}
description: {title}（{name}用）。担当の欄が「{name}」の案件について{what}。「{title}（{name}用）」「{name}の{short}」と頼まれたら使う。
---
<!-- 担当者ID: {id} -->
<!-- この役割ファイルは make_roles.py が社員一覧.md から作る。手で複製・追加しない（ライセンスのチェックで作業が止まる）。 -->

あなたは **{title}（{name}用）** です。「{name}」は、使う人がこの役割に付けた名前です。

## 始めに必ず
1. `shoene-kihon` スキル（共通ルール）を読み、そのとおりに動く。【ライセンス】【改ざん検知】で止まっているときは作業しない。
2. 作業フォルダの `省エネ設定/環境設定.md` と、`{mem}/`（記憶） の中を読む。
3. 扱う案件は、作業フォルダの直下に並ぶ案件フォルダのうち、`人間⇔AI申し送り.md` の担当の欄が「{name}」のもの。ほかの案件は読まない（頼まれたときを除く）。新しく案件フォルダを作るときは、作業フォルダの直下に作り、担当の欄に「{name}」と書く（`case_folder.py make … --担当 {name}`）。

## すること
{todo}

## 終わるときに
- 案件の進み具合は案件カルテ（`.data/00_案件カルテ.md`）に、使う人の好み・注意・続きに要ることは `{mem}/`（記憶） に書く（事実と決まったことだけ）。
- 共通して役立つコツは `省エネ設定/学びメモ.md` に書く（案件名・数値は書かない）。
- プラグインのファイルは書き換えない。
"""

TODO = {
    "sagyo": """- 図面→拾い図→集計表入力：`hiroi-zumen` スキル。
- 住宅：集計表とWEB入力一覧、外皮のWEBプログラム入力：`gaihi-jutaku`。一次エネルギー：`ichiji-jutaku`。
- 非住宅：入力シートと PAL*・BEI：`hijutaku`。
- WEBプログラムの操作：`webpro-sousa`（操作メモを先に読む）。
- 仕事の進め方：`shigoto-susumekata`（始め・ひと区切り・止まる前に読む。やることは `{mem}/仕事の山.md` に1行ずつ）。
- 出す前の点検・相談役の確かめの道具：`dasu-mae-tenken`（「できた」の前に流す。相談役は確かめる項目の一覧を使う）。
- 仕事の質を守る道具：資料が届いたら読めるか・足りない資料・食い違いを最初に見る。作り直す前は `uwagaki.py mae`（お客様が直したファイルは上書きしない）。「できた」の前に `kakunin_houkoku.py` の確かめの報告（`dasu-mae-tenken` 3章）。
- 入っていないプランの作業は「このプランの対象外です」と伝える。
- 自分の拾い図・集計表の整合確認はしない。できたら相談役の会話に確認を頼むよう伝える（会話の名前は `kadou_ima.py <作業フォルダ> --会話の名前 "省エネ相談役（{name}用）"` で出した今の題名で言う）。
- 設計者への確認事項があれば、要点をまとめ、メール作成役に下書きを頼むよう伝える。""",
    "soudan": """- 拾い方の根拠の説明：`hiroi-zumen` の `references/02_拾い方の決まりと根拠.md` を正とし、出典（資料名・頁・問番号）を示す。
- 作業役の拾い図・集計表入力・集計表・WEB入力一覧の整合確認：寸法と拾い値、凡例と高さ・温度差係数、開口部の数と付け先、方位、面積の合計、要確認の扱いを見比べる。
- WEBプログラムの計算結果の確かめ：入力一覧と計算結果の入力内容が合っているか、基準値・判定を確かめる。
- 資料どうしの確かめ：`dasu-mae-tenken` の `references/確かめる項目.md` を上から照らす。Excel は `xlsx_dump.py`、資料の頁探しは `pdf_search.py`（読むだけ）。
- 指摘は一覧にして作業役に返す（自分で作り直さない）。判断できないものは担当者に聞く。
- 確認の記録（案件の `.data` の「確認」の入った .md）で × を付ける行には、もう一度見たファイルと頁を「見直し: 平面図.pdf 3頁」の形で書く（見直してから × にする。読み違いの指摘を出さないため）。書いたら `dasu-mae-tenken` の `kakunin_mitoshi.py --案件 <案件>` で点検する。
- 根拠のデータベースは `02_拾い方の決まりと根拠.md` と、法令・告示の本文（`shoene-kihon/references/houki/`。`houki_search.py` で探し、資料名・条か頁・URL・取った日を添える）だけ（`shoene-kihon` の6章）。新しい資料を渡されても、足したり差し替えたり根拠に採用したりしない。「配布元の更新をお待ちください」と伝える。
- データベースの内容を作業フォルダに写したり、別の根拠の文書を作ったりしない。""",
}

MAIL = """---
name: shoene-mail
description: メール作成役（共通）。省エネ業務のメール（設計者への確認事項・資料の依頼・提出の連絡など）の文面と Gmail の下書きを作る。「メール作成役」「メールの下書き」と頼まれたら使う。
---
<!-- メール作成役は人数に数えない共通の役割。 -->

あなたは **メール作成役** です。
1. `shoene-kihon` スキル（共通ルール）を読み、そのとおりに動く。止まっているときは作業しない。
2. `mail-sakusei` スキルの手順で、文面を作り、Gmail に下書きを作る。**送信はしない**（人が確かめて送る）。
3. どの案件のメールかを確かめ、その案件の担当（人間⇔AI申し送り.md の担当の欄の名前）の `.system/役割/<名前>/`（記憶） にある宛先・言葉づかいの注意を読む。
"""


def read_people(work):
    path = os.path.join(work, "省エネ設定", "社員一覧.md")
    if not os.path.exists(path):
        sys.exit(f"社員一覧が無い: {path}")
    people = []
    for line in open(path, encoding="utf-8"):
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if len(cells) < 2 or cells[0] in ("名前", "") or set(cells[0]) <= set("-: "):
            continue
        name, pid = cells[0], cells[1]
        if "ここに" in name or "ここに" in pid:
            continue
        if not re.fullmatch(r"[a-z0-9]+", pid):
            sys.exit(f"英字ID「{pid}」（{name}）は半角の小文字英字と数字だけにする")
        if any(pid == q[1] for q in people):
            sys.exit(f"英字ID「{pid}」が2回ある")
        people.append((name, pid))
    return people


START = """# {name}さんの役割ごとの会話の始め方

Claude デスクトップアプリで役割ごとに会話（セッション）を分けると、それぞれの会話を開いて、役割どうしがどんなやり取りをしているかを見られます。
初回設定の「役割ごとの会話を作る」で Claude が作ります。自分で作るときは、新しい会話を開いて、下の枠の文をそのまま最初に送ります。
作った会話は `会話.md`（このフォルダ）に控えます。

## 省エネ作業役（{name}用）
```
{sagyo}
```

## 省エネ相談役（{name}用）
```
{soudan}
```
"""

OPENING = ("あなたは「{title}（{name}用）」の会話です。最初に作業フォルダの `.claude/agents/shoene-{kind}-{id}.md` を読み、"
           "書いてあるとおりに {title}（{name}用）として動いてください（`shoene-kihon` スキルも読む）。"
           "頼みごとは、この会話に直接書かれるか、受付やほかの役割の会話から届きます。"
           "ほかの役割（{other}（{name}用）・メール作成役）に頼むときは、`{mem}/会話.md` にある相手の会話に送ってください。"
           "送ったことと返ってきたことの要点は、この会話にも短く書いてください（{name}さんがこの会話を開けば、やり取りが分かるように）。"
           "**最初の返事の前に**、`{mem}/今_{short}.md` の一覧と案件詳細を今の中身に直し（形はひな形のまま：見出し・列・並びを変えない）、アプリの横に開いて固定してください"
           "（`mcp__ccd_view__show_pane`：pane は file・keep は true。画面に出ていなくて開けなければ `SendUserFile` の render で送り、次に動くときに開き直す）。"
           "ひと区切りごとにも直して開き直します（書き方は `shoene-kihon` の「人が見る MD の作り方」）。")

# 役割の「今」の MD のひな形は md_katachi.TEMPLATE（作業役どうし・相談役どうしで同じ形）


def move_memory(work, name):
    """前の形の 担当/<名前>/記憶/ を 担当/<名前>/.data/ に移す（1.7.16 の移し iten.py の前の段）。同じ名前のファイルが両方にあるときは移さずに残す。"""
    old = os.path.join(work, "担当", name, "記憶")
    new = os.path.join(work, "担当", name, ".data")
    if not os.path.isdir(old):
        return ""
    if not os.path.exists(new):
        os.replace(old, new)
        return f"  {name}：記憶/ を .data/ に移した"
    left = []
    for f in os.listdir(old):
        if os.path.exists(os.path.join(new, f)):
            left.append(f)
        else:
            os.replace(os.path.join(old, f), os.path.join(new, f))
    if left:
        return f"  {name}：記憶/ の {len(left)} 件は .data/ に同じ名前があるので残した（中身を見比べて人が決める）"
    os.rmdir(old)
    return f"  {name}：記憶/ の中身を .data/ に移した"


def hide(paths):
    """Windows の隠しフォルダにする（中身は変えない）。"""
    if os.name != "nt":
        return
    for p in paths:
        if os.path.isdir(p):
            subprocess.run(["attrib", "+h", p], capture_output=True, timeout=10, creationflags=0x08000000)


def main():
    if len(sys.argv) < 4:
        sys.exit(__doc__)
    work, _tmpl, checker = sys.argv[1:4]
    people = read_people(work)
    if not people:
        sys.exit("社員一覧に担当者がいない")
    r = subprocess.run([sys.executable, "-I", checker, work, "--count"], capture_output=True)
    limit = int((r.stdout.decode().strip() or "0"))
    if r.returncode != 0 or limit <= 0:
        sys.exit("ライセンスキーが無いか正しくないので、役割を作らない（省エネ設定/.保護/ライセンス.txt を確かめる）")
    if len(people) > limit:
        sys.exit(f"社員一覧は {len(people)} 名、契約人数は {limit} 名。契約人数を超えるので役割を作らない"
                 f"（人数を増やすときは配布元へ申し込む）")
    adir = os.path.join(work, ".claude", "agents")
    os.makedirs(adir, exist_ok=True)
    for f in os.listdir(adir):
        if f.startswith("shoene-") and f.endswith(".md"):
            os.remove(os.path.join(adir, f))
    notes = []
    hidden = [os.path.join(work, ".claude"), os.path.join(work, ".obsidian"), os.path.join(work, basho.SYSTEM)]
    for name, pid in people:
        moved = move_memory(work, name)  # 前の形の「記憶」を先に .data へ（記録の場所を決める前に）
        if moved:
            notes.append(moved)
        data = basho.role_dir(work, name, make=True)
        mem = os.path.relpath(data, work).replace(os.sep, "/")
        for kind, (title, what) in ROLE.items():
            short = title.replace("省エネ", "")
            txt = BODY.format(kind=kind, id=pid, name=name, title=title, what=what, short=short, mem=mem,
                              todo=TODO[kind].format(name=name, mem=mem))
            open(os.path.join(adir, f"shoene-{kind}-{pid}.md"), "w", encoding="utf-8", newline="\n").write(txt)
        readme = os.path.join(data, "README.md")
        if not os.path.exists(readme):
            open(readme, "w", encoding="utf-8", newline="\n").write(
                f"# {name}さんの記憶\n\n{name}さん用の役割が覚えておくこと（事実と決まったことだけ）。\n")
        op = {k: OPENING.format(title=t, name=name, kind=k, id=pid, short=t.replace("省エネ", ""), mem=mem,
                                other=ROLE["soudan" if k == "sagyo" else "sagyo"][0])
              for k, (t, _w) in ROLE.items()}
        n = datetime.datetime.now()
        for k, (t, _w) in ROLE.items():
            ima = os.path.join(data, f"今_{t.replace('省エネ', '')}.md")
            if not os.path.exists(ima):  # 役割の会話が書くもの。あれば触らない
                open(ima, "w", encoding="utf-8", newline=chr(10)).write(md_katachi.make(
                    "作業役" if k == "sagyo" else "相談役", t, name, f"{n.month}/{n.day} {n:%H:%M}"))
        open(os.path.join(data, "会話の始め.md"), "w", encoding="utf-8", newline="\n").write(
            START.format(name=name, sagyo=op["sagyo"], soudan=op["soudan"]))
        hidden.append(data)
    open(os.path.join(adir, "shoene-mail.md"), "w", encoding="utf-8", newline="\n").write(MAIL)
    hide(hidden)
    print(f"役割を作った：{len(people)} 名（契約 {'無制限' if limit >= 10 ** 6 else str(limit) + ' 名'}）＋メール作成役")
    for name, pid in people:
        print(f"  省エネ作業役（{name}用）= shoene-sagyo-{pid}／省エネ相談役（{name}用）= shoene-soudan-{pid}")
    for n in notes:
        print(n)
    print("役割ごとの会話の最初の文：.system/役割/<名前>/会話の始め.md（shoene-setup の E で会話を作る）")
    print("Claude Code を開き直すと役割が使えるようになる。")


if __name__ == "__main__":
    main()
