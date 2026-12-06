---
name: shoene-setup
description: 省エネ計算 自動ツールの初回設定、必要な道具（Claude のプラン・Claude in Chrome・Git・Python・PDF-XChange・Jw_cad・Dropbox・Gmail コネクタ）の入れ方の案内、役割の作り直し。作業フォルダ（Dropbox など）に省エネ設定・社員一覧・ライセンス・担当者フォルダ・CLAUDE.md を用意し、社員一覧から担当者ごとの省エネ作業役・省エネ相談役とメール作成役を作る。「初回設定」「セットアップ」「役割を作り直す」「社員を追加」「Chrome とつなぎたい」「何を入れればいい？」と頼まれたとき、環境設定.md が無いときに使う。
---

# 初回設定・役割の作り直し

初めての人に向けて、1つずつ確かめながら進める。専門用語は言い換える。

## A. 初回設定

0. **必要な道具がそろっているか確かめる**：`references/必要な道具と入れ方.md` のチェック表を1つずつ確かめ、無いものは同じファイルの手順で入れ方を案内する（特に Claude in Chrome の接続、Git、Python）。
1. **作業フォルダを決める**：Claude Code で開いているフォルダが作業フォルダ（例：Dropbox の中の「省エネ業務」）。違うフォルダなら、開き直してもらう。
2. **ひな形を写す**（すでにあるファイルは上書きしない）：
   - `${CLAUDE_PLUGIN_ROOT}/skills/shoene-setup/templates/CLAUDE.md` → 作業フォルダの `CLAUDE.md`
   - 同じ `templates/` の `環境設定.md`・`社員一覧.md`・`WEBプロ操作メモ.md`・`学びメモ.md`・`使用量記録.md` → 作業フォルダの `省エネ設定/`
3. **環境設定.md を埋める**：利用者に聞きながら `ここに…` を書き換える。Python・PDF-XChange・Jw_cad は、ふつうの場所にあるか確かめてから聞く。
4. **ライセンスキーを置く**：配布元から受け取ったキー（1行の長い文字）を会話に貼ってもらい、Claude が `省エネ設定/.保護/ライセンス.txt` にそのまま1行で書く（`.保護` は隠しフォルダ。利用者にフォルダを開かせない）。
5. **社員一覧.md を埋める**：名前と英字ID（例 山田 → yamada）。人数は契約人数まで。
6. **役割を作る**：B を行う。
7. **PC の確認**：`python -I ${CLAUDE_PLUGIN_ROOT}/skills/hiroi-zumen/scripts/check_env.py 省エネ設定/環境設定.md`。NG の項目は直し方を案内する（必要なら `python -m pip install pymupdf pyyaml openpyxl`）。
8. **WEBプログラムの操作メモを取り込む**：この事務所に、WEBプログラムの使い方を覚えさせた別の会話があれば、`webpro-sousa` スキルの「取り込み」の手順で `省エネ設定/WEBプロ操作メモ.md` に写す。
9. **ライセンスの確認**：`python -I ${CLAUDE_PLUGIN_ROOT}/scripts/license_check.py <作業フォルダ>` が OK になることを確かめる。
10. Claude Code を開き直してもらう（役割が読み込まれる）。

## B. 役割を作る・作り直す（社員の追加・入れ替え）

1. `省エネ設定/社員一覧.md` を直す（追加・削除・名前の変更）。
2. 実行：
   ```
   python -I ${CLAUDE_PLUGIN_ROOT}/skills/shoene-setup/scripts/make_roles.py <作業フォルダ> ${CLAUDE_PLUGIN_ROOT}/skills/shoene-setup/templates ${CLAUDE_PLUGIN_ROOT}/scripts/license_check.py
   ```
3. 契約人数を超えるときは止まる。そのときは、人数を減らすか、配布元に人数の追加を申し込むよう伝える。
4. 社員を外しても `担当/<名前>/` のフォルダは消さない（案件と記憶が入っている）。消すかどうかは利用者が決める。
5. Claude Code を開き直してもらう。

## 決まり

- 役割ファイルを手で複製・追加しない。契約人数を超えると、すべての作業が止まる（人数を戻すと再開）。
- プラグインのフォルダには何も書かない。設定・記憶・案件はすべて作業フォルダに置く。
