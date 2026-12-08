# 省エネ計算 自動ツール 体験版（外壁の拾い）

Claude（デスクトップアプリ・claude.ai）に「プラグイン」として入れて使う体験版です。平面図の PDF 1枚から、外壁拾い図（PDF・注釈で描く。方位確認の頁と方位ごとの面積の式つき）を作ります。

## ダウンロード
- [shoene-kabe-demo.zip](https://github.com/shoene-tool/shoene-kit/raw/main/demo/shoene-kabe-demo.zip)（約 26 KB）
- このページは、省エネ計算 自動ツールの配布所（GitHub の shoene-tool/shoene-kit）です。ZIP はここからだけ配っています。
- SHA-256：`477f4856fd526ea128b1b9b4a5bc22ac8c09682602b822c6df6028d8b276fa44`

## ZIP の中身（開く前に、このページで全部読めます）
ZIP には文字のファイルが5つだけ入っています。中身は、このフォルダの [shoene-kabe-demo](shoene-kabe-demo) と同じです。

| ファイル | 中身 |
|---|---|
| [.claude-plugin/plugin.json](shoene-kabe-demo/.claude-plugin/plugin.json) | 画面に出る名前「省エネ計算 体験版（外壁の拾い）」と説明 |
| [skills/…/SKILL.md](shoene-kabe-demo/skills/shoene-kabe-demo/SKILL.md) | Claude への手順（何を聞き、どう作るか） |
| [skills/…/references/壁の拾いの基本.md](shoene-kabe-demo/skills/shoene-kabe-demo/references/壁の拾いの基本.md) | 外壁を拾うときの決まり |
| [skills/…/references/製品版の入れ方.md](shoene-kabe-demo/skills/shoene-kabe-demo/references/製品版の入れ方.md) | 製品版の案内 |
| [skills/…/scripts/kabe.py](shoene-kabe-demo/skills/shoene-kabe-demo/scripts/kabe.py) | 拾い図を描く Python のプログラム（Claude の中で動きます） |

実行ファイル（.exe など）やマクロは入っていません。お使いのパソコンでは何も動きません。

## 入れ方（1回だけ）
1. Claude（デスクトップアプリか claude.ai）の「設定」→「機能」で、「ファイルの作成と編集」をオンにします。オフのままだと体験版が動きません。
2. 左の「プラグイン」（画面によっては「カスタマイズ」→「プラグイン」）で「プラグインをアップロード」を押し、ZIP をそのまま選びます（解凍しません・名前を変えません）。
3. 一覧に「省エネ計算 体験版（外壁の拾い）」が出れば準備できました。前に入れた体験版があれば、先に取り外してから入れます。

（画面の名前は Claude の更新で変わることがあります。）

## 使い方
1. **新しいチャット**を開き、平面図の PDF を添えて「この平面図から外壁を拾って」と書きます（体験版は平面図だけを扱います）。
2. Claude が、外壁の高さ・方位・開口部を差し引くかを、選択肢でまとめて聞きます。
3. できた「外壁拾い図.pdf」を開いて、線が壁心にのっているか、長さが図面の寸法と合うかを見てください。拾い図は注釈で描いてあるので、PDF-XChange などで直せます。

## 体験版でできないこと
- 床・屋根・開口部の拾い図、熱橋、外皮計算書・一次エネルギー計算書、WEBプログラムの入力、審査機関の書類は、製品版の機能です。
- 体験版の結果は目安です。個別の物件の判断は、審査機関・所管行政庁に確かめてください。
- 無料版の Claude には、5時間ごと・週ごとの使える量があります。大きな図面では途中で止まることがあります。

製品版：省エネ計算 自動ツール（[配布所のはじめのページ](https://github.com/shoene-tool/shoene-kit)）
