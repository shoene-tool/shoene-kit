---
name: hijutaku
description: 非住宅の省エネ計算。拾い図と仕様から非住宅入力（YAML）と入力シートの下書きを作り、建築研究所の公式入力シート（モデル建物法入力支援ツール・標準入力法）に Excel で書き込み、WEBPRO（非住宅版）で PAL*・BEI を計算して結果を保存する。「非住宅」「モデル建物法」「標準入力法」「WEBPRO」「PAL*」「BEI」と頼まれたときに使う。非住宅プラン。
---
<!-- SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。 -->

# 非住宅の省エネ計算（入力シート→WEBPRO）

## 0. 始める前に
1. `shoene-kihon` を読む。ライセンスが止まっていれば作業しない。
2. 計算方法（モデル建物法／標準入力法）と、建築物用途ごとのモデル建物を担当者に確かめる（図面だけで決めない）。
3. 拾い図（`hiroi-zumen`。非住宅の様式で）ができていること。
4. 住宅＋非住宅の複合建築物・用途がいくつもある建物は、`shoene-kyotsu` の `shoene-kihon/references/複合建築物の進め方.md` を読む（計算対象一覧・計算の仕方の概略・共用部の標準入力法の室面積と室用途・全階の通り道）。

## 1. 非住宅入力（YAML）と下書きを作る
1. `${CLAUDE_PLUGIN_ROOT}/skills/hijutaku/非住宅入力_例.yaml` を案件の `.data/拾い図読み取り/非住宅入力.yaml` に写し、拾い図・矩計図・建具表・設備図から埋める（各行に出どころ。分からなければ空にして要確認）。
2. 確かめて下書きを作る：
   ```
   python -I ${CLAUDE_PLUGIN_ROOT}/skills/hijutaku/scripts/hijutaku_build.py <非住宅入力.yaml> <出力.xlsx> --check
   python -I ${CLAUDE_PLUGIN_ROOT}/skills/hijutaku/scripts/hijutaku_build.py <非住宅入力.yaml> <案件>/【AI出力】05_拾い図/非住宅下書き_<案件名>.xlsx
   ```
   シート：様式A 基本情報／様式B-1 開口部仕様／様式B-2 断熱仕様／様式B-3 外皮仕様／面積の確かめ（方位別の外皮面積・開口部面積・窓面積率）／設備（様式C〜I）／要確認。

## 1.5 設計図書の根拠の頁・赤枠の仕様書を作る（入力シートに書く前に必ず）
非住宅入力.yaml の値（建具・ガラス・U・η・断熱材・厚さ・面積・設備など）ごとに、根拠の頁を抜き出して赤枠を付ける。手順は `shoene-kyotsu` の `shoene-kihon/references/段の順番と根拠資料.md`：
`konkyo.py list <案件>` → 根拠対応表.csv を埋める → `konkyo.py make <案件>`（続けて最新図の確認が動き、使用図面一覧ができる。根拠には元資料のいちばん新しい版を使う）→ `konkyo.py check <案件>`。
「段がそろった」と出るまで 2・3 に進まない（ガードが excel_apply.ps1・WEBPRO の操作・計算書のフォルダ（03）への保存を止める）。

## 2. 公式の入力シートに書き込む
1. 公式の入力シートは、建築研究所のサイト（https://building.lowenergy.jp/ から）で**最新版**を落とし、`環境設定.md` の「公式入力シートの置き場」に置いてもらう（読むだけ）。案件フォルダに写してから書く。
2. 形を確かめる（版で列が変わる）：
   `python -I ${CLAUDE_PLUGIN_ROOT}/skills/hijutaku/scripts/sheet_map.py <入力シートの写し.xlsx>`
3. 下書きの値を、どのシートのどのセルに書くかを決め、手順（JSON）を作って Excel そのもので書く：
   `powershell -NoProfile -ExecutionPolicy Bypass -File ${CLAUDE_PLUGIN_ROOT}/skills/hijutaku/scripts/excel_apply.ps1 <入力シートの写し.xlsx> <手順.json> <出力.xlsx>`
   - 手順 JSON の書き方は excel_apply.ps1 の先頭のとおり（`set`・`clear` など）。**openpyxl で公式の入力シートを保存しない**（入力規則・名前の定義が壊れて読み込めなくなる）。
   - 選択肢のある欄（プルダウン）は、入力マニュアルの候補と一字一句同じ言葉にする（違うと WEBPRO でエラーになる）。
   - 【モデル建物法】様式C1 の機種は、メーカーの仕様書で見分ける：JIS B 8616・天井カセット・三相 → 「パッケージエアコンディショナ(空冷式)」、JIS C 9612・壁掛・単相 → 「ルームエアコンディショナ」（モデル建物法の入力マニュアルの空調の機種の頁）。名前に「エアコン」とあるだけで決めない。
4. `excel_check.ps1` で開き直し、エラーの値が無いことを確かめる。
5. 【標準入力法】書いた値が見出しの列と合っているか、共用の通り道が階ごとにそろっているかを止める点検にかける（NG なら直してから 3 へ）：
   `python -I ${CLAUDE_PLUGIN_ROOT}/skills/hijutaku/scripts/check_input_columns.py <入力シート.xlsx>`（列のずれ・大分類と小分類・数値の列・様式1 との写し）
   `python -I ${CLAUDE_PLUGIN_ROOT}/skills/hijutaku/scripts/check_floor_corridors.py <入力シート.xlsx> [拾い図.pdf]`（廊下・階段・通路の階ごとの抜け。形が違う階は、理由を拾い図に「1F の 屋外階段2 は無い（理由）」と書いて PDF を渡す）

## 3. WEBPRO で計算する
`webpro-sousa`（操作メモを先に読む）に従い、入力シートを読み込ませて計算する。エラー・警告が出たら、入力マニュアルで直し方を確かめて入力シートを直す（直した内容は作業記録に）。
PAL*（BPI）・BEI と判定を読み、計算結果の PDF と入力シートを `【AI出力】03_モデル建物法計算書/` か `【AI出力】03_標準入力法計算書/` に保存する（名前は `<書類名>_<物件名>_<YYMMDD>`。複数用途は物件名の後ろに用途名）。

## 4. 報告
- PAL*（BPI）・BEI・判定、ファイルの場所（設計図書の根拠資料・仕様書も）、要確認。相談役に整合確認を頼むよう伝える。

## 根拠
- モデル建物法・標準入力法の入力マニュアル（`hiroi-zumen` の `02` の参考資料の表、根拠資料フォルダ）。**版が上がるので、使う前に最新を確かめる**。
