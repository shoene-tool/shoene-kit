# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""申し送りシート（一次エネ入力）を作る・読む。担当の方が WEBプロ住宅版の設備の選択を住戸ごとに書き、AI はそのとおりに入れる。

使い方:
  python -I moushiokuri_ichiji.py tsukuru <案件フォルダ> [--住戸 101,102,201]   案件フォルダ直下に 申し送りシート_一次エネ入力.xlsx を作る（同名があれば止まる）
  python -I moushiokuri_ichiji.py yomu <申し送りシート_一次エネ入力.xlsx>      住戸ごとの設備の選択（☑ の行はその行、ほかは共通入力）と申し送りを出す

シート：使い方・住戸一覧・外皮〜コージェネ（WEBプロ住宅版のタブと同じ分け方。4〜5 行目が見出し・6 行目が共通入力・7 行目が記入例・8 行目から住戸）・申し送り・選択肢。
外皮の値（外皮面積の合計・UA・ηAC・ηAH）はこのシートに書かない（外皮計算書から入れる）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（openpyxl など）がユーザーの場所に入っていても、python -I で読めるように
import argparse
import os
import sys

sys.dont_write_bytecode = True

# WEBプロ住宅版のタブごとの項目：(シート名, 題, [(項目, 予備（空）, 記入例)])
SHEETS = [('外皮',
  '外皮（WEBプロ住宅版「外皮」タブの選択）',
  [('通風の利用（主たる居室）', None, None), ('通風の利用（その他の居室）', None, None), ('蓄熱の利用', None, None), ('床下空間を経由して外気を導入する換気方式の利用', None, None)]),
 ('暖房',
  '暖房（WEBプロ住宅版「暖房」タブの選択）',
  [('暖房方式', None, None),
   ('主たる居室：暖房設備機器または放熱器の種類', None, None),
   ('主たる居室：エネルギー消費効率の入力', None, None),
   ('その他の居室：暖房設備機器または放熱器の種類', None, None),
   ('その他の居室：エネルギー消費効率の入力', None, None)]),
 ('冷房',
  '冷房（WEBプロ住宅版「冷房」タブの選択）',
  [('冷房方式', None, None),
   ('主たる居室：冷房設備機器の種類', None, None),
   ('主たる居室：エネルギー消費効率の入力', None, None),
   ('その他の居室：冷房設備機器の種類', None, None),
   ('その他の居室：エネルギー消費効率の入力', None, None)]),
 ('換気', '換気（WEBプロ住宅版「換気」タブの選択）', [('換気設備の方式', None, None), ('比消費電力の入力', None, None), ('比消費電力 [W/(m3/h)]（小数2桁）', None, None), ('換気回数', None, None)]),
 ('熱交換', '熱交換（WEBプロ住宅版「熱交換」タブの選択）', [('熱交換型換気設備', None, None)]),
 ('給湯',
  '給湯（WEBプロ住宅版「給湯」タブの選択）',
  [('給湯設備・浴室等の有無', None, None),
   ('熱源機の種類', None, '電気ヒートポンプ給湯機（CO2冷媒またはR32冷媒）（太陽熱利用設備を使用しないもの）'),
   ('効率の入力', None, '入力しない（規定値を用いる）'),
   ('効率の値 [%]（小数1桁）', None, None),
   ('ふろ機能の種類', None, None),
   ('配管方式', None, None),
   ('台所水栓', None, None),
   ('台所水栓：手元止水機能', None, None),
   ('台所水栓：水優先吐水機能', None, None),
   ('浴室シャワー水栓', None, None),
   ('浴室シャワー水栓：手元止水機能', None, None),
   ('浴室シャワー水栓：小流量吐水機能', None, None),
   ('洗面水栓', None, None),
   ('洗面水栓：水優先吐水機能', None, None),
   ('浴槽の保温措置', None, '高断熱浴槽を使用する')]),
 ('照明',
  '照明（WEBプロ住宅版「照明」タブの選択）',
  [('主たる居室の照明設備', None, None),
   ('主たる居室：照明器具の種類', None, None),
   ('主たる居室：多灯分散照明方式', None, None),
   ('主たる居室：調光が可能な制御', None, None),
   ('その他の居室の照明設備', None, None),
   ('その他の居室：照明器具の種類', None, None),
   ('その他の居室：調光が可能な制御', None, None),
   ('非居室の照明設備', None, None),
   ('非居室：照明器具の種類', None, None),
   ('非居室：人感センサー', None, None)]),
 ('太陽光', '太陽光（WEBプロ住宅版「太陽光」タブの選択）', [('太陽光発電設備', None, None)]),
 ('太陽熱', '太陽熱（WEBプロ住宅版「太陽熱」タブの選択）', [('液体集熱式太陽熱利用設備', None, None), ('空気集熱式太陽熱利用設備', None, None)]),
 ('コージェネ', 'コージェネ（WEBプロ住宅版「コージェネ」タブの選択）', [('コージェネレーション設備', None, None)])]

CHOICES = {'外皮｜通風の利用（主たる居室）': ['評価しない、または利用しない', '利用する（換気回数5回/h相当以上）', '利用する（換気回数20回/h相当以上）'],
 '外皮｜通風の利用（その他の居室）': ['評価しない、または利用しない', '利用する（換気回数5回/h相当以上）', '利用する（換気回数20回/h相当以上）'],
 '外皮｜蓄熱の利用': ['評価しない、または利用しない', '利用する'],
 '外皮｜床下空間を経由して外気を導入する換気方式の利用': ['評価しない、または利用しない', '通年利用する'],
 '暖房｜暖房方式': ['居室のみを暖房する', '住戸全体を暖房する', '設置しない'],
 '暖房｜主たる居室：暖房設備機器または放熱器の種類': ['ルームエアコンディショナー',
                              'FF暖房機',
                              '電気蓄熱暖房器',
                              '電気ヒーター床暖房',
                              'ルームエアコンディショナー付温水床暖房機',
                              '温水暖房',
                              '温水床暖房',
                              'パネルラジエーター',
                              'ファンコンベクター',
                              'ペレットストーブ',
                              'その他の暖房設備機器',
                              '暖房設備機器または放熱器を設置しない'],
 '暖房｜主たる居室：エネルギー消費効率の入力': ['入力しない（規定値を用いる）', '入力する'],
 '暖房｜その他の居室：暖房設備機器または放熱器の種類': ['ルームエアコンディショナー',
                               'FF暖房機',
                               '電気蓄熱暖房器',
                               '電気ヒーター床暖房',
                               'ルームエアコンディショナー付温水床暖房機',
                               '温水暖房',
                               '温水床暖房',
                               'パネルラジエーター',
                               'ファンコンベクター',
                               'ペレットストーブ',
                               'その他の暖房設備機器',
                               '暖房設備機器または放熱器を設置しない'],
 '暖房｜その他の居室：エネルギー消費効率の入力': ['入力しない（規定値を用いる）', '入力する'],
 '冷房｜冷房方式': ['居室のみを冷房する', '住戸全体を冷房する', '設置しない'],
 '冷房｜主たる居室：冷房設備機器の種類': ['ルームエアコンディショナー', 'その他の冷房設備機器', '冷房設備機器を設置しない'],
 '冷房｜主たる居室：エネルギー消費効率の入力': ['入力しない（規定値を用いる）', '入力する'],
 '冷房｜その他の居室：冷房設備機器の種類': ['ルームエアコンディショナー', 'その他の冷房設備機器', '冷房設備機器を設置しない'],
 '冷房｜その他の居室：エネルギー消費効率の入力': ['入力しない（規定値を用いる）', '入力する'],
 '換気｜換気設備の方式': ['ダクト式第一種換気設備', 'ダクト式第二種換気設備、またはダクト式第三種換気設備', '壁付け式第一種換気設備', '壁付け式第二種換気設備、または壁付け式第三種換気設備'],
 '換気｜比消費電力の入力': ['入力しない（省エネルギー手法を評価しない、または採用しない）', '入力しない（省エネルギー手法を採用する）', '入力する'],
 '換気｜比消費電力 [W/(m3/h)]（小数2桁）': [],
 '換気｜換気回数': ['0.5回/h', '0.7回/h', '0.0回/h'],
 '熱交換｜熱交換型換気設備': ['評価しない、または設置しない', '設置する'],
 '給湯｜給湯設備・浴室等の有無': ['給湯設備がある（浴室等がある）', '給湯設備がある（浴室等がない）', '給湯設備がない'],
 '給湯｜熱源機の種類': ['ガス従来型給湯機',
               'ガス潜熱回収型給湯機',
               '石油従来型給湯機',
               '石油潜熱回収型給湯機',
               '電気ヒーター給湯機',
               '電気ヒートポンプ給湯機（CO2冷媒またはR32冷媒）（太陽熱利用設備を使用しないもの）',
               '電気ヒートポンプ・ガス瞬間式併用型給湯機',
               'ガス従来型給湯温水暖房機',
               'ガス潜熱回収型給湯温水暖房機',
               '石油従来型給湯温水暖房機',
               '石油潜熱回収型給湯温水暖房機',
               '電気ヒーター給湯温水暖房機',
               '電気ヒートポンプ・ガス瞬間式併用型給湯温水暖房機（暖房部：電気ヒートポンプ・ガス | 給湯部：ガス | 貯湯タンク：あり）',
               '電気ヒートポンプ・ガス瞬間式併用型給湯温水暖房機（暖房部：電気ヒートポンプ・ガス | 給湯部：ガス | 貯湯タンク：なし）',
               '電気ヒートポンプ・ガス瞬間式併用型給湯温水暖房機（暖房部：電気ヒートポンプ・ガス | 給湯部：電気ヒートポンプ・ガス）',
               '電気ヒートポンプ・ガス瞬間式併用型給湯温水暖房機（暖房部：ガス | 給湯部：電気ヒートポンプ・ガス）',
               'コージェネレーション',
               'その他の給湯設備機器',
               '給湯設備機器を設置しない'],
 '給湯｜効率の入力': ['入力しない（規定値を用いる）', '効率（エネルギー消費効率）を入力', '効率（モード熱効率）を入力'],
 '給湯｜効率の値 [%]（小数1桁）': [],
 '給湯｜ふろ機能の種類': ['給湯単機能', 'ふろ給湯機（追焚なし）', 'ふろ給湯機（追焚あり）'],
 '給湯｜配管方式': ['評価しない、または先分岐方式', 'ヘッダー方式'],
 '給湯｜台所水栓': ['評価しない、または2バルブ水栓', '2バルブ水栓以外のその他の水栓'],
 '給湯｜台所水栓：手元止水機能': ['採用しない', '採用する'],
 '給湯｜台所水栓：水優先吐水機能': ['採用しない', '採用する'],
 '給湯｜浴室シャワー水栓': ['評価しない、または2バルブ水栓', '2バルブ水栓以外のその他の水栓'],
 '給湯｜浴室シャワー水栓：手元止水機能': ['採用しない', '採用する'],
 '給湯｜浴室シャワー水栓：小流量吐水機能': ['採用しない', '採用する'],
 '給湯｜洗面水栓': ['評価しない、または2バルブ水栓', '2バルブ水栓以外のその他の水栓'],
 '給湯｜洗面水栓：水優先吐水機能': ['採用しない', '採用する'],
 '給湯｜浴槽の保温措置': ['評価しない、または高断熱浴槽を使用しない', '高断熱浴槽を使用する'],
 '照明｜主たる居室の照明設備': ['設置しない', '設置する'],
 '照明｜主たる居室：照明器具の種類': ['すべての機器においてLEDを使用している', 'すべての機器において白熱灯以外を使用している', 'いずれかの機器において白熱灯を使用している'],
 '照明｜主たる居室：多灯分散照明方式': ['評価しない、または採用しない', '採用する'],
 '照明｜主たる居室：調光が可能な制御': ['評価しない、または採用しない', '採用する'],
 '照明｜その他の居室の照明設備': ['設置しない', '設置する'],
 '照明｜その他の居室：照明器具の種類': ['すべての機器においてLEDを使用している', 'すべての機器において白熱灯以外を使用している', 'いずれかの機器において白熱灯を使用している'],
 '照明｜その他の居室：調光が可能な制御': ['評価しない、または採用しない', '採用する'],
 '照明｜非居室の照明設備': ['設置しない', '設置する'],
 '照明｜非居室：照明器具の種類': ['すべての機器においてLEDを使用している', 'すべての機器において白熱灯以外を使用している', 'いずれかの機器において白熱灯を使用している'],
 '照明｜非居室：人感センサー': ['評価しない、または採用しない', '採用する'],
 '太陽光｜太陽光発電設備': ['設置しない', '設置する'],
 '太陽熱｜液体集熱式太陽熱利用設備': ['評価しない、または設置しない', '設置する'],
 '太陽熱｜空気集熱式太陽熱利用設備': ['評価しない、または設置しない', '設置する'],
 'コージェネ｜コージェネレーション設備': ['設置しない', '設置する'],
 '外皮ルート': ['性能', '仕様']}


NAME = "申し送りシート_一次エネ入力.xlsx"
# シートの形の版。見出し・列・シートを変えたら上げる（更新のあとの起動で、前の形のシートを中身を写して作り直す。sheet_kousin.py）
FORM = "1.7.19"
FIRST = 8
LAST = 65
ROUTE = ("性能", "仕様")
FONT = "游ゴシック"
HOWTO = [
    "申し送りシート（一次エネ入力）の書き方",
    "",
    "このシートに書いたとおりに、AI が WEBプロ（エネルギー消費性能計算プログラム（住宅版））に設備を入れます。案件フォルダの直下に置きます。",
    "",
    "■ シートの構成",
    "　・「住戸一覧」：住戸名、外皮ルート（性能／仕様）、住戸ごとの申し送り（文章）。",
    "　・「外皮」「暖房」「冷房」「換気」「熱交換」「給湯」「照明」「太陽光」「太陽熱」「コージェネ」：WEBプロ住宅版のタブと同じ分け方の、設備の選択。",
    "　・「申し送り」：文章での申し送り（どの作業についてでも書けます）。",
    "　・「選択肢」：リストの元（書き換えません）。",
    "",
    "■ 書き方",
    "　1. 「住戸一覧」の 8 行目から住戸名を書きます。設備のシートの同じ行に住戸名が出ます。",
    "　2. 設備のシートの 6 行目「共通入力」に、全部の住戸に共通の内容を入れます（薄い灰色のセル。リストから選びます）。",
    "　3. 8 行目からの住戸の行は、共通入力と同じ内容が自動で入ります（灰色）。",
    "　4. ある住戸の、ある設備だけ変えるときは、その住戸の「個別入力」を ☑ にします。行が薄い灰色（入力の色）になるので、変えたいセルに直接入力（リストから選択）します。変えないセルはそのままで、共通入力と同じです。",
    "　5. 「個別入力」が ☑ でない行は、セルを書き換えても共通入力の内容で扱います（書き換えたセルは赤字になります）。",
    "　6. 個別入力をやめるときは ☑ を消し、書き換えたセルに上か下の行（共通入力と同じセル）を写して貼ります。",
    "　7. 7 行目「記入例」は例です（AI は読みません）。",
    "　8. リストに無い内容や、選ぶと追加の入力が要る設備（温水暖房の熱源機、太陽光発電の容量・方位、効率の値など）は、「住戸一覧」の申し送りか「申し送り」のシートに文章で書いてください。",
    "　9. 共通入力が空の項目は、設備図・仕様書から AI が読んだ値を使います（分からなければ空のまま聞きます）。",
    "",
    "■ AI が外皮計算から入れる項目（このシートには書きません）",
    "　・住戸名、床面積（主たる居室・その他の居室・合計）：拾い図から",
    "　・外皮面積の合計、UA、ηAC、ηAH：外皮計算書から",
    "　・外皮ルートが「仕様」の住戸は、外皮を「仕様基準により外皮性能を評価する」で入れます。",
    "",
    "■ 注意",
    "　・シート名、見出しの行（4〜5 行目）、6 行目（共通入力）、列の並び、行の位置は変えないでください（行の挿入・削除・並べ替えをしない）。",
    "　・選択肢は WEBプロ住宅版 Ver.3.11.0（2026 年 10 月）の画面から作りました。",
]


def _wb_template(units):
    import openpyxl
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
    from openpyxl.worksheet.datavalidation import DataValidation
    fill = lambda c: PatternFill("solid", fgColor=c)
    # 見た目は外皮計算書とそろえる（見出し＝灰色 D9D9D9・入力＝薄い灰色 F2F2F2・式＝白・枠 808080・游ゴシック 9）
    HEAD, GRP, GRAY, INP = fill("D9D9D9"), fill("D9D9D9"), fill("FFFFFF"), fill("F2F2F2")
    thin = Side(style="thin", color="808080")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    f10, fb = Font(name=FONT, size=9), Font(name=FONT, size=9, bold=True)
    ex = Font(name=FONT, size=9, italic=True, color="808080")
    fit = Alignment(shrink_to_fit=True, vertical="center")
    wrap = Alignment(wrap_text=True, vertical="center")
    cen = Alignment(horizontal="center", vertical="center", wrap_text=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "使い方"
    for i, t in enumerate(HOWTO, 1):
        ws.cell(i, 1, t).font = Font(name=FONT, size=12 if i == 1 else 9)
        ws.cell(i, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 140

    # 選択肢（リストの元）
    sc = wb.create_sheet("選択肢")
    col_of = {}
    for c, (h, vals) in enumerate(CHOICES.items(), 1):
        sc.cell(1, c, h).font = fb
        for r, v in enumerate(vals, 2):
            sc.cell(r, c, v).font = f10
        sc.column_dimensions[L(c)].width = 24
        col_of[h] = (L(c), len(vals) + 1)

    def lst(sh, key, rng):
        cl, n = col_of[key]
        dv = DataValidation(type="list", formula1=f"'選択肢'!${cl}$2:${cl}${n}", allow_blank=True)
        sh.add_data_validation(dv)
        for part in rng.split():
            dv.add(part)

    def top(sh, title, note):
        sh.cell(1, 1, title).font = Font(name=FONT, size=12)
        sh.cell(2, 1, note + "（薄い灰色＝入力・白＝式）").font = f10

    def hcell(sh, r, c, v, f):
        x = sh.cell(r, c, v)
        x.font, x.fill, x.alignment, x.border = fb, f, cen, box

    # 住戸一覧
    s1 = wb.create_sheet("住戸一覧", 1)
    top(s1, "住戸一覧", "8 行目から住戸名を書きます。ここに書いた住戸名が、設備のシート（外皮〜コージェネ）の同じ行に出ます。")
    for c, (g, h, w) in enumerate((("基本", "住戸名", 20), ("基本", "外皮ルート", 12), ("申し送り", "住戸ごとの申し送り（文章）", 90)), 1):
        hcell(s1, 4, c, g, GRP if c == 1 else HEAD)
        hcell(s1, 5, c, h, GRP if c == 1 else HEAD)
        s1.column_dimensions[L(c)].width = w
    for c, v in enumerate(("（設備シートの共通入力の行）", "－", "－"), 1):
        x = s1.cell(6, c, v)
        x.font, x.fill, x.border, x.alignment = f10, GRAY, box, (cen if c > 1 else fit)
    for c, v in enumerate(("記入例", "性能", "（例）この住戸だけ給湯が電気ヒートポンプ給湯機。型番○○、JIS 効率 3.3。"), 1):
        x = s1.cell(7, c, v)
        x.font, x.border, x.alignment = ex, box, (wrap if c == 3 else fit)
    for r in range(FIRST, LAST + 1):
        for c in (1, 2, 3):
            x = s1.cell(r, c)
            x.fill, x.border, x.font, x.alignment = INP, box, f10, (wrap if c == 3 else fit)
    for i, u in enumerate(units):
        s1.cell(FIRST + i, 1, u)
    lst(s1, "外皮ルート", f"B{FIRST}:B{LAST}")
    s1.freeze_panes = "B6"

    # 設備のシート（WEBプロ住宅版のタブごと）
    note = ("6 行目の「共通入力」に全部の住戸に共通の内容を入れます。8 行目からは共通入力と同じ内容になります。"
            "ある住戸だけ変えるときは「個別入力」を ☑ にして、その行のセルに直接入れます。")
    for k, (name, title, cols) in enumerate(SHEETS):
        sh = wb.create_sheet(name, 2 + k)
        top(sh, title, note)
        heads = [("基本", "住戸名", 20), (name, "個別入力", 9)] + [(name, h, 30) for h, _, _ in cols]
        for c, (g, h, w) in enumerate(heads, 1):
            hcell(sh, 4, c, g, GRP if c == 1 else HEAD)
            hcell(sh, 5, c, h, GRP if c == 1 else HEAD)
            sh.column_dimensions[L(c)].width = w
        sh.row_dimensions[5].height = 45
        n = len(heads)
        for c, v in enumerate(["共通入力（全住戸）", "－"] + [None for _ in cols], 1):   # 共通入力は空で配る（設備図・仕様書から書く。決めつけの初めの値を置かない）
            x = sh.cell(6, c, v)
            x.font, x.border, x.alignment = (fb if c == 1 else f10), box, (cen if c == 2 else fit)
            x.fill = GRAY if c <= 2 else INP
        for c, v in enumerate(["記入例", "☑" if any(e for _, _, e in cols) else None] + [e for _, _, e in cols], 1):
            x = sh.cell(7, c, v)
            x.font, x.border, x.alignment = ex, box, (cen if c == 2 else fit)
        for r in range(FIRST, LAST + 1):
            a = sh.cell(r, 1, f"=IF('住戸一覧'!A{r}=\"\",\"\",'住戸一覧'!A{r})")
            a.font, a.fill, a.border, a.alignment = f10, GRAY, box, fit
            b = sh.cell(r, 2)
            b.font, b.fill, b.border, b.alignment = f10, INP, box, cen
            for c in range(3, n + 1):
                cl = L(c)
                x = sh.cell(r, c, f'=IF({cl}$6="","",{cl}$6)')
                x.font, x.border, x.alignment = f10, box, fit
        dv = DataValidation(type="list", formula1='"☑"', allow_blank=True)
        sh.add_data_validation(dv)
        dv.add(f"B{FIRST}:B{LAST}")
        for c, (h, _, _) in enumerate(cols, 3):
            lst(sh, f"{name}｜{h}", f"{L(c)}6 {L(c)}{FIRST}:{L(c)}{LAST}")
        rng = f"C{FIRST}:{L(n)}{LAST}"
        sh.conditional_formatting.add(rng, FormulaRule(formula=[f'AND($B{FIRST}<>"☑",C{FIRST}<>IF(C$6="","",C$6))'], font=Font(color="FF0000"), stopIfTrue=True))
        sh.conditional_formatting.add(rng, FormulaRule(formula=[f'$B{FIRST}="☑"'], fill=PatternFill("solid", bgColor="F2F2F2")))
        sh.conditional_formatting.add(rng, FormulaRule(formula=[f'$B{FIRST}<>"☑"'], font=Font(color="7F7F7F"), fill=PatternFill("solid", bgColor="FFFFFF")))
        sh.freeze_panes = "C6"

    # 申し送り（文章）
    sm = wb.create_sheet("申し送り", 2 + len(SHEETS))
    top(sm, "申し送り（文章）", "AI に伝えたいことを自由に書いてください。対象住戸が空なら全部の住戸が対象です。")
    for c, (h, w) in enumerate((("No.", 6), ("対象住戸（空＝全住戸）", 24), ("申し送り", 100), ("AI の対応（AI が書く）", 50)), 1):
        hcell(sm, 4, c, h, HEAD)
        sm.column_dimensions[L(c)].width = w
    for c, v in enumerate(("例", "201, 202", "（例）2階の2住戸は浴室に高断熱浴槽。ほかは代表の住戸と同じ。", None), 1):
        x = sm.cell(5, c, v)
        x.font, x.border, x.alignment = ex, box, (wrap if c >= 3 else fit)
    for i in range(1, 21):
        for c in range(1, 5):
            x = sm.cell(5 + i, c, i if c == 1 else None)
            x.font, x.border, x.alignment = f10, box, (wrap if c >= 3 else fit)
            if c in (2, 3):
                x.fill = INP
        sm.row_dimensions[5 + i].height = 36
    sm.freeze_panes = "A5"
    return wb


def tsukuru(case, units):
    if not os.path.isdir(case):
        sys.exit(f"案件フォルダが見つからない：{case}")
    out = os.path.join(case, NAME)
    if os.path.exists(out):
        sys.exit(f"もうある（上書きしない）：{out}\n書き直すときはこのファイルを開いて直す。作り直すなら前のものを old に移してから。")
    wb = _wb_template(units)
    wb.properties.keywords = "shoene-sheet-form:" + FORM
    wb.save(out)
    print(f"作った：{out}")
    print("担当の方に開いてもらい、住戸一覧と設備のシートの薄い灰色の欄を書いてもらう（書き方は「使い方」のシート）。")
    return out


def yomu(path):
    """{住戸名: {外皮ルート, 申し送り, 設備: {シート: {項目: 値}}}} と、申し送り（文章）のリスト。
    ☑ の行はその行の値、☑ でなければ 6 行目の共通入力（式の結果ではなく、元の値から読む）。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=False)
    s1 = wb["住戸一覧"]
    units = {}
    for r in range(FIRST, LAST + 1):
        u = str(s1.cell(r, 1).value or "").strip()
        if u:
            units[u] = {"行": r, "外皮ルート": str(s1.cell(r, 2).value or "").strip() or "性能",
                        "申し送り": str(s1.cell(r, 3).value or "").strip(), "設備": {}}
    for name, _, cols in SHEETS:
        sh = wb[name]
        common = {h: sh.cell(6, c).value for c, (h, _, _) in enumerate(cols, 3)}
        for u, m in units.items():
            r = m["行"]
            own = str(sh.cell(r, 2).value or "").strip() == "☑"
            got = {}
            for c, (h, _, _) in enumerate(cols, 3):
                v = sh.cell(r, c).value
                if not own or (isinstance(v, str) and v.startswith("=")):
                    v = common[h]
                if v not in (None, ""):
                    got[h] = v
            m["設備"][name] = got
    sm = wb["申し送り"]
    notes = []
    for r in range(6, sm.max_row + 1):
        t = str(sm.cell(r, 3).value or "").strip()
        if t:
            notes.append({"対象住戸": str(sm.cell(r, 2).value or "").strip() or "全住戸", "申し送り": t})
    return units, notes


def main(argv=None):
    ap = argparse.ArgumentParser(description="申し送りシート（一次エネ入力）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("tsukuru")
    a.add_argument("case")
    a.add_argument("--住戸", dest="units", default="")
    b = sub.add_parser("yomu")
    b.add_argument("xlsx")
    x = ap.parse_args(argv)
    if x.cmd == "tsukuru":
        units = [u.strip() for u in x.units.replace("、", ",").split(",") if u.strip()]
        tsukuru(x.case, units)
        return 0
    units, notes = yomu(x.xlsx)
    if not units:
        print("住戸が書かれていない（住戸一覧の 8 行目から住戸名を書く）")
    for u, m in units.items():
        print(f"住戸 {u}（外皮ルート {m['外皮ルート']}）" + (f"：{m['申し送り']}" if m["申し送り"] else ""))
        for name, got in m["設備"].items():
            if got:
                print(f"  {name}：" + "・".join(f"{k}={v}" for k, v in got.items()))
    for n in notes:
        print(f"申し送り（{n['対象住戸']}）：{n['申し送り']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
