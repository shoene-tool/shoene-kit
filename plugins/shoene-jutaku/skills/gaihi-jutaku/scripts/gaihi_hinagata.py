# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""外皮計算書（Excel）のひな形を作る。住宅の外皮平均熱貫流率 UA・平均日射熱取得率 ηAC・ηAH を、Excel の式で計算する。

使い方:
  python -I gaihi_hinagata.py <出力.xlsx> [住戸の数（既定 1）] [そのうち外皮ルートが仕様の住戸の数（既定 0。うしろの住戸）]
      空のひな形（入れるのは薄い灰色のセルだけ）

ふつうは gaihi_keisansho.py が、集計表入力.yaml の値を入れた外皮計算書を作る（このファイルの make() を使う）。

シートの並び（印刷の順）:
  1頁目（表紙の中身と結果一覧・基準値と判定。表紙のシートは入れる所で印刷しない） → 部位別の熱貫流率（熱橋の場所・補強・形状No.・参照元も同じ表） → 熱橋一覧 → 部位リスト（RC造・鉄骨造・木造・基礎） → 開口部リスト
  → 仕様基準（外皮ルートが仕様の住戸があるとき。告示266号で住戸ごとに判定） → 計算書_（住戸名。性能の住戸）
  使い方・係数・熱橋リスト（入れるシート。印刷は部位別の熱貫流率の頁の下の表）は印刷しない。
紙: 住戸ごとの計算書は A3 横（列が多いので字を 8pt くらいに保つ）。ほかは A4 縦。部位リストは 1頁に1部位。
色は白黒（見出し＝灰色 D9D9D9・入力＝薄い灰色 F2F2F2・式＝塗りなし）、字は游ゴシック・太字なし。
計算の方法: 国土交通省ほか「住宅の省エネルギー基準と評価方法2024」の性能基準の計算方法（係数の表の頁はシート「係数」）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（openpyxl など）がユーザーの場所に入っていても、python -I で読めるように
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.pagebreak import Break
import re

VER = "版1（外皮計算書のひな形。住戸ごとの計算書は A3 横・ほかは A4 縦・結果一覧に基準値と判定・部位リストは構造ごと）"

FN = "游ゴシック"
F0 = Font(name=FN, size=9)
FB = Font(name=FN, size=9, bold=True)   # 計算に使う最終の U・ψ・ηd だけ太字
FS = Font(name=FN, size=9)
HDR = PatternFill("solid", fgColor="D9D9D9")
INP = PatternFill("solid", fgColor="F2F2F2")
_thin = Side(style="thin", color="808080")
BOX = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
DIAG = Border(left=_thin, right=_thin, top=_thin, bottom=_thin, diagonal=_thin, diagonalUp=True)   # この部位で使わない欄（斜線）
CEN = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRP = Alignment(vertical="center", wrap_text=True)

# 形（gaihi_keisansho.py と印刷の道具もこの数を使う）
NL = 10          # 1部位の層の数
NB = 20          # 1シートの部位の数
BH = 21          # RC造・鉄骨造の1部位の行の数（20行＋空き1行）
WBH = 23         # 木造の1部位の行の数
B0 = 5           # 最初の部位の行
FB0, FB1 = 6, 45     # 部位リスト_基礎の行
TB0, TB1 = 6, 65     # 熱橋リスト の行
# 鉄筋コンクリート造等の構造熱橋部の線熱貫流率 ψ（国の表と照合済み。形状No. ①-0〜⑱-2：-0 断熱補強なし・-1 仕様1・-2 仕様2）
# (境界の組合せ, 取り合う面の組み合わせ, 特徴, [補強なし, 仕様1, 仕様2] か None（構造熱橋部は生じない）, 丸数字)
NETSUKYO = [
    ("[外気3室内1(+)]", "内断熱面と内断熱面", "構造熱橋部は生じない", None, ""),
    ("", "外断熱面と外断熱面", "壁式等", [1.05, 0.55, 1.0], "①"), ("", "外断熱面と外断熱面", "壁式等以外", [1.8, 0.6, 0.6], "②"),
    ("", "内断熱面と外断熱面", "壁式等", [0.7, 0.2, 0.6], "③"), ("", "内断熱面と外断熱面", "壁式等以外", [1.4, 0.3, 0.85], "④"),
    ("[外気3室内1(T)]", "内断熱面と内断熱面", "構造熱橋部は生じない", None, ""),
    ("", "外断熱面と外断熱面", "壁式等", [0.85, 0.5, 0.85], "⑤"), ("", "外断熱面と外断熱面", "壁式等以外", [1.2, 0.8, 0.8], "⑥"),
    ("", "内断熱面と外断熱面", "壁式等", [0.85, 0.35, 0.7], "⑦"), ("", "内断熱面と外断熱面", "壁式等以外", [0.75, 0.3, 0.7], "⑧"),
    ("[外気2室内2(+,T)]", "内断熱面と内断熱面", "壁式等", [1.1, 0.65, 0.9], "⑨"), ("", "内断熱面と内断熱面", "壁式等以外", [1.6, 0.85, 1.15], "⑩"),
    ("", "外断熱面と外断熱面※", "壁式等", [1.1, 0.65, 1.05], "⑪"), ("", "外断熱面と外断熱面※", "壁式等以外", [1.6, 1.1, 1.1], "⑫"),
    ("", "内断熱面と外断熱面", "壁式等", [1.1, 0.65, 1.0], "⑬"), ("", "内断熱面と外断熱面", "壁式等以外", [1.65, 0.95, 1.5], "⑭"),
    ("[外気1室内3(+,T)]", "内断熱面と内断熱面", "壁式等", [1.15, 0.85, 1.1], "⑮"), ("", "内断熱面と内断熱面", "壁式等以外", [2.0, 1.2, 1.8], "⑯"),
    ("", "外断熱面と外断熱面", "構造熱橋部は生じない", None, ""),
    ("", "内断熱面と外断熱面", "壁式等", [0.9, 0.55, 0.85], "⑰"), ("", "内断熱面と外断熱面", "壁式等以外", [1.7, 1.0, 1.55], "⑱"),
]
NETSUKYO_NOTE = "※ 外気2室内2(+,T) の外断熱面と外断熱面（⑪・⑫）は十字形のみ。T形は構造熱橋部は生じない。"


def netsukyo_psi():
    """形状No.（①-0 など）→ ψ の dict"""
    out = {}
    for _, _, _, v, m in NETSUKYO:
        if v:
            for j, x in enumerate(v):
                out[f"{m}-{j}"] = x
    return out
# 仕様基準：告示266号 1(2)イ・ロ の表（地域 1・2 / 3 / 4 / 5・6・7 / 8。None は基準なし）。告示の表の順。
# (建て方, 表, 構造の区分, [部位], [施工法など], [値5つ])
YANE = ["屋根", "天井"]
FG, FS_ = "床（外気に接する部分）", "床（その他の部分）"
KG, KS = "基礎壁（外気に接する部分）", "基礎壁（その他の部分）"
IN, OUT, RYO = "内断熱", "外断熱", "両面断熱"
SHIYOU_ROWS = [
    # ---- イ 熱貫流率（一戸建て） ----
    ("戸建", "U", "RC", YANE, [IN], [0.11, 0.18, 0.18, 0.18, 1.18]),
    ("戸建", "U", "RC", YANE, [OUT], [0.09, 0.16, 0.16, 0.16, 1.26]),
    ("戸建", "U", "RC", YANE, [RYO], [0.17, 0.24, 0.24, 0.24, 1.26]),
    ("戸建", "U", "RC", ["壁"], [IN], [0.18, 0.35, 0.35, 0.35, None]),
    ("戸建", "U", "RC", ["壁"], [OUT, RYO], [0.33, 0.51, 0.51, 0.51, None]),
    ("戸建", "U", "RC", [FG], [IN, RYO], [0.18, 0.18, 0.39, 0.39, None]),
    ("戸建", "U", "RC", [FG], [OUT], [0.08, 0.08, 0.29, 0.29, None]),
    ("戸建", "U", "RC", [FS_], [IN, RYO], [0.31, 0.31, 0.61, 0.61, None]),
    ("戸建", "U", "RC", [FS_], [OUT], [0.16, 0.16, 0.46, 0.46, None]),
    ("戸建", "U", "RC", [KG], [IN, OUT, RYO], [0.27, 0.27, 0.52, 0.52, None]),
    ("戸建", "U", "RC", [KS], [IN, OUT, RYO], [0.71, 0.71, 1.38, 1.38, None]),
    ("戸建", "U", "他", YANE, ["－"], [0.17, 0.24, 0.24, 0.24, 0.99]),
    ("戸建", "U", "他", ["壁"], ["－"], [0.35, 0.53, 0.53, 0.53, None]),
    ("戸建", "U", "他", [FG], ["－"], [0.24, 0.24, 0.34, 0.34, None]),
    ("戸建", "U", "他", [FS_], ["－"], [0.34, 0.34, 0.48, 0.48, None]),
    ("戸建", "U", "他", [KG], ["－"], [0.27, 0.27, 0.52, 0.52, None]),
    ("戸建", "U", "他", [KS], ["－"], [0.71, 0.71, 1.38, 1.38, None]),
    # ---- イ 熱貫流率（共同住宅等・複合建築物の住宅部分） ----
    ("共同", "U", "RC", YANE, [IN], [0.38, 0.55, 0.75, 0.92, 1.18]),
    ("共同", "U", "RC", YANE, [OUT, RYO], [0.40, 0.57, 0.77, 0.94, 1.26]),
    ("共同", "U", "RC", ["壁"], [IN], [0.47, 0.70, 0.97, 0.97, None]),
    ("共同", "U", "RC", ["壁"], [OUT, RYO], [0.63, 0.86, 1.13, 1.13, None]),
    ("共同", "U", "RC", [FG], [IN, RYO], [0.44, 0.61, 0.81, 0.98, None]),
    ("共同", "U", "RC", [FG], [OUT], [0.27, 0.44, 0.64, 0.81, None]),
    ("共同", "U", "RC", [FS_], [IN, RYO], [0.64, 0.88, 1.17, 1.41, None]),
    ("共同", "U", "RC", [FS_], [OUT], [0.40, 0.64, 0.93, 1.17, None]),
    ("共同", "U", "RC", [KG], [IN, OUT, RYO], [0.52, 1.22, 1.22, 1.22, None]),
    ("共同", "U", "RC", [KS], [IN, OUT, RYO], [1.38, 3.08, 3.08, 3.08, None]),
    ("共同", "U", "他", YANE, ["－"], [0.41, 0.58, 0.76, 0.93, 0.99]),
    ("共同", "U", "他", ["壁"], ["－"], [0.47, 0.62, 0.92, 0.92, None]),
    ("共同", "U", "他", [FG], ["－"], [0.34, 0.40, 0.40, 0.40, None]),
    ("共同", "U", "他", [FS_], ["－"], [0.49, 0.57, 0.57, 0.57, None]),
    ("共同", "U", "他", [KG], ["－"], [0.71, 1.22, 1.22, 1.22, None]),
    ("共同", "U", "他", [KS], ["－"], [1.60, 3.08, 3.08, 3.08, None]),
    # ---- ロ(イ) 断熱材の熱抵抗（一戸建て） ----
    ("戸建", "R", "RC", YANE, [IN], [8.9, 5.4, 5.4, 5.4, 0.7]),
    ("戸建", "R", "RC", YANE, [OUT], [10.9, 6.1, 6.1, 6.1, 0.6]),
    ("戸建", "R", "RC", YANE, [RYO], [5.7, 4.0, 4.0, 4.0, 0.6]),
    ("戸建", "R", "RC", ["壁"], [IN], [5.4, 2.7, 2.7, 2.7, None]),
    ("戸建", "R", "RC", ["壁"], [OUT, RYO], [2.8, 1.8, 1.8, 1.8, None]),
    ("戸建", "R", "RC", [FG], [IN, RYO], [5.3, 5.3, 2.3, 2.3, None]),
    ("戸建", "R", "RC", [FG], [OUT], [12.3, 12.3, 3.2, 3.2, None]),
    ("戸建", "R", "RC", [FS_], [IN, RYO], [2.9, 2.9, 1.3, 1.3, None]),
    ("戸建", "R", "RC", [FS_], [OUT], [5.9, 5.9, 1.8, 1.8, None]),
    ("戸建", "R", "RC", [KG], [IN, OUT, RYO], [3.5, 3.5, 1.7, 1.7, None]),
    ("戸建", "R", "RC", [KS], [IN, OUT, RYO], [1.2, 1.2, 0.5, 0.5, None]),
    ("戸建", "R", "木軸充填", ["屋根"], ["－"], [6.6, 4.6, 4.6, 4.6, 0.96]),
    ("戸建", "R", "木軸充填", ["天井"], ["－"], [5.7, 4.0, 4.0, 4.0, 0.78]),
    ("戸建", "R", "木軸充填", ["壁"], ["－"], [3.3, 2.2, 2.2, 2.2, None]),
    ("戸建", "R", "木軸充填", [FG], ["－"], [5.2, 5.2, 3.3, 3.3, None]),
    ("戸建", "R", "木軸充填", [FS_], ["－"], [3.3, 3.3, 2.2, 2.2, None]),
    ("戸建", "R", "木軸充填", [KG], ["－"], [3.5, 3.5, 1.7, 1.7, None]),
    ("戸建", "R", "木軸充填", [KS], ["－"], [1.2, 1.2, 0.5, 0.5, None]),
    ("戸建", "R", "木枠充填", ["屋根"], ["－"], [6.6, 4.6, 4.6, 4.6, 0.96]),
    ("戸建", "R", "木枠充填", ["天井"], ["－"], [5.7, 4.0, 4.0, 4.0, 0.89]),
    ("戸建", "R", "木枠充填", ["壁"], ["－"], [3.6, 2.3, 2.3, 2.3, None]),
    ("戸建", "R", "木枠充填", [FG], ["－"], [4.2, 4.2, 3.1, 3.1, None]),
    ("戸建", "R", "木枠充填", [FS_], ["－"], [3.1, 3.1, 2.0, 2.0, None]),
    ("戸建", "R", "木枠充填", [KG], ["－"], [3.5, 3.5, 1.7, 1.7, None]),
    ("戸建", "R", "木枠充填", [KS], ["－"], [1.2, 1.2, 0.5, 0.5, None]),
    ("戸建", "R", "外張内張", YANE, ["－"], [5.7, 4.0, 4.0, 4.0, 0.78]),
    ("戸建", "R", "外張内張", ["壁"], ["－"], [2.9, 1.7, 1.7, 1.7, None]),
    ("戸建", "R", "外張内張", [FG], ["－"], [3.8, 3.8, 2.5, 2.5, None]),
    ("戸建", "R", "外張内張", [FS_], ["－"], [None, None, None, None, None]),
    ("戸建", "R", "外張内張", [KG], ["－"], [3.5, 3.5, 1.7, 1.7, None]),
    ("戸建", "R", "外張内張", [KS], ["－"], [1.2, 1.2, 0.5, 0.5, None]),
    # ---- ロ(イ) 断熱材の熱抵抗（共同住宅等・複合建築物の住宅部分） ----
    ("共同", "R", "RC", YANE, [IN], [2.5, 1.6, 1.2, 0.9, 0.7]),
    ("共同", "R", "RC", YANE, [OUT, RYO], [2.3, 1.6, 1.1, 0.9, 0.6]),
    ("共同", "R", "RC", ["壁"], [IN], [1.9, 1.2, 0.8, 0.8, None]),
    ("共同", "R", "RC", ["壁"], [OUT, RYO], [1.4, 1.0, 0.7, 0.7, None]),
    ("共同", "R", "RC", [FG], [IN, RYO], [2.0, 1.4, 1.0, 0.8, None]),
    ("共同", "R", "RC", [FG], [OUT], [3.5, 2.0, 1.3, 1.0, None]),
    ("共同", "R", "RC", [FS_], [IN, RYO], [1.2, 0.8, 0.5, 0.4, None]),
    ("共同", "R", "RC", [FS_], [OUT], [2.2, 1.2, 0.7, 0.5, None]),
    ("共同", "R", "RC", [KG], [IN, OUT, RYO], [1.7, 0.6, 0.6, 0.6, None]),
    ("共同", "R", "RC", [KS], [IN, OUT, RYO], [0.5, 0.1, 0.1, 0.1, None]),
    ("共同", "R", "木造充填", ["屋根"], ["－"], [2.9, 2.0, 1.4, 1.1, 1.0]),
    ("共同", "R", "木造充填", ["天井"], ["－"], [2.3, 1.6, 1.1, 0.9, 0.8]),
    ("共同", "R", "木造充填", ["壁"], ["－"], [2.5, 1.8, 1.1, 1.1, None]),
    ("共同", "R", "木造充填", [FG], ["－"], [3.4, 2.9, 2.9, 2.9, None]),
    ("共同", "R", "木造充填", [FS_], ["－"], [2.1, 1.7, 1.7, 1.7, None]),
    ("共同", "R", "木造充填", [KG], ["－"], [1.2, 0.6, 0.6, 0.6, None]),
    ("共同", "R", "木造充填", [KS], ["－"], [0.4, 0.1, 0.1, 0.1, None]),
    ("共同", "R", "外張内張", YANE, ["－"], [2.5, 1.7, 1.2, 1.0, 0.9]),
    ("共同", "R", "外張内張", ["壁"], ["－"], [2.2, 1.6, 1.0, 1.0, None]),
    ("共同", "R", "外張内張", [FG], ["－"], [3.1, 2.6, 2.6, 2.6, None]),
    ("共同", "R", "外張内張", [FS_], ["－"], [None, None, None, None, None]),
    ("共同", "R", "外張内張", [KG], ["－"], [1.2, 0.6, 0.6, 0.6, None]),
    ("共同", "R", "外張内張", [KS], ["－"], [0.4, 0.1, 0.1, 0.1, None]),
]
# ロ(ロ) 鉄骨造の充填断熱の壁（外装材の熱抵抗の区分：高・中・低。一戸建て 0.56・0.15、共同住宅等 0.5・0.1）
SK = ["壁（鉄骨柱・梁部分）", "壁（一般部・金属部材なし）", "壁（一般部・金属部材あり）", "壁（金属部材）"]
SHIYOU_STEEL = {
    "戸建": {"高": [[1.91, 0.63, 0.08, 0.08], [2.12, 1.08, 1.08, 1.08], [3.57, 2.22, 2.22, 2.22], [0.72, 0.33, 0.33, 0.33]],
             "中": [[1.91, 0.85, 0.31, 0.31], [2.43, 1.47, 1.47, 1.47], [3.57, 2.22, 2.22, 2.22], [1.08, 0.50, 0.50, 0.50]],
             "低": [[1.91, 1.27, 0.63, 0.63], [3.00, 1.72, 1.72, 1.72], [3.57, 2.22, 2.22, 2.22], [1.43, 0.72, 0.72, 0.72]]},
    "共同": {"高": [[1.2, 1.2, 0.4, 0.4], [1.5, 1.0, 1.0, 1.0], [2.5, 2.0, 1.9, 1.9], [0.7, 0.3, 0.3, 0.3]],
             "中": [[1.6, 1.6, 0.8, 0.8], [1.9, 1.4, 1.4, 1.4], [3.0, 2.4, 2.3, 2.3], [1.2, 0.7, 0.7, 0.7]],
             "低": [[1.7, 1.7, 0.9, 0.9], [2.0, 1.5, 1.5, 1.5], [3.1, 2.5, 2.4, 2.4], [1.3, 0.8, 0.8, 0.8]]},
}


def shiyou_table():
    """キー「建て方|U か R|構造の区分|部位|施工法など」→ 地域 5 区分の基準値。"""
    t = {}
    for ken, kind, cls, parts, subs, vals in SHIYOU_ROWS:
        for p in parts:
            for s in subs:
                k = "|".join((ken, kind, cls, p, s))
                assert k not in t, k
                t[k] = list(vals)
    for ken, d in SHIYOU_STEEL.items():
        for grade, rows in d.items():
            for p, vals in zip(SK, rows):
                t["|".join((ken, "R", "鉄骨充填", p, grade))] = list(vals) + [None]
    return t


O0, O1 = 6, 105      # 開口部リスト の行
N0, N1 = 10, 409     # 計算書の部位の行
RR0, RR1 = 15, 114   # 結果一覧の住戸の行（上に表紙の中身。1頁目）
REGC = "表紙!$D$9"   # 地域の区分
KENC = "表紙!$D$12"  # 建て方（一戸建て／共同住宅等）
SKP, SKO = 12, 10    # 仕様基準の1住戸の部位の行・開口部の行
SKH = SKP + SKO + 7  # 仕様基準の1住戸の行の数（見出し3＋部位＋開口部の見出し1＋開口部＋熱橋2＋空き1）
SKB0 = 5             # 仕様基準の最初の住戸の行
ROUTES = ("熱貫流率", "断熱材の熱抵抗")


def put(ws, ref, v=None, fill=None, font=F0, box=False, al=None):
    c = ws[ref]
    if v is not None:
        c.value = v
    c.font = font
    if fill is not None:
        c.fill = fill
    if box:
        c.border = BOX
        if al is None or not al.wrap_text:          # 表のセルの字は、必ずセルの幅に収める（折り返さない所は縮小して全体を表示）
            a = al or Alignment(vertical="center")
            al = Alignment(horizontal=a.horizontal, vertical=a.vertical or "center", shrink_to_fit=True)
    if al is not None:
        c.alignment = al
    return c


def _half(ch):
    """半角の幅の字か（ギリシャ文字 Σ・η・ν は日本語の字形で全角の幅になる）"""
    o = ord(ch)
    return o < 0x2000 and not 0x370 <= o < 0x400


# 意味の切れ目：「（」「[」空白の前・「・」「）」「、」「の」「に」のあと・材料の名前の言葉の切れ目（高性能／グラスウール など）
BRK = (r"(?=[（\[ ])|(?<=[・）、のに])|(?<=高性能|押出法|窯業系|構造用|硬質ウ|吹付け)"
       r"|(?=フォーム|グラスウール|ロックウール|ボード|サイディング|ポリスチレン)|(?<![0-9A-Za-z/])(?=[0-9]+K)")


def brk(t, w):
    """長い見出しを、意味の切れ目（「（」「[」の前・「・」「）」「、」のあと）で改行する。w は列の幅"""
    if not isinstance(t, str) or "\n" in t or t.startswith("="):
        return t
    cap = max(2.0, (w - 1) / 2)

    def ln(x):
        return lw(x) / 2
    if ln(t) <= cap:
        return t
    lines = []
    for seg in [x for x in re.split("(?<=／)", t) if x]:     # 「／」で区切った出どころ（寸法：建具表／U・η：仕様書 など）は区切りごとに行を分ける
        lines.append("")
        for p in [p for p in re.split(BRK, seg) if p]:
            if lines[-1] and ln(lines[-1] + p) > cap:
                lines.append(p.lstrip())
            else:
                lines[-1] += p
    return "\n".join(x.rstrip() for x in lines)


# 中身の文を意味の切れ目で改行してよい列（式から引かれない、読むだけの欄）。ほかの列は幅を中身に合わせる
SOFT = {"部位リスト_基礎": "CEFGM", "熱橋リスト": "CDEI", "開口部リスト": "FGIU", "部位リスト_RC造": "BG", "部位リスト_鉄骨造": "BG",
        "部位リスト_木造": "BFJ", "計算書_": ("E", "AH")}


SHRINK = {"部位リスト_RC造": "B", "部位リスト_鉄骨造": "B", "部位リスト_木造": "BF"}   # 材料の欄：長い名前は縮小して全体を表示
SHRINK_MAX = 1.5                                    # 縮小は幅の 1.5 倍まで（それより長い名前は意味の切れ目で改行）


def shrink_cell(ws, c):
    return CL(c.column) in SHRINK.get(ws.title, "") and c.row > 5


def soft_cols(title):
    return SOFT.get("計算書_" if title.startswith("計算書_") else title, ())


def lw(x, sz=1.0):
    """1行の字の幅（列の幅の単位。全角 2・半角 1。印刷で確かめた）"""
    return sum((1.2 if ch.isascii() and ch.isalpha() else 1.0) if _half(ch) else 2.0 for ch in x) * sz


def fit_text(ws, auto_rows=()):
    """枠のあるセルの字を、必ずセルの幅に収める。幅に入る文は「縮小して全体を表示」のまま、
    入らない長い文は折り返して行の高さを足す（縮めすぎて読めなくならないように）。auto_rows：印刷の前に高さを合わせる行（足さない）"""
    import math
    widths = {}
    spans = {}
    for m in ws.merged_cells.ranges:
        spans[(m.min_row, m.min_col)] = (m.max_col, m.max_row)
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if not isinstance(v, str) or v.startswith("=") or not c.border.left.style:
                continue
            mc, mr = spans.get((c.row, c.column), (c.column, c.row))
            w = sum((ws.column_dimensions[CL(k)].width or 8.43) for k in range(c.column, mc + 1))
            sz = (c.font.sz or 9) / 9
            parts = [sum(1.0 if _half(ch) else 1.8 for ch in x) * sz for x in v.split(chr(10))]
            if len(parts) == 1 and parts[0] <= w * 1.05:
                continue
            if len(parts) == 1 and shrink_cell(ws, c) and parts[0] <= w * SHRINK_MAX:
                al = c.alignment
                c.alignment = Alignment(horizontal=al.horizontal, vertical="center", shrink_to_fit=True, wrap_text=False)
                continue
            if CL(c.column) in soft_cols(ws.title) and "\n" not in v and lw(v, sz) > w:
                v = c.value = brk(v, w / sz)                 # 言葉の途中で折れないように、意味の切れ目で改行
            lines = sum(max(1, math.ceil(sum(1.0 if _half(ch) else 2.0 for ch in x) * sz / max(w, 1))) for x in v.split(chr(10)))   # 全角は幅 2（印刷で確かめた）
            al = c.alignment
            c.alignment = Alignment(horizontal=al.horizontal, vertical="center", wrap_text=True)
            if mr == c.row and c.row not in auto_rows:
                h = lines * 14.5 * sz + 3
                if (ws.row_dimensions[c.row].height or 15) < h:
                    ws.row_dimensions[c.row].height = h


def overflow(ws, auto_rows=()):
    """印刷で字がセルからはみ出しそうなセルの一覧（出す前の点検）。折り返さないのに幅より長い字・
    折り返すのに行の高さが足りない字（印刷の前に高さを合わせる行 auto_rows は見ない）。印刷で隠す列の幅は数えない"""
    import math
    ph = {"結果一覧": HIDE_RES, "開口部リスト": HIDE_OPN, "部位別の熱貫流率": HIDE_U, "熱橋リスト": HIDE_T, "部位リスト_基礎": HIDE_F, "仕様基準": HIDE_SK}
    if ws.title == "熱橋一覧":
        return []                                        # 元の様式のまま（見ない・変えない）
    hide = set(HIDE_CALC if ws.title.startswith("計算書_") else ph.get(ws.title, ()))
    spans = {(m.min_row, m.min_col): (m.max_col, m.max_row) for m in ws.merged_cells.ranges}
    bad = []
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if not isinstance(v, str) or v.startswith("=") or not c.border.left.style or ws.column_dimensions[CL(c.column)].hidden or CL(c.column) in hide:
                continue
            mc, mr = spans.get((c.row, c.column), (c.column, c.row))
            w = sum((ws.column_dimensions[CL(k)].width or 8.43) for k in range(c.column, mc + 1) if CL(k) not in hide)
            sz = (c.font.sz or 9) / 9
            parts = [sum(1.0 if _half(ch) else 1.8 for ch in x) * sz for x in v.split(chr(10))]
            if not (c.alignment and c.alignment.wrap_text):
                lim = SHRINK_MAX if (c.alignment and c.alignment.shrink_to_fit and shrink_cell(ws, c)) else 1.12
                if len(parts) > 1 or parts[0] > w * lim:       # 縮小は 8pt まで（9pt の 0.89）。材料の欄は SHRINK_MAX まで
                    bad.append((ws.title, c.coordinate, v))
                continue
            if any(lw(y, sz) > w + 0.5 for x in v.split(chr(10)) for y in x.split(" ")):
                bad.append((ws.title, c.coordinate, v))     # 言葉の途中で折れる（幅を広げるか、意味の切れ目で改行）
                continue
            if c.row in auto_rows:
                continue
            lines = sum(max(1, math.ceil(sum(1.0 if _half(ch) else 2.0 for ch in x) * sz / max(w, 1))) for x in v.split(chr(10)))   # 全角は幅 2（印刷で確かめた）
            h = sum((ws.row_dimensions[r].height or 15) for r in range(c.row, mr + 1))
            if lines * 13.5 * sz > h + 1:
                bad.append((ws.title, c.coordinate, v))
    return bad


def open_cells(ws, r0, r1, c1):
    """表（r0〜r1 行・A〜c1 列）の中で枠の無いセル（〼にすべき空き欄）の一覧"""
    from openpyxl.cell.cell import MergedCell
    out = []
    for row in ws.iter_rows(min_row=r0, max_row=r1, max_col=c1):
        for c in row:
            if isinstance(c, MergedCell):
                continue
            if not (c.border.left.style and c.border.top.style and c.border.right.style and c.border.bottom.style):
                out.append(c.coordinate)
    return out


def fit_headers(wb):
    """見出し（灰色の塗り）の改行に合わせて行の高さを足りるようにする"""
    for ws in wb.worksheets:
        need = {}
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and "\n" in c.value and c.fill.fill_type == "solid":
                    n = c.value.count("\n") + 1
                    need[c.row] = max(need.get(c.row, 0), n * 14.5 + 3)
        for r, h in need.items():
            if (ws.row_dimensions[r].height or 15) < h:
                ws.row_dimensions[r].height = h


def hdr_row(ws, row, names, col0=1, widths=None):
    if widths:
        for i, w in enumerate(widths):
            ws.column_dimensions[CL(col0 + i)].width = w
    for i, n in enumerate(names):
        col = col0 + i
        w, j = ws.column_dimensions[CL(col)].width or 8.43, i + 1
        while n and j < len(names) and names[j] == "":
            w += ws.column_dimensions[CL(col0 + j)].width or 8.43
            j += 1
        put(ws, f"{CL(col)}{row}", brk(n, w), HDR, box=True, al=CEN)


def paper(ws, kind, title_rows=None):
    """kind：A4縦（ふつう）か A3横（住戸ごとの計算書）。横は1頁の幅に合わせ、縦は頁を分ける。"""
    ps = ws.page_setup
    if kind == "A3横":
        ps.paperSize, ps.orientation = 8, "landscape"
    else:
        ps.paperSize, ps.orientation = 9, "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ps.fitToWidth = 1
    ps.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.25
    ws.page_margins.top = ws.page_margins.bottom = 0.4
    ws.oddFooter.center.text = "&P / &N"
    ws.oddFooter.center.font = "游ゴシック,標準"
    if title_rows:
        ws.print_title_rows = title_rows


MAKER = "（作る人へ）"   # この字で始まる注の行は、PDF に出さない（gaihi_keisansho_pdf.ps1 が隠す）
# PDF に出さない入力の列（入れた値は右の「採用」の列に出る）。gaihi_keisansho_pdf.ps1 もこの列を隠す
HIDE_RES = ("B", "M")                  # 結果一覧：計算書のシート名・引き当てできない行
HIDE_CALC = ("G", "K", "U", "AI")      # 計算書：H入力・面積入力・U入力・引当て
HIDE_OPN = ("K",)                      # 開口部リスト：ηd入力
HIDE_U = ("J",)                        # 部位別の熱貫流率：確認（重複・値なし。作る人の確かめ用）
HIDE_T = ("G",)                        # 熱橋リスト：ψ入力
HIDE_F = ("H", "J")                    # 部位リスト_基礎：ψ入力・U入力（値は「採用する値」に出る）
HIDE_SK = ("O", "P", "Q")              # 仕様基準：引くためのキー・構造の区分・行の印


def wrap_notes(ws, last_col, visible=1.0, hide=()):
    """2〜9行目の A 列の注（枠の無い文）を、A から last_col までまとめて折り返し、行の高さを文の長さに合わせる。
    visible：印刷で見える幅の割合（何も入れない列を隠すシートは小さめにする）。hide：印刷で隠す列。"""
    import math
    from openpyxl.utils import column_index_from_string
    lc = column_index_from_string(last_col)
    width = sum((ws.column_dimensions[CL(i)].width or 8.43) for i in range(1, lc + 1) if CL(i) not in hide) * visible
    for r in range(2, 10):
        c = ws.cell(r, 1)
        if not isinstance(c.value, str) or c.border.left.style:
            continue
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=lc)
        c.alignment = Alignment(vertical="top", wrap_text=True)
        lines = max(1, math.ceil(len(c.value) * 2.4 / max(width, 1)))
        ws.row_dimensions[r].height = 18 * lines


def make(units=None, routes=None):
    """ひな形のブックを作って返す。units＝住戸の名前のリスト。返り値 (wb, 形の dict)。
    routes＝{住戸名: "熱貫流率" か "断熱材の熱抵抗"}。ここに書いた住戸は外皮ルートが仕様基準（計算書を作らず、シート「仕様基準」で判定）。
    書かない住戸は性能基準（住戸ごとの計算書で UA・ηAC）。共同住宅で性能と仕様の住戸がまざってもよい。"""
    units = list(units or ["住戸1"])
    routes = dict(routes or {})
    for u, rt in routes.items():
        if u not in units or rt not in ROUTES + ("",):
            raise ValueError(f"仕様基準の住戸 {u} のルート {rt}（住戸は units の中・ルートは {ROUTES} のどちらか）")
    perf = [u for u in units if u not in routes]
    spec_units = [u for u in units if u in routes]
    wb = Workbook()
    wb._named_styles["Normal"].font = Font(name=FN, size=9)
    ws_cov = wb.active
    ws_cov.title = "表紙"
    ws_res = wb.create_sheet("結果一覧")
    ws_u = wb.create_sheet("部位別の熱貫流率")
    ws_t = wb.create_sheet("熱橋リスト")                  # 部位別の熱貫流率のすぐ後に熱橋
    ws_nk = wb.create_sheet("熱橋一覧")
    ws_rc = wb.create_sheet("部位リスト_RC造")
    ws_s = wb.create_sheet("部位リスト_鉄骨造")
    ws_w = wb.create_sheet("部位リスト_木造")
    ws_f = wb.create_sheet("部位リスト_基礎")
    ws_o = wb.create_sheet("開口部リスト")
    ws_sk = wb.create_sheet("仕様基準") if spec_units else None
    calc_names = [f"計算書_{u}"[:31] for u in perf]
    ws_calcs = [wb.create_sheet(n) for n in calc_names]
    ws_how = wb.create_sheet("使い方")
    wk = wb.create_sheet("係数")

    # ======================= 表紙 =======================
    put(ws_cov, "B3", "外皮計算書", font=Font(name=FN, size=24))
    put(ws_cov, "B5", "外皮平均熱貫流率（UA）及び冷房期の平均日射熱取得率（ηAC）の計算", font=Font(name=FN, size=11))
    if not spec_units:
        METHOD = "性能基準"
    elif not perf:
        METHOD = "仕様基準"
    else:
        METHOD = "性能基準・仕様基準（住戸ごと）"
    put(ws_cov, "B21", MAKER + "この表紙は入れる所。PDF では1頁目（結果一覧の頁）の上にまとめて出し、この頁は出さない", font=FS)
    cov_items = [
        (7, "物件名", None), (8, "建築地", None), (9, "地域の区分", None), (10, "構造", None),
        (11, "住戸の数", f'=COUNTIF(結果一覧!$B${RR0}:$B${RR1},"?*")'), (12, "建て方", None),
        (13, "設計者　資格", None), (14, "設計者　登録番号", None), (15, "設計者　氏名", None),
        (16, "計算の方法", METHOD), (17, "作成日", None), (18, "軽微変更", None), (19, "設計者　住所", None),
    ]
    for r, a, f in cov_items:
        put(ws_cov, f"B{r}", a, box=True, al=WRP)
        put(ws_cov, f"C{r}", None, box=True)
        ws_cov.merge_cells(f"B{r}:C{r}")
        ws_cov.merge_cells(f"D{r}:H{r}")
        put(ws_cov, f"D{r}", f, None if f else INP, box=True, al=Alignment(horizontal="left", vertical="center", wrap_text=True))
        for col in "EFGH":
            put(ws_cov, f"{col}{r}", None, None if f else INP, box=True)
    dv_r = DataValidation(type="whole", operator="between", formula1="1", formula2="8", allow_blank=True)
    ws_cov.add_data_validation(dv_r)
    dv_r.add("D9")
    dv_k = DataValidation(type="list", formula1='"一戸建て,共同住宅等"', allow_blank=True)
    ws_cov.add_data_validation(dv_k)
    dv_k.add("D12")
    ws_cov.row_dimensions[18].height = 60
    for col, w in (("A", 3), ("B", 26), ("C", 2), ("D", 14), ("E", 14), ("F", 14), ("G", 14), ("H", 14), ("I", 2)):
        ws_cov.column_dimensions[col].width = w
    paper(ws_cov, "A4縦")
    ws_cov.print_area = "A1:I22"

    # ======================= 係数 =======================
    put(wk, "A1", "係数の表（評価方法2024＝国交省・国総研・建研「住宅の省エネルギー基準と評価方法2024」戸建住宅版。頁は PDF の頁）")
    NU_C = {
        "S": [0.502, 0.507, 0.476, 0.437, 0.472, 0.434, 0.412, 0.480],
        "E": [0.545, 0.503, 0.468, 0.518, 0.500, 0.512, 0.509, 0.515],
        "N": [0.329, 0.341, 0.335, 0.322, 0.373, 0.341, 0.307, 0.325],
        "W": [0.508, 0.529, 0.553, 0.481, 0.518, 0.504, 0.495, 0.505],
        "SE": [0.560, 0.527, 0.487, 0.508, 0.500, 0.498, 0.490, 0.528],
        "NE": [0.430, 0.412, 0.390, 0.426, 0.437, 0.431, 0.415, 0.414],
        "NW": [0.411, 0.428, 0.447, 0.401, 0.442, 0.427, 0.406, 0.411],
        "SW": [0.526, 0.548, 0.550, 0.481, 0.520, 0.491, 0.479, 0.517],
    }
    NU_H = {
        "S": [0.935, 0.856, 0.851, 0.815, 0.983, 0.936, 1.023, 0],
        "E": [0.564, 0.554, 0.540, 0.531, 0.568, 0.579, 0.543, 0],
        "N": [0.260, 0.263, 0.284, 0.256, 0.238, 0.261, 0.227, 0],
        "W": [0.535, 0.544, 0.542, 0.527, 0.538, 0.523, 0.548, 0],
        "SE": [0.823, 0.766, 0.751, 0.724, 0.846, 0.833, 0.843, 0],
        "NE": [0.333, 0.341, 0.348, 0.330, 0.310, 0.325, 0.281, 0],
        "NW": [0.325, 0.341, 0.351, 0.326, 0.297, 0.317, 0.284, 0],
        "SW": [0.790, 0.753, 0.750, 0.723, 0.815, 0.763, 0.848, 0],
    }
    JP = {"S": "南", "E": "東", "N": "北", "W": "西", "SE": "南東", "NE": "北東", "NW": "北西", "SW": "南西"}
    NDIR = 2 + len(NU_C) + 2 + len(NU_C)

    def nu_rows(tab):
        out = [["H(上)"] + [1] * 8, ["H(下)"] + [0] * 8]
        out += [[k] + v for k, v in tab.items()]
        out += [["上面"] + [1] * 8, ["下面"] + [0] * 8]
        out += [[JP[k]] + v for k, v in tab.items()]
        return out

    put(wk, "A3", "① 冷房期の方位係数 νC（表2.3.4.1・PDF98）。天窓・屋根・上面は 1、下面は 0")
    hdr_row(wk, 4, ["", "方位", "1", "2", "3", "4", "5", "6", "7", "8"], widths=[2, 24, 8, 14, 8, 8, 8, 8, 8, 8])
    NUC0 = 5
    for i, r in enumerate(nu_rows(NU_C)):
        for j, v in enumerate(r):
            put(wk, f"{CL(2 + j)}{NUC0 + i}", v)
    NUC1 = NUC0 + NDIR - 1
    put(wk, f"A{NUC1 + 2}", "② 暖房期の方位係数 νH（表2.3.4.2・PDF98）。8地域は表が「―」なので 0（8地域は ηAH を使わない）")
    NUH0 = NUC1 + 4
    hdr_row(wk, NUH0 - 1, ["", "方位", "1", "2", "3", "4", "5", "6", "7", "8"])
    for i, r in enumerate(nu_rows(NU_H)):
        for j, v in enumerate(r):
            put(wk, f"{CL(2 + j)}{NUH0 + i}", v)
    NUH1 = NUH0 + NDIR - 1

    H0 = NUH1 + 4
    put(wk, f"A{H0 - 2}", "③ 温度差係数 H（図2.2.6.1・表2.2.6.1・PDF82）。ここに無い空間・例外（床下の基礎壁など）は 計算書の「H入力」に書く")
    hdr_row(wk, H0 - 1, ["", "隣接空間", "H", "参照元"])
    HT = [("外気", 1.0, "PDF82"), ("外気に通じる空間", 1.0, "PDF82（小屋裏・天井裏等）"), ("小屋裏", 1.0, "PDF82"), ("天井裏", 1.0, "PDF82"),
          ("通気層", 1.0, "外気に通じる空間（評価方法2024 PDF50 の例も Ro 0.11 の通気層）"), ("床下", 0.7, "PDF82（外気に通じる床下）"),
          ("外気に通じる床下", 0.7, "PDF82"), ("外気に通じていない空間", 0.7, "技術情報 3-2（外気に通じていない床裏・小屋裏・天井裏など）"),
          ("住戸と同様の熱的環境の空間", f'=IF({REGC}="",0.15,IF({REGC}<=3,0.05,0.15))', "技術情報 3-2（1〜3地域 0.05・4〜8地域 0.15。地域から自動）")]
    for i, (a, b, c) in enumerate(HT):
        put(wk, f"B{H0 + i}", a)
        put(wk, f"C{H0 + i}", b)
        put(wk, f"D{H0 + i}", c)
    H1 = H0 + 19

    R0 = H1 + 4
    put(wk, f"A{R0 - 2}", "④ 表面熱伝達抵抗（表2.2.3.1・PDF49〜50）")
    hdr_row(wk, R0 - 1, ["", "部位種別|外気側", "部位種別", "外気側の空間", "Rse（外気側）", "Rsi（室内側）"])
    RT = [("屋根", "外気", 0.04, 0.09), ("屋根", "通気層", 0.09, 0.09), ("天井", "小屋裏", 0.09, 0.09), ("天井", "外気", 0.04, 0.09),
          ("外壁", "外気", 0.04, 0.11), ("外壁", "通気層", 0.11, 0.11), ("床", "外気", 0.04, 0.15), ("床", "床下", 0.15, 0.15)]
    for i, (a, b, c, d) in enumerate(RT):
        r = R0 + i
        put(wk, f"B{r}", f'=C{r}&"|"&D{r}')
        put(wk, f"C{r}", a)
        put(wk, f"D{r}", b)
        put(wk, f"E{r}", c)
        put(wk, f"F{r}", d)
    R1 = R0 + 14

    FF0 = R1 + 4
    put(wk, f"A{FF0 - 2}", "⑤ 窓の枠の係数（表2.3.3.1・PDF90）：ηd＝ηg×係数。窓の取得日射熱補正係数は定数 fC 0.93・fH 0.51（表2.3.3.5・PDF95）")
    hdr_row(wk, FF0 - 1, ["", "枠の種類", "係数"])
    FTB = [("木製・樹脂製", 0.72), ("複合・金属製", 0.8), ("枠の影響なし", 1.0)]
    for i, (a, b) in enumerate(FTB):
        put(wk, f"B{FF0 + i}", a)
        put(wk, f"C{FF0 + i}", b)
    FF1 = FF0 + len(FTB) - 1

    K0 = FF1 + 4
    put(wk, f"A{K0 - 2}", "⑥ 基準値（UA：表2.2.1.x・ηAC：表2.3.1.1 PDF85）。「－」は基準なし")
    hdr_row(wk, K0 - 1, ["", "地域", "基準UA", "基準ηAC"])
    KT = [(1, 0.46, "－"), (2, 0.46, "－"), (3, 0.56, "－"), (4, 0.75, "－"), (5, 0.87, 3.0), (6, 0.87, 2.8), (7, 0.87, 2.7), (8, "－", 6.7)]
    for i, (a, b, c) in enumerate(KT):
        put(wk, f"B{K0 + i}", a)
        put(wk, f"C{K0 + i}", b)
        put(wk, f"D{K0 + i}", c)
    K1 = K0 + 7

    NK0 = K1 + 4
    put(wk, f"A{NK0 - 2}", "⑦ 構造熱橋部の線熱貫流率 ψ（シート「熱橋一覧」の値を形状No. で引くための並び）")
    hdr_row(wk, NK0 - 1, ["", "形状No.", "ψ [W/mK]"])
    for i, (code, v) in enumerate(netsukyo_psi().items()):
        put(wk, f"B{NK0 + i}", code)
        put(wk, f"C{NK0 + i}", v)
    NK1 = NK0 + len(netsukyo_psi()) - 1

    SK0 = NK1 + 4
    put(wk, f"A{SK0 - 2}", "⑧ 仕様基準の基準値（告示266号 1(2)イ 熱貫流率 U・ロ（イ）断熱材の熱抵抗 R・ロ（ロ）鉄骨造の充填断熱の壁）。キー＝建て方|U か R|構造の区分|部位|施工法（鉄骨は外装材の熱抵抗の区分 高・中・低）。「－」は基準なし")
    hdr_row(wk, SK0 - 1, ["", "キー", "地域1・2", "3", "4", "5・6・7", "8"])
    _skt = shiyou_table()
    for i, (k, vals) in enumerate(_skt.items()):
        put(wk, f"B{SK0 + i}", k)
        for j, v in enumerate(vals):
            put(wk, f"{CL(3 + j)}{SK0 + i}", "－" if v is None else v)
    SK1 = SK0 + len(_skt) - 1
    SKK, SKV = f"係数!$B${SK0}:$B${SK1}", f"係数!$C${SK0}:$G${SK1}"
    SKL0 = SK1 + 4
    put(wk, f"A{SKL0 - 2}", "⑨ 仕様基準の部位の選び方（リスト）")
    SK_PARTS = ["屋根", "天井", "壁", FG, FS_, KG, KS] + SK
    for i, v in enumerate(SK_PARTS):
        put(wk, f"B{SKL0 + i}", v)
    SKPL = f"=係数!$B${SKL0}:$B${SKL0 + len(SK_PARTS) - 1}"

    NUC = f"係数!$C${NUC0}:$J${NUC1}"
    NUCK = f"係数!$B${NUC0}:$B${NUC1}"
    NUH = f"係数!$C${NUH0}:$J${NUH1}"
    NUHK = f"係数!$B${NUH0}:$B${NUH1}"
    HK, HV = f"係数!$B${H0}:$B${H1}", f"係数!$C${H0}:$C${H1}"
    RK, RSE, RSI = f"係数!$B${R0}:$B${R1}", f"係数!$E${R0}:$E${R1}", f"係数!$F${R0}:$F${R1}"
    FK, FV = f"係数!$B${FF0}:$B${FF1}", f"係数!$C${FF0}:$C${FF1}"
    NKK, NKV = f"係数!$B${NK0}:$B${NK1}", f"係数!$C${NK0}:$C${NK1}"
    KINDS = '"屋根,天井,外壁,床"'
    OUTS = '"外気,通気層,小屋裏,床下"'

    # ======================= 部位リスト（RC造・鉄骨造） =======================
    def list_top(ws, title, note):
        put(ws, "A1", title, font=Font(name=FN, size=12))
        put(ws, "A4", MAKER + "薄い灰色＝入力・白＝式", font=FS)

    def rc_s_sheet(ws, pre, title, note, steel):
        list_top(ws, title, note)
        for i, w in enumerate([6, 26, 9, 9, 10, 9, 22, 22], 1):
            ws.column_dimensions[CL(i)].width = w
        dvk = DataValidation(type="list", formula1=KINDS, allow_blank=True)
        dvo = DataValidation(type="list", formula1=OUTS, allow_blank=True)
        ws.add_data_validation(dvk)
        ws.add_data_validation(dvo)
        pos = []
        for k in range(1, NB + 1):
            b = B0 + (k - 1) * BH
            v = b + 1
            hdr_row(ws, b, ["番号", "仕様名", "部位種別", "外気側の空間", "", "", "断熱の工法（外断熱・内断熱など）", ""])
            put(ws, f"A{v}", f'=IF(B{v}="","","{pre}-{k}")', box=True, al=CEN)
            for col in "BCDG":
                put(ws, f"{col}{v}", None, INP, box=True)
            put(ws, f"E{v}", None, box=True)
            put(ws, f"F{v}", None, box=True)
            put(ws, f"H{v}", None, box=True)
            dvk.add(f"C{v}")
            dvo.add(f"D{v}")
            for rr in (b, v):
                ws.merge_cells(f"D{rr}:F{rr}")
                ws.merge_cells(f"G{rr}:H{rr}")
            hdr_row(ws, b + 2, ["層No", "材料", "λ [W/mK]", "d [mm]", "R（製品の表示値）", "R [m2K/W]", "参照元", "参考図"])
            l0, l1 = b + 3, b + 2 + NL
            for r in range(l0, l1 + 8):
                put(ws, f"H{r}", None, box=True)
            ws.merge_cells(f"H{l0}:H{l1 + 7}")              # 参考図（gaihi_keisansho.py が貼る）。部位の U の行まで1つの欄
            for j in range(NL):
                r = l0 + j
                put(ws, f"A{r}", j + 1, box=True, al=CEN)
                for col in "BCDEG":
                    put(ws, f"{col}{r}", None, INP, box=True)
                put(ws, f"F{r}", f'=IF(E{r}<>"",E{r},IF(AND(C{r}<>"",D{r}<>""),ROUND(D{r}/1000/C{r},3),""))', box=True)
            rse, rsi, sr, ug, ur, ud, ua = (l1 + 1, l1 + 2, l1 + 3, l1 + 4, l1 + 5, l1 + 6, l1 + 7)
            lab = [(rse, "Rse（外気側の表面熱伝達抵抗）"), (rsi, "Rsi（室内側の表面熱伝達抵抗）"),
                   (sr, "ΣR＝Rse＋層の R の合計＋Rsi"),
                   (ug, "Ug（一般部の熱貫流率）＝1÷ΣR" if steel else "U（計算）＝1÷ΣR"),
                   (ur, "Ur（鉄骨による補正熱貫流率。技術情報 表7）" if steel else ""),
                   (ud, ""),
                   (ua, "部位の U＝Ug＋Ur" if steel else "部位の U")]
            for r, t in lab:
                for cc in "BCDE":
                    put(ws, f"{cc}{r}", None, box=True)        # 結合した欄の右の枠も引く
                ws.merge_cells(f"A{r}:E{r}")                   # 層No の列から1つの欄に（左の空き欄を作らない＝四角の表）
                put(ws, f"A{r}", t, box=True)
                put(ws, f"F{r}", None, box=True)
                put(ws, f"G{r}", None, box=True)
            put(ws, f"F{rse}", f'=IF(OR(C{v}="",D{v}=""),"",IFERROR(INDEX({RSE},MATCH(C{v}&"|"&D{v},{RK},0)),""))')
            put(ws, f"F{rsi}", f'=IF(OR(C{v}="",D{v}=""),"",IFERROR(INDEX({RSI},MATCH(C{v}&"|"&D{v},{RK},0)),""))')
            put(ws, f"F{sr}", f'=IF(OR(F{rse}="",F{rsi}="",COUNT(F{l0}:F{l1})=0),"",ROUND(F{rse}+SUM(F{l0}:F{l1})+F{rsi},3))')
            put(ws, f"F{ug}", f'=IF(OR(F{sr}="",F{sr}=0),"",ROUND(1/F{sr},2))')
            if steel:
                put(ws, f"F{ur}", None, INP, box=True)
                put(ws, f"G{ur}", None, INP, box=True)
                put(ws, f"F{ua}", f'=IF(B{v}="","",IF(F{ud}<>"",F{ud},IF(F{ug}="","",ROUND(F{ug}+N(F{ur}),2))))', font=FB)
                ws[f"F{ua}"].number_format = "0.00"
            else:
                put(ws, f"F{ua}", f'=IF(B{v}="","",IF(F{ud}<>"",F{ud},F{ug}))', font=FB)
                ws[f"F{ua}"].number_format = "0.00"
                ws.row_dimensions[ur].hidden = True           # RC造は補正の行を使わない
            ws.row_dimensions[ud].hidden = True               # U（メーカー資料）の行は出さない（その U は部位の U の欄に入れる。前の版の Excel の値は式が読む）
            if k < NB and k % 2 == 0:
                ws.row_breaks.append(Break(id=b + BH - 1))   # 1頁に2部位
            pos.append((v, ua))
        paper(ws, "A4縦", "1:3")
        return pos

    POS_RC = rc_s_sheet(ws_rc, "RC", "部位リスト　RC造", "U は層の熱抵抗から求める（技術情報 第三章第三節 3-3-3〜5頁）。梁・柱・スラブの取り合いなどの構造熱橋は「熱橋リスト」へ", False)
    POS_S = rc_s_sheet(ws_s, "S", "部位リスト　鉄骨造", "U＝一般部の U（Ug）＋鉄骨による補正（Ur。表7）（技術情報 第三章第三節 3-3-8〜10頁）。柱・梁は「熱橋リスト」へ", True)

    # ======================= 部位リスト（木造） =======================
    # 国の WEBプロの木造の入力と同じ考え：一般部（断熱材のところ）と熱橋部（柱・間柱・たる木など）の層を左右に並べ、
    # 下へ Rse・Rsi・ΣR・U・面積比率・部位の U の順に読む（部位の U＝一般部の比率×U＋熱橋部の比率×U）
    list_top(ws_w, "部位リスト　木造", "")
    for i, w in enumerate([4, 18, 7, 6, 8, 18, 7, 6, 8, 13, 16], 1):
        ws_w.column_dimensions[CL(i)].width = w
    dvk = DataValidation(type="list", formula1=KINDS, allow_blank=True)
    dvo = DataValidation(type="list", formula1=OUTS, allow_blank=True)
    for d_ in (dvk, dvo):
        ws_w.add_data_validation(d_)
    POS_W = []
    PARTS = [("一般部", 2), ("熱橋部", 6)]   # 部分の名前と、材料の列（その右が λ・d・R）
    for k in range(1, NB + 1):
        b = B0 + (k - 1) * WBH
        v = b + 1
        hdr_row(ws_w, b, ["番号", "仕様名", "", "部位種別", "", "外気側の空間", "", "計算の方法・断熱の工法", "", "", ""])
        put(ws_w, f"A{v}", f'=IF(B{v}="","","W-{k}")', box=True, al=CEN)
        for col in ("B", "D", "F", "H"):
            put(ws_w, f"{col}{v}", None, INP, box=True)
        for col in "CEGIJK":
            put(ws_w, f"{col}{v}", None, INP, box=True)
        dvk.add(f"D{v}")
        dvo.add(f"F{v}")
        for rr in (b, v):
            for m_ in ("B{0}:C{0}", "D{0}:E{0}", "F{0}:G{0}", "H{0}:K{0}"):
                ws_w.merge_cells(m_.format(rr))
        g, h = b + 2, b + 3
        put(ws_w, f"A{g}", "部分", HDR, box=True, al=CEN)
        for nm, c0 in PARTS:
            ws_w.merge_cells(f"{CL(c0)}{g}:{CL(c0 + 3)}{g}")
            for cc in range(c0, c0 + 4):
                put(ws_w, f"{CL(cc)}{g}", None, HDR, box=True)
            put(ws_w, f"{CL(c0)}{g}", "一般部（断熱材のところ）" if nm == "一般部" else "熱橋部（柱・間柱・たる木など）", HDR, box=True, al=CEN)
        for col, t in (("J", "参照元"), ("K", "参考図（一般部）")):
            put(ws_w, f"{col}{g}", brk(t, ws_w.column_dimensions[col].width), HDR, box=True, al=CEN)
            put(ws_w, f"{col}{h}", None, HDR, box=True)
            ws_w.merge_cells(f"{col}{g}:{col}{h}")
        names = ["層No"]
        for _ in PARTS:
            names += ["材料", "λ [W/mK]", "d [mm]", "R [m2K/W]"]
        hdr_row(ws_w, h, names)
        l0, l1 = b + 4, b + 3 + NL
        for j in range(NL):
            r = l0 + j
            put(ws_w, f"A{r}", j + 1, box=True, al=CEN)
            for nm, c0 in PARTS:
                m_, la, d_, R_ = (CL(c0), CL(c0 + 1), CL(c0 + 2), CL(c0 + 3))
                for col in (m_, la, d_):
                    put(ws_w, f"{col}{r}", None, INP, box=True)
                put(ws_w, f"{R_}{r}", f'=IF(AND({la}{r}<>"",{d_}{r}<>""),ROUND({d_}{r}/1000/{la}{r},3),"")', box=True)
            put(ws_w, f"J{r}", None, INP, box=True)
            put(ws_w, f"K{r}", None, box=True)              # 参考図の欄の枠
        rse, rsi, sr, uu, aa, ud, ua = (l1 + 1, l1 + 2, l1 + 3, l1 + 4, l1 + 5, l1 + 6, l1 + 7)
        labs = {rse: "Rse（外気側の表面熱伝達抵抗）", rsi: "Rsi（室内側の表面熱伝達抵抗）", sr: "ΣR＝Rse＋層の R の合計＋Rsi", uu: "U＝1÷ΣR",
                aa: "面積比率（一般部＋熱橋部＝1）", ud: "", ua: "部位の U＝Σ（面積比率×U）"}
        for r, t in labs.items():
            for cc in range(1, 12):
                put(ws_w, f"{CL(cc)}{r}", None, box=True)
            put(ws_w, f"A{r}", t, box=True)
            ws_w.merge_cells(f"A{r}:D{r}")                  # 層No の列から1つの欄に（左の空き欄を作らない）
            ws_w.merge_cells(f"F{r}:H{r}" if r not in (ud, ua) else f"F{r}:I{r}")
        ws_w.merge_cells(f"K{l0}:K{ua}")                    # 参考図（gaihi_keisansho.py が貼る）。部位の U の行まで1つの欄
        rse_f = f'IFERROR(INDEX({RSE},MATCH(D{v}&"|"&F{v},{RK},0)),"")'
        rsi_f = f'IFERROR(INDEX({RSI},MATCH(D{v}&"|"&F{v},{RK},0)),"")'
        put(ws_w, f"E{rse}", f'=IF(OR(D{v}="",F{v}=""),"",{rse_f})', box=True)
        put(ws_w, f"E{rsi}", f'=IF(OR(D{v}="",F{v}=""),"",{rsi_f})', box=True)
        put(ws_w, f"I{rse}", f'=E{rse}', box=True)
        put(ws_w, f"I{rsi}", f'=E{rsi}', box=True)
        for nm, c0 in PARTS:
            R_ = CL(c0 + 3)
            put(ws_w, f"{R_}{sr}", f'=IF(OR($E${rse}="",$E${rsi}="",COUNT({R_}{l0}:{R_}{l1})=0),"",ROUND($E${rse}+SUM({R_}{l0}:{R_}{l1})+$E${rsi},3))', box=True)
            put(ws_w, f"{R_}{uu}", f'=IF(OR({R_}{sr}="",{R_}{sr}=0),"",1/{R_}{sr})', box=True)
            ws_w[f"{R_}{uu}"].number_format = "0.000"
            put(ws_w, f"{R_}{aa}", None, INP, box=True)
        put(ws_w, f"J{aa}", f'=IF(COUNT(E{aa},I{aa})=0,"",IF(ABS(SUM(E{aa},I{aa})-1)>0.0001,"比率の合計が 1 でない",""))', box=True)
        ws_w.row_dimensions[ud].hidden = True               # U（メーカー資料）の行は出さない（その U は部位の U の欄に入れる。前の版の Excel の値は式が読む）
        put(ws_w, f"E{ua}", f'=IF(B{v}="","",IF(E{ud}<>"",E{ud},IF(OR(COUNT(E{aa},I{aa})<2,E{uu}="",I{uu}=""),"",ROUND(E{aa}*E{uu}+I{aa}*I{uu},2))))',
            box=True, font=FB)
        ws_w[f"E{ua}"].number_format = "0.00"
        if k < NB and k % 2 == 0:
            ws_w.row_breaks.append(Break(id=b + WBH - 1))   # 1頁に2部位
        POS_W.append((v, ua))
    paper(ws_w, "A4縦", "1:3")

    # ======================= 部位リスト（基礎） =======================
    put(ws_f, "A1", "部位リスト　基礎（土間床の外周部・基礎壁）", font=Font(name=FN, size=12))
    put(ws_f, "A3", MAKER + "薄い灰色＝入力・白＝式", font=FS)
    hdr_row(ws_f, 5, ["番号", "仕様名", "種類", "基礎の形", "断熱の位置", "断熱材・厚さ", "評価の方法", "ψ入力 [W/mK]", "RC造の部位番号（U×A）", "U入力 [W/m2K]", "ψ・U", "単位", "参照元", "参考図"],
            widths=[5, 12, 14, 8, 8, 20, 12, 7, 12, 7, 7, 6, 10, 14])
    ws_f.row_dimensions[5].height = 34
    dvfk = DataValidation(type="list", formula1='"土間床の外周部,基礎壁"', allow_blank=True)
    dvfm = DataValidation(type="list", formula1='"外周部の ψ,基礎壁の U×A,付録D の一体評価"', allow_blank=True)
    ws_f.add_data_validation(dvfk)
    ws_f.add_data_validation(dvfm)
    POS_F = []
    for i in range(FB1 - FB0 + 1):
        r = FB0 + i
        put(ws_f, f"A{r}", f'=IF(B{r}="","","F-{i + 1}")', box=True, al=CEN)
        for col in "BCDEFGHIJM":
            put(ws_f, f"{col}{r}", None, INP, box=True, al=WRP)
        put(ws_f, f"N{r}", None, box=True)
        dvfk.add(f"C{r}")
        dvfm.add(f"G{r}")
        POS_F.append(r)
    paper(ws_f, "A4縦", "1:5")

    # ======================= 熱橋リスト =======================
    put(ws_t, "A1", "熱橋リスト（構造熱橋）", font=Font(name=FN, size=12))
    put(ws_t, "A3", MAKER + "薄い灰色＝入力・白＝式。形状No. が空なら仕様名の「熱橋①-1」の ①-1 を形状No. として引く。熱橋一覧に無い ψ（鉄骨造の柱など）は「ψ入力」に書く", font=FS)
    hdr_row(ws_t, 5, ["番号", "仕様名", "場所", "種類（梁・柱・スラブなど）", "断熱の補強", "形状No.", "ψ入力", "ψ [W/mK]", "参照元"],
            widths=[5, 16, 18, 16, 12, 8, 6, 9, 22])
    ws_t.row_dimensions[5].height = 34
    POS_T = []
    for i in range(TB1 - TB0 + 1):
        r = TB0 + i
        put(ws_t, f"A{r}", f'=IF(B{r}="","","T-{i + 1}")', box=True, al=CEN)
        for col in "BCDEFGI":
            put(ws_t, f"{col}{r}", None, INP, box=True, al=WRP)
        code = f'IF(F{r}<>"",F{r},SUBSTITUTE(B{r},"熱橋",""))'
        put(ws_t, f"H{r}", f'=IF(B{r}="","",IF(G{r}<>"",G{r},IFERROR(INDEX({NKV},MATCH({code},{NKK},0)),"")))', box=True, font=FB)
        POS_T.append(r)
    paper(ws_t, "A4縦", "1:5")

    # ======================= 熱橋一覧（構造熱橋部の ψ） =======================
    import netsukyo_genpon as ng                      # 元の様式のまま（字・枠・幅・高さ・結合）
    for col, w in ng.WIDTHS.items():
        ws_nk.column_dimensions[col].width = w
    for r, h in ng.HEIGHTS.items():
        ws_nk.row_dimensions[r].height = h
    for ref, v, fname, fsz, fill, ha, va, wrap, bd, nf in ng.CELLS:
        c = ws_nk[ref]
        c.value = v
        c.font = Font(name=fname, size=fsz)
        if fill:
            c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal=ha, vertical=va, wrap_text=wrap or None)
        sd = [Side(style=x, color="000000") if x else Side() for x in bd]
        c.border = Border(left=sd[0], right=sd[1], top=sd[2], bottom=sd[3])
        c.number_format = nf
    for m in ng.MERGES:
        ws_nk.merge_cells(m)
    import base64
    from openpyxl.drawing.image import Image as _XImg
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
    from openpyxl.drawing.xdr import XDRPositiveSize2D

    class _Png(_XImg):                                  # Pillow なしで PNG をそのまま貼る
        def __init__(self, b, w, h):
            self.ref, self._b, self.format = None, b, "png"
            self.width, self.height = w, h

        def _data(self):
            return self._b
    for col, coff, row, roff, cx, cy, b64 in ng.IMAGES:
        im = _Png(base64.b64decode(b64), round(cx / 9525), round(cy / 9525))
        im.anchor = OneCellAnchor(_from=AnchorMarker(col=col, colOff=coff, row=row, rowOff=roff), ext=XDRPositiveSize2D(cx, cy))
        ws_nk.add_image(im)
    paper(ws_nk, "A4縦")
    ws_nk.print_area = "A1:I27"

    # ======================= 部位別の熱貫流率（集める） =======================
    # 隠し列 P〜X に全部位を決まった順で並べ、数え上げ（X）で詰めて A〜J に出す。
    UH0 = 6
    ent = []
    for v, ua in POS_RC:
        ent.append((f"'部位リスト_RC造'!A{v}", f"'部位リスト_RC造'!B{v}", f"'部位リスト_RC造'!C{v}", '"RC造"', f"'部位リスト_RC造'!G{v}", f"'部位リスト_RC造'!F{ua}", '"W/m2K"', '"部位リスト RC造"'))
    for v, ua in POS_S:
        ent.append((f"'部位リスト_鉄骨造'!A{v}", f"'部位リスト_鉄骨造'!B{v}", f"'部位リスト_鉄骨造'!C{v}", '"鉄骨造"', f"'部位リスト_鉄骨造'!G{v}", f"'部位リスト_鉄骨造'!F{ua}", '"W/m2K"', '"部位リスト 鉄骨造"'))
    for v, ua in POS_W:
        ent.append((f"'部位リスト_木造'!A{v}", f"'部位リスト_木造'!B{v}", f"'部位リスト_木造'!D{v}", '"木造"', f"'部位リスト_木造'!H{v}", f"'部位リスト_木造'!E{ua}", '"W/m2K"', '"部位リスト 木造"'))
    NSTR = len(ent)                      # RC・鉄骨・木（基礎の「RC造の部位番号」はここだけを引く）
    for r in POS_F:
        ent.append((f"'部位リスト_基礎'!A{r}", f"'部位リスト_基礎'!B{r}", f"'部位リスト_基礎'!C{r}", '"基礎"', f"'部位リスト_基礎'!G{r}", f"'部位リスト_基礎'!K{r}", f"'部位リスト_基礎'!L{r}", '"部位リスト 基礎"'))
    for r in POS_T:
        t = f"熱橋リスト!{{}}{r}".format
        code = f'IF({t("F")}<>"",{t("F")},SUBSTITUTE({t("B")},"熱橋",""))'
        # 熱橋リストのシートは印刷しないので、場所・断熱の補強・形状No.・参照元もこの表に出す（別の表にしない）
        kou = (f'=IF(Q@R@="","",IF({t("C")}<>"","場所："&{t("C")}&CHAR(10),"")&IF({t("E")}<>"","補強："&{t("E")}&CHAR(10),"")'
               f'&"形状No."&{code})')                    # 区切りごとに改行（言葉の途中で折らない）
        # 参照元：熱橋一覧から ψ を引いたときは「熱橋一覧・（補強の図面）」。ψ入力のときは書いた参照元だけ
        doko = f'=IF(Q@R@="","",IF({t("G")}="","熱橋一覧"&IF({t("I")}<>"","・"&{t("I")},""),{t("I")}))'
        # 構造：熱橋一覧は鉄筋コンクリート造等の表なので RC造（ψ入力は鉄骨造の柱など）。部位の種類は「熱橋（種類）」
        kozo = f'=IF(Q@R@="","",IF({t("G")}="","RC造","鉄骨造"))'
        shu = f'=IF(Q@R@="","","熱橋"&IF({t("D")}<>"","（"&{t("D")}&"）",""))'
        ent.append((t("A"), t("B"), shu, kozo, kou, t("H"), '"W/mK"', doko))
    UH1 = UH0 + len(ent) - 1
    for i, e in enumerate(ent):
        r = UH0 + i
        for col, f in zip("PQRSTUVW", e):
            if f.startswith("="):
                put(ws_u, f"{col}{r}", f.replace("@R@", str(r)))
            elif f.startswith('"'):
                put(ws_u, f"{col}{r}", f'=IF(Q{r}="","",{f})')
            else:
                put(ws_u, f"{col}{r}", f'=IF({f}="","",{f})')
        put(ws_u, f"X{r}", f'=IF(Q{r}="",0,1)' + (f"+X{r - 1}" if i else ""))
    UP, UQ, UU = f"部位別の熱貫流率!$P${UH0}:$P${UH1}", f"部位別の熱貫流率!$Q${UH0}:$Q${UH1}", f"部位別の熱貫流率!$U${UH0}:$U${UH1}"
    UPS, UUS = f"部位別の熱貫流率!$P${UH0}:$P${UH0 + NSTR - 1}", f"部位別の熱貫流率!$U${UH0}:$U${UH0 + NSTR - 1}"
    for col in "PQRSTUVWX":
        ws_u.column_dimensions[col].hidden = True
    put(ws_u, "A1", "部位別の熱貫流率（部位リストと熱橋の値の一覧）", font=Font(name=FN, size=12))
    put(ws_u, "A3", MAKER + "同じ仕様名が2つあると「重複」と出る（仕様名を変える）", font=FS)
    hdr_row(ws_u, 5, ["No", "部位番号", "仕様名", "部位の種類", "構造", "断熱の工法・評価の方法", "U・ψ", "単位", "どのリスト・参照元", "確認"],
            widths=[4, 8, 19, 14, 7, 24, 7, 7, 18, 7])
    ws_u.row_dimensions[5].height = 30
    for k in range(1, len(ent) + 1):
        r = UH0 + k - 1
        put(ws_u, f"A{r}", f'=IF({k}>MAX($X${UH0}:$X${UH1}),"",{k})', box=True, al=CEN)
        for col, hc in zip("BCDEFGHI", "PQRSTUVW"):
            put(ws_u, f"{col}{r}", f'=IF($A{r}="","",INDEX(${hc}${UH0}:${hc}${UH1},MATCH($A{r},$X${UH0}:$X${UH1},0)))', box=True, al=WRP,
                font=FB if col == "G" else F0)                # U・ψ は計算に使う最終の値
        put(ws_u, f"J{r}", f'=IF($A{r}="","",IF(COUNTIF($Q${UH0}:$Q${UH1},C{r})>1,"重複",IF(G{r}="","値なし","")))', box=True)
    paper(ws_u, "A4縦", "1:5")

    # 基礎の採用値（RC造の部位番号を引くのは RC・鉄骨・木の範囲だけ。循環しない）
    for r in POS_F:
        put(ws_f, f"K{r}", f'=IF(B{r}="","",IF(H{r}<>"",H{r},IF(J{r}<>"",J{r},IF(I{r}<>"",IFERROR(INDEX({UUS},MATCH(I{r},{UPS},0)),""),""))))', box=True, font=FB)
        put(ws_f, f"L{r}", f'=IF(B{r}="","",IF(H{r}<>"","W/mK",IF(OR(J{r}<>"",I{r}<>""),"W/m2K","")))', box=True)

    # ======================= 開口部リスト =======================
    put(ws_o, "A1", "開口部リスト（窓・ドア）", font=Font(name=FN, size=12))
    put(ws_o, "A4", MAKER + "薄い灰色＝入力・白＝式。窓の ηd の値は「ηd入力」に入れる。印刷では、ηd入力と何も入れていない列は出さない", font=FS)
    hdr_row(ws_o, 5, ["記号（建具表）", "種類", "幅 [m]", "高さ [m]", "面積 [m2]", "建具の仕様", "ガラスの仕様", "U [W/m2K]", "枠の種類", "ηg（ガラス）", "ηd入力", "ηd",
                      "付属部材", "y1", "y2", "z", "fC入力", "fH入力", "ηC", "ηH", "参照元"],
            widths=[11, 5, 6, 6, 6, 14, 14, 10, 13, 10, 6, 7, 8, 4, 4, 4, 6, 6, 6, 6, 20])
    ws_o.row_dimensions[5].height = 58
    dv_o = DataValidation(type="list", formula1='"窓,ドア,天窓"', allow_blank=True)
    dv_f = DataValidation(type="list", formula1=f"={FK}", allow_blank=True)
    ws_o.add_data_validation(dv_o)
    ws_o.add_data_validation(dv_f)
    for r in range(O0, O1 + 1):
        for col in "ABCDFGHIJKMNOPQRU":
            put(ws_o, f"{col}{r}", None, INP, box=True)
        dv_o.add(f"B{r}")
        dv_f.add(f"I{r}")
        put(ws_o, f"E{r}", f'=IF(AND(C{r}<>"",D{r}<>""),ROUND(C{r}*D{r},2),"")', box=True)
        put(ws_o, f"L{r}", (f'=IF(A{r}="","",IF(K{r}<>"",K{r},IF(B{r}="ドア",IF(H{r}="","",ROUND(0.034*H{r},3)),'
                            f'IF(J{r}="","",ROUND(J{r}*IFERROR(INDEX({FV},MATCH(I{r},{FK},0)),1),3)))))'), box=True, font=FB)
        ws_o[f"H{r}"].font = FB                           # 開口部の U は計算に使う最終の値
        put(ws_o, f"S{r}", f'=IF(L{r}="","",IF(B{r}="ドア",L{r},ROUND(L{r}*IF(Q{r}="",0.93,Q{r}),3)))', box=True)
        put(ws_o, f"T{r}", f'=IF(L{r}="","",IF(B{r}="ドア",L{r},ROUND(L{r}*IF(R{r}="",0.51,R{r}),3)))', box=True)
        for col in "JKLST":
            ws_o[f"{col}{r}"].number_format = "0.000"     # η は3桁（計算書と同じ見た目）
    paper(ws_o, "A4縦", "1:5")
    OK, OU, OD, OC, OH = (f"開口部リスト!$A${O0}:$A${O1}", f"開口部リスト!$H${O0}:$H${O1}", f"開口部リスト!$L${O0}:$L${O1}",
                          f"開口部リスト!$S${O0}:$S${O1}", f"開口部リスト!$T${O0}:$T${O1}")

    # ======================= 仕様基準（告示266号。外皮ルートが仕様の住戸） =======================
    OF, OT, OM, OG = (f"開口部リスト!$F${O0}:$F${O1}", f"開口部リスト!$B${O0}:$B${O1}", f"開口部リスト!$M${O0}:$M${O1}", f"開口部リスト!$J${O0}:$J${O1}")
    shiyou_rows = {}
    if ws_sk is not None:
        REG = REGC
        KEN = f'IF({KENC}="一戸建て","戸建","共同")'
        RI = f"IF({REG}<=2,1,IF({REG}=3,2,IF({REG}=4,3,IF({REG}<=7,4,5))))"
        put(ws_sk, "A1", "仕様基準（告示266号）による判定　外皮ルートが「仕様」の住戸", font=Font(name=FN, size=12))
        put(ws_sk, "A2", "住戸ごとにルートを1つ選ぶ（熱貫流率＝告示 1(2)イ／断熱材の熱抵抗＝1(2)ロ）。部位ごとに混ぜない（質疑応答集 問8）。"
                         "開口部（1(3)）と RC 造等の構造熱橋部（1(2)ハ）は、どちらのルートでも同じ基準。鉄骨造の充填断熱の壁は、熱抵抗のルートでは 1(2)ロ（ロ）の表で見る。", font=FS)
        put(ws_sk, "A3", MAKER + "薄い灰色＝入力・白＝式。熱抵抗のルートの R は「R入力」か、λ と厚さから 厚さ÷λ（小数第3位以下を切り捨て）。"
                             "両面断熱・充填と外張の併用は、R の合計を「R入力」に書く（告示の備考3・4）。表紙の「建て方」と「地域の区分」で基準値を引く。", font=FS)
        for col, w in zip("ABCDEFGHIJKLMN", [4, 11, 14, 11, 8, 7, 9, 7, 6, 5, 6, 7, 7, 10]):
            ws_sk.column_dimensions[col].width = w
        dv_rt = DataValidation(type="list", formula1='"熱貫流率,断熱材の熱抵抗"', allow_blank=True)
        dv_pt = DataValidation(type="list", formula1=SKPL, allow_blank=True)
        dv_st = DataValidation(type="list", formula1='"鉄筋コンクリート造等,木造軸組構法,木造枠組壁工法,鉄骨造"', allow_blank=True)
        dv_ko = DataValidation(type="list", formula1='"内断熱,外断熱,両面断熱,充填断熱,外張断熱,内張断熱"', allow_blank=True)
        dv_ar = DataValidation(type="list", formula1='"あり,なし"', allow_blank=True)
        dv_kt = DataValidation(type="list", formula1='"北±22.5度"', allow_blank=True)
        dv_nk = DataValidation(type="list", formula1='"内断熱,外断熱"', allow_blank=True)
        for dv in (dv_rt, dv_pt, dv_st, dv_ko, dv_ar, dv_kt, dv_nk):
            ws_sk.add_data_validation(dv)
        for k, unit in enumerate(spec_units):
            b = SKB0 + k * SKH
            shiyou_rows[unit] = b
            RT = f"$H${b}"
            for col, v in (("A", "住戸名"), ("D", "住戸タイプ名"), ("G", "ルート"), ("K", "判定")):
                put(ws_sk, f"{col}{b}", v, HDR, box=True, al=CEN)
            ws_sk.merge_cells(f"A{b}:B{b}")
            put(ws_sk, f"B{b}", None, HDR, box=True)
            put(ws_sk, f"C{b}", unit, INP, box=True, al=WRP)
            ws_sk.merge_cells(f"E{b}:F{b}")
            put(ws_sk, f"E{b}", None, INP, box=True, al=WRP)
            put(ws_sk, f"F{b}", None, INP, box=True)
            ws_sk.merge_cells(f"H{b}:J{b}")
            put(ws_sk, f"H{b}", routes.get(unit) or None, INP, box=True, al=CEN)
            for col in "IJ":
                put(ws_sk, f"{col}{b}", None, INP, box=True)
            dv_rt.add(f"H{b}")
            p0, p1 = b + 3, b + 2 + SKP
            o0, o1 = b + 4 + SKP, b + 3 + SKP + SKO
            h = o1 + 2
            ws_sk.merge_cells(f"L{b}:N{b}")
            put(ws_sk, f"L{b}", (f'=IF({RT}="","ルートを選ぶ",IF(COUNTIF(M{p0}:M{p1},"否")+COUNTIF(M{o0}:M{o1},"否")+COUNTIF(M{h},"否")>0,"不適合",'
                                 f'IF(COUNTIF(C{p0}:C{p1},"?*")=0,"確認",IF(COUNTIF(M{p0}:M{p1},"確認")+COUNTIF(M{p0}:M{p1},"未入力")+COUNTIF(M{o0}:M{o1},"未入力")'
                                 f'+COUNTIF(M{h},"未入力")>0,"確認","適合"))))'), box=True, al=CEN)
            for col in "MN":
                put(ws_sk, f"{col}{b}", None, box=True)
            ws_sk.row_dimensions[b].height = 36
            ws_sk.merge_cells(f"A{b + 1}:N{b + 1}")
            put(ws_sk, f"A{b + 1}", (f'=IF({RT}="熱貫流率","告示266号 1(2)イ：部位の熱貫流率 U（部位別の熱貫流率の値）が基準値以下",'
                                     f'IF({RT}="断熱材の熱抵抗","告示266号 1(2)ロ：断熱材の熱抵抗 R が基準値以上（鉄骨造の充填断熱の壁は（ロ）の表。外装材の熱抵抗で区分）",""))'), font=FS, al=WRP)
            hdr_row(ws_sk, b + 2, ["No", "部位", "仕様名（部位リストの名前）", "構造", "施工法", "外装材の R（鉄骨）", "断熱材", "λ [W/mK]", "厚さ [mm]", "R入力",
                                   "設計値", "基準値", "判定", "参照元"])
            put(ws_sk, f"K{b + 2}", f'=IF({RT}="熱貫流率","U（設計）",IF({RT}="","設計値","R（設計）"))', HDR, box=True, al=CEN)
            put(ws_sk, f"L{b + 2}", f'=IF({RT}="熱貫流率","基準値（以下）",IF({RT}="","基準値","基準値（以上）"))', HDR, box=True, al=CEN)
            ws_sk.row_dimensions[b + 2].height = 58
            for i in range(SKP):
                r = p0 + i
                put(ws_sk, f"A{r}", f'=IF(B{r}="","",{i + 1})', box=True, al=CEN)
                for col in "BCDEFGHIJN":
                    put(ws_sk, f"{col}{r}", None, INP, box=True, al=WRP)
                dv_pt.add(f"B{r}")
                dv_st.add(f"D{r}")
                dv_ko.add(f"E{r}")
                cls = (f'IF(D{r}="鉄筋コンクリート造等","RC",IF({RT}="熱貫流率","他",IF(E{r}="充填断熱",IF(D{r}="木造軸組構法",IF({KEN}="戸建","木軸充填","木造充填"),'
                       f'IF(D{r}="木造枠組壁工法",IF({KEN}="戸建","木枠充填","木造充填"),IF(D{r}="鉄骨造","鉄骨充填",""))),IF(OR(E{r}="外張断熱",E{r}="内張断熱"),"外張内張",""))))')
                put(ws_sk, f"P{r}", f'=IF(B{r}="","",{cls})')
                grade = f'IF(F{r}="","",IF(F{r}>=IF({KEN}="戸建",0.56,0.5),"高",IF(F{r}>=IF({KEN}="戸建",0.15,0.1),"中","低")))'
                put(ws_sk, f"O{r}", f'=IF(B{r}="","",{KEN}&"|"&IF({RT}="熱貫流率","U","R")&"|"&P{r}&"|"&B{r}&"|"&IF(P{r}="RC",E{r},IF(P{r}="鉄骨充填",{grade},"－")))')
                put(ws_sk, f"Q{r}", "部")
                put(ws_sk, f"K{r}", (f'=IF(B{r}="","",IF({RT}="熱貫流率",IFERROR(INDEX({UU},MATCH(C{r},{UQ},0)),""),'
                                     f'IF(J{r}<>"",J{r},IF(AND(ISNUMBER(H{r}),ISNUMBER(I{r})),IF(H{r}>0,ROUNDDOWN(I{r}/1000/H{r},2),""),""))))'), box=True, al=CEN)
                m = f"MATCH(O{r},{SKK},0)"
                put(ws_sk, f"L{r}", (f'=IF(B{r}="","",IF({KENC}="","建て方が空",IF({REG}="","地域が空",IF({RT}="","",IF(ISNA({m}),"表に無い",'
                                     f'IF(INDEX({SKV},{m},{RI})="－","基準なし",INDEX({SKV},{m},{RI})))))))'), box=True, al=CEN)
                put(ws_sk, f"M{r}", (f'=IF(B{r}="","",IF(ISNUMBER(L{r}),IF(K{r}="","未入力",IF({RT}="熱貫流率",IF(K{r}<=L{r},"適","否"),IF(K{r}>=L{r},"適","否"))),'
                                     f'IF(L{r}="基準なし","基準なし","確認")))'), box=True, al=CEN)
            ws_sk.conditional_formatting.add(f"F{p0}:J{p1}", FormulaRule(formula=[f'{RT}="熱貫流率"'], fill=HDR))
            hdr_row(ws_sk, o0 - 1, ["No", "開口部の記号", "建具の仕様", "種類", "U [W/m2K]", "U の基準値（以下）", "付属部材", "ηd", "ηg", "ひさし・軒",
                                    "北±22.5°", "日射の基準", "判定", "参照元"])
            ws_sk.row_dimensions[o0 - 1].height = 58
            for i in range(SKO):
                r = o0 + i

                def look(rng, r=r):
                    return f'IF(B{r}="","",IFERROR(INDEX({rng},MATCH(B{r},{OK},0))&"",""))'

                def lookn(rng, r=r):
                    return f'IF(B{r}="","",IFERROR(IF(INDEX({rng},MATCH(B{r},{OK},0))="","",INDEX({rng},MATCH(B{r},{OK},0))),""))'
                put(ws_sk, f"A{r}", f'=IF(B{r}="","",{i + 1})', box=True, al=CEN)
                for col in "BJKN":
                    put(ws_sk, f"{col}{r}", None, INP, box=True, al=WRP)
                dv_ar.add(f"J{r}")
                dv_kt.add(f"K{r}")
                put(ws_sk, f"C{r}", "=" + look(OF), box=True, al=WRP)
                put(ws_sk, f"D{r}", "=" + look(OT), box=True, al=CEN)
                put(ws_sk, f"E{r}", "=" + lookn(OU), box=True, al=CEN)
                put(ws_sk, f"F{r}", f'=IF(B{r}="","",IF({REG}="","地域が空",IF({REG}<=3,2.3,IF({REG}=4,3.5,IF({REG}<=7,4.7,"基準なし")))))', box=True, al=CEN)
                put(ws_sk, f"G{r}", "=" + look(OM), box=True, al=CEN)
                put(ws_sk, f"H{r}", "=" + lookn(OD), box=True, al=CEN)
                put(ws_sk, f"I{r}", "=" + lookn(OG), box=True, al=CEN)
                for col in "HI":
                    ws_sk[f"{col}{r}"].number_format = "0.000"
                need = f'AND(D{r}<>"ドア",OR(AND({KEN}="戸建",{REG}>=5),AND({KEN}="共同",{REG}=8,K{r}<>"北±22.5度")))'
                ea = f'IF({KEN}="戸建",IF({REG}=8,0.53,0.59),0.52)'
                eg = f'IF({KEN}="戸建",IF({REG}=8,0.66,0.73),0.65)'
                put(ws_sk, f"L{r}", f'=IF(B{r}="","",IF({need},"ηd "&TEXT({ea},"0.00")&" 以下・ηg "&TEXT({eg},"0.00")&" 以下・付属部材・ひさしのどれか","なし"))', box=True, al=WRP)
                put(ws_sk, f"M{r}", (f'=IF(B{r}="","",IF(E{r}="","未入力",IF(AND(ISNUMBER(F{r}),E{r}>F{r}),"否",IF({need},IF(OR(AND(ISNUMBER(H{r}),H{r}<={ea}),'
                                     f'AND(ISNUMBER(I{r}),I{r}<={eg}),AND(G{r}<>"",G{r}<>"なし"),J{r}="あり"),"適","否"),"適"))))'), box=True, al=CEN)
                put(ws_sk, f"Q{r}", "開")
            hdr_row(ws_sk, h - 1, ["", "構造熱橋部（RC 造等）", "有無", "断熱補強の施工法", "補強の範囲 [mm]", "補強の R", "", "", "", "", "", "基準", "判定", "参照元"])
            ws_sk.row_dimensions[h - 1].height = 58
            put(ws_sk, f"A{h}", None, box=True)
            put(ws_sk, f"B{h}", "床・間仕切壁等が断熱層を貫通する部分", box=True, al=WRP)
            for col in "CDEFN":
                put(ws_sk, f"{col}{h}", None, INP, box=True, al=WRP)
            for col in "GHIJK":
                put(ws_sk, f"{col}{h}", None, box=True)
            dv_ar.add(f"C{h}")
            dv_nk.add(f"D{h}")
            rng = f'IF(D{h}="内断熱",IF({REG}<=2,900,IF({REG}<=4,600,450)),IF({REG}<=2,450,IF({REG}<=4,300,200)))'
            put(ws_sk, f"L{h}", (f'=IF(C{h}<>"あり","－",IF({REG}=8,"基準なし",IF(OR(D{h}="内断熱",D{h}="外断熱"),"範囲 "&{rng}&"mm 以上・R 0.6 以上","施工法を選ぶ")))'), box=True, al=WRP)
            put(ws_sk, f"M{h}", (f'=IF(C{h}="","",IF(C{h}="なし","－",IF({REG}=8,"基準なし",IF(OR(E{h}="",F{h}="",AND(D{h}<>"内断熱",D{h}<>"外断熱")),"未入力",'
                                 f'IF(AND(E{h}>={rng},F{h}>=0.6),"適","否")))))'), box=True, al=CEN)
            put(ws_sk, f"Q{h}", "熱")
            ws_sk.row_dimensions[h].height = 30
        for col in HIDE_SK:
            ws_sk.column_dimensions[col].hidden = True
        paper(ws_sk, "A4縦")
        last = SKB0 + len(spec_units) * SKH - 2
        ws_sk.print_area = f"A1:N{last}"
        for k in range(1, len(spec_units)):
            ws_sk.row_breaks.append(Break(id=SKB0 + k * SKH - 1))

    # ======================= 住戸の計算書（A3 横） =======================
    def calc_sheet(wc, unit):
        put(wc, "A1", "外皮平均熱貫流率（UA）及び平均日射熱取得率（ηAC・ηAH）計算書", font=Font(name=FN, size=12))
        # 入力のセル（L3 住戸名・Q3 住戸の位置・V3 床面積）は前の版と同じ所（照らしの道具が写す）
        top = [("A3", "物件名", 2), ("J3", "住戸名", 2), ("N3", "住戸の位置", 3), ("S3", "床面積 [m2]", 3), ("X3", "地域の区分", 3),
               ("A4", "ΣA [m2]", 2), ("F4", "ΣA(L)・\nU・H\n[W/K]", 2), ("J4", "ΣA(L)・\nη(ηC)\n・νC", 2), ("N4", "ΣA(L)・\nη(ηH)・νH", 3), ("S4", "引き当て" + chr(10) + "できない行", 3),
               ("A5", "UA [W/m2K]", 2), ("F5", "基準値", 2), ("J5", "判定", 2),
               ("A6", "ηAC", 2), ("F6", "基準値", 2), ("J6", "判定", 2), ("N6", "ηAH", 3)]
        for ref, t, n in top:
            put(wc, ref, t, HDR, box=True)
            for cc in range(wc[ref].column + 1, wc[ref].column + n):
                put(wc, f"{CL(cc)}{wc[ref].row}", None, HDR, box=True)
            wc.merge_cells(f"{ref}:{CL(wc[ref].column + n - 1)}{wc[ref].row}")
        vals = {
            "C3": ('=IF(表紙!$D$7="","",表紙!$D$7)', 7), "L3": (None, 2), "Q3": (None, 2), "V3": (None, 2), "AA3": (f'=IF({REGC}="","",{REGC})', 2),
            "C4": (f"=SUM(R{N0}:R{N1})", 3), "H4": (f"=SUM(W{N0}:W{N1})", 2), "L4": (f"=SUM(AD{N0}:AD{N1})", 2), "Q4": (f"=SUM(AG{N0}:AG{N1})", 2),
            "V4": (f'=COUNTIF(AI{N0}:AI{N1},"×")', 2),
            "C5": ('=IF(C4=0,"",ROUNDUP(ROUND(H4/C4,10),2))', 3), "H5": ('=IF(結果一覧!$D$9="","",結果一覧!$D$9)', 2),
            "L5": ('=IF(OR(C5="",結果一覧!$D$9=""),"",IF(V4>0,"確認",IF(結果一覧!$D$9="－","基準なし",IF(C5<=結果一覧!$D$9,"適合","不適合"))))', 2),
            "C6": ('=IF(C4=0,"",ROUNDUP(ROUND(L4/C4*100,10),1))', 3), "H6": ('=IF(結果一覧!$D$10="","",結果一覧!$D$10)', 2),
            "L6": ('=IF(OR(C6="",結果一覧!$D$10=""),"",IF(V4>0,"確認",IF(結果一覧!$D$10="－","基準なし",IF(C6<=結果一覧!$D$10,"適合","不適合"))))', 2),
            "Q6": ('=IF(C4=0,"",ROUNDDOWN(ROUND(Q4/C4*100,10),1))', 2),
        }
        for ref, (f, n) in vals.items():
            fill = INP if f is None else None
            put(wc, ref, f, fill, box=True, al=Alignment(horizontal="left", vertical="center"), font=FB if ref in ("C4", "C5", "C6") else F0)   # 最終の ΣA・UA・ηAC は太字
            for cc in range(wc[ref].column + 1, wc[ref].column + n):
                put(wc, f"{CL(cc)}{wc[ref].row}", None, fill, box=True)
            wc.merge_cells(f"{ref}:{CL(wc[ref].column + n - 1)}{wc[ref].row}")
        wc["L3"] = unit
        _cov = set()
        for m_ in wc.merged_cells.ranges:
            for rr_ in range(m_.min_row, m_.max_row + 1):
                for cc_ in range(m_.min_col, m_.max_col + 1):
                    _cov.add((rr_, cc_))
        for rr_ in range(3, 7):                           # 行ごとに、空いた所を1つの欄にまとめて枠を引く
            run = []
            for cc_ in range(1, column_index_from_string("AB") + 2):
                if cc_ <= column_index_from_string("AB") and (rr_, cc_) not in _cov and wc.cell(rr_, cc_).value is None:
                    run.append(cc_)
                    continue
                if run:                                   # 結合はせず、外まわりだけ線を引く（中の縦線は引かない）
                    for c2 in run:
                        wc.cell(rr_, c2).border = Border(left=_thin if c2 == run[0] else Side(), right=_thin if c2 == run[-1] else Side(), top=_thin, bottom=_thin)
                    run = []
        # 上の欄の右の空きに記号の凡例（読む人が記号の意味を引けるように）
        LEG = ("記号の凡例（計算書の列の記号）\n"
               "A：面積 [m2]　L：長さ [m]（熱橋・土間床外周）\n"
               "按分：L に掛ける割合（空けると 1）\n"
               "U：熱貫流率 [W/m2K]　ψ：線熱貫流率 [W/mK]\n"
               "H：温度差係数　日射：受けない部位は「なし」\n"
               "部位η：0.034×U×fa×fsh（開口部はリストの値）\n"
               "fa・fsh：部位η の補正係数（空けると 1）\n"
               "ηC・ηH：冷房期・暖房期の日射熱取得率\n"
               "νC・νH：方位係数（冷房期・暖房期）\n"
               "ΣA(L)・U・H：A（L）×U（ψ）×H の合計")
        for r_ in range(3, 7):
            for cc in range(column_index_from_string("AD"), column_index_from_string("AH") + 1):
                put(wc, f"{CL(cc)}{r_}", None, box=True)
        put(wc, "AD3", LEG, box=True, font=FS, al=Alignment(horizontal="left", vertical="top", wrap_text=True))
        wc.merge_cells("AD3:AH6")
        put(wc, "A8", MAKER + "薄い灰色＝入力　白＝式。窓・ドアの行は「窓・ドアが付く外壁のNo」に、その面積を差し引く外壁の行の No を書く。H・面積・U を表と違う値にするときは「H入力」「面積入力」「U入力」に書く", font=FS)
        heads = ["No", "方位", "部位", "部位説明（仕様名・部位番号・開口部の記号）", "部位名称（場所・図面）", "隣接空間", "H入力", "H", "幅 [m]", "高さ [m]", "面積入力 [m2]", "面積 [m2]",
                 "数", "勾配\nα", "窓・ドア\nが付く\n外壁のNo", "差引前\nの面積", "開口\n面積", "A [m2]", "L [m]", "按分", "U入力（ψ）", "U（ψ）", "A(L)・U・H",
                 "日射", "fa", "fsh", "部位η", "ηC", "νC", "A(L)・\nη(ηC)\n・νC", "ηH", "νH", "A(L)・\nη(ηH)\n・νH", "参照元", "引当て（×＝値なし）"]
        widths = [5, 6, 11, 18, 14, 10, 5, 5, 6, 8, 8, 8, 4, 5, 8, 7, 7, 8, 7, 7, 7, 6, 9, 4, 4, 4, 6, 6, 6, 7, 6, 6, 7, 20, 6]
        hdr_row(wc, 9, heads, widths=widths)
        wc.row_dimensions[9].height = 84
        dv_d = DataValidation(type="list", formula1='"H(上),H(下),N,NE,E,SE,S,SW,W,NW"', allow_blank=True)
        dv_p = DataValidation(type="list", formula1='"屋根,天井,外壁,床(外気),床(その他),基礎等,開口部,熱橋部"', allow_blank=True)
        dv_h = DataValidation(type="list", formula1=f"={HK}", allow_blank=True)
        dv_x = DataValidation(type="list", formula1='"なし"', allow_blank=True)
        for d_ in (dv_d, dv_p, dv_h, dv_x):
            wc.add_data_validation(d_)
        for r in range(N0, N1 + 1):
            for col in ["B", "C", "D", "E", "F", "G", "I", "J", "K", "M", "N", "O", "S", "T", "U", "X", "Y", "Z", "AH"]:
                put(wc, f"{col}{r}", None, INP, box=True, al=WRP if col in ("D", "E", "AH") else None)
            dv_d.add(f"B{r}")
            dv_p.add(f"C{r}")
            dv_h.add(f"F{r}")
            dv_x.add(f"X{r}")
            qb = f'IF(S{r}<>"",S{r}*IF(T{r}="",1,T{r}),IF(R{r}="",0,R{r}))'
            F = {
                "A": f'=IF(AND(B{r}="",C{r}=""),"",ROW()-{N0 - 1})',
                "H": f'=IF(C{r}="","",IF(G{r}<>"",G{r},IFERROR(INDEX({HV},MATCH(F{r},{HK},0)),"")))',
                "L": f'=IF(K{r}<>"",K{r},IF(AND(I{r}<>"",J{r}<>""),ROUND(I{r}*J{r},2),""))',
                "P": f'=IF(L{r}="","",ROUND(L{r}*IF(M{r}="",1,M{r})*SQRT(1+IF(N{r}="",0,N{r})^2),2))',
                "Q": f'=IF(OR(C{r}="",C{r}="開口部",A{r}=""),"",IF(COUNTIF($O${N0}:$O${N1},A{r})=0,"",SUMIFS($P${N0}:$P${N1},$O${N0}:$O${N1},A{r})))',
                "R": f'=IF(P{r}="","",ROUND(P{r}-IF(Q{r}="",0,Q{r}),2))',
                "V": (f'=IF(C{r}="","",IF(U{r}<>"",U{r},IF(C{r}="開口部",IFERROR(INDEX({OU},MATCH(D{r},{OK},0)),""),'
                      f'IFERROR(INDEX({UU},MATCH(D{r},{UQ},0)),IFERROR(INDEX({UU},MATCH(D{r},{UP},0)),"")))))'),
                "W": f'=IF(OR(V{r}="",H{r}=""),"",ROUND({qb}*V{r}*H{r},2))',
                "AA": (f'=IF(OR(C{r}="",V{r}="",X{r}="なし",X{r}="×",B{r}="H(下)",B{r}="下面"),"",IF(C{r}="開口部",IFERROR(INDEX({OD},MATCH(D{r},{OK},0)),""),'
                       f'ROUND(0.034*V{r}*IF(Y{r}="",1,Y{r})*IF(Z{r}="",1,Z{r}),3)))'),
                "AB": f'=IF(AA{r}="","",IF(C{r}="開口部",IFERROR(INDEX({OC},MATCH(D{r},{OK},0)),""),AA{r}))',
                "AC": f'=IF(AA{r}="","",IFERROR(INDEX({NUC},MATCH(B{r},{NUCK},0),{REGC}),""))',
                "AD": f'=IF(OR(AB{r}="",AC{r}=""),"",ROUND({qb}*AB{r}*AC{r},3))',
                "AE": f'=IF(AA{r}="","",IF(C{r}="開口部",IFERROR(INDEX({OH},MATCH(D{r},{OK},0)),""),AA{r}))',
                "AF": f'=IF(AA{r}="","",IFERROR(INDEX({NUH},MATCH(B{r},{NUHK},0),{REGC}),""))',
                "AG": f'=IF(OR(AE{r}="",AF{r}=""),"",ROUND({qb}*AE{r}*AF{r},3))',
                "AI": (f'=IF(AND(N(R{r})<=0,N(S{r})<=0),"",IF(OR(V{r}="",H{r}="",AND(X{r}<>"なし",X{r}<>"×",B{r}<>"H(下)",B{r}<>"下面",'
                       f'OR(AA{r}="",AB{r}="",AC{r}="",AE{r}="",AF{r}=""))),"×",""))'),
            }
            for col, f in F.items():
                put(wc, f"{col}{r}", f, box=True)
            for col in ("I", "J", "L", "P", "Q", "R", "S"):
                # 幅（I）・高さ（J）・長さ（S）は入れた桁まで出す（1.675 を 1.68 に丸めて見せると、面積・開口部リストと合わなく見える）
                wc[f"{col}{r}"].number_format = "0.00#" if col in ("I", "J", "S") else "0.00"
        wc.conditional_formatting.add(f"AI{N0}:AI{N1}", CellIsRule(operator="equal", formula=['"×"'], fill=HDR))
        wc.conditional_formatting.add("V4", CellIsRule(operator="greaterThan", formula=["0"], fill=HDR))
        for r in (3, 4, 5, 6):
            wc.row_dimensions[r].height = 42                     # 右の記号の凡例（10行）が入る高さ
        wc.row_dimensions[4].height = 44                     # 国のプログラムの書き方の記号は長いので3行まで
        wc.freeze_panes = f"E{N0}"
        paper(wc, "A3横", "1:9")

    for u, wc in zip(perf, ws_calcs):
        calc_sheet(wc, u)

    # ======================= 結果一覧（基準値と判定も） =======================
    # 1頁目：表紙の中身（物件名・建築地・地域の区分など）と住戸の一覧を1つの頁に（表紙のシートは入れる所で、印刷しない）
    put(ws_res, "A1", "外皮計算書", font=Font(name=FN, size=18))
    ws_res.row_dimensions[1].height = 30
    put(ws_res, "A2", "外皮平均熱貫流率（UA）及び冷房期の平均日射熱取得率（ηAC）の計算", font=Font(name=FN, size=10))
    ws_res.row_dimensions[2].height = 20

    def cov(ref):
        return f'=IF(表紙!{ref}="","",表紙!{ref})'

    def cell2(r, a, f, l0, l1, v0, v1):
        ws_res.merge_cells(f"{l0}{r}:{l1}{r}")
        ws_res.merge_cells(f"{v0}{r}:{v1}{r}")
        for cc in range(column_index_from_string(l0), column_index_from_string(l1) + 1):
            put(ws_res, f"{CL(cc)}{r}", a if CL(cc) == l0 else None, HDR, box=True, al=WRP)
        for cc in range(column_index_from_string(v0), column_index_from_string(v1) + 1):
            put(ws_res, f"{CL(cc)}{r}", f if CL(cc) == v0 else None, box=True, al=Alignment(horizontal="left", vertical="center", wrap_text=True))
        ws_res.row_dimensions[r].height = 22
    sekkei = '=表紙!$D$13&IF(表紙!$D$14="","","　"&表紙!$D$14)&IF(表紙!$D$15="","","　"&表紙!$D$15)'
    # 物件名のすぐ下に設計者の名前と住所
    full = [(3, "物件名", cov("$D$7")), (4, "設計者", sekkei), (5, "設計者の住所", cov("$D$19")), (6, "建築地", cov("$D$8"))]
    left = [(7, "地域の区分", f'=IF({REGC}="","",{REGC})'), (8, "構造", cov("$D$10")),
            (9, "基準 UA [W/m2K]", f'=IF({REGC}="","",INDEX(係数!$C${K0}:$C${K1},{REGC}))'),
            (10, "基準 ηAC", f'=IF({REGC}="","",INDEX(係数!$D${K0}:$D${K1},{REGC}))'),
            (11, "計算の方法", cov("$D$16")), (12, "作成日", cov("$D$17"))]
    right = [(7, "建て方", cov("$D$12")), (8, "住戸の数", f'=COUNTIF(B{RR0}:B{RR1},"?*")'),
             (9, "UA の最大（住棟）", f'=IF(COUNT(G{RR0}:G{RR1})=0,"",MAX(G{RR0}:G{RR1}))'),
             (10, "ηAC の最大（住棟）", f'=IF(COUNT(H{RR0}:H{RR1})=0,"",MAX(H{RR0}:H{RR1}))'),
             (11, "適合する住戸の数", f'=COUNTIF(N{RR0}:N{RR1},"○")&" ／ "&COUNTIF(B{RR0}:B{RR1},"?*")'),
             (12, "軽微変更", cov("$D$18"))]
    if not perf:                                          # 仕様基準の住戸だけ：UA・ηAC の基準値と最大は使わない（判定は仕様基準の表）
        left = [(r, a, "－" if r in (9, 10) else f) for r, a, f in left]
        right = [(r, a, "－" if r in (9, 10) else f) for r, a, f in right]
    for r, a, f in full:
        cell2(r, a, f, "A", "C", "D", "O")
    for r, a, f in left:
        cell2(r, a, f, "A", "C", "D", "G")
    for r, a, f in right:
        cell2(r, a, f, "H", "J", "K", "O")
    put(ws_res, "A13", MAKER + "「計算書のシート名」に住戸の計算書のシート名を書くと、そのシートの値を拾う（住戸を足すときは計算書のシートを写して名前を変え、ここに1行足す）。上の物件名などは表紙のシートに入れる。", font=FS)
    hdr_row(ws_res, RR0 - 1, ["No", "計算書のシート名", "住戸名", "住戸の位置", "床面積 [m2]", "ΣA [m2]", "UA", "ηAC", "ηAH", "ΣA(L)・U・H [W/K]",
                               "UA の判定", "ηAC の判定", "引き当てできない行", "判定", "計算ルート"],
            widths=[4, 14, 12, 12, 8, 8, 6, 6, 8, 8, 8, 8, 8, 6, 11])
    ws_res.row_dimensions[RR0 - 1].height = 58
    row_units = perf + spec_units
    for i in range(RR1 - RR0 + 1):
        r = RR0 + i
        if i < len(row_units) and row_units[i] in shiyou_rows:
            b = shiyou_rows[row_units[i]]
            put(ws_res, f"A{r}", i + 1, box=True, al=CEN)
            put(ws_res, f"B{r}", "仕様基準", box=True, al=WRP)
            put(ws_res, f"C{r}", f"=仕様基準!C{b}&\"\"", box=True, al=CEN)
            put(ws_res, f"D{r}", "－", box=True, al=CEN)
            put(ws_res, f"E{r}", None, box=True)
            put(ws_res, f"F{r}", None, box=True)
            ws_res.merge_cells(f"G{r}:L{r}")
            put(ws_res, f"G{r}", f'="仕様基準（"&仕様基準!H{b}&"）"', box=True, al=CEN)
            for col in "HIJKLM":
                put(ws_res, f"{col}{r}", None, box=True)
            put(ws_res, f"N{r}", f'=IF(仕様基準!L{b}="適合","○",IF(仕様基準!L{b}="不適合","×","確認"))', box=True, al=CEN)
            put(ws_res, f"O{r}", "仕様基準", box=True, al=CEN)
            continue
        s = f'"\'"&$B{r}&"\'!"'

        def g(ref, s=s):
            return f'IFERROR(INDIRECT({s}&"{ref}"),"")'
        put(ws_res, f"A{r}", f'=IF(B{r}="","",{i + 1})', box=True, al=CEN)
        put(ws_res, f"B{r}", calc_names[i] if i < len(calc_names) else None, INP, box=True, al=WRP)
        cells = {"C": "L3", "D": "Q3", "E": "V3", "F": "C4", "G": "C5", "H": "C6", "I": "Q6", "J": "H4", "K": "L5", "L": "L6", "M": "V4"}
        for col, ref in cells.items():
            put(ws_res, f"{col}{r}", f'=IF($B{r}="","",IF({g(ref)}="","",{g(ref)}))', box=True, al=CEN)
        put(ws_res, f"N{r}", f'=IF(OR($B{r}="",G{r}=""),"",IF(AND(K{r}="適合",OR(L{r}="適合",L{r}="基準なし")),"○",IF(OR(K{r}="不適合",L{r}="不適合"),"×","確認")))', box=True, al=CEN)
        put(ws_res, f"O{r}", f'=IF($B{r}="","","性能基準")', box=True, al=CEN)   # 住戸ごとの計算ルート
    paper(ws_res, "A4縦", f"{RR0 - 1}:{RR0 - 1}")

    for ws_ in wb.worksheets:
        fit_text(ws_)
    fit_headers(wb)

    # ======================= 使い方 =======================
    HOW = [
        "外皮計算書（Excel）ひな形　" + VER,
        "",
        "■ シートの並び（印刷の順。住戸ごとの計算書は A3 横、ほかは A4 縦）",
        "1頁目（表紙の中身と結果一覧・基準値と判定。表紙のシートは入れる所で印刷しない） → 部位別の熱貫流率（熱橋の場所・補強・形状No.・参照元も同じ表） → 熱橋一覧 → 部位リスト（RC造・鉄骨造・木造・基礎） → 開口部リスト → 仕様基準（仕様の住戸があるとき） → 計算書_（住戸名）",
        "・使い方・係数は印刷しない。使わない構造の部位リストも印刷しない（gaihi_keisansho.py の pdf が、使ったシート・使った行だけを出す）",
        "",
        "■ 入れる順番（薄い灰色のセルだけ入れる。白は式）",
        "1. 表紙：物件名・建築地・地域の区分・構造・設計者（計算表紙の様式と同じ。住所も）・作成日（入れる所。印刷では結果一覧の頁の上に出る）",
        "2. 部位リスト：構造に合うシートに、1部位ずつ 仕様名・部位種別・外気側の空間・層（材料・λ・厚さ）。番号（RC-1・S-1・W-1）は自動",
        "   ・RC造：層だけで U。鉄骨造：Ug＋Ur（表7 の値を Ur に）。木造：一般部と熱橋部（柱・間柱・たる木など）の層と面積比率（一般部＋熱橋部＝1）",
        "   ・計算しない U（メーカー資料の値など）は「部位の U」の欄に入れ（式を上書き）、参照元を右に書く",
        "3. 部位リスト_基礎：土間床の外周部の ψ、基礎壁（RC造の部位番号を書くと U を引く／付録D の一体評価は ψ）",
        "4. 熱橋リスト：構造熱橋の ψ。RC 造等は形状No.（①-0〜⑱-2。仕様名を「熱橋①-1」にしてもよい）で熱橋一覧から引く。表に無い ψ は「ψ入力」（長さは計算書の行で）",
        "5. 開口部リスト：記号・種類・U・ηg と枠の種類（または ηd入力）。fC・fH は空なら 0.93・0.51",
        "6. 部位別の熱貫流率：自動で集まる。「重複」「値なし」が出たら部位リストを直す",
        "7. 計算書：住戸名・住戸の位置・床面積。1行に1部位（方位・部位・部位説明＝仕様名か部位番号・隣接空間・幅・高さか面積・数）",
        "   ・開口部は「親No」に差し引く外壁の No を書くと、外壁の A から自動で引く",
        "   ・熱橋・土間床の外周は「L」と「按分」（ψ はリストから。違うときは「U入力」）",
        "   ・日射を受けない部位は「日射」に ×。方位を空にする行（土間床の外周の ψ など）も ×",
        "8. 住戸を足すとき：計算書のシートを写し（シート見出しを右クリック → 移動またはコピー → コピーを作成）、名前を「計算書_住戸名」に変え、結果一覧の「計算書のシート名」に1行足す",
        "9. 結果一覧で全住戸の UA・ηAC・判定を見る。「引き当てできない行」が 0 でなければ判定は「確認」（計算書の右端の × の行を直す）",
        "10. 外皮ルートが「仕様」の住戸（共同住宅で性能の住戸とまざってもよい）：計算書は作らず、シート「仕様基準」の住戸のブロックで判定する",
        "   ・住戸ごとにルートを1つ選ぶ（熱貫流率 U ＝告示 1(2)イ／断熱材の熱抵抗 R ＝1(2)ロ）。部位ごとに混ぜない（質疑応答集 問8）",
        "   ・部位・仕様名・構造・断熱材の施工法（RC 造等は内・外・両面、木造・鉄骨造は充填・外張・内張）。U のルートは部位別の熱貫流率の U を仕様名で引く",
        "   ・R のルートは R入力か λ と厚さ。鉄骨造の充填断熱の壁は、部位を「壁（鉄骨柱・梁部分）」などの4つから選び、外装材の熱抵抗を入れる（1(2)ロ（ロ）の表）",
        "   ・開口部は記号を書くと開口部リストから U・ηd・ηg・付属部材を引く。ひさし・軒（出寸法が高さの0.3倍以上）は「あり」。共同住宅の8地域は北±22.5度の窓を除く",
        "   ・RC 造等は構造熱橋部の断熱補強（1(2)ハ）。表紙の「建て方」と「地域の区分」で基準値を引く",
        "",
        "■ 丸め（評価方法2024 PDF35「計算途中では統一的な丸め方」）",
        "・行ごとに 面積2桁・R3桁・U2桁・η3桁・q2桁・m3桁 で丸めて足す",
        "・UA は小数第3位以下を切り上げ2桁、ηAC は小数第2位以下を切り上げ1桁、ηAH は小数第2位以下を切り下げ1桁（PDF35・PDF87）",
        "・木造の面積比率：各部分の U は丸めずに a を掛けて足し、最後に2桁",
    ]
    for i, t in enumerate(HOW, 1):
        put(ws_how, f"A{i}", t)
    ws_how["A1"].font = Font(name=FN, size=12)
    ws_how.column_dimensions["A"].width = 130

    for ws_, lc, vis, hide in ((ws_res, "N", 1.0, HIDE_RES), (ws_u, "J", 1.0, HIDE_U), (ws_rc, "G", 1.0, ()), (ws_s, "G", 1.0, ()), (ws_w, "N", 1.0, ()),
                               (ws_f, "M", 1.0, HIDE_F), (ws_t, "I", 1.0, HIDE_T), (ws_o, "U", 0.6, HIDE_OPN)):
        wrap_notes(ws_, lc, vis, hide)
    for wc in ws_calcs:
        wrap_notes(wc, "AI", hide=HIDE_CALC)
    if ws_sk is not None:
        wrap_notes(ws_sk, "N", hide=HIDE_SK)
    shape = dict(POS_RC=POS_RC, POS_S=POS_S, POS_W=POS_W, POS_F=POS_F, POS_T=POS_T, calc_names=calc_names, perf=perf, shiyou_rows=shiyou_rows)
    return wb, shape


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    n = int(sys.argv[2]) if len(sys.argv) > 2 else 1
    ns = int(sys.argv[3]) if len(sys.argv) > 3 else 0
    names = [f"住戸{i}" for i in range(1, n + 1)]
    wb, _ = make(names, {u: "" for u in names[n - ns:]} if ns else None)
    wb.save(sys.argv[1])
    print("保存:", sys.argv[1])
