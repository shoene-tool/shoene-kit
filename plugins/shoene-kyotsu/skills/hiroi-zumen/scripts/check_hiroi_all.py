# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""拾い図を出す前の点検を1回でまとめて流す（references/01_拾い図の作り方.md 3.6 の、機械で見られるものを全部）。

使い方：
  python -I check_hiroi_all.py <拾い図.pdf> --base <元図面_グレースケール.pdf> [--base <2つ目>] \
      [--type 戸建|共同住宅|非住宅|複合|仕様基準併用] [--final] [--no-shukei] [--in-gaihi] [--prev <前の版の拾い図.pdf>] [--allow-pages 12,13] [--hito-pages 2-11] [--png <画像のフォルダ>]
  --base   ：下絵にしたグレースケール版（複数可）。注釈を除いた絵がどれかの頁と同じかを見る。
  --type   ：要る頁の種類を見る（下の REQUIRED）。仕様基準併用＝外皮は仕様基準・一次エネは計算。外皮の面積は拾わないので高さの頁は要らない。
             部位の種類（断熱の仕様）・居室・床面積と開放部分の頁は要る。
  --final  ：最後の形（住宅は末尾に集計表、共同住宅はその後ろに温度差係数判定）も見る。
  --no-shukei：集計表を作らない道（拾う値から計算の入力表を直接作る）。--final でも「集計表が末尾に無い」を見ない。
  --in-gaihi：集計表と温度差係数判定を拾い図に付けず、外皮計算書（Excel）のシートに入れる形。--final でも末尾の集計表・
             温度差係数判定の頁を求めない（--no-shukei も含む）。
  --prev   ：前の版。頁の数・大きさが大きく変わっていないか（白紙の頁・フォントの膨らみ）。
  --allow-pages：元図面と合わなくてよい頁（CAD を焼き込んだ頁など）。頁は表紙込みで数える。
  --hito-pages：人が手で作った頁（このツールで描いていない頁。2-11 や 2,3,5 の形・表紙込み）。作者・線の太さ・--kyuseki などの
             頁ごとの点検から外し、元図面との照合もしない。外した NG の数は「人が作った頁で外した」と出し、点検OKの印にも頁を残す。
             頁の数・頁の種類（4）・ファイルの大きさなど、PDF 全体の点検は外さない。
  頁の番号は、納品の PDF の頁（表紙込み）で出す。1枚目が表紙なら外して読み、番号に PAGE_OFFSET を足す。
  NG が1つでもあれば終了コード 1（「できた」と言わずに直す）。注意は数えない（見て判断する）。
  NG が無く、拾い図が案件の【AI出力】05_拾い図 の中にあれば、案件の .data/拾い図点検OK.json に MD5 の印を書く。

見るもの（番号は報告の番号）：
  1. 下絵がグレースケールか　2. 線の太さ（3.3b）・注釈の作者／コメント／ポップアップ・拾い表の頁・題名が四隅にあるか
  3. 事務所の中の連絡事項（check_internal_notes.py。【必須】53）　4. 要る頁の種類（--type）
  5. 注釈を除いた絵が元図面と同じか　6. 大きさ・前の版との比べ
  7. 壁の頁の開口部の寸法（NG。【必須】48・68）　8. 名前・式の（ ）書きの候補（注意。【必須】49・39）
  9. 備考の項目が文で終わっている（注意。【必須】54）　10. テラス・バルコニーなどの頁に備考の「上下」が無い（NG。【必須】55）
  11. 面積の式の箱の形：44 の改行の形（名前／1項ずつ改行・行末に＋／＝合計）か 96 の1行の形（凡例名 計算式＝答え）（NG。【必須】44・96）
  11b. 式の項の寸法が同じ頁の図の中に無い（注意）　11c. 文字の箱の折り返し（注意）・札が元図面の文字を隠す（NG。斜めの札は文字の帯で照らす）
  12. 参照数値の赤枠が元図面の数字の上に無い（NG。hiroi_lib.word_boxes の枠で比べる）
  13〜19. 見た目の決まり（hiroi_lib.checkback_59_70。【必須】59〜70）と、熱橋の長さの二重計上（02 の 2.9）
  20〜25. 見た目の決まり（hiroi_lib.checkback_72_80・annot_layout。【必須】72〜80）：CAD求積の説明の枠・文字の箱の重なり（NG）・
         床の頁の図の中の床の種類の札（NG）・説明の箱が1頁に3つ以上（NG。80）・注釈が多い壁・床の頁の白地の箱（NG。77）・
         床面積の頁の住戸の色分け（注意。79）
  25b. 注釈が頁の外へはみ出す（NG）
  26〜29. 面積の頁の矩形の範囲に同系色の点線の ×（82）・図の中は寸法だけ／算定式は箱（83）・枠付きの算定式の箱は白地（84）・
         高さの線・矢印を白地の箱から離す（85・89）（NG）
  30. 寸法の札の引出線（無い・短すぎ・先が線の上に無い。86）　31. 床の寸法が延床の求積図（壁芯）にあるか（87。--kyuseki <PDF>[::頁]、
         求積図が無い案件は --no-kyuseki "理由"）　32. 引出線どうしが交わらない（90）
  33〜42. 相談役が目で見ていた確認項目（91）：「○頁参照」・方位の円弧・熱橋の丸（注意）・寸法の札 6pt・算定式の箱の通り芯・
         CAD求積の出どころ（注意）・複合のファイル名・表の太線（注意）・算定式の計の赤字・屋根の勾配（注意）
  --追加の点検 <.py>：事務所だけの点検を足す（中に tenken(doc, pdf_path, args) → (NG の一覧, 注意の一覧)）。一般の点検は外せない。
  43. 引出線（subject「引出線」の線・札の縁から出る2点の線）が、自分の札でないテキストボックスの上を通る → NG（hiroi_lib の dim_lead は通らない置き場を選ぶ。92）。
  45〜47. 頁の組み立てと札の書き方（93）：45 外壁の札に方位（「W1北 8950」）・46 床面積と居室・吹抜（仮想床）は別々の頁
         （1室の住戸でも分ける）・47 別紙の題名か題名の下に縮尺。
  48・49. 真北の線と高さの矢印（94）：48 方位確認の頁に真北の線（凡例にも）・49 高さの両矢印は赤。
  50. 凡例の線の色（95）：凡例の見本の線（線が無ければ塗り）が黒・灰色・白とそれに近い色（RGB の最大−最小が 0.2 未満）→ NG。
  51〜53. 位置は図面で・式は箱で（96）：51 注釈に計算ソフトの名前（NG）・52 赤が「＝」の直後の答えでない／式の行に凡例名が無い（注意）・
         53 文字の箱に位置の言葉（通り芯・X1・BX1）や長い文（注意）・枠の1行が 30 字超（注意）・40 字超（NG）。
  54〜56. 98・71：54 凡例を方位で分けた頁の図の中の札に方位の字（NG。このとき 45 は見ない）・
         55 ふちのある文字の箱の背景が白でない（NG）・56 題名に「開口」「建具」「窓」「ドア」「サッシ」がある頁（開口部の頁を作らない。NG）。
  57〜59. 98：57 --type が無いときも、3頁以上で高さ（高さ・階高・天井高）の頁が無い（NG。--type があれば 4 で見る。仕様基準併用は高さの頁が要らない）・
         58 表紙が無い（--final は NG、ほかは注意）・59 凡例に住戸名が3つ以上（住戸と同じ順・平行かを目で見る。注意。97）。
  56 は題名のほか、注釈の「開口部の記号＋幅×高さ」（AW-2 1,165×1,100 など）も NG。
  60. 屋根・勾配の頁の式の寸法（勾配の式の水平距離など）が図の中に無い（注意。96）。
  49 の続き（94 ②④）：高さの頁の札の文字が赤でない・両矢印と札の字の向きが平行でない（NG）。
  61. 図・式に出てくる部位の番号（屋根①・W1 など）が凡例に無い（NG。99）。
  62・63. 算定式の箱の答えが赤でない（NG）・箱に説明の行（・※ で始まる・台形・経緯・「算定式」だけ）がある（注意。96）。最後に NG と注意の件数をまとめて出す。
  49 は、題名に「天井高」があり平面図の「CH=2500」を拾う頁なら、両矢印が無くても止めない（94 ③）。
  65. 高さの頁で床が GL より低い（1SL=GL-300 など）のに、外壁の高さの札に GL（起点）が無い（札に「基礎断熱」があれば NG、床断熱・断熱の位置が無ければ注意。02 の 2.2）。
  66・67. 吹抜のある住戸で立面図との照合（案件の .data/立面照合.yaml か --rimen）が無い・吹抜の上部の外壁が書いていない（NG）、方位ごとの外皮の面積が立面図と 2%（最低 0.5㎡）より違う（NG）。照合が無いだけは注意。
  68. 札に「天井断熱」があるのに、高さの頁のいちばん上の階の外壁の札に天井（天井・CH）までと書いていない（NG。屋根断熱も混ざれば注意。住宅だけ：非住宅は天井断熱材の下端【モデル・26】。02 の 2.2）。
  64. 空欄の札（NG）：中身の無い文字の箱、値の無い「H=」、最後の行が「階高：」で終わる札、「□」「〇〇」「XX」などの仮の字（階高・天井高さなどを書き忘れない）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品がユーザーの場所に入っていても python -I で読めるように
import argparse
import os
import re
import sys

import pymupdf as fitz

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import hiroi_lib as hl  # noqa: E402
import check_internal_notes as cin  # noqa: E402

PAGE_OFFSET = 1   # 「N頁」は納品の PDF の頁（表紙込み）。表紙を外して読むので、外した doc の i 番目（0始まり）は i＋1＋PAGE_OFFSET 頁
                  # 表紙が無いときは skip_cover が 0 にする。環境変数 HIROI_PAGE_OFFSET（整数）があれば、表紙の有無によらずその値を使う
                  # （例：表紙をまだ付けていない PDF も表紙込みで数える事務所は 1）
COVER = 0        # 読むときに外した表紙の枚数（0 か 1）


def _flat(t):
    return re.sub(r"\s+", "", t or "")


def is_cover(page):
    """表紙の頁か：文字が少なく、建築士・登録・第…号（設計者の欄）があるか、題名が「拾い図 表紙」。"""
    t = _flat(page.get_text())
    if any(_flat(a.info.get("content") or "").startswith("拾い図表紙") for a in page.annots()):
        return True
    return len(t) <= 160 and "建築士" in t and "登録" in t and bool(re.search(r"第[0-9*]+号", t))


def skip_cover(doc, set_offset=False):
    """1枚目が表紙なら、読むだけの doc から外す（保存しない）。set_offset=True なら、表紙の有無で PAGE_OFFSET を 1／0 にする。"""
    global PAGE_OFFSET, COVER
    cover = doc.page_count > 1 and is_cover(doc[0])
    if cover:
        doc.delete_page(0)
    if set_offset:
        COVER = 1 if cover else 0
        fixed = os.environ.get("HIROI_PAGE_OFFSET", "").strip()
        PAGE_OFFSET = int(fixed) if fixed.lstrip("-").isdigit() else COVER
    return doc

# 頁の種類：題名（14pt 以上）に入る言葉のどれか
COMMON = [("方位", ("方位",)), ("高さ", ("高さ",)), ("外壁", ("外壁", "壁")), ("居室", ("居室",)),
          ("床面積・開放部分", ("床面積", "開放部分"))]
REQUIRED = {
    "戸建": COMMON,
    "共同住宅": COMMON + [("界壁・界床", ("界壁", "界床"))],
    "非住宅": [("方位", ("方位",)), ("階高", ("階高",)), ("天井高", ("天井高",)), ("面積", ("面積",)), ("外壁", ("外壁", "外皮"))],
}
REQUIRED["複合"] = REQUIRED["共同住宅"] + [k for k in REQUIRED["非住宅"] if k[0] in ("階高", "天井高")]
# 仕様基準：外皮の面積を計算しないので高さ（階高・天井高）の頁は要らない。部位の種類（断熱の仕様）の頁は要る
REQUIRED["仕様基準併用"] = [k for k in COMMON if k[0] in ("居室", "床面積・開放部分")] + [("部位の種類", ("部位", "断熱", "外壁の種類"))]
MAX_MB = 15

GENERIC_SUBJ = {"テキストボックス", "ポリライン", "ポリゴン", "四角形", "矩形", "矢印", "凡例", "引出線", "図面枠", "枠",
                "タイプライター", "寸法線", "線", "楕円", "雲形", "四角形の注釈"}
SRC_OK = re.compile(r"[0-9０-９①-⑳㉑-㉟A-Za-zＡ-Ｚ]|頁|CAD|図|別紙|参照|求積|表|※|計算書|カタログ|仕様")
PAREN = re.compile(r"[（(]([^（()）" + chr(10) + r"]{1,30})[)）]")
NUM_PAREN = re.compile(r"\d(?:\.\d+)?\s*(?:㎡|m2|m²|m)?[（(]([^（()）" + chr(10) + r"]{1,20})[)）]")
OPEN_DIM = re.compile(r"^\s*[A-Z]{1,3}[-‐]?\d{1,3}[A-Za-z]?[\s　:：]*\d+(?:\.\d+)?\s*[×xX＊*]\s*\d")


def paren_and_opening(doc):
    """7・8：壁の頁の開口部の寸法（NG）と、名前・式の（ ）書きの候補（注意）。"""
    open_hits, paren_hits = [], []
    for i, page in enumerate(doc):
        title = " ".join((a.info.get("content") or "") for a in page.annots()
                         if a.type[1] == "FreeText" and hl._ft_size(doc, a) >= 14)
        wall = "壁" in title and "開口" not in title
        for a in page.annots():
            subj = (a.info.get("subject") or "").strip()
            if subj and subj not in GENERIC_SUBJ:
                for m in PAREN.finditer(subj):
                    if not SRC_OK.search(m.group(1)):
                        paren_hits.append("p%d 名前「%s」" % (i + 1, subj))
            if a.type[1] != "FreeText" or hl._ft_size(doc, a) >= 14:
                continue
            c = (a.info.get("content") or "").replace(chr(13), chr(10))
            for m in NUM_PAREN.finditer(c):
                if not SRC_OK.search(m.group(1)):
                    paren_hits.append("p%d 「%s」" % (i + 1, m.group(0)))
            if wall:
                for ln in c.split(chr(10)):
                    if OPEN_DIM.match(ln):
                        open_hits.append("p%d「%s」" % (i + 1, ln.strip()[:24]))
    return list(dict.fromkeys(open_hits)), list(dict.fromkeys(paren_hits))


BIKOU_END = re.compile(r"(。|ない|無い|た|ず|する|です|ます|である|だ|いる|れる|られる|なる"
                       r"|(?<=[ぁ-ゟ一-鿿])[るうくすつむぶぐ]"   # 動詞の終わり（入る・除く・示す）
                       r"|大きい|小さい|多い|少ない|高い|低い|長い|短い|広い|狭い|近い|遠い|厚い|薄い|よい|良い|同じ)\s*$")
BIKOU_MID = re.compile(r"。")  # 「。」はかっこの中でも外でも文の区切り（「（3頁。天井断熱）」）


def bikou_sentences(doc):
    """9：備考の「・」の項目が文で終わっているもの（注意）。"""
    hits = []
    for i, page in enumerate(doc):
        for a in page.annots():
            if a.type[1] != "FreeText" or hl._ft_size(doc, a) >= 14:
                continue
            c = (a.info.get("content") or "").replace(chr(13), chr(10))
            ls_ = c.split(chr(10))
            # 備考は箱の頭でなくてもよい（算定式の箱の下に「備考」の行がある形）
            k0 = next((k for k, ln in enumerate(ls_) if ln.strip() == "備考" or ln.strip().startswith(("備考：", "備考 "))), None)
            if k0 is None:
                continue
            items, cur = [], None
            for ln in ls_[k0 + 1:]:
                t = ln.strip()
                if t.startswith("・"):
                    if cur:
                        items.append(cur)
                    cur = t
                elif t and cur is not None:
                    cur += t
            if cur:
                items.append(cur)
            for it in items:
                it2 = re.sub(r"[（(][^）)]*[）)]" + chr(92) + "s*$", "", it)   # 終わりの（ ）を除いて見る（「…拾わない（床面積のみ）」）
                end_ng = BIKOU_END.search(it) or BIKOU_END.search(it2)
                out_ = re.sub(r"[（(][^）)]*[）)]", "", it)          # かっこの外
                segs = [g for m_ in re.finditer(r"[（(]([^）)]*)[）)]", it) for g in m_.group(1).split("。")]
                in_ng = any(BIKOU_END.search(g) for g in segs)      # かっこの中も文で終わる（「（…。別の行で入れる）」）
                if end_ng or in_ng or "。" in out_:
                    hits.append("p%d「…%s」" % (i + 1, it[-16:]))
                elif BIKOU_MID.search(it):
                    # かっこの中の「。」だけで、終わりは名詞（「（3頁。天井断熱）」）→ 「。」を「・」に変えるだけ
                    hits.append("p%d「…%s」（かっこの中の「。」を「・」に）" % (i + 1, it[-16:]))
    return list(dict.fromkeys(hits))


OPEN_SPACE = re.compile(r"テラス|バルコニー|ポーチ|ピロティ")


def terrace_updown(doc):
    """10：テラス・バルコニー・ポーチ・ピロティを注釈に描いた頁に、備考の「上下」の項目が無いもの（止める。【必須】55）。"""
    hits = []
    for i, page in enumerate(doc):
        named, bikou = [], ""
        if any((a.info.get("content") or "").startswith("拾い図 算定式") for a in page.annots()):
            continue                       # 「算定式」の頁（式をまとめた頁。上下は元の頁の備考に書く）は見ない
        for a in page.annots():
            c = (a.info.get("content") or "").replace(chr(13), chr(10))
            if c.lstrip().startswith("備考"):
                bikou += c
            elif (chr(10) not in c.strip() and len(c.strip()) <= 24 and not c.lstrip().startswith("・")) or \
                    (a.type[1] in ("Polygon", "Square") and OPEN_SPACE.search(a.info.get("subject") or "")):
                # 名前の札（1行・24字以下・「・」で始まらない）か、subject にテラスなどがある図形だけ数える（説明の文は数えない）
                named += OPEN_SPACE.findall(c) or OPEN_SPACE.findall(a.info.get("subject") or "")
        if named and "上下" not in bikou:
            hits.append("p%d（%s）" % (i + 1, "・".join(dict.fromkeys(named))))
    return hits


PROD = re.compile(r"(?<![A-Za-z0-9.,])\d[\d.,]*\)?\s*×\s*\(?\d")   # 数字×数字（AW1×2・F×4 は数えない）


ONE_LINE = re.compile(r"^[^\d(（＋+＝=\s・][^\s]*(?:\s[^\d(（\s][^\s]*)?\s+[\d(（].*[＝=]\s*[\d.,]+\s*㎡?$")


def formula_lines(doc):
    """11：面積の式の箱の形（【必須】44・96）。どちらかの形ならよい（図面の余白・置く位置で選ぶ）：
    44 の改行の形＝1行目に名前、式は1項ずつ改行（行末に＋）、最後の行に ＝合計。
    96 の1行の形＝「凡例名 計算式＝答え」（行の頭が名前で、空白のあとに式、最後が ＝答え）。
    ㎡ のある箱で、どちらの形でもない行（名前の無い1行に掛け算が2つ以上・掛け算と「＝…㎡」が同じ行）→ NG。備考（・で始まる行）は見ない。"""
    hits = []
    for i, page in enumerate(doc):
        for a in page.annots():
            if a.type[1] != "FreeText":
                continue
            c = (a.info.get("content") or "").replace(chr(13), chr(10))
            if "㎡" not in c or "×" not in c:
                continue
            for ln in c.split(chr(10)):
                s = ln.strip()
                if s.startswith("備考"):
                    break                  # 備考から下は説明（式でない）
                if not s or s.startswith("・") or s.startswith("（"):
                    continue
                if ONE_LINE.match(s):
                    continue               # 96 の1行の形「凡例名 計算式＝答え」
                n = len(PROD.findall(s))
                if n >= 2 or (n == 1 and "＝" in s and "㎡" in s.split("＝")[-1]):
                    hits.append("p%d「%s」" % (i + 1, s[:36]))
    return hits


def formula_dims_in_drawing(doc):
    """11b：式の項（3.805×3.040 の形）の寸法が、同じ頁の図の中に書いてあるか（注意。どの寸法で面積を出したか分かるように）。
    図の中の寸法の文字（注釈）か、元図面の寸法の数字（mm）のどちらかがあればよい。"""
    hits = []
    term = re.compile(r"(?<![\d.])(\d+\.\d{3})×(\d+\.\d{3})(?![\d])")
    for i, page in enumerate(doc):
        boxes, labels = [], set()
        for a in page.annots():
            if a.type[1] != "FreeText":
                continue
            c = (a.info.get("content") or "").replace(chr(13), chr(10))
            if "㎡" in c and chr(10) in c:
                boxes.append(c)
            else:
                labels.add(c.strip())
                m_ = re.match(r"(\d+\.\d{3})（", c.strip())
                if m_:
                    labels.add(m_.group(1))   # 「3.040（3.805−0.765）」の括弧の式の札は、頭の数字を札とみる
        if not boxes or any(x.startswith("拾い図 算定式") for x in labels):
            continue                       # 「算定式」の頁（式をまとめた頁。寸法は元の頁の図の中）は見ない
        nums = {w[4].replace(",", "") for w in page.get_text("words")}
        miss = []
        for c in boxes:
            for ln in c.split(chr(10)):
                if ln.strip().startswith("備考"):
                    break
                if ln.strip().startswith(("・", "（")):
                    continue
                for w_, d_ in term.findall(ln):
                    if "%s×%s" % (w_, d_) in labels or (w_ in labels and d_ in labels):
                        continue           # 辺ごとに書いた寸法（幅と奥行を別の札）
                    mm = {str(int(round(float(x) * 1000))) for x in (w_, d_)}
                    if not mm <= nums:
                        miss.append("%s×%s" % (w_, d_))
        if miss:
            hits.append("p%d %s" % (i + 1, "・".join(dict.fromkeys(miss))[:80]))
    return hits


def mark_alignment(doc):
    """12：参照数値の赤枠（mark。四角形の注釈）が、元図面の数字の上にあるか。
    逆向きの文字（縦に見える寸法）は get_text("words") の枠が基線の反対側に出るので、hl.word_boxes の枠と比べる。
    赤枠の中に、どれかの語の枠の 85% 以上が入っていなければ NG。凡例の見本（近くに「参照」の文字）は数えない。"""
    hits = []
    for i, page in enumerate(doc):
        sq = [a for a in page.annots() if a.type[1] == "Square" and a.info.get("subject") == "四角形"
              and a.rect.width < 80 and a.rect.height < 80 and not (a.colors.get("fill") or [])]
        if not sq:
            continue
        wb = hl.word_boxes(page, display=False)
        legend = [a.rect for a in page.annots() if a.type[1] == "FreeText" and "参照" in (a.info.get("content") or "")]
        for a in sq:
            r = a.rect
            if any(abs((r.x0 + r.x1) / 2 - (L.x0 + L.x1) / 2) < 120 and abs((r.y0 + r.y1) / 2 - (L.y0 + L.y1) / 2) < 120 for L in legend):
                continue
            best, near = 0.0, ""
            for b, w in wb:
                x = fitz.Rect(b) & r
                if x.is_empty or b.get_area() <= 0:
                    continue
                f = x.get_area() / b.get_area()
                if f > best:
                    best, near = f, w
            if best < 0.85:
                hits.append("p%d %s（%s）" % (i + 1, "「%s」と %.0f%% だけ重なる" % (near, best * 100) if near else "中に数字が無い",
                                            ",".join("%.0f" % v for v in r)))
    return hits


_WAVE = str.maketrans({"〜": "~", "～": "~", "〰": "~", "－": "-", "−": "-", "‐": "-", "‑": "-", "–": "-", "—": "-", "ー": "ー"})


def _norm_word(t):
    """札の中身と、外観から取れる語を同じ形にそろえる"""
    import unicodedata
    return unicodedata.normalize("NFKC", t).translate(_WAVE).replace(" ", "").replace("　", "")


def _label_quad(doc, page, a):
    """札の外観が斜めに回してあるとき（AP の Matrix が 90° の倍数でない）、文字の帯の4つの角を表示の座標で返す。回していなければ None。
    """
    try:
        n = doc.xref_get_key(a.xref, "AP/N")
        if n[0] != "xref":
            return None
        x = int(n[1].split()[0])
        m = doc.xref_get_key(x, "Matrix")
        bb = doc.xref_get_key(x, "BBox")
        if m[0] != "array" or bb[0] != "array":
            return None
        mv = [float(v) for v in m[1].strip("[]").split()]
        bv = [float(v) for v in bb[1].strip("[]").split()]
    except Exception:
        return None
    if abs(mv[1]) < 1e-3 or abs(mv[2]) < 1e-3:
        return None                                  # 回していない札（b・c が 0）は今までどおり四角で見る（90° などに回した札も帯で見る）
    corners = [(bv[0], bv[1]), (bv[2], bv[1]), (bv[2], bv[3]), (bv[0], bv[3])]
    q = [(mv[0] * cx + mv[2] * cy + mv[4], mv[1] * cx + mv[3] * cy + mv[5]) for cx, cy in corners]
    qx0, qx1 = min(t[0] for t in q), max(t[0] for t in q)
    qy0, qy1 = min(t[1] for t in q), max(t[1] for t in q)
    if qx1 - qx0 <= 0 or qy1 - qy0 <= 0:
        return None
    r = a.rect                                     # PyMuPDF の注釈の四角（回す前の頁・y は下向き）
    # 帯は文字の太さまで細くする
    sx, sy = 1.5, max(0.0, ((bv[3] - bv[1]) - _ap_font_size(doc, x)) / 2.0)
    inner = [(bv[0] + sx, bv[1] + sy), (bv[2] - sx, bv[1] + sy), (bv[2] - sx, bv[3] - sy), (bv[0] + sx, bv[3] - sy)]
    q = [(mv[0] * cx + mv[2] * cy + mv[4], mv[1] * cx + mv[3] * cy + mv[5]) for cx, cy in inner]
    pts = []
    for cx, cy in q:
        px = r.x0 + (cx - qx0) / (qx1 - qx0) * r.width
        py = r.y1 - (cy - qy0) / (qy1 - qy0) * r.height
        pts.append(fitz.Point(px, py) * page.rotation_matrix)
    return pts


def _ap_font_size(doc, x):
    """外観の流れの中の文字の大きさ（Tf）。読めなければ 6"""
    try:
        m = re.search(rb"([0-9.]+) Tf", doc.xref_stream(x) or b"")
        return float(m.group(1)) if m else 6.0
    except Exception:
        return 6.0


def _in_quad(pt, quad):
    """点が凸の四角形の中か（辺の向きの符号がそろう）"""
    sg = 0
    for k in range(4):
        a_, b_ = quad[k], quad[(k + 1) % 4]
        c = (b_.x - a_.x) * (pt.y - a_.y) - (b_.y - a_.y) * (pt.x - a_.x)
        if abs(c) < 1e-9:
            continue
        s_ = 1 if c > 0 else -1
        if sg == 0:
            sg = s_
        elif s_ != sg:
            return False
    return True


def _quad_cover(r, quad, n=6):
    """語の枠 r のうち、回した札の帯に入る割合（n×n の点で数える）"""
    hit = 0
    for i in range(n):
        for j in range(n):
            pt = fitz.Point(r.x0 + (i + 0.5) * r.width / n, r.y0 + (j + 0.5) * r.height / n)
            hit += _in_quad(pt, quad)
    return hit / float(n * n)


def annot_layout(doc):
    """11c：文字の箱の重なり・名前の行の折り返し（注意）・札が元図面の文字を隠す（NG）。
    (a) 箱の行が箱の幅より長い（PDF ビューアで折り返して「）」が次の行に落ちる）
    (b) 文字の箱どうしが重なる（寸法の札が名前の札に隠れる・札が式の箱の中に入る）
    (c) 札（1行の文字の箱）が元図面の文字を隠す。幅は表示の向きで測る。文字の大きさは DA の Tf。"""
    wraps, overlaps, words_hidden = [], [], []
    for i, page in enumerate(doc):
        fts = []
        for a in page.annots():
            if a.type[1] != "FreeText":
                continue
            c = (a.info.get("content") or "").replace(chr(13), chr(10))
            da = doc.xref_get_key(a.xref, "DA")[1] or ""
            m = re.search(r"([\d.]+) Tf", da)
            size = float(m.group(1)) if m else hl.MINSIZE
            R = a.rect * page.rotation_matrix
            R.normalize()
            fts.append((R, c, _label_quad(doc, page, a)))
            if "㎡" not in c or "×" not in c:
                continue                   # (a) は面積の式の箱だけ（備考・説明の箱は折り返してよい）
            for ln in c.split(chr(10)):
                if ln.strip().startswith("備考"):
                    break
                if ln.strip() and not ln.strip().startswith("・") and hl.tw(ln, size) > R.width - 2 * hl.PAD + 0.5:
                    wraps.append("p%d「%s」" % (i + 1, ln.strip()[:30]))
        # (c) 札（1行の文字の箱。式の箱・凡例・備考・題名は除く）が元図面の文字を隠す
        wb = None
        for R, c, quad in fts:
            if chr(10) in c or c.startswith(("凡例", "備考", "拾い図", "算定式は")) or len(c) > 24:
                continue
            if wb is None:
                # 注釈の外観の文字も語として出るので、注釈の中身にある語は除く（元図面の文字だけ）
                own = " ".join(_norm_word(c_) for _, c_, _q in fts)   # 〜と～・全角半角はそろえて比べる
                wb = [(r, w) for r, w in hl.word_boxes(page) if w.strip() and _norm_word(w) not in own]
            for r, w in wb:
                if quad is not None:          # 斜めに回した札は、文字の帯で見る（軸にそろえた四角だと両わきの文字まで当たる）
                    if r.get_area() > 0 and _quad_cover(r, quad) > 0.3:
                        words_hidden.append("p%d「%s」が「%s」を" % (i + 1, c[:14], w[:10]))
                        break
                    continue
                x = r & R
                if not x.is_empty and r.get_area() > 0 and x.get_area() > 0.3 * r.get_area():
                    words_hidden.append("p%d「%s」が「%s」を" % (i + 1, c[:14], w[:10]))
                    break
        fts = [(R, c) for R, c, _q in fts]
        for j in range(len(fts)):
            for k in range(j + 1, len(fts)):
                x = fts[j][0] & fts[k][0]
                if x.is_empty:
                    continue
                a_, b_ = sorted((fts[j], fts[k]), key=lambda t: -t[0].get_area())
                if a_[1].startswith("凡例") or b_[1].startswith("凡例"):
                    continue                   # 凡例の箱と中の行（並べて置く形）は数えない
                if x.width > 1.5 and x.height > 1.5:   # 枠の線が触れる程度より多く重なる（【必須】73：重ねない）
                    overlaps.append("p%d「%s」と「%s」" % (i + 1, a_[1].split(chr(10))[0][:16], b_[1].split(chr(10))[0][:16]))
    return wraps, overlaps, words_hidden


def off_page(doc):
    """25b：注釈が頁の外へはみ出す（別紙に多く載せると、下の段が頁の外へ出ることがある）。
    表示の向き（/Rotate を戻した向き）で、注釈の四角が頁の四角から 1pt より多く出ていたら NG。"""
    out = []
    for i, page in enumerate(doc):
        P = page.rect
        for a in page.annots() or []:
            if a.type[1] in ("Link", "Widget", "Popup"):
                continue
            R = a.rect * page.rotation_matrix
            R.normalize()
            if R.x0 < P.x0 - 1 or R.y0 < P.y0 - 1 or R.x1 > P.x1 + 1 or R.y1 > P.y1 + 1:
                c = (a.info.get("content") or a.type[1]).replace(chr(13), chr(10)).split(chr(10))[0]
                out.append("p%d「%s」" % (i + 1, c[:16]))
    return out


def _seg_hits_rect(p, q, R):
    """線分 p-q が四角 R に入るか（端と途中の点で見る。細かい線の触れは数えない）"""
    for k in range(21):
        x = p.x + (q.x - p.x) * k / 20.0
        y = p.y + (q.y - p.y) * k / 20.0
        if R.x0 + 0.5 < x < R.x1 - 0.5 and R.y0 + 0.5 < y < R.y1 - 0.5:
            return True
    return False


def _title_of(doc, page):
    return " ".join((a.info.get("content") or "").replace(chr(13), " ").replace(chr(10), " ")
                    for a in page.annots() if a.type[1] == "FreeText" and hl._ft_size(doc, a) >= 14)


CAD_AREA_LABEL = re.compile(r"^[^×＝＋=+*]{0,20}?[0-9]+\.[0-9]{2,3}\s*㎡(?:[（(][^）)]*[）)])?$")   # CAD求積の範囲の面積の札
HOUI8 = re.compile(r"北東|北西|南東|南西|北|南|東|西")
WALL_LEN_LABEL = re.compile(r"^W[0-9]+([^0-9\s]*)\s*[0-9]+(?:\.[0-9]+)?$")


def page_layout_checks(doc, warn=None):
    """45〜47：頁の組み立てと札の書き方（01 の【必須】93）。
    45 外壁の頁の壁の札（「W1北 8950」の形：W＋番号＋長さ）に方位の字が無い（開口部の名前だけの札「W1」は長さが無いので見ない）
    46 1つの頁の題名に「床面積」と「居室」、または「床面積」と「吹抜・仮想床」が両方ある（別々の頁にする）。
       1室だけの住戸で範囲が同じでも分ける
    47 題名に「別紙」がある頁に、縮尺（「縮尺」か「1/数字」）の字が無い（判定表などの表の頁は見ない）"""
    out = []
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        # 外壁の頁だけ（界壁・共用部の壁の頁は日射を見ないので方位は要らない。壁別紙・展開図・立面の寸法は平面の頁の札で方位が決まる）
        if "外壁" in title and not re.search(r"開口|熱橋|別紙|展開図|立面", title) and not legend_houi(page):
            miss = []
            lens, lens_dir = [], 0
            for a in page.annots():
                if a.type[1] != "FreeText":
                    continue
                c = (a.info.get("content") or "").strip()
                if chr(10) in c or chr(13) in c:
                    continue
                m = WALL_LEN_LABEL.match(c)
                if m and not HOUI8.search(m.group(1) or ""):
                    miss.append(c)
                if re.search(r"[0-9]+\.[0-9]{3}", c) and len(c) <= 30 and not c.startswith(("凡例", "備考", "算定式")):
                    lens.append(c)               # 長さの札（「外壁① 4.785」「5.460(H=2,500)」「W1北 8.950」など）
                    lens_dir += bool(HOUI8.search(c))
            if lens and lens_dir == 0 and not HOUI8.search(re.sub(r"(北東|北西|南東|南西|北|南|東|西)(?=棟|側|館)", "", title)) and not miss:
                out.append("p%d 45 外壁の頁の長さの札に方位が1つも無い（「W1北 8.950」のように札ごとに方位を書く。【必須】93）：%s%s" % (i + 1, "、".join(lens[:4]), " ほか" if len(lens) > 4 else ""))
            if miss:
                out.append("p%d 45 外壁の札に方位が無い（「W1北 8950」の形にする。【必須】93）：%s%s" % (i + 1, "、".join(miss[:6]), " ほか" if len(miss) > 6 else ""))
        if "床面積" in title and ("吹抜" in title or "仮想床" in title or "居室" in title):
            out.append("p%d 46 床面積と居室・吹抜（仮想床）が同じ頁（別々の頁にする。1室の住戸でも分ける。【必須】93）：%s" % (i + 1, title[:30]))
        if "別紙" in title and not re.search(r"判定|表", title):
            txt = title + " " + " ".join((a.info.get("content") or "") for a in page.annots() if a.type[1] == "FreeText")
            if not re.search(r"縮尺|1\s*/\s*[0-9]+", txt):
                out.append("p%d 47 別紙の題名の下に縮尺が無い（「縮尺 1/100（A3）」。【必須】93）：%s" % (i + 1, title[:30]))
    return out


def north_height_checks(doc, warn=None):
    """48・49（01 の【必須】94）。
    48 方位確認の頁（題名に「方位」）に「真北」の字が無い → NG。凡例があるのに「真北」の字が1つだけ（凡例に真北の線の見本が無いかも）→ 注意
    49 高さの頁（題名に「高さ」「階高」「天井高」）の両矢印（両端が矢じりの線）が赤でない・1本も無い → NG"""
    out = []
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        fts = [(a.info.get("content") or "") for a in page.annots() if a.type[1] == "FreeText"]
        if "方位" in title:
            n_n = sum("真北" in c for c in fts)
            if n_n == 0:
                out.append("p%d 48 方位確認の頁に真北の線（「真北」の字）が無い（角度を測った図と凡例に真北を示す線を描く。【必須】94）" % (i + 1))
            elif n_n == 1 and any(c.strip().startswith("凡例") for c in fts) and warn is not None:
                warn.append("p%d 48 凡例に真北の線の見本が無いかもしれない（「真北」の字が1つだけ。凡例にも真北を示す線を描く。【必須】94）" % (i + 1))
        if re.search(r"高さ|階高|天井高", title) and "外壁" not in title:
            bad = 0
            n_arrow = 0
            for a in page.annots():
                if a.type[1] != "Line":
                    continue
                le = a.line_ends or (0, 0)
                if not (le[0] and le[1]):
                    continue                     # 両端が矢じりの線（高さの両矢印）だけ
                n_arrow += 1
                col = list((a.colors or {}).get("stroke") or [])
                if not (len(col) >= 3 and col[0] > 0.8 and col[1] < 0.3 and col[2] < 0.3):
                    bad += 1
            ch_page = "天井高" in title and re.search(r"C\.?H\s*[=＝]?\s*[0-9]{3,4}", page.get_text() + " ".join((a.info.get("content") or "") for a in page.annots()))
            if n_arrow == 0 and not ch_page:     # 平面図・平面詳細図の「CH=2500」を赤枠で拾う天井高の頁は、両矢印が無くてよい（94 ③）
                out.append("p%d 49 高さの頁に高さを拾った両矢印が1本も無い（高さの拾いが無い。断面図・矩計図に両矢印と値を描く。図面に高さが無ければ不足資料にする。【必須】94）" % (i + 1))
            if bad:
                out.append("p%d 49 高さの矢印が赤でない（%d 本。高さを拾った両矢印は赤にする。【必須】94）" % (i + 1, bad))
    return out


def _da_color(doc, a):
    """文字の色（DA の「r g b rg」）。読めなければ None"""
    try:
        da = doc.xref_get_key(a.xref, "DA")[1] or ""
    except Exception:
        return None
    m = re.search(r"([0-9.]+)\s+([0-9.]+)\s+([0-9.]+)\s+rg", da)
    return tuple(float(x) for x in m.groups()) if m else None


def _is_red(col):
    return bool(col) and len(col) >= 3 and col[0] > 0.8 and col[1] < 0.3 and col[2] < 0.3


def _shown_dir(page, p0, p1, k=2.0):
    """画面に見える向き（頁の回転を入れて）：'横'・'縦'・None（斜め）"""
    m = page.rotation_matrix
    q0, q1 = fitz.Point(p0) * m, fitz.Point(p1) * m
    dx, dy = abs(q1.x - q0.x), abs(q1.y - q0.y)
    if dx > dy * k:
        return "横"
    if dy > dx * k:
        return "縦"
    return None


def _text_dir(page, a):
    """1行の札の字の向き（画面で）：箱の形で見る（横長＝横書き・縦長＝縦書き）"""
    r = a.rect * page.rotation_matrix
    w, h = abs(r.width), abs(r.height)
    if "\n" in (a.info.get("content") or "").strip().replace("\r", "\n"):
        return None
    if w > h * 1.5:
        return "横"
    if h > w * 1.5:
        return "縦"
    return None


def _is_title_box(doc, a, title):
    t = (a.info.get("content") or "").strip()
    try:
        da = doc.xref_get_key(a.xref, "DA")[1] or ""
    except Exception:
        da = ""
    m = re.search(r"([0-9.]+)\s+Tf", da)
    return (title and t == title.strip()) or (m and float(m.group(1)) >= 14) or "題名" in (a.info.get("subject") or "")


BELOW_GL = re.compile(r"(?:SL|FL|ＳＬ|ＦＬ|土間床上端|スラブ上端|床)\s*[=＝:：]?\s*(?:GL|ＧＬ)\s*[-−－▲ー]\s*[0-9０-９]"
                      r"|(?:GL|ＧＬ)\s*[=＝]\s*[0-9０-９]?\s*(?:SL|FL|ＳＬ|ＦＬ)\s*[+＋]\s*[0-9０-９]")


def ceiling_top_checks(doc):
    """68（02 の 2.2）。札のどこかに「天井断熱」があるのに、高さの頁のいちばん上の階の外壁の高さの札に天井（天井・CH）までと書いていない → NG
    （屋根断熱・桁上断熱も混ざる住戸は注意）。いちばん上の外壁の上端は、天井断熱なら天井仕上面（天井高）まで。"""
    ng, warn = [], []
    allt = "\n".join((a.info.get("content") or "") for pg in doc for a in pg.annots() if a.type[1] == "FreeText")
    if "天井断熱" not in allt:
        return ng, warn
    mixed = re.search(r"屋根断熱|桁上断熱", allt)
    walls = []
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        if not (re.search(r"高さ|階高", title) and "外壁" not in title):
            continue
        for a in page.annots():
            t = (a.info.get("content") or "").strip()
            m = re.search(r"([0-9０-９])\s*[FＦ階]\s*外壁", t) if a.type[1] == "FreeText" else None
            if m:
                walls.append((int(m.group(1).translate(str.maketrans("０１２３４５６７８９", "0123456789"))), i, t))
    if not walls:
        return ng, warn
    top = max(w[0] for w in walls)
    bad = [(i, t) for f, i, t in walls if f == top and not re.search(r"天井|C\.?H", t)]
    for i, t in bad:
        msg = ("p%d 68 天井断熱なのに、いちばん上の階の外壁の高さの札に天井までと書いていない（「%s」。天井断熱は天井仕上面（天井高）まで。"
               "スラブ・軒桁の上で取らない。札に「（2SL〜天井）」のように上端を書く。02 の 2.2）" % (i + 1, t.replace("\n", " ")[:24]))
        (warn if mixed else ng).append(msg + ("（屋根断熱も混ざる住戸：断熱の位置ごとに確かめる）" if mixed else ""))
    return ng, warn


def gl_origin_checks(doc):
    """65（02 の 2.2）。高さの頁に、床が GL より低いと読める字（「1SL=GL-300」「GL=1FL+200」など）があり、
    外壁の高さの札（「外壁」を含む札）のどれにも GL（起点）もドライエリアも書いていないとき：
    札のどこかに「基礎断熱」がある → NG（基礎断熱で土間床上端が GL より低いときは GL から）。
    「床断熱」だけ・断熱の位置が札に無い → 注意（床断熱も IBEC の回答で GL から。床の断熱を壁へ続ける納まりは未確定）。(NG, 注意) を返す。"""
    out, warn = [], []
    allt = "\n".join((a.info.get("content") or "") for pg in doc for a in pg.annots() if a.type[1] == "FreeText")
    kiso = "基礎断熱" in allt
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        if not (re.search(r"高さ|階高", title) and "外壁" not in title):
            continue
        fts = [(a.info.get("content") or "") for a in page.annots() if a.type[1] == "FreeText"]
        m = BELOW_GL.search(page.get_text() + "\n" + "\n".join(fts))
        if not m:
            continue
        walls = [t for t in fts if "外壁" in t]
        if walls and not any(re.search(r"GL|ＧＬ|地盤面|ドライエリア", t) for t in walls):
            msg = ("p%d 65 床が GL より低い（「%s」）のに、外壁の高さの札に GL からと書いていない（基礎断熱で土間床上端が GL より低いときは GL から取り、"
                   "札に「（GL〜2FL）」のように起点を書く。ドライエリアに面す所だけは床から。床断熱も IBEC の回答で GL から。02 の 2.2）" % (i + 1, m.group().strip()))
            (out if kiso else warn).append(msg + ("" if kiso else "（基礎断熱と読めないので注意：床断熱も GL から。床の断熱を壁へ続ける納まりは未確定なので確かめる）"))
    return out, warn


FUKINUKE = re.compile(r"吹抜|吹き抜")


def has_fukinuke(doc):
    return any(FUKINUKE.search(a.info.get("content") or "") for pg in doc for a in pg.annots() if a.type[1] == "FreeText")


def case_rimen(pdf):
    """拾い図が案件の【AI出力】05 の中なら、案件の .data/立面照合.yaml（あれば）。"""
    folder = os.path.dirname(os.path.abspath(pdf))
    if not os.path.basename(folder).startswith("【AI出力】05"):
        return ""
    p = os.path.join(os.path.dirname(folder), ".data", "立面照合.yaml")
    return p if os.path.exists(p) else ""


def rimen_checks(doc, path, no_rimen=""):
    """66・67（02 の 2.3）。外壁の頁がある拾い図で：
    66 吹抜のある住戸（札に「吹抜」）なのに立面図との照合が無い・照合に吹抜の上部の外壁が書いていない → NG
    67 方位ごとの 立面（立面図で寸法から出した外皮の見付け面積＝外壁＋窓・ドア。パラペット・天井断熱の小屋裏の妻壁・基礎断熱でない基礎・車庫など熱的境界の外は除く）と 拾い（拾った外壁＋窓・ドアの合計）の差が 2%（最低 0.5㎡）を超える → NG。
       照合が無いだけ（吹抜なし）→ 注意。--no-rimen "理由" で外す。
    .data/立面照合.yaml の書き方：
      方位:
        北: {立面: 52.30, 拾い: 51.80}
        東: {立面: 30.10, 拾い: 30.10}
      吹抜:
        - {場所: リビング吹抜, 上部の外壁: "p6 W9北 3,640（吹抜上部 H=2,950）"}"""
    ng, warn = [], []
    if not any("外壁" in _title_of(doc, pg) for pg in doc):
        return ng, warn
    fk = has_fukinuke(doc)
    if fk and not any(FUKINUKE.search(a.info.get("content") or "") for pg in doc if "外壁" in _title_of(doc, pg)
                      for a in pg.annots() if a.type[1] == "FreeText"):
        ng.append("66 吹抜のある住戸なのに、外壁の頁に吹抜の上部の外壁の札（「W9北 3,640（吹抜上部 H=2,950）」など）が1つも無い（02 の 2.3）")
    if not path:
        if no_rimen:
            return ng, warn
        if fk:
            ng.append("66 吹抜のある住戸なのに立面図との照合が無い（吹抜の上部・セットバックの外壁を断面図・立面図と照らして拾い、"
                      "方位ごとの面積を .data/立面照合.yaml に書く。02 の 2.3。照合できない案件は --no-rimen \"理由\"）")
        else:
            warn.append("67 立面図との照合が無い（.data/立面照合.yaml。外壁の拾い忘れに気づける。02 の 2.3）")
        return ng, warn
    try:
        import yaml
        d = yaml.safe_load(open(path, encoding="utf-8")) or {}
    except Exception as e:
        return ["67 立面照合を読めない（%s）" % e], warn
    hou = d.get("方位") or {}
    if not hou:
        ng.append("67 立面照合に方位ごとの面積が無い（方位: 北: {立面: .., 拾い: ..}）")
    for k, v in hou.items():
        try:
            r, h = float((v or {}).get("立面")), float((v or {}).get("拾い"))
        except (TypeError, ValueError):
            ng.append("67 立面照合の %s に 立面・拾い の数が無い" % k)
            continue
        tol = max(0.5, 0.02 * r)
        if abs(r - h) > tol:
            ng.append("67 %s の外皮の面積が立面図と合わない（立面 %.2f㎡・拾い %.2f㎡・差 %.2f㎡。吹抜の上部・セットバック・妻壁の拾い忘れか、高さの起点を確かめる。02 の 2.3）"
                      % (k, r, h, h - r))
    if fk:
        fl = d.get("吹抜") or []
        if not fl:
            ng.append("66 吹抜のある住戸なのに、立面照合に吹抜の上部の外壁が書いていない（吹抜: - {場所: .., 上部の外壁: \"頁 行\"}）")
        for x in fl:
            if not str((x or {}).get("上部の外壁") or "").strip():
                ng.append("66 吹抜「%s」の上部の外壁をどこで拾ったかが無い" % (x or {}).get("場所", "?"))
    return ng, warn


def height_label_checks(doc):
    """49 の続き（01 の【必須】94 ②④）。高さの頁（題名に「高さ」「階高」「天井高」）で：
    札（題名・凡例・縮尺の箱を除く文字）の文字が赤でない → NG。
    両矢印と、いちばん近い札の字の向きが平行でない（縦の矢印に横書きの札など）→ NG。"""
    out = []
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        if not (re.search(r"高さ|階高|天井高", title) and "外壁" not in title):
            continue
        legend_x = {a.xref for g in _legend_groups(page) for a in g}
        labels = []
        for a in page.annots():
            if a.type[1] != "FreeText":
                continue
            t = (a.info.get("content") or "").strip()
            if not t or a.xref in legend_x or t.startswith(("凡例", "縮尺")) or _is_title_box(doc, a, title):
                continue
            labels.append(a)
        nb = [(a.info.get("content") or "").strip()[:16] for a in labels if not _is_red(_da_color(doc, a))]
        if nb:
            out.append("p%d 49 高さの頁の札の文字が赤でない（%d 個：%s。高さの札は矢印と同じ赤。【必須】94 ②）" % (i + 1, len(nb), "・".join(nb[:4])))
        bad = []
        for a in page.annots():
            if a.type[1] != "Line":
                continue
            le = a.line_ends or (0, 0)
            if not (le[0] and le[1]) or not labels:
                continue
            v = a.vertices
            if not v or len(v) < 2:
                continue
            p0, p1 = fitz.Point(v[0]), fitz.Point(v[-1])
            near = min(labels, key=lambda L: _rect_seg_dist(L.rect, p0, p1))
            if _rect_seg_dist(near.rect, p0, p1) > 40:
                continue
            ld, td = _shown_dir(page, p0, p1), _text_dir(page, near)
            if ld and td and ld != td:
                bad.append((near.info.get("content") or "").strip()[:16])
        if bad:
            out.append("p%d 49 高さの矢印と札の字の向きが平行でない（%d 個：%s。札の字は矢印と同じ向きに書く。【必須】94 ④）" % (i + 1, len(bad), "・".join(bad[:4])))
    return out


PART_NO = re.compile(r"(?<![A-Za-z0-9Ａ-Ｚａ-ｚ])(?:屋根|天井|床|外壁|基礎壁|妻壁|下屋|W)[①-⑳0-9０-９]{1,2}(?![0-9０-９])")


def legend_name_checks(doc):
    """61（01 の【必須】99）。凡例のある頁で、札・算定式の箱に出てくる部位の番号（屋根①・W1 など）が凡例に無い → NG。"""
    out = []
    for i, page in enumerate(doc):
        groups = _legend_groups(page)
        if not groups:
            # 凡例の無い頁でも、算定式の箱に部位の番号があれば、その凡例が要る（別紙の頁は元の頁の凡例を使うので除く）
            nos = []
            if any("別紙" in (a.info.get("content") or "") and (a.info.get("content") or "").strip().startswith("拾い図")
                   for a in page.annots() if a.type[1] == "FreeText"):
                continue
            for a in page.annots():
                t = (a.info.get("content") or "").replace("\r", "\n")
                if a.type[1] != "FreeText" or "見本の説明" in t or t.strip().startswith("凡例"):
                    continue
                if any(ANS.search(x) and not SETSUMEI.match(x.strip()) for x in t.split("\n")):
                    nos += [m.group(0) for m in PART_NO.finditer(t) if m.group(0) not in nos]
            if nos:
                out.append("p%d 61 算定式の箱に部位の番号があるのに、頁に凡例が無い（%s。凡例に「%s …」の行を足す。【必須】99）" % (i + 1, "・".join(nos[:6]), nos[0]))
            continue
        legend_x = {a.xref for g in groups for a in g}
        heads = [a for a in page.annots() if a.type[1] == "FreeText" and (a.info.get("content") or "").strip().startswith("凡例")]
        legend_txt = " ".join((a.info.get("content") or "") for g in groups for a in g if a.type[1] == "FreeText")
        legend_txt += " " + " ".join((a.info.get("content") or "") for a in heads)
        legend_txt = legend_txt.translate(str.maketrans("０１２３４５６７８９", "0123456789"))
        miss = []
        for a in page.annots():
            if a.type[1] != "FreeText" or a.xref in legend_x or a in heads:
                continue
            t = (a.info.get("content") or "")
            if t.strip().startswith("凡例") or "見本の説明" in t:
                continue
            for m in PART_NO.finditer(t):
                k = m.group(0).translate(str.maketrans("０１２３４５６７８９", "0123456789"))
                if not re.search(re.escape(k) + r"(?![0-9])", legend_txt) and k not in miss:
                    miss.append(k)
        if miss:
            out.append("p%d 61 図・式に出てくる部位の番号が凡例に無い（%s。凡例に「%s …」の行を足す。【必須】99）" % (i + 1, "・".join(miss[:6]), miss[0]))
    return out


SETSUMEI = re.compile(r"^(?:・|台形|経緯|算定式$)")
ANS = re.compile(r"(?<![CHＣＨcAaＡ])[＝=]\s*[0-9０-９]")     # 答えの「＝」（C=1.0・H=2900 などの書き添えは除く）


def _answer_red(rc):
    """RC（リッチテキスト）で、最後の答えの「＝」のすぐあとの数字が赤の span の中か"""
    paras = re.findall(r"<p[^>]*>(.*?)</p>", rc, re.S) or [rc]
    for para in reversed(paras):
        plain, pos, inside, k = [], [], False, 0
        for j, ch in enumerate(para):
            if ch == "<":
                inside = True
            if not inside:
                plain.append(ch)
                pos.append(j)
            if ch == ">":
                inside = False
        txt = "".join(plain)
        ms = list(ANS.finditer(txt))
        if not ms or SETSUMEI.match(txt.strip()):
            continue
        m = ms[-1]
        num_j = pos[m.end() - 1]                       # 答えの最初の数字の位置（RC の中）
        opened = para.rfind('<span style="color:#FF0000">', 0, num_j)
        closed = para.rfind("</span>", 0, num_j)
        return opened > closed
    return False


def formula_box_checks(doc):
    """62・63（01 の【必須】96 ②③）。算定式の箱（答えの「＝」のある、ふちのある箱）：
    62 答え（最後の「＝」のあとの値）が赤でない → NG。63 説明の行（「・」で始まる・台形・経緯・「算定式」だけの行）→ 注意。"""
    ng, warn = [], []
    for i, page in enumerate(doc):
        for a in page.annots():
            if a.type[1] != "FreeText":
                continue
            t = (a.info.get("content") or "").replace("\r", "\n")
            ans_lines = [x.strip() for x in t.split("\n") if ANS.search(x) and not SETSUMEI.match(x.strip())]
            if not ans_lines:
                continue
            if t.strip().startswith(("凡例", "見本の説明")):
                continue
            try:
                rc = doc.xref_get_key(a.xref, "RC")[1] or ""
            except Exception:
                rc = ""
            red_ans = _answer_red(rc) if rc else False
            if not red_ans and _is_red(_da_color(doc, a)):
                red_ans = True                # 箱の字が全部赤（答えも赤）。赤が答えだけかは 52 が見る
            if not red_ans:
                last_line = ans_lines[-1]
                ng.append("p%d 62 算定式の箱の答えが赤でない「%s」（「凡例名 式＝答え」の答えを赤。【必須】96 ②）" % (i + 1, last_line[-24:]))
            for line in t.split("\n"):
                if SETSUMEI.match(line.strip()):
                    warn.append("p%d 63 算定式の箱に説明の行「%s」（箱は「凡例名 式＝答え」だけ。説明は書かない。【必須】96 ③）" % (i + 1, line.strip()[:20]))
    return ng, warn


LEGEND_GRAY_CHROMA = 0.2   # 50（95）：RGB の最大−最小がこれ未満の色は「色の無い色」（黒・灰色・白とそれに近い色。0〜255 なら差が 51 未満）


def _legend_groups(page):
    """凡例の字（「凡例」で始まるテキストボックス）から、くっついて並ぶ小さな注釈（見本の線・塗り、ふち無しの文字）をたどって集める。"""
    anns = list(page.annots())
    out = []
    for L in anns:
        if L.type[1] != "FreeText" or not (L.info.get("content") or "").strip().startswith("凡例"):
            continue
        group = [L]
        rest = [a for a in anns if a.xref != L.xref]
        grown = True
        while grown:
            grown = False
            for a in list(rest):
                r = a.rect
                if a.type[1] == "FreeText":
                    if (a.colors or {}).get("stroke") or max(r.width, r.height) > 160:
                        continue                 # 枠のある札・大きな箱は凡例の文字でない
                elif a.type[1] in ("Line", "PolyLine", "Polygon", "Square", "Ink"):
                    if max(r.width, r.height) > 60:
                        continue                 # 図の中の長い線は見本でない
                else:
                    continue
                if any(fitz.Rect(g.rect.x0 - 6, g.rect.y0 - 6, g.rect.x1 + 6, g.rect.y1 + 6).intersects(r) for g in group):
                    group.append(a)
                    rest.remove(a)
                    grown = True
        out.append(group[1:])
    return out


def legend_color_checks(doc):
    """50（01 の【必須】95）。凡例の見本の線の色（線が無い見本は塗りの色）が、黒・灰色・白とそれに近い色 → NG。
    「近い」は RGB（0〜1）の最大−最小が LEGEND_GRAY_CHROMA 未満。"""
    out = []
    for i, page in enumerate(doc):
        bad = []
        for items in _legend_groups(page):
            for a in items:
                if a.type[1] == "FreeText":
                    continue
                col = (a.colors or {}).get("stroke") or (a.colors or {}).get("fill")
                if not col or len(col) < 3:
                    continue
                if max(col[:3]) - min(col[:3]) < LEGEND_GRAY_CHROMA:
                    bad.append("(%s)" % ",".join("%.2g" % x for x in col[:3]))
        if bad:
            out.append("p%d 50 凡例の線が色の無い色（黒・灰色・白とそれに近い色）%s（赤・青・緑・橙・紫など色のある色にする。図の中の同じ線も同じ色に。【必須】95）" % (i + 1, "・".join(sorted(set(bad)))))
    return out


_SOFT = ("A", "re" + "po", "レ" + "ポ", "エー")   # 計算ソフトの名前（配るファイルに名前そのものを書かないよう、分けて組む）
BANNED_SOFT = re.compile(r"[AＡ][-‐－ー]?(?:%s|ｒｅｐｏ)|[AＡ]%s|%s%s" % (_SOFT[1], _SOFT[2], _SOFT[3], _SOFT[2]), re.I)
POS_WORDS = re.compile(r"通り芯|通芯|[XYＸＹ]\s?[0-9０-９]{1,2}(?![0-9０-９])|B[XY][0-9]{1,2}")
RED_SPAN = re.compile(r'<span style="color:#FF0000">(.*?)</span>', re.S)


def rule96_checks(doc):
    """51〜53（01 の【必須】96）。
    51 注釈（文字・題名）に計算ソフトの名前（禁止語.txt の計算ソフトの名前と同じ）→ NG。
    52 赤の文字が「＝」の直後の答えでない・式の行に凡例名が無い（数字や括弧で始まる）→ 注意。
    53 文字の箱に位置（通り芯・X1・BX1 など）・長い文（1行 60 字以上で「。」がある）→ 注意。
    53 枠の1行の字数：25 字が目安。30 字を超えたら注意、40 字を超えたら NG。"""
    ng, warn = [], []
    for i, page in enumerate(doc):
        pn = i + 1                    # 表紙込みの番号には、最後に _pg が直す
        m0 = BANNED_SOFT.search(page.get_text())   # 頁の文字（注釈の文字も含むことがあるので、注釈で見つからないときだけ出す）
        n_before = len(ng)
        for a in page.annots():
            txt = (a.info.get("content") or "").replace("\r", "\n")
            subj = a.info.get("subject") or ""
            if BANNED_SOFT.search(txt) or BANNED_SOFT.search(a.info.get("title") or ""):
                ng.append("p%d 51 注釈に計算ソフトの名前「%s」（図にも枠にも書かない。【必須】96）" % (pn, BANNED_SOFT.search(txt + (a.info.get("title") or "")).group(0)))
            if a.type[1] != "FreeText" or not txt.strip():
                continue
            try:
                rc = doc.xref_get_key(a.xref, "RC")[1] or ""
            except Exception:
                rc = ""
            for para in re.findall(r"<p>(.*?)</p>", rc, re.S):
                for m in RED_SPAN.finditer(para):
                    before = re.sub(r"<[^>]+>", "", para[:m.start()]).rstrip()
                    after = re.sub(r"<[^>]+>", "", para[m.end():]).strip()
                    if not before.endswith(("＝", "=")) or re.search(r"[0-9０-９]", after):
                        warn.append("p%d 52 赤の文字「%s」が「＝」の直後の答えでない（赤は計算書に入れる答えだけ。【必須】96）" % (pn, re.sub(r"<[^>]+>", "", m.group(1))[:20]))
            if "題名" in subj:
                continue
            for line in txt.split("\n"):
                t = line.strip()
                t2 = re.sub(r"[（(]H[=＝][^)）]*[)）]", "", t)   # 「9100(H=2900)」の高さ書きは式ではない
                if ("＝" in t2 or "=" in t2) and not t2.startswith(("＝", "=", "+", "＋")) and re.match(r"[0-9０-９(（]", t2):
                    warn.append("p%d 52 式の行に凡例名が無い「%s」（「凡例名 計算式＝答え」の形。【必須】96）" % (pn, t[:24]))
                if len(t) >= 60 and "。" in t:
                    warn.append("p%d 53 文字の箱に長い文「%s…」（経緯は書かない。位置は図面で示す。【必須】96）" % (pn, t[:20]))
                if len(t) > 40:
                    ng.append("p%d 53 枠の1行が %d 字「%s…」（1行は 25 字が目安・40 字を超えない。改行する。【必須】96）" % (pn, len(t), t[:20]))
                elif len(t) > 30:
                    warn.append("p%d 53 枠の1行が %d 字「%s…」（1行は 25 字が目安。改行する。【必須】96）" % (pn, len(t), t[:20]))
            m = POS_WORDS.search(txt)
            if m and "通り芯" not in subj:
                warn.append("p%d 53 文字の箱に位置の言葉「%s」（位置は図面で示し、枠に書かない。【必須】96）" % (pn, m.group(0)))
        if m0 and len(ng) == n_before:
            ng.append("p%d 51 頁の文字に計算ソフトの名前「%s」（図にも枠にも書かない。【必須】96）" % (pn, m0.group(0)))
    return ng, warn


OPENING_SIZE = re.compile(r"(?<![A-Za-z])(?:AW|AD|SD|WD|SW|FIX|W|D)[-‐－]?[0-9]+[A-Za-z]?\s*[:：]?\s*(?:[0-9]{1,2},[0-9]{3}|[0-9]{3,4})(?![0-9.,])\s*[×xX＊*]\s*(?:[0-9]{1,2},[0-9]{3}|[0-9]{3,4})(?![0-9.])")   # 「AW-2 1,165×1,100」（56・71）


def slope_dims_check(doc):
    """60（01 の【必須】96）：屋根・勾配の頁の式の寸法（勾配の式の水平距離など）が、図の中に書いてあるか（注意）。
    式の最後の「×1.0xx〜1.4xx＝」は勾配の係数として見ない。"""
    out = []
    num = re.compile(r"(?<![\d.])(\d+\.\d{3})(?![\d])")
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        if not re.search(r"屋根|勾配", title):
            continue
        fts = [(a.info.get("content") or "").replace(chr(13), chr(10)) for a in page.annots() if a.type[1] == "FreeText"]
        labels = " ".join(c for c in fts if "＝" not in c and "=" not in c)
        words = {w[4].replace(",", "") for w in page.get_text("words")}
        miss = []
        for c in fts:
            for ln in c.split(chr(10)):
                if "＝" not in ln and "=" not in ln:
                    continue
                left = re.split(r"[＝=]", ln)[0]
                left = re.sub(r"×\s*1\.[0-4][0-9]{2}\s*$", "", left.strip())
                for v in num.findall(left):
                    if v in labels or str(int(round(float(v) * 1000))) in words:
                        continue
                    miss.append(v)
        if miss:
            out.append("p%d 60 屋根・勾配の式の寸法が図の中に無い（%s。勾配の式に使った水平の長さも図に寸法で書く。【必須】96）" % (i + 1, "・".join(dict.fromkeys(miss))[:60]))
    return out


def legend_houi(page):
    """凡例を方位で分けた頁か：凡例の字に、違う方位（北・南東 など。真北は除く）が2つ以上ある。"""
    words = set()
    for a in page.annots():
        c = a.info.get("content") or ""
        if a.type[1] == "FreeText" and c.strip().startswith("凡例"):
            words |= set(HOUI8.findall(c.replace("真北", "")))
    for items in _legend_groups(page):
        for a in items:
            if a.type[1] == "FreeText":
                words |= set(HOUI8.findall((a.info.get("content") or "").replace("真北", "")))
    return len(words) >= 2


def _is_white(col):
    return bool(col) and len(col) >= 3 and min(col[:3]) >= 0.98


def rule98_checks(doc):
    """54〜56（01 の【必須】98・71）。
    54 凡例を方位で分けた頁で、図の中の札（凡例・題名・式の箱でない1行の字）に方位の字 → NG
    55 ふち（枠）のある文字の箱の背景が白でない → NG（枠付きの算定式の箱は 28 で見る）
    56 題名に「開口」「建具」「窓」「ドア」「サッシ」がある頁（開口部の頁はどの計算方法でも作らない）→ NG"""
    ng = []
    for i, page in enumerate(doc):
        pn = i + 1
        title = _title_of(doc, page)
        if re.search(r"開口|建具|窓|ドア|サッシ", title):
            ng.append("p%d 56 開口部の頁がある「%s」（どの計算方法の拾い図にも建具表の寸法と開口部の面積の求積を載せない。【必須】71）" % (pn, title[:20]))
        an = list(page.annots())
        osz = [m_.group(0) for a in an if a.type[1] == "FreeText" for m_ in [OPENING_SIZE.search(a.info.get("content") or "")] if m_]
        if osz:
            ng.append("p%d 56 開口部の記号と寸法の札がある「%s」%s（拾い図に建具表の寸法を載せない。【必須】71）" % (pn, osz[0][:20], " ほか" if len(osz) > 1 else ""))
        if "方位" not in title and legend_houi(page):
            in_leg = {a.xref for g in _legend_groups(page) for a in g}
            hit = []
            for a in an:
                if a.type[1] != "FreeText" or a.xref in in_leg or hl._ft_size(doc, a) >= 14:
                    continue
                c = (a.info.get("content") or "").replace(chr(13), chr(10)).strip()
                if not c or chr(10) in c or "＝" in c or c.startswith(("凡例", "備考", "算定式")):
                    continue
                c2 = re.sub(r"(北東|北西|南東|南西|北|南|東|西)(?=棟|側|館)", "", c.replace("真北", ""))
                if HOUI8.search(c2):
                    hit.append(c[:14])
            if hit:
                ng.append("p%d 54 凡例を方位で分けたのに、図の中の札に方位の字がある（方位は凡例の色で示す。【必須】98）：%s%s" % (pn, "、".join(hit[:5]), " ほか" if len(hit) > 5 else ""))
        bad = []
        for a in an:
            if a.type[1] != "FreeText":
                continue
            if ((a.border or {}).get("width") or 0) <= 0:
                continue
            c = (a.info.get("content") or "").replace(chr(13), chr(10)).strip()
            if chr(10) in c and "＝" in c and ("㎡" in c or "m" in c):
                continue                     # 枠付きの算定式の箱は 28
            if not _is_white((a.colors or {}).get("stroke")):
                bad.append(c.split(chr(10))[0][:14] or "（空）")
        if bad:
            ng.append("p%d 55 ふちのある文字の箱の背景が白でない（白地にする。【必須】98・12）：%s%s" % (pn, "、".join(bad[:5]), " ほか" if len(bad) > 5 else ""))
    return ng


def _same_family(c1, c2, tol=0.35):
    """同系色か（RGB の差の大きさ。赤と薄い赤・青と薄い青は同じとみる）"""
    if not c1 or not c2:
        return False
    import colorsys
    h1, l1, s1 = colorsys.rgb_to_hls(*c1[:3])
    h2, l2, s2 = colorsys.rgb_to_hls(*c2[:3])
    if s1 < 0.15 or s2 < 0.15:                       # 灰色・黒は色の差で比べる
        return sum(abs(x - y) for x, y in zip(c1, c2)) < tol * 3
    dh = abs(h1 - h2)
    return min(dh, 1 - dh) < 0.08


def checkback_1208b(doc):
    """26〜29：面積・高さの頁の見た目（01 の【必須】82〜85）。
    26 面積の頁の矩形の範囲（4つ角の塗りの範囲）に、同系色の点線の対角線 × が無い・実線・色違い → NG（65・82）
    27 面積の頁で、図の中の札（1行の文字の箱）に式（× ＝ ＋ ㎡）が入る → NG（寸法は図の中、算定式は算定式の箱。65・83）
       面積の頁で、算定式の項の寸法が図の中に無い（11b）も NG にする（役割を分ける＝寸法は図の中に必ず書く）
    28 枠付きの算定式の箱の背景が白でない → NG（84）
    29 高さの頁で、線・矢印が白地の文字の箱（題名も含む）に重なる → NG（85・89）"""
    ng, warn = [], []
    fd_pages = {}
    for h in formula_dims_in_drawing(doc):
        m = re.match(r"p(\d+) ", h)
        if m:
            fd_pages[int(m.group(1))] = h
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        area = ("面積" in title or "床" in title) and "壁" not in title and "熱橋" not in title and "高さ" not in title
        height = "高さ" in title or "階高" in title
        an = list(page.annots())
        if area:
            diags = []
            for a in an:
                if a.type[1] in ("Line", "PolyLine") and len(a.vertices or []) == 2:
                    v = [fitz.Point(x) * page.rotation_matrix for x in a.vertices]
                    diags.append((v, (a.border or {}).get("dashes") or [], (a.colors or {}).get("stroke")))
            for a in an:
                if a.type[1] not in ("Polygon", "Square") or (a.info.get("subject") or "") in ("凡例", "四角形"):
                    continue
                fill = (a.colors or {}).get("fill")
                if not fill:
                    continue                          # 塗りの無い四角は面積の範囲でない（赤枠・枠線）
                if a.type[1] == "Polygon":
                    v = [fitz.Point(x) * page.rotation_matrix for x in (a.vertices or [])]
                    if len(v) == 5 and abs(v[0].x - v[4].x) < 1 and abs(v[0].y - v[4].y) < 1:
                        v = v[:4]
                    if len(v) != 4:
                        continue
                    xs = sorted({round(p.x) for p in v}); ys = sorted({round(p.y) for p in v})
                    if not (max(xs) - min(xs) > 0 and all(min(abs(p.x - min(xs)), abs(p.x - max(xs))) < 1.5 and min(abs(p.y - min(ys)), abs(p.y - max(ys))) < 1.5 for p in v)):
                        continue                      # 軸にそろった四角だけ（台形などは 64 の CAD求積）
                    R = fitz.Rect(min(p.x for p in v), min(p.y for p in v), max(p.x for p in v), max(p.y for p in v))
                else:
                    R = a.rect * page.rotation_matrix
                    R.normalize()
                if R.width < 15 or R.height < 15:
                    continue
                corners = [(fitz.Point(R.x0, R.y0), fitz.Point(R.x1, R.y1)), (fitz.Point(R.x1, R.y0), fitz.Point(R.x0, R.y1))]
                col = (a.colors or {}).get("stroke") or fill
                found, bad = 0, []
                for c0, c1 in corners:
                    hit = None
                    for v, dash, sc in diags:
                        if (abs(v[0] - c0) < 4 and abs(v[1] - c1) < 4) or (abs(v[0] - c1) < 4 and abs(v[1] - c0) < 4):
                            hit = (dash, sc)
                            break
                    if hit is None:
                        continue
                    found += 1
                    if not hit[0]:
                        bad.append("実線")
                    if not (_same_family(hit[1], col) or _same_family(hit[1], fill)):
                        bad.append("色違い")
                tag = "%.0f×%.0f" % (R.width, R.height)
                if found < 2:
                    ng.append("p%d 26 矩形の面積の範囲（%s）に対角線の × が無い（同系色の点線で × を描く。hiroi_lib の area_cross）" % (i + 1, tag))
                elif bad:
                    ng.append("p%d 26 矩形の面積の範囲（%s）の × が%s（同系色の点線にする）" % (i + 1, tag, "・".join(dict.fromkeys(bad))))
            page_txt = " ".join((a.info.get("content") or "") for a in an if a.type[1] == "FreeText")
            cad_page = "CAD求積" in page_txt or "CAD 求積" in page_txt
            n_cad_label = 0
            for a in an:
                if a.type[1] != "FreeText" or hl._ft_size(doc, a) >= 14:
                    continue
                c = (a.info.get("content") or "").replace(chr(13), chr(10)).strip()
                if not c or chr(10) in c or c.startswith(("凡例", "備考", "拾い図", "算定式")):
                    continue
                # CAD で求積した範囲は、図の真ん中に面積の札を書く（【必須】83。「土間床 58.70㎡」の形。式の記号 × ＝ ＋ は入れない）
                if cad_page and CAD_AREA_LABEL.match(c):
                    n_cad_label += 1
                    continue
                # 寸法の値の後ろの括弧の式「1.200（0.300＋0.900）」「0.550（6.050−5.500）」は寸法の内訳なので式と見ない
                c27 = re.sub(r"(\d+\.\d{3})\s*[（(][0-9.,\s+＋\-−－ー]+[）)]", r"\1", c)
                if re.search(r"[×＝＋㎡]|\d\s*[*xX]\s*\d", c27):
                    ng.append("p%d 27 図の中の札「%s」に式が入っている（図の中は寸法だけ、算定式は算定式の箱に。CAD求積の範囲の面積の札は「土間床 58.70㎡」の形で「CAD求積」の字と同じ頁に）" % (i + 1, c[:18]))
            if cad_page and n_cad_label == 0 and warn is not None:
                warn.append("p%d 27 CAD求積の頁なのに、図の中に面積の札が無い（CAD で求積した範囲の真ん中に「土間床 58.70㎡」の形で書く。【必須】83）" % (i + 1))
            if (i + 1) in fd_pages:
                ng.append(fd_pages[i + 1].replace("p%d " % (i + 1), "p%d 27 算定式の項の寸法が図の中に無い：" % (i + 1), 1) + "（図の中に寸法を書く）")
        for a in an:
            if a.type[1] != "FreeText":
                continue
            c = (a.info.get("content") or "").replace(chr(13), chr(10)).strip()
            bw = (a.border or {}).get("width") or 0
            if bw > 0 and chr(10) in c and "＝" in c and ("㎡" in c or "m" in c) and list((a.colors or {}).get("stroke") or []) != [1.0, 1.0, 1.0]:
                ng.append("p%d 28 枠付きの算定式の箱「%s」の背景が白でない（白地にする）" % (i + 1, c.split(chr(10))[0][:16]))
        if height:
            whites = []
            for a in an:
                if a.type[1] == "FreeText" and list((a.colors or {}).get("stroke") or []) == [1.0, 1.0, 1.0]:
                    whites.append((a.rect, (a.info.get("content") or "").replace(chr(13), chr(10)).split(chr(10))[0]))
            rm = page.rotation_matrix
            for la in an:
                if la.type[1] not in ("Line", "PolyLine"):
                    continue
                pts = [fitz.Point(p) * rm for p in (la.vertices or [])]
                lw = (la.border or {}).get("width") or 1.0
                le = la.line_ends or (0, 0)
                head = 3.0 * max(lw, 1.0)                            # 矢じり・黒丸の横の広がり
                mg = 1.0 + lw / 2.0                                  # 線の途中：箱の外の余白 1pt＋線の太さの半分
                parts = []                                           # (p, q, 余白)。矢じりのある端の 8pt は矢じりの幅も足す
                for k in range(len(pts) - 1):
                    p_, q_ = pts[k], pts[k + 1]
                    L_ = abs(q_ - p_)
                    if L_ < 1e-6:
                        continue
                    u_ = (q_ - p_) / L_
                    s0 = 8.0 if (k == 0 and le[0]) else 0.0
                    s1 = 8.0 if (k == len(pts) - 2 and le[1]) else 0.0
                    if s0 + s1 >= L_:
                        parts.append((p_, q_, mg + head))
                        continue
                    if s0:
                        parts.append((p_, p_ + u_ * s0, mg + head))
                    if s1:
                        parts.append((q_ - u_ * s1, q_, mg + head))
                    parts.append((p_ + u_ * s0, q_ - u_ * s1, mg))
                for R, c in whites:
                    R = R * rm
                    R.normalize()
                    hit = [m_ for p_, q_, m_ in parts if _rect_seg_dist(R, p_, q_) < m_]
                    if hit:
                        ng.append("p%d 29 高さの線・矢印が白地の箱「%s」に重なる・近すぎる（線は %.1fpt・矢じりの所は %.1fpt 以上離す。箱をずらすか線を短く）" % (i + 1, c[:14], mg, mg + head))
                        break
    return list(dict.fromkeys(ng)), list(dict.fromkeys(warn))


def _cross(p1, p2, q1, q2, e=0.03):
    """2本の線分が途中で交わるか（端どうしが触れる・端が相手の線の上に乗るのは数えない）"""
    d = (p2.x - p1.x) * (q2.y - q1.y) - (p2.y - p1.y) * (q2.x - q1.x)
    if abs(d) < 1e-9:
        return False
    t = ((q1.x - p1.x) * (q2.y - q1.y) - (q1.y - p1.y) * (q2.x - q1.x)) / d
    u = ((q1.x - p1.x) * (p2.y - p1.y) - (q1.y - p1.y) * (p2.x - p1.x)) / d
    return e < t < 1 - e and e < u < 1 - e


def leader_cross_check(doc):
    """32：引出線どうしが交わらない（01 の【必須】90）。
    引出線＝subject「引出線」の線と、2点の線で片方の端が寸法の札の箱の縁（2pt 以内）にあり、長さ 6pt 以上のもの（対角線は除く）。"""
    ng = []
    for i, page in enumerate(doc):
        rm = page.rotation_matrix
        labels = []
        for a in page.annots():
            if a.type[1] == "FreeText" and hl._ft_size(doc, a) < 14:
                c = (a.info.get("content") or "").strip()
                if chr(10) not in c and chr(13) not in c and DIM_LABEL.match(c):
                    R = a.rect * rm; R.normalize()
                    labels.append((R, c))
        leads = []
        for a in page.annots():
            if a.type[1] not in ("Line", "PolyLine") or len(a.vertices or []) != 2:
                continue
            sub = a.info.get("subject") or ""
            if sub == "対角線":
                continue
            v = [fitz.Point(x) * rm for x in a.vertices]
            if abs(v[1] - v[0]) < 6:
                continue
            lab = None
            for R, c in labels:
                d0, d1 = _rect_seg_dist(R, v[0], v[0]), _rect_seg_dist(R, v[1], v[1])
                if min(d0, d1) <= 2.0 and max(d0, d1) > 4.0:
                    lab = c
                    break
            if sub == "引出線" or lab:
                key = tuple(sorted(((round(v[0].x, 1), round(v[0].y, 1)), (round(v[1].x, 1), round(v[1].y, 1)))))
                leads.append((v, lab or "?", key))
        seen = set()
        for x in range(len(leads)):
            for y in range(x + 1, len(leads)):
                (v1, c1, k1), (v2, c2, k2) = leads[x], leads[y]
                if k1 == k2 or (k1, k2) in seen:
                    continue
                if _cross(v1[0], v1[1], v2[0], v2[1]):
                    seen.add((k1, k2))
                    ng.append("p%d 32 引出線どうしが交わる「%s」と「%s」（札の置き場を入れ替えるか反対側へ。hiroi_lib の dim_lead は交わらない所を選ぶ）" % (i + 1, c1, c2))
    return list(dict.fromkeys(ng))


def leader_over_text_check(doc):
    """43：引出線がほかのテキストボックスの上を通らない（01 の【必須】92）。
    引出線は 32 と同じ見分け方（subject「引出線」の線、または2点の線で片方の端が寸法の札の縁 2pt 以内）。
    箱は頁のすべての FreeText。線の端が縁 2pt 以内にある箱（自分の札・指す先の箱）は数えない。箱の縁から 1pt 内側より中を通るときだけ数える。"""
    ng = []
    for i, page in enumerate(doc):
        rm = page.rotation_matrix
        boxes, labels = [], []
        for a in page.annots():
            if a.type[1] != "FreeText":
                continue
            c = (a.info.get("content") or "").strip()
            R = a.rect * rm
            R.normalize()
            boxes.append((R, c))
            if hl._ft_size(doc, a) < 14 and chr(10) not in c and chr(13) not in c and DIM_LABEL.match(c):
                labels.append((R, c))
        if not boxes:
            continue
        for a in page.annots():
            if a.type[1] not in ("Line", "PolyLine"):
                continue
            sub = a.info.get("subject") or ""
            if sub == "対角線":
                continue
            v = [fitz.Point(x) * rm for x in (a.vertices or [])]
            if len(v) < 2:
                continue
            lab = None
            # 札の縁から出る2点の線は、Line の注釈（引出線の道具・PDF-XChange の線）だけを引出線と見る。
            # PolyLine（subject「ポリライン」）は拾い線・範囲の辺・寸法線で、端に札があっても引出線でない
            if a.type[1] == "Line" and len(v) == 2 and abs(v[1] - v[0]) >= 6:
                for R, c in labels:
                    d0, d1 = _rect_seg_dist(R, v[0], v[0]), _rect_seg_dist(R, v[1], v[1])
                    if min(d0, d1) <= 2.0 and max(d0, d1) > 4.0:
                        lab = c
                        break
            if not (sub == "引出線" or lab):
                continue
            for R, c in boxes:
                if min(_rect_seg_dist(R, v[0], v[0]), _rect_seg_dist(R, v[-1], v[-1])) <= 2.0:
                    continue
                Ri = fitz.Rect(R.x0 + 0.5, R.y0 + 0.5, R.x1 - 0.5, R.y1 - 0.5)
                if Ri.is_empty:
                    continue
                if any(_seg_hits_rect(v[k], v[k + 1], Ri) for k in range(len(v) - 1)):
                    ng.append("p%d 43 引出線「%s」がテキストボックス「%s」の上を通る（札の置き場を変えて、ほかの箱をよけて引く。hiroi_lib の dim_lead は通らない置き場を選ぶ）"
                              % (i + 1, lab or "引出線", c.replace(chr(13), " ").replace(chr(10), " ")[:16]))
    return list(dict.fromkeys(ng))


def soudan_1208(doc, pdf_path, typ):
    """33〜42：相談役が目で見ていた確認項目を道具にしたもの（01 の【必須】91）。"""
    ng, warn = [], []
    has_cad = False
    area_src = False
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        an = list(page.annots())
        if "CAD求積" in title or "CAD 求積" in title:
            has_cad = True
        fts = [a for a in an if a.type[1] == "FreeText" and hl._ft_size(doc, a) < 14]
        area = ("面積" in title or "床" in title) and "壁" not in title and "熱橋" not in title and "高さ" not in title
        for a in fts:
            c = (a.info.get("content") or "").replace(chr(13), chr(10)).strip()
            if re.search(r"算定式は\s*[0-9０-９]+\s*頁|[0-9０-９]+\s*頁(を)?参照", c):
                ng.append("p%d 33 「%s」（算定式と拾い図は同じ頁に）" % (i + 1, c.split(chr(10))[0][:18]))
            if area and ("CAD求積" in c or "別紙" in c):
                area_src = True
            bw = (a.border or {}).get("width") or 0
            formula = bw > 0 and "＝" in c and ("㎡" in c or "m" in c) and chr(10) in c
            if formula:
                if re.search(r"(?<![A-Za-z])[XY]\s*[0-9]+\s*[〜~～\-－]\s*[XY]?\s*[0-9]+", c):
                    ng.append("p%d 37 算定式の箱に通り芯の位置「%s」（式に位置の注釈を書かない）" % (i + 1, c.split(chr(10))[0][:16]))
                rc = doc.xref_get_key(a.xref, "RC")[1] or ""
                if re.search(r"(^|\n)\s*(合計|小計|計)\s*[＝=：:]?\s*[0-9]", c) and "FF0000" not in rc.upper():
                    ng.append("p%d 41 算定式の箱「%s」に赤い字が無い（計算書に入れる値は赤）" % (i + 1, c.split(chr(10))[0][:16]))
                if "屋根" in title and "勾配" not in c and not re.search(r"×\s*1\.[0-9]{2,3}(?![0-9])", c) and "陸屋根" not in c:
                    warn.append("p%d 42 屋根の式「%s」に勾配の係数・「勾配」の字が無い（屋根断熱は勾配なり。陸屋根なら書く）" % (i + 1, c.split(chr(10))[0][:16]))
            if chr(10) not in c and DIM_LABEL.match(c) and any(k in title for k in ("壁", "床", "面積", "高さ", "屋根", "天井", "開口")):
                sz = hl._ft_size(doc, a)
                if abs(sz - 6.0) > 0.3:
                    ng.append("p%d 36 寸法の札「%s」が %.1fpt（図の中の寸法は 6pt）" % (i + 1, c, sz))
        if "方位" in title:
            curve = False
            for a in an:
                if a.type[1] == "Ink" or a.type[1] == "Circle":
                    curve = True
                elif a.type[1] == "PolyLine" and len(a.vertices or []) >= 6:
                    curve = True                 # 6点以上の折れ線は円弧（振れの小さい方位では弧がほぼ直線に見えるので曲がりは見ない）
            if not curve:
                ng.append("p%d 34 方位の頁に円弧が無い（方位の角度を円弧で示す）" % (i + 1))
        if "熱橋" in title and not any(a.type[1] == "Circle" for a in an):
            warn.append("p%d 35 熱橋の頁に丸が無い（垂直方向の熱橋は丸で示す。無ければよい）" % (i + 1))
        if not an and sheet_kind(page):
            rows = sorted({round(b[1]) for b in page.get_text("blocks")})
            hl_ = [it for dr in page.get_drawings() for it in dr["items"] if it[0] == "l" and abs(it[1].y - it[2].y) < 0.5]
            ws = sorted({round(dr.get("width") or 0, 2) for dr in page.get_drawings() if any(it[0] == "l" for it in dr["items"])})
            if len(rows) >= 13 and hl_ and len(ws) < 2:
                warn.append("p%d 40 表が %d 行あるのに、太さの違う区切りの線が無い（10行ごとに太線）" % (i + 1, len(rows)))
    if has_cad and not area_src:
        warn.append("38 CAD求積の頁があるのに、面積の頁に「CAD求積」「別紙」の字が無い（数値の出どころを書く）")
    if typ == "複合":
        fn = os.path.basename(pdf_path)
        if not any(k in fn for k in ("住戸", "共用部", "非住宅")):
            ng.append("39 --type 複合 なのにファイル名に「住戸」「共用部」「非住宅」が無い（住戸と共用部・非住宅部分はファイルを分け、表紙・頁番号・凡例をそれぞれ完結させる）")
    return list(dict.fromkeys(ng)), list(dict.fromkeys(warn))


DIM_LABEL = re.compile(r"^\d{1,3}(?:[.,]\d{3})+$|^\d+\.\d{2,3}$")


def _pt_seg_dist(p, a, b):
    ax, ay, bx, by = a.x, a.y, b.x, b.y
    dx, dy = bx - ax, by - ay
    L2 = dx * dx + dy * dy
    t = 0 if L2 == 0 else max(0, min(1, ((p.x - ax) * dx + (p.y - ay) * dy) / L2))
    return abs(p - fitz.Point(ax + t * dx, ay + t * dy))


def _rect_seg_dist(R, a, b):
    if _seg_hits_rect(a, b, fitz.Rect(R.x0 - 0.6, R.y0 - 0.6, R.x1 + 0.6, R.y1 + 0.6)):
        return 0.0
    cs = [fitz.Point(R.x0, R.y0), fitz.Point(R.x1, R.y0), fitz.Point(R.x1, R.y1), fitz.Point(R.x0, R.y1)]
    d = min(_pt_seg_dist(c, a, b) for c in cs)
    for k in range(4):
        d = min(d, _pt_seg_dist(a, cs[k], cs[(k + 1) % 4]), _pt_seg_dist(b, cs[k], cs[(k + 1) % 4]))
    return d


def leaders_check(doc, far=10.0, short=6.0):
    """30：寸法の札がどの線の寸法か分かるか（01 の【必須】86）。壁・床・面積・高さの頁で、
    (a) 寸法の札（「3.640」「12,740」の形の1行）が、自分で描いた線（拾い線・範囲の辺・引出線・矢印）から far pt より離れ、
        引出線も付いていない → NG（引出線が無い）
    (b) 引出線（subject「引出線」か、札の辺から出る線）の長さが short pt より短い → NG（短すぎ）
    (c) 引出線の札と反対の端が、拾い線・範囲の辺の上（3pt 以内）に無い → NG（どこを指すか分からない）"""
    ng = []
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        if not any(k in title for k in ("壁", "床", "面積", "高さ", "屋根", "天井")):
            continue
        rm = page.rotation_matrix
        geo, leads = [], []
        labels = []
        for a in page.annots():
            t = a.type[1]
            if t in ("Polygon", "PolyLine", "Line", "Square"):
                if (a.info.get("subject") or "") in ("凡例", "四角形"):
                    continue
                if t == "Square":
                    R = a.rect * rm; R.normalize()
                    v = [fitz.Point(R.x0, R.y0), fitz.Point(R.x1, R.y0), fitz.Point(R.x1, R.y1), fitz.Point(R.x0, R.y1), fitz.Point(R.x0, R.y0)]
                else:
                    v = [fitz.Point(x) * rm for x in (a.vertices or [])]
                    if t == "Polygon" and v:
                        v = v + [v[0]]
                segs = [(v[k], v[k + 1]) for k in range(len(v) - 1)]
                if (a.info.get("subject") or "") == "引出線":
                    leads.extend(segs)
                else:
                    geo.extend(segs)
            elif t == "FreeText" and hl._ft_size(doc, a) < 14:
                c = (a.info.get("content") or "").strip()
                if chr(10) not in c and chr(13) not in c and DIM_LABEL.match(c):
                    R = a.rect * rm; R.normalize()
                    labels.append((R, c))
        if not labels:
            continue
        for R, c in labels:
            mine = [(p, q) for p, q in leads if min(_pt_seg_dist(p, R.tl, R.tr), _pt_seg_dist(p, R.bl, R.br), _pt_seg_dist(p, R.tl, R.bl), _pt_seg_dist(p, R.tr, R.br), _pt_seg_dist(q, R.tl, R.tr), _pt_seg_dist(q, R.bl, R.br), _pt_seg_dist(q, R.tl, R.bl), _pt_seg_dist(q, R.tr, R.br)) < 2.0]
            if mine:
                for p, q in mine:
                    if abs(q - p) < short:
                        ng.append("p%d 30 引出線が短すぎる「%s」（%.1fpt。%dpt 以上にして指す所が分かるように）" % (i + 1, c, abs(q - p), int(short) + 2))
                    far_end = q if R.contains(p) or _rect_seg_dist(R, p, p) < _rect_seg_dist(R, q, q) else p
                    if geo and min(_pt_seg_dist(far_end, x, y) for x, y in geo) > 3.0:
                        ng.append("p%d 30 引出線の先が拾い線の上に無い「%s」（どこの寸法か分からない）" % (i + 1, c))
                continue
            if not geo or min(_rect_seg_dist(R, x, y) for x, y in geo) > far:
                ng.append("p%d 30 寸法「%s」が線から離れていて引出線が無い（pg.dim_lead で引出線を付ける）" % (i + 1, c))
    return list(dict.fromkeys(ng))


def _m_values(text):
    """文字から寸法の値（m・小数3桁）を集める：「12,740」「12740」（mm）・「12.740」（m）"""
    out = set()
    for m in re.finditer(r"(?<![\d.,])(\d{1,3}(?:,\d{3})+|\d{3,6})(?![\d.,])", text):
        v = int(m.group(1).replace(",", ""))
        if 300 <= v <= 200000:
            out.add(round(v / 1000.0, 3))
    for m in re.finditer(r"(?<![\d.])(\d{1,3}\.\d{3})(?![\d])", text):
        out.add(round(float(m.group(1)), 3))
    return out


KYUSEKI_MIN_VALUES = 6   # 求積図から読めた寸法の値がこれより少なければ「読めない」（31）


def kabeshin_check(doc, kyuseki):
    """31：床の拾い図の寸法が、延床の求積図の壁芯の寸法とそろっているか（01 の【必須】87・87b。壁芯の寸法が外壁と床の寸法の基準）。
    kyuseki＝[(求積図の PDF, 頁の番号の集合 or None)]。求積図の文字（寸法・式）の値を集め、床・面積の頁の寸法の札と算定式の項が
    その中に無ければ NG、2つの和なら注意（どの壁芯の和か式に書く）。
    ・値のすぐ後に括弧の式「0.550（6.050−5.500）」があり、式の数がみな求積図にあって計算が合えば OK（壁芯の座標どうしの差・和）。
      式の数が求積図に無い・計算が合わない → NG。
    ・「＝」の後の答えの値（30.180m・15.425m など）は寸法でないので見ない。
    ・求積図の2つの寸法の差になっている値も、括弧の式が無ければ NG（差は何にでも当たるので出どころを書かせる）。計の行は見ない。"""
    V = set()
    for path, pages in kyuseki:
        kd = fitz.open(path)
        for j, pg in enumerate(kd):
            if pages and (j + 1) not in pages:
                continue
            V |= _m_values(pg.get_text())
    ng, warn = [], []
    if not V:
        return ["31 求積図から寸法を読めなかった（--kyuseki の PDF・頁を確かめる）"], []
    if len(V) < KYUSEKI_MIN_VALUES:
        # 寸法が文字でなく線で描かれた求積図は照らせない。NG にせず「読めない」と出し、目で照らす
        return [], ["31 求積図の寸法を文字で読めない（読めた値 %d 個。寸法が線で描かれている）。床の寸法は求積図と目で照らす"
                    "（居室の寸法が求積図に無い案件は --no-kyuseki \"理由\"）" % len(V)]
    Vl = sorted(V)
    pair = {round(a + b, 3) for a in Vl for b in Vl}
    diff = {round(abs(a - b), 3) for a in Vl for b in Vl if a != b}
    term = re.compile(r"(?<![\d.])(\d+\.\d{3})(?![\d])")
    paren = re.compile(r"(?<![\d.])(\d+\.\d{3})\s*[（(]([0-9.,\s+＋\-−－ー]+)[）)]")
    inV = lambda x: any(abs(x - y) <= 0.0015 for y in Vl)
    bad_paren = []
    for i, page in enumerate(doc):
        title = _title_of(doc, page)
        if not (("床" in title or "面積" in title) and "壁" not in title and "熱橋" not in title and "高さ" not in title and "照明" not in title and "空調" not in title):
            continue
        vals = []
        for a in page.annots():
            if a.type[1] != "FreeText" or hl._ft_size(doc, a) >= 14:
                continue
            c = (a.info.get("content") or "").replace(chr(13), chr(10))
            for ln in c.split(chr(10)):
                s_ = ln.strip()
                if s_.startswith("備考"):
                    break
                if s_.startswith(("・", "（", "凡例")) or "㎡" in s_.split("＝")[-1] and "×" not in s_:
                    continue
                if "壁芯外" in s_:
                    continue
                if re.match(r"^(計|合計|小計|総計)", s_):
                    continue               # 計の行（計 15.425m）は答えの値。壁芯でない理由を書いた行（例「0.110（壁芯外：柱の出）」）は上で飛ばす
                # 括弧の式で出どころを示した値（求積図の寸法だけの和・差）
                for m in paren.finditer(s_):
                    expr = m.group(2).replace(",", "").replace("＋", "+").replace("−", "-").replace("－", "-").replace("ー", "-")
                    nums = [round(float(x), 3) for x in re.findall(r"\d+\.\d{3}", expr)]
                    try:
                        ok_calc = nums and abs(eval(re.sub(r"[^0-9.+\-]", "", expr)) - float(m.group(1))) <= 0.0015
                    except Exception:
                        ok_calc = False
                    if ok_calc and all(inV(x) for x in nums):
                        s_ = s_.replace(m.group(0), "")      # 確かめ済み。下で数えない
                    else:
                        bad_paren.append("p%d「%s」" % (i + 1, m.group(0)[:30]))
                        s_ = s_.replace(m.group(0), "")
                # 「＝」の後の答え（30.180m など）は寸法でない
                if "＝" in s_:
                    lft, _, rgt = s_.partition("＝")
                    ops = re.compile(r"[×＋+−\-]")
                    # 式＝答え（0.550×3.000＝1.650）なら左だけ、答え＝式（外周 30.180m＝12.000＋3.090）なら右だけを見る
                    body = rgt if (not ops.search(lft) and ops.search(rgt)) else re.sub(r"＝[^×＋+＝]*$", "", s_)
                else:
                    body = s_
                vals += [round(float(x), 3) for x in term.findall(body)]
        miss, two = [], []
        for v in dict.fromkeys(vals):
            if any(abs(v - x) <= 0.001 for x in (v,) if v in V) or any(abs(v - x) <= 0.0015 for x in Vl):
                continue
            if any(abs(v - x) <= 0.0015 for x in pair):
                two.append("%.3f" % v)
            elif any(abs(v - x) <= 0.0015 for x in diff):
                miss.append("%.3f（差なら括弧の式を）" % v)   # 差は数が多く何にでも当たるので、括弧の式で出どころを書かない限り通さない
            else:
                miss.append("%.3f" % v)
        if miss:
            ng.append("p%d 31 求積図（壁芯）に無い寸法：%s（壁芯で拾い直す。外壁の内法・外面で拾っていないか）" % (i + 1, "・".join(miss[:10])))
        if two:
            warn.append("p%d 31 求積図の2つの寸法の和になっている：%s（「1.550（1.000＋0.550）」のように括弧の式で出どころを書く）" % (i + 1, "・".join(two[:10])))
    if bad_paren:
        ng.append("31 括弧の式の数が求積図に無いか、計算が合わない：%s" % "・".join(bad_paren[:10]))
    return ng, warn


def _pg(msg):
    """報告の頁の番号（p3・頁 3：・頁3 ）を表紙込みに直す。中では表紙を外した doc の i＋1 で書いている。"""
    msg = re.sub(r"(?<![A-Za-z0-9_])p([0-9]+)", lambda m: "p%d" % (int(m.group(1)) + PAGE_OFFSET), msg)
    msg = re.sub(r"頁([0-9]+) ", lambda m: "頁%d " % (int(m.group(1)) + PAGE_OFFSET), msg)
    return re.sub(r"頁 ([0-9]+)：", lambda m: "頁 %d：" % (int(m.group(1)) + PAGE_OFFSET), msg)


def sheet_kind(page, titled_ok=False):
    """Excel から PDF にした表の頁（注釈が無く、頁の文字に「温度差係数」「集計表」「算定表」がある）なら、その種類を返す。
    titled_ok=True：注釈が「集計表…」の題名（FreeText）だけの頁も表の頁とみなす（元図面との照合で使う）。"""
    an = list(page.annots())
    if an and titled_ok and all(a.type[1] == "FreeText" and (a.info.get("content") or "").strip().startswith("集計表") for a in an):
        return "集計表"
    if an:
        return ""
    txt = page.get_text()
    for w in ("温度差係数", "集計表", "算定表"):
        if w in txt:
            return w
    return ""


def titles(doc):
    """頁ごとの題名（14pt 以上の FreeText と、焼き込んだ頁の「拾い図」「集計表」で始まる文字。表の頁は種類）"""
    res = []
    for page in doc:
        t = []
        k = sheet_kind(page)
        if k:
            res.append("（表の頁）" + k)
            continue
        for a in page.annots():
            if a.type[1] == "FreeText" and hl._ft_size(doc, a) >= 14:
                t.append((a.info.get("content") or "").replace("\r", " ").replace("\n", " "))
        for b in page.get_text("dict")["blocks"]:
            for ln in b.get("lines", []):
                for sp in ln["spans"]:
                    if sp["size"] >= 14 and sp["text"].strip().startswith(("拾い図", "集計表")):
                        t.append(sp["text"].strip())
        res.append(" / ".join(dict.fromkeys(t)))
    return res


def render(page, dpi=20):
    pix = page.get_pixmap(dpi=dpi, annots=False, colorspace=fitz.csGRAY)
    return pix.width, pix.height, pix.samples


def blank(sample):
    return sum(1 for v in sample if v < 245) / max(1, len(sample)) < 0.002


def diff(a, b):
    if a[0] != b[0] or a[1] != b[1]:
        return 999
    return sum(abs(x - y) for x, y in zip(a[2], b[2])) / len(a[2])


def parse_pages(text):
    """「2-11」「2,3,5」「2-4,7」を頁の番号の集まりにする（表紙込み）。"""
    out = set()
    for part in (text or "").replace("、", ",").split(","):
        part = part.strip().replace("〜", "-").replace("～", "-")
        if not part:
            continue
        if "-" in part:
            x, y = part.split("-", 1)
            out |= set(range(int(x), int(y) + 1))
        else:
            out.add(int(part))
    return out


def pages_text(pages):
    """頁の集まりを「2-11」「2,5」の形にする。"""
    ps, out = sorted(pages), []
    i = 0
    while i < len(ps):
        j = i
        while j + 1 < len(ps) and ps[j + 1] == ps[j] + 1:
            j += 1
        out.append(str(ps[i]) if i == j else "%d-%d" % (ps[i], ps[j]))
        i = j + 1
    return ",".join(out)


_HEAD_PG = re.compile(r"^(?:p([0-9]+)|頁 ?([0-9]+)[：\s])")
_ITEM_PG = re.compile(r"^(?:p|頁 ?)([0-9]+)")
_SPLIT_PG = re.compile(r"(?:、|・)(?=(?:p|頁 ?)[0-9]+)")
_MORE = re.compile(r"\s*ほか(?:\s*[0-9]+\s*件)?\s*$")
HITO = set()        # --hito-pages（表紙込み）。あるときは、まとめた行の項目を切り詰めない（外したあとの残りを正しく数えるため）


def _LIM(n):
    """まとめた行に並べる項目の数。--hito-pages のときは切り詰めない。"""
    return 10 ** 6 if HITO else n


BLANK_MARK = re.compile(r"□|〇〇|○○|XX|ｘｘ|＊＊|\?\?|？？")
BLANK_END = re.compile(r"[=＝]\s*$")
BLANK_COLON = re.compile(r"(?:高|長さ|寸法|面積).*[:：]\s*$")


def blank_label_checks(doc):
    """64. 空欄の札：中身の無い文字の箱・値の無い「H=」・仮の字（□・〇〇 など）。"""
    out = []
    for i, page in enumerate(doc):
        bad = []
        for a in page.annots() or []:
            if a.type[1] != "FreeText":
                continue
            c = (a.info.get("content") or "").strip()
            if not c:
                bad.append("（中身なし）")
                continue
            lines = [x.strip() for x in c.splitlines() if x.strip()]
            for k, ln in enumerate(lines):
                if BLANK_MARK.search(ln) or BLANK_END.search(ln) or (k == len(lines) - 1 and BLANK_COLON.search(ln)):
                    bad.append(ln[:16])
        if bad:
            out.append("p%d 64 空欄の札がある（値を書く。階高・天井高さ・入力に使う寸法は図に書く）：%s%s"
                       % (i + 1, "、".join(bad[:5]), " ほか" if len(bad) > 5 else ""))
    return out


def drop_pages(msgs, pages):
    """頁の番号（表紙込み）が pages の NG・注意を外す。まとめた行（「…: p3 …、頁5 …」）は項目ごとに外す。(残り, 外した数) を返す。
    切り詰めた行（末尾が「ほか」）は、見えない項目がほかの頁かもしれないので、全部外れても行を残す。"""
    keep, gone = [], 0
    for m in msgs:
        mm = _HEAD_PG.match(m)
        if mm:
            if int(mm.group(1) or mm.group(2)) in pages:
                gone += 1
            else:
                keep.append(m)
            continue
        cut = re.search(r": |：", m)
        if not cut:
            keep.append(m)
            continue
        head, body = m[:cut.end()], m[cut.end():]
        more = _MORE.search(body)
        tail = more.group(0) if more else ""
        if more:
            body = body[:more.start()]
        items = _SPLIT_PG.split(body)
        if not _ITEM_PG.match(items[0]):
            keep.append(m)
            continue
        rest = [it for it in items if not (_ITEM_PG.match(it) and int(_ITEM_PG.match(it).group(1)) in pages)]
        gone += len(items) - len(rest)
        if rest or tail:
            keep.append(head + "、".join(rest) + (tail if rest else "（切り詰めた残りの項目。--hito-pages の頁以外かを見る）"))
    return keep, gone


def stamp_ok(pdf, with_base, final, kind=None, hito=(), hito_ng=0):
    """拾い図の PDF が 【AI出力】05_拾い図 の中なら、案件の .data/拾い図点検OK.json に MD5 を書く（NG が無いときだけ呼ぶ）。"""
    import hashlib, json, time
    full = os.path.abspath(pdf)
    folder = os.path.dirname(full)
    if not os.path.basename(folder).startswith("【AI出力】05"):
        return
    case = os.path.dirname(folder)
    data_dir = os.path.join(case, ".data")
    if not os.path.isdir(data_dir):
        return
    md5 = hashlib.md5(open(full, "rb").read()).hexdigest()
    path = os.path.join(data_dir, "拾い図点検OK.json")
    try:
        rec = json.load(open(path, encoding="utf-8"))
    except Exception:
        rec = {}
    rec[os.path.basename(full)] = {"md5": md5, "time": time.strftime("%Y-%m-%d %H:%M"), "base": with_base, "final": final, "type": kind}
    if hito:   # 人が作った頁は点検から外した（その頁の NG の数も残す。人が目で見る）
        rec[os.path.basename(full)]["hito_pages"] = sorted(hito)
        rec[os.path.basename(full)]["hito_pages_ng"] = hito_ng
        rec[os.path.basename(full)]["note"] = "人が作った頁 %s は点検から外した" % pages_text(hito)
    json.dump(rec, open(path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("点検OKの印を書いた：", path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("--base", action="append", default=[])
    ap.add_argument("--type", choices=list(REQUIRED), default=None)
    ap.add_argument("--final", action="store_true")
    ap.add_argument("--no-shukei", action="store_true")
    ap.add_argument("--in-gaihi", action="store_true", help="集計表・温度差係数判定は外皮計算書のシートに入れる形（--final でも末尾の頁を求めない）")
    ap.add_argument("--prev")
    ap.add_argument("--allow-pages", default="")
    ap.add_argument("--hito-pages", default="", help="人が手で作った頁（表紙込み。2-11 や 2,3,5）。頁ごとの点検から外し、印に残す")
    ap.add_argument("--no-stamp", action="store_true", help="点検OKの印を書かない（試験用）")
    ap.add_argument("--kyuseki", action="append", default=[], help="延床の求積図（壁芯）の PDF。頁を限るときは <PDF>::3,4（31。01 の【必須】87）")
    ap.add_argument("--rimen", default="", help="立面図との照合（YAML。無ければ案件の .data/立面照合.yaml。66・67）")
    ap.add_argument("--no-rimen", default="", help="立面図と照合できない案件の理由（66・67 を見ない）")
    ap.add_argument("--no-kyuseki", default="", help="求積図が無い案件の理由（書けば 31 を見ない。作業記録にも書く）")
    ap.add_argument("--追加の点検", dest="tsuika", action="append", default=[],
                    help="事務所だけの点検の .py（中に tenken(doc, pdf_path, args) を書き、(NG の一覧, 注意の一覧) を返す）。何度でも渡せる")
    ap.add_argument("--png", help="頁の画像を出すフォルダ（目で見る用。%%TEMP%% の下に。案件フォルダには出さない）")
    a = ap.parse_args()
    if a.in_gaihi:
        a.no_shukei = True
    ng, warn = [], []
    doc = skip_cover(fitz.open(a.pdf), set_offset=True)
    allow = {int(x) - PAGE_OFFSET for x in a.allow_pages.split(",") if x.strip()}   # --allow-pages は表紙込みの頁
    hito = parse_pages(a.hito_pages)                       # 表紙込みの頁
    HITO.clear()
    HITO.update(hito)
    allow |= {p - PAGE_OFFSET for p in hito}               # 人が作った頁は元図面と照らさない

    # 1. 下絵がグレースケール（【必須】グレースケール・3.6）
    for b in a.base:
        bad = hl.color_pages(fitz.open(b))
        if bad:
            ng.append("元図面に色が残る頁（グレースケール版を作る）: %s %s" % (os.path.basename(b), bad[:10]))
    bad = [t for t in hl.color_pages(doc) if t[0] + PAGE_OFFSET not in hito]
    if bad:
        ng.append("拾い図の下絵に色が残る頁: %s" % bad[:10])
    if not a.base:
        warn.append("--base を渡していないので、注釈を除いた絵と元図面の照合をしていない")

    # 2. 線の太さ・作者・コメント・拾い表の頁・題名（3.3b・【必須】25・21）
    bad = [(t[0] + PAGE_OFFSET,) + tuple(t[1:]) for t in hl.check_widths(doc) if t[0] + PAGE_OFFSET not in hito]   # 頁は表紙込み
    if bad:
        ng.append("3.3b に無い線の太さ: %s%s" % (bad[:10], " ほか" if len(bad) > _LIM(10) else ""))
    bad = [(t[0] + PAGE_OFFSET,) + tuple(t[1:]) for t in hl.check_comments(doc) if t[0] + PAGE_OFFSET not in hito]
    if bad:
        ng.append("作者が決めた名前（環境変数 HIROI_AUTHOR）でない・コメント・ポップアップ: %s" % bad[:10])
    bad = [p + PAGE_OFFSET for p in hl.table_pages(doc) if p + PAGE_OFFSET not in hito]
    if bad:
        ng.append("「拾い表」の頁が入っている（拾い表は .data{B}途中 に）: 頁 %s".replace("{B}", chr(92)) % bad)
    bad = [p + PAGE_OFFSET for p in hl.title_missing(doc) if not sheet_kind(doc[p - 1]) and p + PAGE_OFFSET not in hito]
    if bad:
        ng.append("題名（14pt 以上）が四隅に無い頁: %s" % bad)

    # 3. 事務所の中の連絡事項（【必須】53）
    hits = cin.check(a.pdf, [])
    for pg, kind, text, found in hits:
        ng.append("事務所の中の連絡事項らしい文 p%d [%s] %s ← %s" % (pg - COVER, kind, text[:60], "・".join(found)))   # 元の PDF の頁 → _pg が表紙込みに直す

    # 4. 頁の種類（3.6：居室・開放部分の頁は戸建てでも必ず。非住宅は階高・天井高の頁）
    tl = titles(doc)
    # 57〜59（【必須】98・97）
    if not a.type and doc.page_count >= 3 and not any(re.search(r"高さ|階高|天井高", t or "") for t in tl):
        ng.append("57 高さの拾いの頁が無い（題名に 高さ・階高・天井高 のどれか。どの計算方法でも要る。【必須】98）")
    if COVER == 0:
        (ng if a.final else warn).append("58 表紙が無い（1枚目に拾い図の表紙を付ける。【必須】98）")
    for pi_, pg_ in enumerate(doc):
        units = set()
        for an_ in pg_.annots():
            c_ = an_.info.get("content") or ""
            if an_.type[1] == "FreeText" and c_.strip().startswith("凡例"):
                units |= set(re.findall(r"(?<![0-9])[1-9]0[1-9](?![0-9])", c_))
        if len(units) >= 3:
            warn.append("p%d 59 凡例に住戸が %d 戸：凡例の住戸がその階の住戸だけで、図の住戸と同じ順・平行かを目で見る（【必須】97）" % (pi_ + 1, len(units)))
    if a.type:
        joined = " | ".join(tl)
        for name, words in REQUIRED[a.type]:
            if not any(w in joined for w in words):
                ng.append("要る頁が無い：%s（題名に %s のどれか）" % (name, "・".join(words)))
        if a.final and a.type not in ("非住宅", "仕様基準併用"):
            tail = [t for t in tl if t]
            if a.type in ("共同住宅", "複合"):
                if not a.in_gaihi and (not tail or "温度差係数" not in tail[-1]):
                    ng.append("共同住宅は末尾に温度差係数判定の頁（05 の集計表）")
                if not a.no_shukei and not any(("集計表" in t or "算定表" in t) for t in tl[-4:]):
                    ng.append("集計表が拾い図の末尾（温度差係数の前）に無い")
            elif not a.no_shukei and not any(("集計表" in t or "算定表" in t) for t in tl[-3:]):
                ng.append("集計表が拾い図の末尾に無い（05 の集計表）")
        if a.final and a.in_gaihi:
            warn.append("--in-gaihi：集計表・温度差係数判定は外皮計算書のシートにあるので、拾い図の末尾の頁は見ていない（外皮計算書の側で見る）")
        elif a.final and a.no_shukei:
            warn.append("--no-shukei：集計表の頁は見ていない（集計表を作らない道。作業記録に理由の1行）")
    else:
        warn.append("--type を渡していないので、要る頁の種類を見ていない")

    # 7・8. 壁の頁の開口部の寸法（【必須】48・68）・名前と式の（ ）書き（49・39）
    oh, ph = paren_and_opening(doc)
    if oh:
        ng.append("7 壁の頁の開口部に寸法がある（【必須】48・68：壁の頁には開口部の寸法も番号の札も書かない）: %s%s" % (oh[:8], " ほか" if len(oh) > _LIM(8) else ""))
    if ph:
        warn.append("8 （ ）書きの候補 %d 件（【必須】49・39。場所の説明・室名の書き足しなら消す）: %s%s"
                    % (len(ph), "、".join(ph[:_LIM(12)]), " ほか" if len(ph) > _LIM(12) else ""))

    # 9. 備考の項目が文で終わっている（54）
    bs = bikou_sentences(doc)
    if bs:
        warn.append("9 備考の項目が文で終わっている候補 %d 件（【必須】54：「未算入」「（矩計図参照）」のように何をしたかで止める）: %s%s"
                    % (len(bs), "、".join(bs[:_LIM(12)]), " ほか" if len(bs) > _LIM(12) else ""))

    # 10. テラス・バルコニーなどの上下（開放部分の頁と照らした印）
    tu = terrace_updown(doc)
    if tu:
        ng.append("10 テラス・バルコニー・ポーチ・ピロティを描いた頁に、備考の「上下」の項目が無い（例「テラス1 上下：上 外気・下 開放部分（求積図）→ 未算入」。開放部分の頁と平面図で照らしてから書く）: %s" % "、".join(tu))

    # 11・12. 面積の式の箱の改行の形・図の中の寸法・参照数値の赤枠の位置（【必須】44）
    fl = formula_lines(doc)
    if fl:
        ng.append("11 面積の式の箱が決まった形でない（44 の改行の形：名前／1項ずつ改行（行末に＋）／＝合計か、96 の1行の形：凡例名 計算式＝答え。【必須】44・96）: %s%s"
                  % ("、".join(fl[:_LIM(8)]), " ほか" if len(fl) > _LIM(8) else ""))
    fd = formula_dims_in_drawing(doc)
    if fd:
        warn.append("11b 式の項の寸法が図の中に見当たらない（図の中の各長方形に寸法を書く。元図面の寸法なら赤枠）: %s" % "、".join(fd[:_LIM(8)]))
    lw, lo, lh = annot_layout(doc)
    if lw:
        warn.append("11c 文字の箱の行が箱の幅より長い（ビューアで折り返す。箱を広げるか言葉を短く。11c）: %s%s"
                    % ("、".join(lw[:_LIM(8)]), " ほか" if len(lw) > _LIM(8) else ""))
    if lo:
        ng.append("20〜25 文字の箱どうしが重なる（重ねない。混みあうときは引出線で離す。【必須】73・75）: %s%s"
                    % ("、".join(lo[:_LIM(8)]), " ほか" if len(lo) > _LIM(8) else ""))
    op = off_page(doc)
    if op:
        ng.append("25b 注釈が頁の外へはみ出す（頁を分けるか箱を小さく）: %s%s"
                  % ("、".join(op[:_LIM(8)]), " ほか %d 件" % (len(op) - 8) if len(op) > _LIM(8) else ""))
    if lh:   # NG（〜と～・斜めの札をそろえて、本当に隠す所だけが出るようにした）
        ng.append("11c 札が元図面の文字・寸法を隠す（隠さない所へずらし、離れたら引出線。11c）: %s%s"
                    % ("、".join(lh[:_LIM(10)]), " ほか %d 件" % (len(lh) - 10) if len(lh) > _LIM(10) else ""))
    ma = mark_alignment(doc)
    if ma:
        ng.append("12 参照数値の赤枠が数字からずれている（hl.word_boxes の枠で描く。逆向きの文字に注意）: %s%s"
                  % ("、".join(ma[:_LIM(8)]), " ほか" if len(ma) > _LIM(8) else ""))

    # 13〜19. 見た目の決まり（【必須】59〜70）と熱橋の長さの二重計上（02 の 2.9）
    cng, cwarn = hl.checkback_59_70(doc)
    c2, w2 = hl.checkback_72_80(doc)      # 20・22〜25. 【必須】72〜80（CAD求積の説明の枠・床の種類の札・説明の箱の数・白地・住戸の色）
    cng, cwarn = cng + c2, cwarn + w2
    if cng:
        ng.append("13〜25 見た目の決まりの形でない（【必須】59〜80・熱橋は 02 の 2.9）: %s%s" % ("、".join(cng[:_LIM(12)]), " ほか %d 件" % (len(cng) - 12) if len(cng) > _LIM(12) else ""))
    if cwarn:
        warn.append("13〜25 見た目の決まりの候補（目で見て判断。【必須】59〜80）: %s%s" % ("、".join(cwarn[:_LIM(12)]), " ほか" if len(cwarn) > _LIM(12) else ""))

    # 26〜29. 面積・高さの頁の見た目（【必須】82〜85・89）
    eng, ewarn = checkback_1208b(doc)
    if eng:
        ng.append("26〜29 面積・高さの頁の見た目（【必須】82〜85）: %s%s" % ("、".join(eng[:_LIM(12)]), " ほか %d 件" % (len(eng) - 12) if len(eng) > _LIM(12) else ""))
    if ewarn:
        warn.append("26〜29 面積・高さの頁の見た目の候補: %s" % "、".join(ewarn[:_LIM(12)]))
    # 30. 寸法の札の引出線（【必須】86）・32. 引出線の交差（90）
    lc = leaders_check(doc)
    if lc:
        ng.append("引出線（30。【必須】86）: %s%s" % ("、".join(lc[:_LIM(12)]), " ほか %d 件" % (len(lc) - 12) if len(lc) > _LIM(12) else ""))
    xc = leader_cross_check(doc)
    if xc:
        ng.append("引出線の交差（32。【必須】90）: %s%s" % ("、".join(xc[:_LIM(12)]), " ほか %d 件" % (len(xc) - 12) if len(xc) > _LIM(12) else ""))
    # 事務所だけの点検（--追加の点検 <.py>）。一般の点検に足すだけで、一般の点検は外せない
    for tp in a.tsuika:
        try:
            import importlib.util as _ilu
            _sp = _ilu.spec_from_file_location("tsuika_%d" % abs(hash(tp)), tp)
            _mod = _ilu.module_from_spec(_sp)
            _sp.loader.exec_module(_mod)
            _ng, _wn = _mod.tenken(doc, a.pdf, a)
            ng += ["（追加の点検 %s）%s" % (os.path.basename(tp), x) for x in (_ng or [])]
            warn += ["（追加の点検 %s）%s" % (os.path.basename(tp), x) for x in (_wn or [])]
        except Exception as ex:
            ng.append("追加の点検 %s を動かせない：%s" % (tp, str(ex)[:80]))
    # 43. 引出線がほかのテキストボックスの上を通らない（【必須】92）
    oc = leader_over_text_check(doc)
    if oc:
        ng.append("引出線がテキストボックスの上を通る（43。【必須】92）: %s%s" % ("、".join(oc[:_LIM(12)]), " ほか %d 件" % (len(oc) - 12) if len(oc) > _LIM(12) else ""))
    # 45〜47. 頁の組み立てと札の書き方（【必須】93）
    for m_ in page_layout_checks(doc, warn):
        ng.append(m_)
    # 48・49. 真北の線・高さの矢印は赤（【必須】94）・高さの札も赤・札の字は矢印と平行
    for m_ in north_height_checks(doc, warn) + height_label_checks(doc):
        ng.append(m_)
    # 61. 図・式に出てくる部位の番号が凡例にある（【必須】99）
    ng += legend_name_checks(doc)
    # 62・63. 算定式の箱の答えは赤・説明の行を書かない（【必須】96）
    _n62, _w62 = formula_box_checks(doc)
    ng += _n62
    warn += _w62
    # 50. 凡例の線は色のある色（【必須】95）
    for m_ in legend_color_checks(doc):
        ng.append(m_)
    # 51〜53. 位置は図面・式は「凡例名 計算式＝答え」・禁止の言葉（【必須】96）
    _n96, _w96 = rule96_checks(doc)
    ng += _n96
    warn += _w96
    # 54〜56. 凡例を方位で分けたら図の中に方位を書かない・ふちのある箱は白地・開口部の頁を作らない（【必須】98・71）
    ng += rule98_checks(doc)
    # 64. 空欄の札（拾い図に空欄を残さない）
    ng += blank_label_checks(doc)
    # 65. 1階の床が GL より低いとき、外壁の高さは GL から（02 の 2.2）
    _n65, _w65 = gl_origin_checks(doc)
    ng += _n65
    warn += _w65
    # 68. 天井断熱なら、いちばん上の外壁は天井まで（02 の 2.2）
    _n68, _w68 = ceiling_top_checks(doc) if a.type != "非住宅" else ([], [])
    ng += _n68
    warn += _w68
    # 60. 屋根・勾配の式の寸法が図の中にあるか（【必須】96。注意）
    warn += slope_dims_check(doc)
    # 33〜42. 相談役の確認項目（【必須】91）
    sn, sw = soudan_1208(doc, a.pdf, a.type)
    if sn:
        ng.append("相談役の確認項目（33〜42。【必須】91）: %s%s" % ("、".join(sn[:_LIM(12)]), " ほか %d 件" % (len(sn) - 12) if len(sn) > _LIM(12) else ""))
    if sw:
        warn.append("相談役の確認項目の候補（33〜42）: %s" % "、".join(sw[:_LIM(12)]))
    # 31. 床の寸法と延床の求積図（壁芯）（【必須】87）
    has_floor = any((("床" in _title_of(doc, pg_)) or ("面積" in _title_of(doc, pg_))) for pg_ in doc)
    if a.kyuseki:
        ks = []
        for k in a.kyuseki:
            path, _, pp = k.partition("::")
            ks.append((path, {int(x) for x in pp.split(",") if x.strip()} or None))
        kn, kw = kabeshin_check(doc, ks)
        if kn:
            ng.append("床の寸法が延床の求積図（壁芯）とそろわない（31。【必須】87）: %s" % "、".join(kn[:_LIM(12)]))
        if kw:
            warn.append("床の寸法の候補（31）: %s" % "、".join(kw[:_LIM(12)]))
    elif has_floor and not a.no_kyuseki:
        ng.append("31 床・面積の頁があるのに --kyuseki（延床の求積図＝壁芯の PDF）を渡していない（求積図が無い案件は --no-kyuseki \"理由\"）")
    # 66・67. 吹抜の上部・セットバックの外壁と立面図との照合（02 の 2.3）
    if a.type != "仕様基準併用":
        _n66, _w66 = rimen_checks(doc, a.rimen or case_rimen(a.pdf), a.no_rimen)
        ng += _n66
        warn += _w66

    # 5. 注釈を除いた絵が元図面の頁と同じ（3.6。注釈でない描き込みが混ざっていない）
    if a.base:
        base_r = []
        for b in a.base:
            bd = fitz.open(b)
            base_r += [render(p) for p in bd]
        for i, page in enumerate(doc):
            if (i + 1) in allow:
                continue
            r = render(page)
            if blank(r[2]) or sheet_kind(page, titled_ok=True):
                continue          # 新しく作った白紙の頁（集計表・表）は注釈だけで描く
            best = min((diff(r, x) for x in base_r), default=999)
            if best > 2.0:
                ng.append("頁 %d：注釈を除いた絵が元図面のどの頁とも合わない（差 %.1f。注釈でない描き込み・下絵の取り違え。CAD を焼き込んだ頁なら --allow-pages）" % (i + 1, best))

    # 6. 大きさ・前の版との比べ（3.4：白紙の頁が残る・フォントが膨らむ）
    mb = os.path.getsize(a.pdf) / 1e6
    if mb > MAX_MB:
        ng.append("ファイルが大きい %.1f MB（drop_tmp_page・subset_yu_only を確かめる。3.4）" % mb)
    if a.prev:
        pd = skip_cover(fitz.open(a.prev))   # 番号は今の版で決めた PAGE_OFFSET のまま
        pmb = os.path.getsize(a.prev) / 1e6
        if pd.page_count != doc.page_count:
            warn.append("頁の数が前の版と違う %d → %d（足した・消した頁が意図どおりか）" % (pd.page_count, doc.page_count))
        if pmb and (mb / pmb > 1.8 or mb / pmb < 0.5):
            warn.append("大きさが前の版から大きく変わった %.1f → %.1f MB" % (pmb, mb))

    if a.png:
        os.makedirs(a.png, exist_ok=True)
        for i, page in enumerate(doc):
            page.get_pixmap(dpi=70).save(os.path.join(a.png, "p%02d.png" % (i + 1 + PAGE_OFFSET)))
        print("画像を出した:", a.png)
    print("頁ごとの題名：")
    for i, t in enumerate(tl):
        print("  %2d  %s" % (i + 1 + PAGE_OFFSET, t or "（題名なし）"))
    ng[:] = [_pg(x) for x in ng]
    warn[:] = [_pg(x) for x in warn]
    hito_ng = hito_warn = 0
    if hito:
        ng[:], hito_ng = drop_pages(ng, hito)
        warn[:], hito_warn = drop_pages(warn, hito)
        print("人が作った頁で外した（--hito-pages %s）：NG %d 件・注意 %d 件" % (pages_text(hito), hito_ng, hito_warn))
    for w in warn:
        print("注意", w)
    if ng:
        print("NG", os.path.basename(a.pdf))
        for n in ng:
            print("  -", n)
        print("直してから出す（「できた」と言わない）。決まりの場所は references/01_拾い図の作り方.md（3.3・3.3b・3.6）。")
        print("まとめ：NG %d 件・注意 %d 件" % (len(ng), len(warn)))
        return 1
    print("OK", os.path.basename(a.pdf), "（%d 頁・%.1f MB）" % (doc.page_count, mb))
    # 点検 OK の印：案件の .data に拾い図の MD5 を書く（「できた」と知らせる前に、この印と最新の PDF を比べられるように）。
    try:
        # 印は全部の点検（--base と --type あり）をしたときだけ書く
        if a.base and a.type and not a.no_stamp:
            stamp_ok(a.pdf, True, a.final, a.type, hito, hito_ng)
        elif not a.no_stamp:
            print("（--base と --type が無いので点検OKの印は書かない）")
    except Exception as e:  # 印が書けなくても点検の結果は変えない
        print("（点検OKの印を書けなかった：%s）" % e)
    print("このあと：画像にして重なり・読みやすさを目で見る（3.6 の 5）。hiroi_walls.py で壁が読めるか。")
    print("まとめ：NG 0 件・注意 %d 件（注意で通すものは、直さない理由を確認の記録に書く）" % len(warn))
    return 0


if __name__ == "__main__":
    sys.exit(main())
