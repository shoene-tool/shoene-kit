# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""集計表入力.yaml から、オリジナルの外皮計算書（Excel。式が残る）を作り、印刷した形の PDF にする。

使い方:
  python -I gaihi_keisansho.py tsukuru <集計表入力.yaml> <外皮計算書.xlsx>     Excel を作る（同名があれば止まる）
  python -I gaihi_keisansho.py pdf <外皮計算書.xlsx> <外皮計算書.pdf>          Excel で計算し直して PDF にし、UA・ηAC・判定を出す
  python -I gaihi_keisansho.py tsukuru <yaml> <xlsx> --pdf <pdf>              続けて PDF も
  python -I gaihi_keisansho.py tsukuru <yaml> <xlsx> --moushiokuri <申し送りシート_外皮計算.xlsx>
      （申し送りは、指定が無ければ yaml から上へ4段までの 申し送りシート_外皮計算.xlsx を読む。雛形は moushiokuri_sheet.py tsukuru）
  （pdf は表紙の 物件名・建築地・地域の区分・設計者・作成日 が空なら止まる。下書きで出すときだけ --shitagaki）

できるもの:
  - 1頁目（表紙の中身と結果一覧・基準値と判定）・部位別の熱貫流率（熱橋も）・部位リスト（構造ごと・基礎）・開口部リスト・住戸ごとの計算書。
  - 計算は Excel の式（評価方法2024 の性能基準の計算方法。丸めも同じ）。PDF は使ったシート・使った行だけ。
    住戸ごとの計算書は A3 横、ほかは A4 縦。白黒・游ゴシック。太字は計算に使う最終の U・ψ・ηd の値だけ。全部の頁に題名。
  - PDF には Microsoft Excel が要る（Excel で計算し直してから印刷する）。

決まり:
  - U・η・ψ が空の部位は空のまま（推測で埋めない）。計算書の右端に × が出て、判定は「確認」になる。
  - 仕様に層（材料・λ・厚さ）を書けば、部位リストで U を計算する。書かなければ U の値を「部位の U」の欄に入れ、参照元を右に書く。
  - 木造の部位に層を書くときは、熱橋部（柱・間柱・たる木など。断熱材のところを木材に置きかえた層）も書く（無いと止める）。
      例 木造外壁: {層: [[...], [高性能グラスウール16K, 0.038, 105], ...], 熱橋部: [[...], [天然木材, 0.12, 105], ...], 面積比率: [0.83, 0.17]}
      面積比率（一般部・熱橋部）を書かなければ、木造軸組の面積比率法の値（外壁 0.83・0.17／屋根 0.86・0.14／天井 0.87・0.13）を入れて要確認に出す。床は書く。
  - 開口部の記号（AW・AD・WD・PW など。1字目は材料、2字目は窓 W・ドア D）と、種類・枠が食い違えば要確認に出す。
  - 表紙の 建築地・設計者（資格・登録番号・氏名・住所）・作成日 は、集計表入力の「表紙:」（無ければ「基本情報:」）から入れる。
    無ければ案件の .data/書類入力データ.md の同じ名前の行（「建築地：…」など）から。作成日が無ければ今日。
    それでも空の欄は「要確認」に出す（計算表紙の様式＝確認申請書の設計者と同じものを入れる。推測で埋めない）。
  - 集計表入力の書き方は gaihi_build.py と同じ（同じ読み方 parse を使う）。仕様には次も書ける：
      構造: RC造／鉄骨造／木造（無ければ 基本情報 の構造）　外気側: 外気／通気層／小屋裏／床下　層: [[材料, λ, 厚さmm], ...]
  - 壁は 長さ・高さ（計算書で 幅×高さ）か、面積（CAD求積の面積をそのまま。出どころに求積図の頁を書く）。
  - 熱橋: [{住戸, 階, 方位, 形状No.（①-0〜⑱-2）か 仕様（ψ を書くとき）, 長さ（数か [数, ...]）, 按分, C, 出どころ,
           場所, 種類, 断熱の補強, 図面}]（場所・種類・断熱の補強は熱橋リストの C・D・E 列に入る。図面は補強の寸法の根拠の図面（例 矩計図）で、参照元に出る。同じ仕様名では最初に書いた値。仕様: に書いてもよい）
      RC 造等の構造熱橋部は形状No. で熱橋一覧の ψ を引く（仕様名は「熱橋①-1」）。表に無い ψ は 仕様: に psi を書いて 仕様 で指す。
  - 住戸: [{住戸, 外皮ルート（性能／仕様）, 仕様基準のルート（熱貫流率／断熱材の熱抵抗）, 住戸タイプ名, 構造熱橋部: {有無, 施工法, 範囲, R}}]
      書かない住戸は 申し送りシート_外皮計算.xlsx の住戸一覧（同じ住戸名）から。どちらにも無ければ性能。
      仕様の住戸は計算書を作らず、シート「仕様基準」に部位・開口部を入れる（共同住宅で性能と仕様の住戸がまざってもよい）。
      仕様には 施工法・断熱材・λ・厚さ・R・外装材の熱抵抗（鉄骨造の充填断熱の壁）・部位区分 も書ける。開口部には ひさし: あり。
  - 開口部の η は窓の値（ηd。枠を含み、付属部材なし）として「ηd入力」に入れる。
    ガラスの値しか無いときは η ではなく ηg と 枠（木製・樹脂製／複合・金属製）を書く（ηd＝ηg×0.72 か 0.8。表2.3.3.1）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（openpyxl など）がユーザーの場所に入っていても、python -I で読めるように
import datetime
import json
import os
import re
import subprocess
import sys

import yaml

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import gaihi_build as gb  # noqa: E402
import gaihi_hinagata as gh  # noqa: E402
import hidden_desk  # noqa: E402  見えないデスクトップで Office を動かす（「発行中…」の窓を出さない）
import sou_zu  # noqa: E402  部位の参考図

HOI_EN = {"北": "N", "北東": "NE", "東": "E", "南東": "SE", "南": "S", "南西": "SW", "西": "W", "北西": "NW"}


def kouzou(name):
    s = str(name or "")
    if "木" in s:
        return "木造"
    if "鉄骨" in s or s.upper().startswith("S"):
        return "鉄骨造"
    if "RC" in s.upper() or "鉄筋" in s:
        return "RC造"
    return ""


# 外皮計算書の形の版（見た目・頁・欄を変えたら上げる）。作った Excel の文書のキーワードに印を入れ、
# 更新のあとの片付け（seiri.gaihi_katachi）が、印の無い・古い外皮計算書を「作り直しが要る」と知らせる
GAIHI_FORM = "1.0.14"
GAIHI_MARK = "shoene-gaihi-form:"


def gaihi_form_of(path):
    """外皮計算書（xlsx）の形の版。印が無ければ空。"""
    try:
        import openpyxl
        kw = openpyxl.load_workbook(path, read_only=True).properties.keywords or ""
    except Exception:
        return ""
    m = re.search(re.escape(GAIHI_MARK) + r"([0-9.]+)", kw)
    return m.group(1) if m else ""


def sheet_mismatch(units, uinfo, mo, kihon_kouzou):
    """申し送りシートに書いてある値（空でないもの）と、計算書に使う値（集計表入力の 住戸:・基本の構造）が違う所。
    集計表入力の値がシートより先に使われるので、黙って食い違わないように止める。[(住戸, 項目, シート, 計算書)]"""
    out = []
    for u in units:
        x, m = uinfo.get(u) or {}, mo.get(u) or {}
        for k in ("外皮ルート", "仕様基準のルート", "住戸タイプ名"):
            sv, yv = str(m.get(k) or "").strip(), str(x.get(k) or "").strip()
            if sv and yv and sv != yv:
                out.append((u, k, sv, yv))
        sk, yk = kouzou(m.get("構造")), kouzou(kihon_kouzou)
        if sk and yk and sk != yk:
            out.append((u, "構造", str(m.get("構造")), str(kihon_kouzou)))
    return out


COVER = [("D8", "建築地", ("建築地", "建設地", "建築場所")), ("D13", "設計者　資格", ("設計者資格", "設計者の資格")),
         ("D14", "設計者　登録番号", ("設計者登録番号", "設計者の登録番号")), ("D15", "設計者　氏名", ("設計者氏名", "設計者の氏名", "設計者")),
         ("D17", "作成日", ("作成日",)), ("D19", "設計者　住所", ("設計者住所", "設計者の住所"))]
COVER_MUST = [("D7", "物件名"), ("D8", "建築地"), ("D9", "地域の区分"), ("D13", "設計者　資格"), ("D14", "設計者　登録番号"),
              ("D15", "設計者　氏名"), ("D19", "設計者　住所"), ("D17", "作成日")]


def shorui_data(yaml_path):
    """案件の .data/書類入力データ.md（yaml から上へ4段まで探す）の「名前：値」を dict で返す"""
    d = os.path.dirname(os.path.abspath(yaml_path))
    for _ in range(5):
        f = os.path.join(d, ".data", "書類入力データ.md")
        if os.path.exists(f):
            out = {}
            for ln in open(f, encoding="utf-8", errors="ignore"):
                m = re.match(r"^[\s\-・*|]*([^:：|]+?)\s*[:：|]\s*(.+?)\s*\|?\s*$", ln)
                if m and m.group(2).strip():
                    out.setdefault(m.group(1).strip().replace(" ", "").replace("　", ""), m.group(2).strip())
            return out
        d = os.path.dirname(d)
    return {}


MO_NAMES = ("申し送りシート_外皮計算.xlsx", "申し送り_外皮計算.xlsx")   # 前の名前も読む
MO_PARTS = {"屋根": "屋根", "天井": "天井", "外壁": "壁", "外気に接する床": "床（外気に接する部分）", "その他の床": "床（その他の部分）",
            "基礎壁・土間床外周": "基礎壁"}


def find_moushiokuri(yaml_path):
    """案件フォルダ直下の 申し送りシート_外皮計算.xlsx（前の名前 申し送り_外皮計算.xlsx も。yaml から上へ4段まで探す）。無ければ None"""
    d = os.path.dirname(os.path.abspath(yaml_path))
    for _ in range(5):
        for nm in MO_NAMES:
            f = os.path.join(d, nm)
            if os.path.exists(f):
                return f
        d = os.path.dirname(d)
    return None


def read_moushiokuri(path):
    """申し送りシート_外皮計算.xlsx を読む。{住戸名: {外皮ルート, 仕様基準のルート, 住戸タイプ名, 構造, 断熱工法（壁）, …, 断熱材: {部位: (材料, 厚さ)}}}。
    項目のシートは、個別入力が ☑ の行はその行の値、☑ でない行は6行目（共通入力）の値（申し送りシートの書き方どおり）。7行目（記入例）は読まない。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=False)
    out = {}
    ws = wb["住戸一覧"]
    order = []
    for r in range(8, ws.max_row + 1):
        name = ws[f"A{r}"].value
        if name in (None, ""):
            continue
        name = str(name).strip()
        order.append((r, name))
        out[name] = {"外皮ルート": str(ws[f"B{r}"].value or "").strip(), "仕様基準のルート": str(ws[f"C{r}"].value or "").strip(),
                     "住戸タイプ名": str(ws[f"D{r}"].value or "").strip(), "申し送り": str(ws[f"E{r}"].value or "").strip(), "断熱材": {}}

    def val(sh, col, r):
        v = sh[f"{col}{r}"].value if str(sh[f"B{r}"].value or "").strip() == "☑" else sh[f"{col}6"].value
        return "" if v is None or (isinstance(v, str) and v.startswith("=")) else (v.strip() if isinstance(v, str) else v)
    for sname in ("構造", "熱橋"):
        if sname not in wb.sheetnames:
            continue
        sh = wb[sname]
        heads = {sh.cell(5, c).value: CLx(c) for c in range(3, sh.max_column + 1) if sh.cell(5, c).value}
        for r, name in order:
            for h, col in heads.items():
                out[name][h] = val(sh, col, r)
    if "断熱仕様" in wb.sheetnames:
        sh = wb["断熱仕様"]
        for c in range(3, sh.max_column + 1, 2):
            h = str(sh.cell(5, c).value or "")
            part = h.split("：")[0]
            if part not in MO_PARTS:
                continue
            for r, name in order:
                m, t = val(sh, CLx(c), r), val(sh, CLx(c + 1), r)
                if m not in ("", None) or t not in ("", None):
                    out[name]["断熱材"][MO_PARTS[part]] = (m, t)
    wb.close()
    return out


def CLx(c):
    from openpyxl.utils import get_column_letter
    return get_column_letter(c)


def shiyou_kouzou(sp, name, base):
    """仕様基準のシートの「構造」の欄（鉄筋コンクリート造等・木造軸組構法・木造枠組壁工法・鉄骨造）"""
    raw = str(sp.get("構造") or "")
    st = kouzou(raw) or kouzou(name) or base or "木造"
    if st == "RC造":
        return "鉄筋コンクリート造等"
    if st == "鉄骨造":
        return "鉄骨造"
    return "木造枠組壁工法" if ("枠組" in raw or "2x4" in raw.lower() or "ツーバイ" in raw) else "木造軸組構法"


def koumoku(d, keys, extra):
    """表紙の値を 表紙: → 基本情報: → 設計者: {資格・登録番号・氏名} → 書類入力データ の順で探す"""
    for sec in (d.get("表紙") or {}, d.get("基本情報") or {}):
        for k in keys:
            if sec.get(k) not in (None, ""):
                return sec[k]
        ds = sec.get("設計者")
        if isinstance(ds, dict):
            for k in keys:
                kk = k.replace("設計者の", "").replace("設計者", "")
                if kk and ds.get(kk) not in (None, ""):
                    return ds[kk]
    for k in keys:
        if extra.get(k):
            return extra[k]
    return None


# 木造軸組の面積比率法（一般部・熱橋部）。面積比率: を書かないときに使う
HIRITSU = {"外壁": (0.83, 0.17), "屋根": (0.86, 0.14), "天井": (0.87, 0.13)}
# 建具の記号：1字目は材料（A アルミ・S スチール・W 木・P 樹脂）、2字目は種類（W 窓・D ドア）
KIGOU_ZAI = {"A": "金属", "S": "金属", "W": "木", "P": "樹脂"}


def kigou_check(code, kind, frame):
    """開口部の記号と種類・枠が食い違っていないか。食い違いの文のリスト"""
    m = re.match(r"([ASWP])([WD])", str(code or "").upper())
    if not m:
        return []
    out = []
    if m.group(2) == "D" and kind != "ドア":
        out.append(f"記号は D（ドア）なのに種類が {kind}")
    if m.group(2) == "W" and kind == "ドア":
        out.append("記号は W（窓）なのに種類がドア")
    zai = KIGOU_ZAI[m.group(1)]
    if frame == "木製・樹脂製" and zai == "金属":
        out.append(f"記号の {m.group(1)}（金属の建具）なのに枠が木製・樹脂製")
    if frame == "複合・金属製" and zai in ("木", "樹脂") and m.group(2) == "W" and m.group(1) == "W":
        out.append("記号の W（木の建具）なのに枠が複合・金属製")
    if frame == "複合・金属製" and m.group(1) == "P":
        out.append("記号の P（樹脂の建具）なのに枠が複合・金属製")
    return out


def waku(s):
    s = str(s or "")
    if "木" in s or "樹脂" in s and "複合" not in s:
        return "木製・樹脂製"
    if "金属" in s or "アルミ" in s or "複合" in s:
        return "複合・金属製"
    return ""


def tsukuru(yaml_path, out, moushiokuri=None):
    if os.path.exists(out):
        sys.exit(f"保存先が既にある（上書きしない。_v2 を付ける）: {out}")
    d = yaml.safe_load(open(yaml_path, encoding="utf-8")) or {}
    kihon, spec, opn, walls, floors, roofs, perims = gb.parse(d)
    if gb.errors:
        print("誤り:")
        for e in gb.errors:
            print("  " + e)
        sys.exit("誤りを直してから作る（gaihi_build.py --check と同じ誤り）")
    bridges = []
    for i, g in enumerate(d.get("熱橋") or []):
        where = f"熱橋 {i + 1} 行目"
        code = str(g.get("形状No.") or g.get("形状No") or "").strip()
        name = g.get("仕様") or (("熱橋" + code) if code else "")
        if not name:
            gb.errors.append(f"{where}: 形状No. も 仕様 も無い")
            continue
        if code and code not in gh.netsukyo_psi():
            gb.errors.append(f"{where}: 形状No. {code} が熱橋一覧に無い（①-0〜⑱-2。構造熱橋部が生じない組み合わせは入れない）")
        ls = g.get("長さ")
        ls = ls if isinstance(ls, list) else [ls]
        vals = [gb.num(x, where + " 長さ") for x in ls]
        if any(v is None for v in vals):
            gb.errors.append(f"{where}: 長さが無い")
            continue
        bridges.append(dict(g, _code=code, _name=name, _L=round(sum(vals), 3), _C=gb.num(g.get("C", 1.0), where + " C"),
                            _r=gb.num(g.get("按分"), where + " 按分")))
        if g.get("方位") not in HOI_EN:
            gb.notes.append(f"{where}: 方位が無い（日射は「なし」にした。外壁の熱橋なら方位を書く）")
    if gb.errors:
        print("誤り:")
        for e in gb.errors:
            print("  " + e)
        sys.exit("誤りを直してから作る")
    units = []
    for x in walls + floors + roofs + perims + bridges + list(d.get("住戸") or []):
        u = str(x.get("住戸", "A"))
        if u not in units:
            units.append(u)
    units = units or ["A"]
    # ---- 外皮ルート（住戸ごと。性能＝計算書で UA・ηAC／仕様＝シート「仕様基準」）。集計表入力の 住戸: → 申し送り_外皮計算.xlsx の住戸一覧 ----
    mo_path = moushiokuri or find_moushiokuri(yaml_path)
    mo = read_moushiokuri(mo_path) if mo_path else {}
    if mo_path:
        print("申し送り:", mo_path)
    uinfo = {}
    for x in d.get("住戸") or []:
        uinfo[str(x.get("住戸", "A"))] = x
    for u, k, sv, yv in sheet_mismatch(units, uinfo, mo, kihon.get("構造")):
        gb.errors.append(f"住戸 {u}: 申し送りシートの{k}「{sv}」と、計算書に使う値「{yv}」が違う（どちらが正しいか担当の方に聞き、"
                         "シートか集計表入力を直してから作る）")
    routes = {}
    for u in units:
        x, m = uinfo.get(u) or {}, mo.get(u) or {}
        kei = str(x.get("外皮ルート") or m.get("外皮ルート") or "性能").strip()
        if kei not in ("性能", "仕様"):
            gb.errors.append(f"住戸 {u}: 外皮ルート「{kei}」は 性能 か 仕様")
            continue
        if kei == "仕様":
            rt = str(x.get("仕様基準のルート") or m.get("仕様基準のルート") or "").strip()
            if rt not in gh.ROUTES:
                gb.notes.append(f"住戸 {u}: 外皮ルートが仕様なのに、仕様基準のルート（熱貫流率／断熱材の熱抵抗）が空か違う（シートの判定は「ルートを選ぶ」）")
                rt = ""
            routes[u] = rt
    if gb.errors:
        print("誤り:")
        for e in gb.errors:
            print("  " + e)
        sys.exit("誤りを直してから作る")
    wb, shape = gh.make(units, routes)
    base = kouzou(kihon.get("構造"))

    # ---- 表紙 ----
    cov = wb["表紙"]
    cov["D7"] = d.get("案件", "")
    cov["D9"] = gb.num(kihon.get("地域区分"), "地域区分")
    if cov["D9"].value is not None:
        cov["D9"] = int(cov["D9"].value)
    cov["D10"] = kihon.get("構造", "")
    tk = str(kihon.get("建て方") or "")
    if tk:
        cov["D12"] = "一戸建て" if "一戸建" in tk else "共同住宅等"
    elif routes:
        gb.notes.append("表紙の「建て方」が空（基本情報 の 建て方。仕様基準の基準値を引けない）")
    extra = shorui_data(yaml_path)
    for ref, label, keys in COVER:
        v = koumoku(d, keys, extra)
        if v is None and ref == "D17":
            v = datetime.date.today().strftime("%Y年%m月%d日")
        if v is not None:
            cov[ref] = v.strftime("%Y年%m月%d日") if isinstance(v, datetime.date) else v
        else:
            gb.notes.append(f"表紙の「{label}」が空（集計表入力の 表紙: か .data/書類入力データ.md に書く。PDF は空のままでは作らない）")
    kei = koumoku(d, ("軽微変更", "直した所"), {})
    if kei:
        cov["D18"] = kei

    # ---- 部位リスト（使った仕様だけ。使い方から部位種別と外気側を決める） ----
    use = {}
    for w in walls:
        use.setdefault(w.get("仕様"), ("外壁", "外気"))
    for f in floors:
        if f["区分"] in ("床断熱", "外気床") and f.get("仕様"):
            use.setdefault(f["仕様"], ("床", "外気" if f["区分"] == "外気床" or (f["_C"] or 0) >= 1 else "床下"))
    for g in roofs:
        if g.get("仕様"):
            kind = "天井" if g.get("種別") == "天井" else "屋根"
            use.setdefault(g["仕様"], (kind, "小屋裏" if kind == "天井" else "外気"))
    count = {"RC造": 0, "鉄骨造": 0, "木造": 0}

    def zu(ws, layers, col, row, wall=False, floor=False, w=sou_zu.ZU_W):
        # 部位の参考図（sou_zu.py）を層の表の右に、どの部位も同じ大きさで貼る。描けなければ注に書く
        if not layers:
            return
        data = sou_zu.png([(x[0], x[2] if len(x) > 2 else None) for x in layers[:gh.NL]], wall, floor)
        if data is None:
            gb.notes.append("参考図：PyMuPDF が無いので部位リストに参考図を入れていない（python -m pip install pymupdf）")
            return
        sou_zu.xl_fixed(data, ws, col, row, w, round(sou_zu.ZU_H * w / sou_zu.ZU_W))
    def tsuki(lays):
        # 通気層の層の位置（無ければ -1）。通気層があれば、外気側を「通気層」（Rse は室内側と同じ値）にし、
        # 通気層とそれより外の層は R に入れない（評価方法：通気層より外の層は熱抵抗に含めない）
        ix = [j for j, x in enumerate(lays[:gh.NL]) if "通気層" in str(x[0] if x else "")]
        return ix[-1] if ix else -1
    SOTO = "通気層より外（除外）"
    for name, (kind, out_side) in use.items():
        if not name:
            continue
        sp = spec.get(name) or {}
        st = kouzou(sp.get("構造")) or kouzou(name) or base or "木造"   # 仕様名に RC・鉄骨・木 があればそれ（木造の家の RC の基礎壁など）
        count[st] += 1
        k = count[st]
        if k > gh.NB:
            gb.notes.append(f"部位リスト_{st}: 部位が {gh.NB} を超えた（{name} は入れていない）")
            continue
        src = str(sp.get("出どころ", "") or "")
        layers = sp.get("層") or []
        u = gb.num(sp.get("U"), f"仕様 {name} の U")
        if st == "木造":
            ws = wb["部位リスト_木造"]
            b = gh.B0 + (k - 1) * gh.WBH
            v = b + 1
            ws[f"B{v}"], ws[f"D{v}"], ws[f"F{v}"] = name, kind, sp.get("外気側") or out_side
            hb = sp.get("熱橋部") or []
            ti, tj = tsuki(layers), tsuki(hb)
            if layers and not hb:
                gb.errors.append(f"仕様 {name}: 木造は熱橋部（柱・間柱・たる木など）の層も書く（例 熱橋部: [[天然木材, 0.12, 105], ...]。"
                                 "一般部の断熱材のところを木材に置きかえた層）")
            for j, lay in enumerate(layers[:gh.NL]):
                r = b + 4 + j
                ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"J{r}"] = lay[0], (None if j <= ti else lay[1]), lay[2], (SOTO if j <= ti else src)
            for j, lay in enumerate(hb[:gh.NL]):
                r = b + 4 + j
                ws[f"F{r}"], ws[f"G{r}"], ws[f"H{r}"] = lay[0], (None if j <= tj else lay[1]), lay[2]
                if j >= len(layers):
                    ws[f"J{r}"] = SOTO if j <= tj else src
            if max(ti, tj) >= 0:
                ws[f"F{v}"] = "通気層"
                gb.notes.append(f"仕様 {name}: 通気層があるので、外気側を通気層（Rse は室内側と同じ値）にし、通気層より外の層は R に入れていない")
            if layers:
                aa = b + 3 + gh.NL + 5
                hi = sp.get("面積比率")
                if hi:
                    a1, a2 = gb.num(hi[0], f"仕様 {name} の面積比率"), gb.num(hi[1], f"仕様 {name} の面積比率")
                    how = str(sp.get("面積比率の出どころ") or src)
                else:
                    a1, a2 = HIRITSU.get(kind, (None, None))
                    how = "面積比率法"
                    if a1 is None:
                        gb.errors.append(f"仕様 {name}: 面積比率（一般部・熱橋部）を書く（例 面積比率: [0.85, 0.15]）")
                    else:
                        gb.notes.append(f"仕様 {name}: 面積比率を書いていないので、木造軸組の面積比率法の値（{a1}・{a2}）を入れた（枠組壁工法など工法が違えば 面積比率: を書く）")
                if a1 is not None:
                    ws[f"E{aa}"], ws[f"I{aa}"] = a1, a2
                    ws[f"J{aa}"] = f'=IF(ABS(SUM(E{aa},I{aa})-1)>0.0001,"比率の合計が 1 でない","{how}")'
                ws[f"H{v}"] = "面積比率法" + (f"・{sp['施工法']}" if sp.get("施工法") else "")
            zu(ws, layers, "K", b + 4, "壁" in str(kind), "床" in str(kind))   # 壁は層を縦に並べる
            if u is not None and not layers:
                ua = b + 3 + gh.NL + 7                         # メーカー資料などの U は部位の U の欄に入れ、参照元を右に
                ws[f"E{ua}"], ws[f"J{ua}"] = u, src
        else:
            ws = wb["部位リスト_" + st]
            b = gh.B0 + (k - 1) * gh.BH
            v = b + 1
            ws[f"B{v}"], ws[f"C{v}"], ws[f"D{v}"] = name, kind, sp.get("外気側") or out_side
            ti = tsuki(layers)
            if sp.get("施工法"):
                ws[f"G{v}"] = sp.get("施工法")
            for j, lay in enumerate(layers[:gh.NL]):
                r = b + 3 + j
                ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"G{r}"] = lay[0], (None if j <= ti else lay[1]), lay[2], (SOTO if j <= ti else src)
            if ti >= 0:
                ws[f"D{v}"] = "通気層"
                gb.notes.append(f"仕様 {name}: 通気層があるので、外気側を通気層（Rse は室内側と同じ値）にし、通気層より外の層は R に入れていない")
            zu(ws, layers, "H", b + 3, "壁" in str(kind), "床" in str(kind), sou_zu.ZU_RC)
            if u is not None and not layers:
                ua = b + 2 + gh.NL + 7                         # メーカー資料などの U は部位の U の欄に入れ、参照元を右に
                ws[f"F{ua}"], ws[f"G{ua}"] = u, src
        if u is None and not layers:
            gb.notes.append(f"仕様 {name}: U も層も無い（計算書のその行は × になる）")

    # ---- 部位リスト_基礎（土間床の外周部の ψ） ----
    wf = wb["部位リスト_基礎"]
    pnames = []
    for g in perims:
        nm = g.get("仕様") or "土間床外周"
        if nm not in pnames:
            pnames.append(nm)
    for i, nm in enumerate(pnames):
        r = gh.FB0 + i
        sp = spec.get(nm) or {}
        wf[f"B{r}"], wf[f"C{r}"], wf[f"G{r}"] = nm, "土間床の外周部", "外周部の ψ"
        for col in "DI":                                       # この部位で使わない欄（基礎の形・RC造の部位番号）は斜線
            wf[f"{col}{r}"].border = gh.DIAG
        psi = gb.num(sp.get("psi"), f"仕様 {nm} の psi")
        if psi is not None:
            wf[f"H{r}"] = psi
        wf[f"M{r}"] = str(sp.get("出どころ", "") or "")
        pos_t = str(sp.get("断熱の位置") or sp.get("施工法") or "").strip()
        if pos_t:
            wf[f"E{r}"] = pos_t
        if sp.get("断熱材"):
            wf[f"F{r}"] = str(sp.get("断熱材"))
        kz = sou_zu.kiso_png(sou_zu.kiso_pos(pos_t))           # 参考図（N 列。どの行も同じ大きさで枠の中の真ん中）
        if kz is not None:
            wf.row_dimensions[r].height = 76
            sou_zu.xl_fixed(kz, wf, "N", r, sou_zu.ZU_KISO, round(sou_zu.KX_H * sou_zu.ZU_KISO / sou_zu.KX_W), top=18)

    # ---- 熱橋リスト（使った熱橋だけ。形状No. は熱橋一覧から ψ を引く） ----
    wt = wb["熱橋リスト"]
    tnames = []
    for g in bridges:
        if g["_name"] in tnames:
            continue
        tnames.append(g["_name"])
        r = gh.TB0 + len(tnames) - 1
        if r > gh.TB1:
            gb.notes.append(f"熱橋リスト: {gh.TB1 - gh.TB0 + 1} を超えた（{g['_name']} は入れていない）")
            continue
        sp = spec.get(g["_name"]) or {}
        same = [x for x in bridges if x["_name"] == g["_name"]]

        def first(key):
            # 同じ仕様名の熱橋の行で最初に書いてある値、無ければ 仕様: の値
            for x in same:
                if str(x.get(key) or "").strip():
                    return str(x.get(key)).strip()
            return str(sp.get(key) or "").strip()
        wt[f"B{r}"] = g["_name"]
        wt[f"C{r}"] = first("場所")
        wt[f"D{r}"] = first("種類")
        wt[f"E{r}"] = first("断熱の補強")
        hok = first("断熱の補強")
        if g["_code"] and hok:
            # 形状No. の枝番（-0 は補強なし、-1・-2 は補強の仕様1・2）と、断熱の補強の欄が合うか
            eda = str(g["_code"]).rsplit("-", 1)[-1]
            nashi = hok in ("なし", "無し", "無", "－", "-")
            if (eda == "0") != nashi:
                gb.notes.append(f"熱橋 {g['_name']}: 断熱の補強が「{hok}」なのに形状No. が {g['_code']}（-0 は補強なし、-1・-2 は補強の仕様1・2）。どちらかを直す")
        if g["_code"]:
            wt[f"F{r}"] = g["_code"]
            wt[f"I{r}"] = first("図面") or str(sp.get("出どころ") or "")   # 補強の寸法の根拠の図面（部位別の表では「熱橋一覧・図面」と出る）
        else:
            psi = gb.num(sp.get("psi"), f"仕様 {g['_name']} の psi")
            if psi is not None:
                wt[f"G{r}"] = psi
            else:
                gb.notes.append(f"熱橋 {g['_name']}: ψ が無い（計算書のその行は × になる）")
            wt[f"I{r}"] = first("図面") or str(sp.get("出どころ", "") or "")

    # ---- 開口部リスト ----
    wo = wb["開口部リスト"]
    sky = {p for g in roofs for p in g["_sky"]}
    for i, o in enumerate(opn.values()):
        r = gh.O0 + i
        kind = "天窓" if o["記号"] in sky else ("ドア" if o.get("種別") == "ドア" else "窓")
        wo[f"A{r}"], wo[f"B{r}"] = o["記号"], kind
        wo[f"C{r}"], wo[f"D{r}"] = gb.num(o.get("W"), ""), gb.num(o.get("H"), "")
        if o["U"] is not None:
            wo[f"H{r}"] = o["U"]
        if kind != "ドア":
            eg = gb.num(o.get("ηg"), f"開口部 {o['記号']} ηg")
            if o["η"] is not None:
                wo[f"K{r}"] = o["η"]          # 窓の ηd（印刷では ηd の列に出る）
            elif eg is not None:
                wo[f"J{r}"] = eg
                wk = waku(o.get("枠"))
                if wk:
                    wo[f"I{r}"] = wk
                else:
                    gb.notes.append(f"開口部 {o['記号']}: ηg はあるが 枠（木製・樹脂製／複合・金属製）が無い（係数 1 で計算している。枠を書く）")
        wo[f"U{r}"] = str(o.get("出どころ", "") or "")
        for e in kigou_check(o["記号"], kind, wo[f"I{r}"].value):
            gb.notes.append(f"開口部 {o['記号']}: {e}")

    # ---- 住戸ごとの計算書 ----
    room = {}
    for g in d.get("居室") or []:
        if g.get("種別") == "住戸面積":
            room[str(g.get("住戸", "A"))] = gb.num(g.get("式"), "居室 住戸面積")
    # ---- 仕様基準（外皮ルートが仕様の住戸） ----
    for unit, b in shape["shiyou_rows"].items():
        ws = wb["仕様基準"]
        x, m = uinfo.get(unit) or {}, mo.get(unit) or {}
        tn = x.get("住戸タイプ名") or m.get("住戸タイプ名")
        if tn:
            ws[f"E{b}"] = tn
        parts = []
        for g in [y for y in roofs if str(y.get("住戸", "A")) == unit]:
            parts.append(("天井" if g.get("種別") == "天井" else "屋根", g.get("仕様"), "屋根・天井"))
        for w in [y for y in walls if str(y.get("住戸", "A")) == unit]:
            parts.append(("壁", w.get("仕様"), "壁"))
        for f in [y for y in floors if str(y.get("住戸", "A")) == unit]:
            if f["区分"] in ("床断熱", "外気床") and f.get("仕様"):
                gai = f["区分"] == "外気床" or (f["_C"] or 0) >= 1
                parts.append((gh.FG if gai else gh.FS_, f.get("仕様"), "床・基礎"))
        for g in [y for y in perims if str(y.get("住戸", "A")) == unit]:
            parts.append((gh.KG if (g["_C"] or 0) >= 1 else gh.KS, g.get("仕様") or "土間床外周", "床・基礎"))
        seen, rows_ = set(), []
        for part, name, grp in parts:
            sp = spec.get(name) or {}
            part = sp.get("部位区分") or part
            if (part, name) in seen or not name:
                continue
            seen.add((part, name))
            rows_.append((part, name, grp, sp))
        if len(rows_) > gh.SKP:
            gb.notes.append(f"仕様基準 {unit}: 部位が {gh.SKP} を超えた（{', '.join(n for _, n, _, _ in rows_[gh.SKP:])} は入れていない）")
        kakou_mo = {"壁": m.get("断熱工法（壁）"), "屋根・天井": m.get("断熱工法（屋根・天井）")}
        kakou_mo["床・基礎"] = kakou_mo["壁"]      # 木造・鉄骨造の床・基礎壁は、家の工法（充填・外張・内張）の行で見る
        rc = base == "RC造"
        for i, (part, name, grp, sp) in enumerate(rows_[:gh.SKP]):
            r = b + 3 + i
            stv = shiyou_kouzou(sp, name, base)
            kk = kakou_mo.get(grp) or ""
            kk = {"付加断熱（充填＋外張）": "充填断熱"}.get(kk, kk)
            ok_rc = ("内断熱", "外断熱", "両面断熱")
            if (stv == "鉄筋コンクリート造等") != (kk in ok_rc) or kk not in ok_rc + ("充填断熱", "外張断熱", "内張断熱"):
                kk = ""                                    # 申し送りの工法が、この部位の構造の施工法に当たらないときは使わない
            kk = sp.get("施工法") or kk
            mat = (m.get("断熱材") or {}).get(part) or (m.get("断熱材") or {}).get(part.split("（")[0]) or ("", "")
            vals = {"B": part, "C": name, "D": stv, "E": kk, "F": gb.num(sp.get("外装材の熱抵抗"), f"仕様 {name} 外装材の熱抵抗"),
                    "G": sp.get("断熱材") or mat[0], "H": gb.num(sp.get("λ"), f"仕様 {name} λ"), "I": gb.num(sp.get("厚さ") or mat[1] or None, f"仕様 {name} 厚さ"),
                    "J": gb.num(sp.get("R"), f"仕様 {name} R"), "N": str(sp.get("出どころ", "") or "")}
            for col, v in vals.items():
                if v not in (None, ""):
                    ws[f"{col}{r}"] = v
            if routes[unit] == "断熱材の熱抵抗" and vals["J"] is None and (vals["H"] is None or vals["I"] is None):
                gb.notes.append(f"仕様基準 {unit} {name}: 断熱材の熱抵抗 R が出ない（仕様 に R か λ と厚さを書く）")
            if not kk and stv != "鉄骨造" and (stv == "鉄筋コンクリート造等" or routes[unit] == "断熱材の熱抵抗"):
                gb.notes.append(f"仕様基準 {unit} {name}: 断熱材の施工法が空（仕様 に 施工法：内断熱／外断熱／両面断熱／充填断熱／外張断熱／内張断熱）")
        ops = []
        for w in [y for y in walls if str(y.get("住戸", "A")) == unit]:
            for pp in w["_open"]:
                ops.append((pp, w["方位"]))
        for g in [y for y in roofs if str(y.get("住戸", "A")) == unit]:
            for pp in g["_sky"]:
                ops.append((pp, ""))
        seen = []
        for pp, hoi in ops:
            if pp not in [q for q, _ in seen]:
                seen.append((pp, hoi))
        if len(seen) > gh.SKO:
            gb.notes.append(f"仕様基準 {unit}: 開口部が {gh.SKO} を超えた（{', '.join(q for q, _ in seen[gh.SKO:])} は入れていない）")
        for i, (pp, hoi) in enumerate(seen[:gh.SKO]):
            r = b + 4 + gh.SKP + i
            o = opn.get(pp) or {}
            ws[f"B{r}"] = pp
            if o.get("ひさし"):
                ws[f"J{r}"] = str(o.get("ひさし"))
            if hoi == "北":
                ws[f"K{r}"] = "北±22.5度"
            ws[f"N{r}"] = str(o.get("出どころ", "") or "")
        h = b + 3 + gh.SKP + gh.SKO + 2
        nk = x.get("構造熱橋部") or {}
        if nk:
            for col, key in (("C", "有無"), ("D", "施工法"), ("E", "範囲"), ("F", "R"), ("N", "出どころ")):
                if nk.get(key) not in (None, ""):
                    ws[f"{col}{h}"] = nk.get(key)
        elif rc:
            gb.notes.append(f"仕様基準 {unit}: RC 造等の構造熱橋部の断熱補強（住戸: の 構造熱橋部: {{有無, 施工法, 範囲, R}}）が無い")

    for unit, sheet in zip(shape["perf"], shape["calc_names"]):
        wc = wb[sheet]
        if room.get(unit) is not None:
            wc["V3"] = round(room[unit], 2)
        rows = []   # (列: 値) の dict

        def add(**kw):
            rows.append(kw)
            return len(rows)        # 行の No（計算書の A 列と同じ数え方）
        for g in [x for x in roofs if str(x.get("住戸", "A")) == unit]:
            part = g["種別"] if g["種別"] in ("屋根", "天井") else "屋根"
            side = ((spec.get(g.get("仕様")) or {}).get("外気側") or ("小屋裏" if part == "天井" else "外気")) if (g["_C"] or 0) >= 1 else "床下"
            no = add(B="H(上)", C=part, D=g.get("仕様"), E=" ".join(str(x) for x in (g.get("階"), part) if x),
                     F=side, G=g["_C"], K=g["_A"], AH=g.get("出どころ", ""))
            for p in g["_sky"]:
                o = opn[p]
                add(B="H(上)", C="開口部", D=p, E="天窓", G=g["_C"], I=gb.num(o.get("W"), ""), J=gb.num(o.get("H"), ""), O=no, AH=o.get("出どころ", ""))
        for w in [x for x in walls if str(x.get("住戸", "A")) == unit]:
            hoi = HOI_EN.get(w["方位"], "")
            dim = dict(K=w["_gross"]) if w.get("面積") not in (None, "") else dict(I=w["_L"], J=w["_H"])   # CAD求積の面積は「面積入力」へ
            no = add(B=hoi, C="外壁", D=w.get("仕様"), E=" ".join(str(x) for x in (w.get("階"), w["方位"], "外壁") if x),
                     F="外気" if (w["_C"] or 0) >= 1 else "床下", G=w["_C"], AH=w.get("出どころ", ""), **dim)
            for p in w["_open"]:
                o = opn[p]
                add(B=hoi, C="開口部", D=p, E=("ドア" if o.get("種別") == "ドア" else "窓"), G=w["_C"],
                    I=gb.num(o.get("W"), ""), J=gb.num(o.get("H"), ""), O=no, AH=o.get("出どころ", ""))
        for f in [x for x in floors if str(x.get("住戸", "A")) == unit]:
            if f["区分"] in ("床断熱", "外気床"):
                part = "床(外気)" if f["区分"] == "外気床" or (f["_C"] or 0) >= 1 else "床(その他)"
                add(B="H(下)", C=part, D=f.get("仕様"), E=" ".join(str(x) for x in (f.get("階"), f["区分"]) if x),
                    F="外気" if part == "床(外気)" else "床下", G=f["_C"], K=f["_A"], AH=f.get("出どころ", ""))
            elif f["区分"] == "土間床":
                add(B="H(下)", C="基礎等", D="土間床（面積）", E="土間床の面積（外周の ψ で計算）", G=1.0, K=f["_A"], U=0, AH=f.get("出どころ", ""))
            elif f["区分"] == "界床":
                gb.notes.append(f"住戸 {unit} 界床 {f.get('階', '')}: 計算書に入れていない（扱いを確かめて行を足す）")
        for g in [x for x in bridges if str(x.get("住戸", "A")) == unit]:
            hoi = HOI_EN.get(g.get("方位"), "")
            basho = str(g.get("場所") or "熱橋")
            kai = None if g.get("階") and basho.startswith(str(g.get("階"))) else g.get("階")   # 場所が階で始まるなら階を2回書かない
            add(B=hoi or None, C="熱橋部", D=g["_name"], E=" ".join(str(x) for x in (kai, g.get("方位"), basho) if x),
                F="外気" if (g["_C"] or 0) >= 1 else "床下", G=g["_C"], S=g["_L"], T=g["_r"], X=None if hoi else "なし", AH=g.get("出どころ", ""))
        for g in [x for x in perims if str(x.get("住戸", "A")) == unit]:
            add(C="基礎等", D=g.get("仕様") or "土間床外周", E="土間床の外周部 " + str(g.get("隣接", "")), G=g["_C"], S=g["_L"], X="なし", AH=g.get("出どころ", ""))
        if len(rows) > gh.N1 - gh.N0 + 1:
            sys.exit(f"住戸 {unit}: 行が {gh.N1 - gh.N0 + 1} を超えた")
        for i, kw in enumerate(rows):
            r = gh.N0 + i
            for col, val in kw.items():
                if val is not None and val != "":
                    wc[f"{col}{r}"] = val
    if cov["D12"].value == "一戸建て":                         # 一戸建ての住戸の位置は使わない欄なので斜線
        for nm in shape["calc_names"]:
            wb[nm]["Q3"].border = gh.DIAG
        for i in range(len(units)):
            wb["結果一覧"][f"D{gh.RR0 + i}"].border = gh.DIAG
    if gb.errors:
        print("誤り:")
        for e in gb.errors:
            print("  " + e)
        sys.exit("誤りを直してから作る")
    auto = {"部位リスト_基礎": range(gh.FB0, gh.FB1 + 1), "熱橋リスト": range(gh.TB0, gh.TB1 + 1), "開口部リスト": range(gh.O0, gh.O1 + 1)}
    for ws_ in wb.worksheets:                                  # 字は必ずセルの幅に収める（長い文は折り返す）
        gh.fit_text(ws_, range(gh.N0, gh.N1 + 1) if ws_.title.startswith("計算書_") else auto.get(ws_.title, ()))
    wb.properties.keywords = GAIHI_MARK + GAIHI_FORM
    wb.save(out)
    print("保存:", out, "（住戸", len(units), "・計算書のシート", "・".join(shape["calc_names"]) or "なし",
          ("・仕様基準の住戸 " + "・".join(shape["shiyou_rows"])) if shape["shiyou_rows"] else "", "）")
    if gb.notes:
        print("要確認（自動）:")
        for e in dict.fromkeys(gb.notes):
            print("  " + e)


def pdf(xlsx, out_pdf, shitagaki=False):
    """Excel で計算し直し、使ったシート・行だけを PDF にする。住戸ごとの値（UA・ηAC・判定）を返す。"""
    if os.path.exists(out_pdf):
        sys.exit(f"保存先が既にある（上書きしない。_v2 を付ける）: {out_pdf}")
    import openpyxl
    wb = openpyxl.load_workbook(xlsx)
    aki = [label for ref, label in COVER_MUST if wb["表紙"][ref].value in (None, "")]
    wb.close()
    if aki and not shitagaki:
        sys.exit("表紙の " + "・".join(aki) + " が空（Excel の表紙に入れてから PDF にする。下書きなら --shitagaki）")
    js = os.path.splitext(out_pdf)[0] + "_値.json"
    ps1 = os.path.join(HERE, "gaihi_keisansho_pdf.ps1")
    r = hidden_desk.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1,
                        "-In", os.path.abspath(xlsx), "-Out", os.path.abspath(out_pdf), "-Json", os.path.abspath(js)],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0 or not os.path.exists(out_pdf):
        msg = r.stdout + r.stderr
        if "Excel.Application" in msg or "80040154" in msg:            # Excel が入っていない
            sys.exit("PDF にできなかった（Microsoft Excel が要る）:\n" + msg[-1500:])
        sys.exit("PDF にできなかった（印刷の道具が止まった）:\n" + msg[-1500:])
    vals = json.load(open(js, encoding="utf-8-sig"))
    os.remove(js)
    print("保存:", out_pdf)
    for v in vals:
        if v.get("ルート") is not None:
            print(f"  {v['住戸']}：仕様基準（{v['ルート'] or 'ルートが空'}）・{v['判定']}")
            continue
        print(f"  {v['住戸']}：UA {v['UA']}（{v['UA判定']}）・ηAC {v['ηAC']}（{v['ηAC判定']}）・ηAH {v['ηAH']}（参考）・引き当てできない行 {v['確認']}")
    return vals


def main():
    a = sys.argv[1:]
    if len(a) >= 3 and a[0] == "tsukuru":
        tsukuru(a[1], a[2], a[a.index("--moushiokuri") + 1] if "--moushiokuri" in a else None)
        if "--pdf" in a:
            pdf(a[2], a[a.index("--pdf") + 1], "--shitagaki" in a)
    elif len(a) >= 3 and a[0] == "pdf":
        pdf(a[1], a[2], "--shitagaki" in a)
    else:
        sys.exit(__doc__)


if __name__ == "__main__":
    main()
