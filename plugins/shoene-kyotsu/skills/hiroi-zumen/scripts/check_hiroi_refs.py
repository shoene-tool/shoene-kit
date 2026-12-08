# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""入力表・拾う値の一覧の「拾い図の頁と名前」に空きが無いか確かめる。空きがあれば止める（終了コード 1）。
計算に使う数値は全部拾い図から拾う（01 の【必須】）。出どころの無い値を入力しないための点検。

使い方:
  python -I check_hiroi_refs.py <入力表.xlsx> [拾い図.pdf]          … 全部のシートで、値のある行に「拾い図」の欄（頁・名前）があるか
  python -I check_hiroi_refs.py <.data/途中/拾う値の一覧.md> [拾い図.pdf]  … 表の全部の行に「拾い図の頁」「名前」があるか

開口部の寸法:
  - 開口部は拾い図に載せない（どの計算方法でも。01 の【必須】71）。入力表の開口部の行（「記号」の列があるシート、
    または「部位」に「開口」がある行）の出どころは「資料：建具表 …」か、建具表が無いときの「資料：<面積表のファイル名> <頁>」。
  - 出どころが「3頁 W1 1.650×1.300」の形（拾い図の頁＋記号＋幅×高さ）なら止める（拾い図に開口部の頁を作っている）。
  - 面積表の有効幅などを写さない。建具表 → 平面図・立面図の記号と寸法の順で取る。

高さの出どころ:
  - 入力表：「部位」に「壁」がある行（開口部は除く）で「高さ」の欄に値があれば、拾い図の欄に「高さ 3頁 3F高さ」の形
    （「高さ」＋頁＋名前。頁は拾い図の PDF の頁＝表紙込み。「3頁 3F高さ」でもよい）が要る。拾う値の一覧：1列目に「高さ」がある行は「拾い図の頁」に「N頁」が要る。
  - 高さの行があるときは拾い図の PDF も渡す（渡さないと止める）。その頁の元図面に「矩計」か「断面」の文字があり、
    名前（3F高さ など）がその頁の注釈にあることを確かめる（その頁の元図面に「矩計」「断面」「基礎立上り」「部分詳細」の字が要る）。H1・H3N・HP の名前は止める（01 の【必須】62）。無ければ止める（高さは矩計図・断面図から拾う）。

天井高・階高と外壁の種類:
  - 拾う値の一覧（.md）の1列目に「天井高」「階高」「外壁の種類」がある行は、「拾い図の頁」に「N頁」、「名前」に名前が要る。
    拾い図の PDF を渡したときは、その頁の注釈か文字にその名前（名前に2桁以上の数値があればその数値）があることを確かめる。PDF を渡さないと止める。
  - 拾う値の一覧には「外壁の種類」の行が少なくとも1つ要る（矩計図・仕上表・断熱仕様の外壁の種類を1種類1行で）。
    外皮が仕様基準（一覧に「外皮は仕様基準」と書いてある）なら、外壁の種類の行は資料の表でよく、拾い図の頁は求めない。
    種類が違えば別の部位にする（外壁が2種類なら判定の壁も2行）。

熱橋（拾い図の PDF を渡したとき。01 の【必須】88）:
  - 入力表の「熱橋」のシートの行：拾い図の欄の頁（「5頁」）に、欄に書いた長さ（小数3桁）が全部あること。
  - 拾い図の熱橋の表の「熱橋C」の段の行（「2F 住戸1 南：… 7.810」）：「なし」の行のほかは、入力表に同じ住戸・方位・長さの行があること。
  - 上か下が住戸に接する線（「上が住戸」「下が住戸」）は「×1/2」が要る。

入力表の決まり：
  - 各シートの見出しの行に「拾い図」を含む列（例「拾い図（頁・名前）」）を置く。
  - 値のある行は、その列に「高さ 3頁 3F高さ」のように拾い図の頁（表紙込み）と名前を書く。拾い図から取らない値（仕様書の U 値・設備など）は
    「資料：06_仕様書 3頁」のように「資料：」で始めて出どころを書く。空きは許さない。
  - 見出しの行より上（表題）と、全部空の行は見ない。1列目が「※」で始まる行は注記として見ない。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))   # python -I でも同じ場所の check_hiroi_all を読めるように

def check_xlsx(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    bad = []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        head = None
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                if isinstance(v, str) and "拾い図" in v and len(v) <= 20:
                    head = (i, j)
                    break
            if head:
                break
        if not head:
            bad.append((ws.title, "-", "「拾い図」の欄が無い"))
            continue
        hi, hj = head
        for i in range(hi + 1, len(rows)):
            r = rows[i]
            vals = [v for k, v in enumerate(r) if k != hj and v not in (None, "")]
            if not vals:
                continue
            if isinstance(r[0], str) and r[0].startswith("※"):
                continue
            ref = r[hj] if hj < len(r) else None
            if ref in (None, "") or (isinstance(ref, str) and not ref.strip()):
                bad.append((ws.title, i + 1, "拾い図の頁・名前が空き：" + " | ".join(str(v) for v in vals[:4])))
    return bad


def check_md(path):
    bad = []
    hdr = None
    for n, line in enumerate(open(path, encoding="utf-8"), 1):
        if not line.startswith("|"):
            hdr = None if not line.strip() else hdr
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if hdr is None:
            hdr = cells
            continue
        if all(re.fullmatch(r":?-+:?", c) for c in cells if c):
            continue
        idx = [k for k, h in enumerate(hdr) if "拾い図" in h or h == "名前"]
        if not idx:
            continue
        for k in idx:
            if k >= len(cells) or not cells[k]:
                bad.append(("md", n, f"「{hdr[k]}」が空き：{cells[0] if cells else ''}"))
    return bad


# 高さの名前は「3F高さ」「3F高さ（北）」「1階高さ」「PH高さ」「RF高さ」の形だけ（01 の【必須】62）。「天井高さ」「610（PH高さ」のような字の並びは名前に数えない
HEIGHT_NAME = r"(?:B?\d+(?:F|階)|PH|RF)高さ(?:[（(][^）)]{1,12}[）)])?"
HEIGHT_REF = re.compile(r"(?:高さ\s*)?(\d+)\s*頁\s*(" + HEIGHT_NAME + r"|H\d+[A-Za-z]*|HP)")
HEIGHT_NAME_MORE = re.compile(r"^[・、,\s]*(" + HEIGHT_NAME + r")")
OLD_HEIGHT = re.compile(r"^(H\d+[A-Za-z]*|HP)$")   # 01 の【必須】62 で使わなくなった名前（H1・H3N・HP）
# 高さの元にしてよい図：矩計図・断面図と、断面を表す詳細図（基礎立上り詳細図・部分詳細図）。「詳細図」だけでは平面詳細図も通るので入れない
SECTION_WORDS = ("矩計", "断面", "基礎立上り", "基礎立ち上り", "基礎立上がり", "部分詳細")


def zen_paren(t):
    """高さの名前のかっこを全角にそろえる（「3F高さ(北)」と「3F高さ（北）」を同じに見る）"""
    return t.replace("(", "（").replace(")", "）")


def height_refs(ref):
    """「高さ 3頁 1F高さ・2F高さ」の形から (頁, 名前) を全部取る（「・」で続く名前も）"""
    out = []
    for m in HEIGHT_REF.finditer(ref):
        pg = int(m.group(1))
        out.append((pg, m.group(2)))
        rest = ref[m.end():]
        while True:
            n = HEIGHT_NAME_MORE.match(rest)
            if not n:
                break
            out.append((pg, n.group(1)))
            rest = rest[n.end():]
    return out


def heights_xlsx(path):
    """壁の高さの行を集める: (refs[(頁, 名前, 場所)], bad[(シート, 行, 何)])"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    refs, bad = [], []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        hi = hj = hh = hb = None
        for i, r in enumerate(rows):
            js = {j: v for j, v in enumerate(r) if isinstance(v, str)}
            ref_j = [j for j, v in js.items() if "拾い図" in v and len(v) <= 20]
            if ref_j:
                hi, hj = i, ref_j[0]
                hh = next((j for j, v in js.items() if v.startswith("高さ")), None)
                hb = next((j for j, v in js.items() if v == "部位"), None)
                break
        if hi is None or hh is None or hb is None:
            continue
        for i in range(hi + 1, len(rows)):
            r = rows[i]
            buhi = r[hb] if hb < len(r) else None
            h = r[hh] if hh < len(r) else None
            if not isinstance(buhi, str) or "壁" not in buhi or "開口" in buhi or h in (None, "", "－", "-"):
                continue
            ref = str(r[hj] or "") if hj < len(r) else ""
            found = height_refs(ref)
            if not found:
                bad.append((ws.title, i + 1, f"高さ {h} の出どころが無い（「高さ 3頁 3F高さ」の形で拾い図の頁（表紙込み）と名前を書く）：{buhi} {ref[:30]}"))
            for pg, name in found:
                if OLD_HEIGHT.match(name):
                    bad.append((ws.title, i + 1, f"高さの名前「{name}」は使わない。「3F高さ」の形にする（01 の【必須】62）：{buhi} {ref[:30]}"))
                else:
                    refs.append((pg, name, f"{ws.title} {i + 1}行"))
    return refs, bad


def heights_md(path):
    refs, bad = [], []
    hdr = None
    for n, line in enumerate(open(path, encoding="utf-8"), 1):
        if not line.startswith("|"):
            hdr = None if not line.strip() else hdr
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if hdr is None:
            hdr = cells
            continue
        if all(re.fullmatch(r":?-+:?", c) for c in cells if c) or not cells or "高さ" not in cells[0]:
            continue
        kp = next((k for k, h in enumerate(hdr) if "拾い図" in h), None)
        kn = next((k for k, h in enumerate(hdr) if h == "名前"), None)
        if kp is None:
            continue
        m = re.search(r"(\d+)\s*頁", cells[kp] if kp < len(cells) else "")
        if not m:
            bad.append(("md", n, f"高さの行に拾い図の頁が無い：{cells[0]}"))
            continue
        cell = cells[kn] if kn is not None and kn < len(cells) and not cells[kn].startswith("無し") else ""
        olds = re.findall(r"(?<![A-Za-z])(H\d+[A-Za-z]*|HP)(?![A-Za-z])", cell)
        if olds:
            bad.append(("md", n, f"高さの名前 {olds} は使わない。「3F高さ」の形にする（01 の【必須】62）：{cells[0]}"))
        names = re.findall(HEIGHT_NAME, cell)
        refs.append((int(m.group(1)), None, f"md {n}行"))
        for nm in names:
            refs.append((int(m.group(1)), nm, f"md {n}行"))
    return refs, bad


NAMED_ITEMS = re.compile(r"天井高|階高|外壁の種類")


def named_md(path, spec=False):
    """天井高・階高・外壁の種類の行: (refs[(頁, 名前, 場所)], bad, 外壁の種類の行の数)。
    spec＝外皮が仕様基準（外皮面積を拾わない）：外壁の種類の行は資料の表に書けばよい（拾い図の頁は要らない）"""
    refs, bad, walls = [], [], 0
    hdr = None
    for n, line in enumerate(open(path, encoding="utf-8"), 1):
        if not line.startswith("|"):
            hdr = None if not line.strip() else hdr
            continue
        cells = [c.strip() for c in line.strip().strip("|").split("|")]
        if hdr is None:
            hdr = cells
            continue
        if all(re.fullmatch(r":?-+:?", c) for c in cells if c) or not cells or not NAMED_ITEMS.search(cells[0]):
            continue
        if "外壁の種類" in cells[0]:
            walls += 1
            if spec:
                continue
        kp = next((k for k, h in enumerate(hdr) if "拾い図" in h), None)
        kn = next((k for k, h in enumerate(hdr) if h == "名前"), None)
        if kp is None or kn is None:
            bad.append(("md", n, f"表に「拾い図の頁」「名前」の列が無い：{cells[0]}"))
            continue
        m = re.search(r"(\d+)\s*頁", cells[kp] if kp < len(cells) else "")
        name = cells[kn] if kn < len(cells) else ""
        if not m or not name:
            bad.append(("md", n, f"{cells[0]} の行に拾い図の頁か名前が無い"))
            continue
        for nm in re.split(r"[・、／/]", name):
            if nm.strip():
                refs.append((int(m.group(1)), nm.strip(), f"md {n}行 {cells[0]}"))
    return refs, bad, walls


def check_named_pdf(refs, pdf):
    import pymupdf as fitz
    import check_hiroi_all as cha
    doc = cha.skip_cover(fitz.open(pdf), set_offset=True)
    PAGE_OFFSET = cha.PAGE_OFFSET   # 頁は納品の PDF の頁（表紙込み）
    bad = []
    norm = lambda t: zen_paren(re.sub(r"\s+", "", t))
    for pg, name, where in dict.fromkeys(refs):
        if pg - PAGE_OFFSET < 1 or pg - PAGE_OFFSET > len(doc):
            bad.append((where, f"拾い図に {pg}頁 が無い"))
            continue
        page = doc[pg - 1 - PAGE_OFFSET]
        notes = " ".join((a.info.get("content") or "") for a in page.annots()) + " " + page.get_text()
        nums = [x.replace(",", "") for x in re.findall(r"\d[\d,.]*\d|\d", name) if len(x.replace(",", "")) >= 2]
        have = set(x.replace(",", "") for x in re.findall(r"\d[\d,.]*\d|\d", notes))
        ok = norm(name) in norm(notes) or (nums and all(x in have for x in nums))
        if not ok:
            bad.append((where, f"{pg}頁 に「{name}」が無い（拾い図にその名前と値を書いてから入力する）"))
    return bad


def check_heights_pdf(refs, pdf):
    import pymupdf as fitz
    import check_hiroi_all as cha
    doc = cha.skip_cover(fitz.open(pdf), set_offset=True)
    PAGE_OFFSET = cha.PAGE_OFFSET   # 頁は納品の PDF の頁（表紙込み）
    bad, seen = [], set()
    for pg, name, where in refs:
        if (pg, name) in seen:
            continue
        seen.add((pg, name))
        if pg - PAGE_OFFSET < 1 or pg - PAGE_OFFSET > len(doc):
            bad.append((where, f"拾い図に {pg}頁 が無い"))
            continue
        page = doc[pg - 1 - PAGE_OFFSET]
        text = page.get_text()
        if not any(w in text for w in SECTION_WORDS):
            bad.append((where, f"高さの {pg}頁 の元図面に「矩計」「断面」「基礎立上り」「部分詳細」の文字が無い（高さは矩計図・断面図・基礎立上り詳細図から拾う）"))
        if name:
            notes = zen_paren(" ".join((a.info.get("content") or "") for a in page.annots()) + " " + text)
            if not re.search(r"(?<![A-Za-z0-9])" + re.escape(zen_paren(name)) + r"(?!\d)", notes):
                bad.append((where, f"{pg}頁 に {name} が無い（高さの名前と両矢印を拾い図に描く）"))
    return bad


OPEN_REF = re.compile(r"((?:\d+\s*頁\s*[・,、]?\s*)+)([A-Z]{1,3}\d+[A-Za-z]?)\s*([\d.,]+)\s*[×xX]\s*([\d.,]+)")
OPEN_NOTE = re.compile(r"(?<![A-Za-z0-9])([A-Z]{1,3}\d+[A-Za-z]?)\s*([\d.,]+)\s*[×xX]\s*([\d.,]+)")


def _m(v):
    """1.650・1,650・1650 を m の数にそろえる。読めなければ None"""
    try:
        x = float(str(v).replace(",", ""))
    except ValueError:
        return None
    return round(x / 1000 if x > 20 else x, 3)


def openings_xlsx(path):
    """開口部の行を集める: (refs[(頁の一覧, 記号, 幅, 高さ, 場所)], bad)"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    refs, bad = [], []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        hi = None
        for i, r in enumerate(rows):
            if any(isinstance(v, str) and "拾い図" in v and len(v) <= 20 for v in r):
                hi = i
                break
        if hi is None:
            continue
        hdr = [v if isinstance(v, str) else "" for v in rows[hi]]
        jr = next(j for j, v in enumerate(hdr) if "拾い図" in v and len(v) <= 20)
        jw = next((j for j, v in enumerate(hdr) if v.startswith("幅")), None)
        jh = next((j for j, v in enumerate(hdr) if v.startswith("高さ")), None)
        js = next((j for j, v in enumerate(hdr) if v == "記号"), None)
        jb = next((j for j, v in enumerate(hdr) if v == "部位"), None)
        if jw is None or jh is None or (js is None and jb is None):
            continue
        for i in range(hi + 1, len(rows)):
            r = rows[i]
            g = lambda j: r[j] if j is not None and j < len(r) else None
            if js is not None:
                sym = g(js)
                if not isinstance(sym, str) or not sym.strip() or sym.startswith("※"):
                    continue
            else:
                if not isinstance(g(jb), str) or "開口" not in g(jb):
                    continue
                sym = None
            w, h, ref = _m(g(jw)), _m(g(jh)), str(g(jr) or "")
            where = f"{ws.title} {i + 1}行"
            m = OPEN_REF.search(ref)
            if not m and ("建具表" in ref or "面積表" in ref):
                continue    # 建具表がある案件は拾い図に寸法を書かない（01 の建具表）。出どころ「資料：建具表 …」でよい
            if m:
                bad.append((where, f"開口部の出どころが拾い図の頁になっている（拾い図に開口部は載せない。出どころは「資料：建具表 …」。01 の【必須】71）：{ref[:40]}"))
                continue
            if not m:
                bad.append((where, f"開口部の出どころが「資料：建具表 …」の形でない：{ref[:40]}"))
                continue
            pages = [int(x) for x in re.findall(r"\d+", m.group(1))]
            rsym, rw, rh = m.group(2), _m(m.group(3)), _m(m.group(4))
            if sym and rsym != sym.strip():
                bad.append((where, f"記号が違う（行 {sym}／拾い図の欄 {rsym}）"))
            if (w, h) != (rw, rh):
                bad.append((where, f"{rsym} の幅×高さが拾い図の欄と違う（行 {w}×{h}／拾い図の欄 {rw}×{rh}）"))
            refs.append((pages, rsym, rw, rh, where))
    return refs, bad


def check_openings_pdf(refs, pdf):
    import pymupdf as fitz
    import check_hiroi_all as cha
    doc = cha.skip_cover(fitz.open(pdf), set_offset=True)
    PAGE_OFFSET = cha.PAGE_OFFSET   # 頁は納品の PDF の頁（表紙込み）
    notes = {}
    bad, seen = [], set()
    for pages, sym, w, h, where in refs:
        for pg in pages:
            if (pg, sym, w, h) in seen:
                continue
            seen.add((pg, sym, w, h))
            if pg - PAGE_OFFSET < 1 or pg - PAGE_OFFSET > len(doc):
                bad.append((where, f"拾い図に {pg}頁 が無い"))
                continue
            if pg not in notes:
                txt = " ".join((a.info.get("content") or "") for a in doc[pg - 1 - PAGE_OFFSET].annots())
                notes[pg] = {(m.group(1), _m(m.group(2)), _m(m.group(3))) for m in OPEN_NOTE.finditer(txt)}
            if (sym, w, h) not in notes[pg]:
                bad.append((where, f"拾い図の {pg}頁 に「{sym} {w:.3f}×{h:.3f}」が無い（記号の近くに幅×高さを書く）"))
    return bad


HB_LINE = re.compile(r"^\s*(\d+F|PH|R階?)\s*(住戸\s*\S+?)\s*(東|西|南|北)\s*[：:](.*)$")
NUM3 = re.compile(r"\d+\.\d{3}")


def _hb_rows(path):
    """入力表の熱橋のシートの行：(シート, 行, 住戸, 方位, 熱橋, 長さ, 拾い図の欄)。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    out = []
    for ws in wb.worksheets:
        if "熱橋" not in ws.title:
            continue
        rows = list(ws.iter_rows(values_only=True))
        head = None
        for i, r in enumerate(rows):
            cells = [str(v) if v is not None else "" for v in r]
            if any("拾い図" in c for c in cells) and any(c.startswith("長さ") for c in cells):
                head = (i, cells)
                break
        if not head:
            continue
        hi, cells = head
        col = lambda key: next((j for j, c in enumerate(cells) if c.startswith(key)), None)
        cu, cf, ch, cl, cr = col("住戸"), col("方位"), col("熱橋"), col("長さ"), next(j for j, c in enumerate(cells) if "拾い図" in c)
        for i in range(hi + 1, len(rows)):
            r = rows[i]
            if not r or all(v is None for v in r) or str(r[0] or "").startswith("※"):
                continue
            g = lambda j: (r[j] if j is not None and j < len(r) else None)
            out.append((ws.title, i + 1, str(g(cu) or "").replace(" ", ""), str(g(cf) or ""), str(g(ch) or ""), g(cl), str(g(cr) or "")))
    return out


def check_heat_bridges(path, pdf):
    """熱橋の表と入力表を照らす（01 の【必須】88。02 の 2.9）。
    ① 入力表の熱橋の行：拾い図の欄の頁に、欄に書いた長さ（小数3桁の数）が全部あること。
    ② 拾い図の熱橋の表の「熱橋C」の段の行（「2F 住戸1 南：… 7.810」の形）：「なし」の行のほかは、
       同じ住戸・方位の入力表の熱橋C の行の長さか、その行の拾い図の欄に、行の最後の長さがあること
       （入力表に入れていない線を全部の長さで残さない）。
    ③ 上か下が住戸に接する線（「上が住戸」「下が住戸」）は「×1/2」が要る（上下の住戸で 1/2 ずつ。02 の 2.9）。"""
    import pymupdf as fitz
    import check_hiroi_all as cha
    rows = _hb_rows(path)
    if not rows:
        return [], 0, 0
    doc = cha.skip_cover(fitz.open(pdf), set_offset=True)
    PAGE_OFFSET = cha.PAGE_OFFSET   # 頁は納品の PDF の頁（表紙込み）
    bad = []
    texts = {}

    def page_text(pg):
        if pg not in texts:
            k = pg - 1 - PAGE_OFFSET
            if k < 0 or k >= len(doc):
                texts[pg] = None
            else:
                page = doc[k]
                texts[pg] = ("\n".join((a.info.get("content") or "") for a in page.annots()) + "\n" + page.get_text()).replace("\r\n", "\n").replace("\r", "\n")
        return texts[pg]

    pages = set()
    for sh, i, u, f, kind, L, ref in rows:
        m = re.match(r"\s*(\d+)\s*頁", ref)
        if not m:
            continue
        pg = int(m.group(1))
        pages.add(pg)
        t = page_text(pg)
        if t is None:
            bad.append((f"{sh} {i}行", f"拾い図に {pg}頁 が無い"))
            continue
        have = set(NUM3.findall(t.replace(",", "")))
        miss = [x for x in NUM3.findall(ref.replace(",", "")) if x not in have]
        if miss:
            bad.append((f"{sh} {i}行 {u} {f} {kind}", f"{pg}頁 の熱橋の表に長さ {'・'.join(miss)} が無い（拾い図の表と入力表を1行ずつ合わせる）"))
    # ② ③：拾い図の熱橋の頁の表
    crow = {}
    for sh, i, u, f, kind, L, ref in rows:
        if "熱橋C" in kind or "熱橋D" in kind:
            crow.setdefault((u, f), []).append((L, ref))
    nline = 0
    for pg in sorted(pages):
        k = pg - 1 - PAGE_OFFSET
        if k < 0 or k >= len(doc):
            continue
        # 注釈ごとに読む（凡例の「熱橋C」が別の箱の行に効かないように）。注釈が無ければ頁の文字
        boxes = [(a.info.get("content") or "").replace("\r\n", "\n").replace("\r", "\n") for a in doc[k].annots()]
        boxes = [b for b in boxes if b.strip()] or [doc[k].get_text()]
        for a_txt in boxes:
            in_c = False
            for line in a_txt.split("\n"):
                if "熱橋C" in line and not HB_LINE.match(line):
                    in_c = True
                    continue
                if re.match(r"\s*(熱橋[ABD]|共用部に面する)", line):
                    in_c = False
                    continue
                m = HB_LINE.match(line)
                if not (in_c and m):
                    continue
                nline += 1
                u, f, rest = m.group(2).replace(" ", ""), m.group(3), m.group(4)
                if "なし" in rest:
                    continue
                if re.search(r"(上|下)が住戸", rest) and not re.search(r"[×x]\s*1\s*/\s*2", rest):
                    bad.append((f"{pg}頁 {line.strip()}", "上か下が住戸に接する線に ×1/2 が無い（上下の住戸で 1/2 ずつ。02 の 2.9）"))
                nums = NUM3.findall(rest.replace(",", ""))
                if not nums:
                    continue
                last = nums[-1]
                cand = crow.get((u, f), [])
                ok = any((isinstance(L, (int, float)) and abs(L - float(last)) < 0.0015) or last in ref.replace(",", "") for L, ref in cand)
                if not ok:
                    bad.append((f"{pg}頁 {line.strip()}", f"入力表に、{u} {f} の熱橋C で長さ {last} の行が無い（入れない線なら表に「熱橋C なし（理由）」と書く。入れるなら入力表に行を足す）"))
    return list(dict.fromkeys(bad)), len(rows), nline


def main(path, pdf=None):
    bad = check_md(path) if path.lower().endswith(".md") else check_xlsx(path)
    for b in bad:
        print("空き", *b)
    if bad:
        sys.exit(f"止めた：拾い図の頁・名前の空きが {len(bad)} か所ある。拾い図に戻って拾ってから入力する")
    print("OK：全部の値に拾い図の頁・名前（または資料）がある")

    refs, hbad = heights_md(path) if path.lower().endswith(".md") else heights_xlsx(path)
    if refs and not pdf and not hbad:
        sys.exit("止めた：高さの行がある。出どころを確かめるため拾い図の PDF も渡す（check_hiroi_refs.py <入力表> <拾い図.pdf>）")
    if pdf and refs:
        hbad += check_heights_pdf(refs, pdf)
    for b in hbad:
        print("高さ", *b)
    if hbad:
        sys.exit(f"止めた：高さの出どころが拾い図に無いところが {len(hbad)} か所ある（01 の高さの決まり）。矩計図・断面図の頁に名前と両矢印で描いてから入力する")
    if refs:
        print(f"OK：高さ {len(set((p, n) for p, n, _ in refs if n))} 種類は、拾い図の矩計図・断面図の頁に名前がある")

    if path.lower().endswith(".md"):
        spec = "外皮は仕様基準" in open(path, encoding="utf-8").read()   # 拾う値の一覧に「外皮は仕様基準」と書いた案件（計算・仕様の併用など）
        nrefs, nbad, walls = named_md(path, spec)
        if walls == 0:
            nbad.append(("md", 0, "「外壁の種類」の行が無い（矩計図・仕上表・断熱仕様の外壁の種類を1種類1行で書く）"))
        if nrefs and not pdf:
            nbad.append(("md", 0, "天井高・階高・外壁の種類の行がある。名前を確かめるため拾い図の PDF も渡す"))
        if pdf and nrefs:
            nbad += check_named_pdf(nrefs, pdf)
        for b in nbad:
            print("天井高・外壁の種類", *b)
        if nbad:
            sys.exit(f"止めた：天井高・階高・外壁の種類の出どころが拾い図に無いところが {len(nbad)} か所ある（01 の天井高・外壁の種類）")
        print(f"OK：天井高・階高・外壁の種類 {len(set(nrefs))} 件は拾い図の頁に名前がある（外壁の種類 {walls} 行）")

    if not path.lower().endswith(".md"):
        orefs, obad = openings_xlsx(path)
        if pdf and orefs:
            obad += check_openings_pdf(orefs, pdf)
        for b in obad:
            print("開口部", *b)
        if obad:
            sys.exit(f"止めた：開口部の寸法の出どころが合わないところが {len(obad)} か所ある（01 の建具表。建具表が最優先。拾い図に「記号 幅×高さ」を書き、入力表に「N頁 記号 幅×高さ」を書く）")
        if orefs:
            print(f"OK：開口部 {len(set((s_, w, h) for _, s_, w, h, _ in orefs))} 種類は、拾い図の頁と記号・幅×高さが入力表と合っている")
        if pdf:
            hbbad, nrows, nline = check_heat_bridges(path, pdf)
            for b in hbbad:
                print("熱橋", *b)
            if hbbad:
                sys.exit(f"止めた：拾い図の熱橋の表と入力表の熱橋の行が合わないところが {len(hbbad)} か所ある（01 の【必須】88・02 の 2.9）。表と入力表を1行ずつ合わせる")
            if nrows:
                print(f"OK：熱橋 {nrows} 行の長さは拾い図の表にあり、表の熱橋C {nline} 行は入力表と合っている（「なし」の行を除く）")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
