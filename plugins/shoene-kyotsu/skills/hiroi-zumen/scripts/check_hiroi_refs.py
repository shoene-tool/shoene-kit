# -*- coding: utf-8 -*-
"""入力表・拾う値の一覧の「拾い図の頁と名前」に空きが無いか確かめる。空きがあれば止める（終了コード 1）。
計算に使う数値は全部拾い図から拾う（01 の【必須】）。出どころの無い値を入力しないための点検。

使い方:
  python -I check_hiroi_refs.py <入力表.xlsx> [拾い図.pdf]          … 全部のシートで、値のある行に「拾い図」の欄（頁・名前）があるか
  python -I check_hiroi_refs.py <.data/途中/拾う値の一覧.md> [拾い図.pdf]  … 表の全部の行に「拾い図の頁」「名前」があるか

開口部の寸法:
  - 入力表の開口部の行（「記号」の列があるシート、または「部位」に「開口」がある行）は、拾い図の欄に
    「3頁 W1 1.650×1.300」の形（頁＋記号＋幅×高さ）が要り、その幅・高さが行の「幅」「高さ」の値と同じであること。
  - 拾い図の PDF を渡したときは、その頁の注釈に同じ「記号 幅×高さ」があること（1,650×1,300 の mm 書きもよい）。
  - 建具表がある案件は拾い図に寸法を書かない（01 の建具表）ので、拾い図の欄に「建具表」とあればこの点検はしない。
  - 面積表の有効幅などを写さない。建具表 → 平面図・立面図の記号と寸法の順で取る。

高さの出どころ:
  - 入力表：「部位」に「壁」がある行（開口部は除く）で「高さ」の欄に値があれば、拾い図の欄に「2頁 3F高さ」の形
    （「高さ」＋頁＋名前）が要る。拾う値の一覧：1列目に「高さ」がある行は「拾い図の頁」に「N頁」が要る。
  - 高さの行があるときは拾い図の PDF も渡す（渡さないと止める）。その頁の元図面に「矩計」か「断面」の文字があり、
    名前（3F高さ など）がその頁の注釈にあることを確かめる。H1・H3N・HP の名前は止める（01 の【必須】62）。無ければ止める（高さは矩計図・断面図から拾う）。

天井高・階高と外壁の種類:
  - 拾う値の一覧（.md）の1列目に「天井高」「階高」「外壁の種類」がある行は、「拾い図の頁」に「N頁」、「名前」に名前が要る。
    拾い図の PDF を渡したときは、その頁の注釈か文字にその名前（名前に2桁以上の数値があればその数値）があることを確かめる。PDF を渡さないと止める。
  - 拾う値の一覧には「外壁の種類」の行が少なくとも1つ要る（矩計図・仕上表・断熱仕様の外壁の種類を1種類1行で）。
    種類が違えば別の部位にする（外壁が2種類なら判定の壁も2行）。

入力表の決まり：
  - 各シートの見出しの行に「拾い図」を含む列（例「拾い図（頁・名前）」）を置く。
  - 値のある行は、その列に「5頁 3F高さ」のように拾い図の頁と名前を書く。拾い図から取らない値（仕様書の U 値・設備など）は
    「資料：06_仕様書 3頁」のように「資料：」で始めて出どころを書く。空きは許さない。
  - 見出しの行より上（表題）と、全部空の行は見ない。1列目が「※」で始まる行は注記として見ない。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import re
import sys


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


HEIGHT_REF = re.compile(r"(?:高さ\s*)?(\d+)\s*頁\s*([^\s　、,]*高さ(?:[（(][^）)]*[）)])?|H\d+[A-Za-z]*|HP)")
OLD_HEIGHT = re.compile(r"^(H\d+[A-Za-z]*|HP)$")   # 01 の【必須】62 で使わなくなった名前（H1・H3N・HP）
SECTION_WORDS = ("矩計", "断面")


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
            m = HEIGHT_REF.search(ref)
            if not m:
                bad.append((ws.title, i + 1, f"高さ {h} の出どころが無い（「2頁 3F高さ」の形で拾い図の頁と名前を書く）：{buhi} {ref[:30]}"))
            elif OLD_HEIGHT.match(m.group(2)):
                bad.append((ws.title, i + 1, f"高さの名前「{m.group(2)}」は使わない。「3F高さ」の形にする（01 の【必須】62）：{buhi} {ref[:30]}"))
            else:
                refs.append((int(m.group(1)), m.group(2), f"{ws.title} {i + 1}行"))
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
        names = re.findall(r"[^\s　、,・]*高さ(?:[（(][^）)]*[）)])?", cell)
        refs.append((int(m.group(1)), None, f"md {n}行"))
        for nm in names:
            refs.append((int(m.group(1)), nm, f"md {n}行"))
    return refs, bad


NAMED_ITEMS = re.compile(r"天井高|階高|外壁の種類")


def named_md(path):
    """天井高・階高・外壁の種類の行: (refs[(頁, 名前, 場所)], bad, 外壁の種類の行の数)"""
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
    doc = fitz.open(pdf)
    bad = []
    norm = lambda t: re.sub(r"\s+", "", t)
    for pg, name, where in dict.fromkeys(refs):
        if pg < 1 or pg > len(doc):
            bad.append((where, f"拾い図に {pg}頁 が無い"))
            continue
        page = doc[pg - 1]
        notes = " ".join((a.info.get("content") or "") for a in page.annots()) + " " + page.get_text()
        nums = [x.replace(",", "") for x in re.findall(r"\d[\d,.]*\d|\d", name) if len(x.replace(",", "")) >= 2]
        have = set(x.replace(",", "") for x in re.findall(r"\d[\d,.]*\d|\d", notes))
        ok = norm(name) in norm(notes) or (nums and all(x in have for x in nums))
        if not ok:
            bad.append((where, f"{pg}頁 に「{name}」が無い（拾い図にその名前と値を書いてから入力する）"))
    return bad


def check_heights_pdf(refs, pdf):
    import pymupdf as fitz
    doc = fitz.open(pdf)
    bad, seen = [], set()
    for pg, name, where in refs:
        if (pg, name) in seen:
            continue
        seen.add((pg, name))
        if pg < 1 or pg > len(doc):
            bad.append((where, f"拾い図に {pg}頁 が無い"))
            continue
        page = doc[pg - 1]
        text = page.get_text()
        if not any(w in text for w in SECTION_WORDS):
            bad.append((where, f"高さの {pg}頁 の元図面に「矩計」「断面」の文字が無い（高さは矩計図・断面図から拾う）"))
        if name:
            notes = " ".join((a.info.get("content") or "") for a in page.annots()) + " " + text
            if not re.search(r"(?<![A-Za-z0-9])" + re.escape(name) + r"(?!\d)", notes):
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
            if not m and "建具表" in ref:
                continue    # 建具表がある案件は拾い図に寸法を書かない（01 の建具表）。出どころ「資料：建具表 …」でよい
            if not m:
                bad.append((where, f"開口部の出どころが「N頁 記号 幅×高さ」の形でない：{ref[:40]}"))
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
    doc = fitz.open(pdf)
    notes = {}
    bad, seen = [], set()
    for pages, sym, w, h, where in refs:
        for pg in pages:
            if (pg, sym, w, h) in seen:
                continue
            seen.add((pg, sym, w, h))
            if pg < 1 or pg > len(doc):
                bad.append((where, f"拾い図に {pg}頁 が無い"))
                continue
            if pg not in notes:
                txt = " ".join((a.info.get("content") or "") for a in doc[pg - 1].annots())
                notes[pg] = {(m.group(1), _m(m.group(2)), _m(m.group(3))) for m in OPEN_NOTE.finditer(txt)}
            if (sym, w, h) not in notes[pg]:
                bad.append((where, f"拾い図の {pg}頁 に「{sym} {w:.3f}×{h:.3f}」が無い（記号の近くに幅×高さを書く）"))
    return bad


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
        nrefs, nbad, walls = named_md(path)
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


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
