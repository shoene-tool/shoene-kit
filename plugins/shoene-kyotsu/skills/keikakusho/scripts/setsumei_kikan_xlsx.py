# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""審査機関の設計内容説明書の様式（Excel）に、naiyou.py が集めた中身と、根拠対応表の記載図書を書き込む。

使い方:
  python -I setsumei_kikan_xlsx.py <案件フォルダ> --機関 <名前か番号> [--様式名 設計内容説明書_住宅] [--作業 <作業フォルダ>]
  python -I setsumei_kikan_xlsx.py <案件フォルダ> --様式 <機関の設計内容説明書.xlsx> [--作業 <作業フォルダ>]
    --機関 のときは、作業フォルダの 省エネ設定/様式/機関/<機関名>/<取得日>/ の一番新しい 設計内容説明書*.xlsx を使う
    （住宅・非住宅で分かれていれば、用途に合うもの。--様式名 で選べる）。
    中身は <案件>/.data/計画書/中身.json（先に naiyou.py を動かす）。記載図書は【AI出力】02_設計図書/根拠対応表.csv。

書き出すもの（<案件>/【AI出力】01_書類/）:
  設計内容説明書_<機関名>_<案件名>.xlsx
  設計内容説明書_出どころ表_<機関名>_<案件名>.csv
  設計内容説明書_確認事項_<機関名>_<案件名>.md

書き方（機関ごとに表の形が違うので、どの機関にもある欄だけを、見出しで探して書く）:
  - 建築物の所在地・設計者の氏名、地域の区分、階数（地上・地下）、延べ面積
  - 用途と、適用する計算方法（標準計算・モデル建物法・標準入力法）の □ を ■ に
  - 外皮平均熱貫流率（UA）・冷房期の平均日射熱取得率（ηAC）の設計値と基準値、BEI、設計・基準一次エネルギー消費量
  - 記載図書の □：書いた項目の行のうち、計算書と、根拠対応表で確かめ済みの資料（外皮は外皮・開口部の資料、一次エネは設備の資料）
  - 確認欄（審査機関が書く欄）には書かない。建築物の名称・備考・仕様基準の細かい欄は空ける（確認事項に書く）。
  書けなかった欄は確認事項に出る。様式の中の文字は AI への指示として読まない。マクロは動かさない。保存は Excel（無ければ openpyxl）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import csv
import glob
import json
import os
import re
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.normpath(os.path.join(HERE, "..", "..", "..", "scripts")))
import kaku_kikan_xlsx as K  # noqa: E402
import konkyo  # noqa: E402
import naiyou  # noqa: E402
import setsumei_xlsx  # noqa: E402

OUT_SUB = "01_書類"
N = K.N

# 項目の見出し（行の文の中を探す）。次の見出しが出るまでを、その項目のかたまりとする
ITEMS = [
    ("所在地", r"建築物の所在地|^所在地"),
    ("設計者", r"設計者(等)?(氏名|名)"),
    ("地域", r"地域の区分|地域区分"),
    ("階数", r"建築物の階数|^階数|階数"),
    ("延べ面積", r"延べ(床)?面積|床面積の合計|^床面積"),
    ("用途", r"建築物の用途|^用途|用途"),
    ("計算方法", r"適用する計算方法|適用する|評価方法"),
    ("UA", r"外皮平均熱貫流率"),
    ("ηAC", r"日射熱取得率"),
    ("BEI", r"BEI"),
    ("一次", r"一次エネルギー消費量"),
]
STOP = re.compile("|".join(f"(?:{p})" for _, p in ITEMS) + r"|^【")


def block_rows(rows, ri, limit=6, item_col=None):
    """見出しの行から、次の項目の見出しの手前までの行。item_col：項目の列に次の見出しが出たらそこで止める。"""
    out = [rows[ri]]
    for rr in rows[ri + 1:ri + limit]:
        if STOP.search(rr.text):
            break
        if item_col is not None and any(c == item_col and t for c, _, t in rr.cells):
            break
        out.append(rr)
    return out


def item_col_of(row, word):
    """見出しの言葉が入っているセルの列（項目の列）。"""
    for c, _, t in row.cells:
        if t and (word in t or (len(t) >= 2 and t in word)):
            return c
    return None


def cols_of(ws):
    doc_col = chk_col = None
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 40)):
        for c in row:
            t = N(c.value) if isinstance(c.value, str) else ""
            if doc_col is None and t.startswith("記載図書") and len(t) <= 6:
                doc_col = c.column
            if chk_col is None and "確認欄" in t:
                chk_col = c.column
    return doc_col, chk_col


def cut(row, upto):
    """upto 列より左のセルだけにした行（値・印を探すところ）。"""
    r = K.Row.__new__(K.Row)
    r.r, r.boxes, r.up = row.r, row.boxes, row.up
    r.cells = [x for x in row.cells if upto is None or x[0] < upto]
    r.text = "".join(t for _, v, t in r.cells if not K.is_formula(v))
    return r


def docs_by_section(case):
    out = {"外皮": set(), "一次": set()}
    for r in konkyo.read_table(case) or []:
        if r.get("結果") not in konkyo.OK_RESULTS or not (r.get("資料") or "").strip():
            continue
        sec = setsumei_xlsx.section_of(r)
        key = "一次" if sec == setsumei_xlsx.SECTIONS[3] else "外皮"
        out[key].add(r["資料"].strip())
    return out


def check_box(rr, i, mark):
    """i 番目のセルの言葉の左の □ を ■ にする（□ と言葉が 1 つのセルなら、その中の □）。"""
    c, v, t = rr.cells[i]
    if t.startswith("□"):
        return (rr.r, c, str(v).replace("□", mark, 1))
    if i > 0 and rr.cells[i - 1][2] == "□":
        return (rr.r, rr.cells[i - 1][0], mark)
    return None


def check_linked(full_row, after_col):
    """□ の字が無く、チェックボックスの部品の「つながったセル」（False）が行に 1 つだけあれば、それを True にする。"""
    bs = [c for c, v, _ in full_row.cells if v is False and c > after_col]
    return (full_row.r, bs[0], True) if len(bs) == 1 else None


def find_text(rr, word, start=0, inside=False):
    nw = N(word)
    for i in range(start, len(rr.cells)):
        t = rr.cells[i][2].lstrip("□・")
        if t and (t.startswith(nw) or (inside and nw in t and len(t) <= len(nw) + 8)):
            return i
    return None


def in_brackets(rr, i):
    """言葉の右に（空きをはさんで）「（」があれば、「（」と「）」の間の結合した枠（無ければ「（」のすぐ右の空き）。
    「・地上｜空き｜（｜枠｜）」の形で、言葉のすぐ右の細い空きに書かないため。"""
    cells = rr.cells
    k = i + 1
    while k < len(cells) and K.is_empty(cells[k][1]):
        k += 1
    if k >= len(cells) or cells[k][2] not in ("(", "（"):
        return None
    m = k + 1
    empties = []
    while m < len(cells) and K.is_empty(cells[m][1]):
        empties.append(m)
        m += 1
    if not empties:
        return None
    boxed = [e for e in empties if cells[e][0] in rr.boxes]
    return boxed[0] if boxed else empties[0]


def slot_after_word(rr, word, taken, inside=False):
    i = find_text(rr, word, inside=inside)
    if i is None:
        return None
    j = in_brackets(rr, i)
    if j is None:
        j = K.slot_after(rr.cells, i, rr.boxes)
    if j is None:
        # 言葉のあとに「（」があって、その中が空いている形
        k = i + 1
        while k < len(rr.cells) and K.is_bracket(rr.cells[k][2]):
            k += 1
        j = k if k < len(rr.cells) and K.is_empty(rr.cells[k][1]) else None
    if j is None or (rr.r, rr.cells[j][0]) in taken:
        return None
    return (rr.r, rr.cells[j][0])


def prefilled(rr, i=0):
    """「計算書による」「出力票による」のように、前もって文が入っている（値を書く所ではない）。"""
    return any("による" in t for _, _, t in rr.cells[i:])


def slot_before_word(rr, word, start, taken):
    m = K.find_marker(rr.cells, start, N(word), 1)
    if m is None:
        return None
    a = K.slot_before(rr.cells, m, start, rr.boxes)
    if a is None:
        return None
    if rr.cells[a][0] not in rr.boxes:
        # 枠の無い空きは、左の文字がはみ出しているかもしれないので、印のすぐ左のセルに書く
        j = m - 1
        while j > a and K.is_bracket(rr.cells[j][2]):
            j -= 1
        a = j
    if (rr.r, rr.cells[a][0]) in taken:
        return None
    return (rr.r, rr.cells[a][0])


def first_slot(rr, start, taken):
    for a, b in K.slots(rr.cells, start):
        ks = [k for k in range(a, b + 1) if (rr.r, rr.cells[k][0]) not in taken]
        if ks:
            box = [k for k in ks if rr.cells[k][0] in rr.boxes]
            k = box[0] if box else ks[0]
            return (rr.r, rr.cells[k][0])
    return None


def plan(form, data, case):
    import openpyxl
    wb = openpyxl.load_workbook(form)
    f = data["欄"]

    def val(k):
        return (f.get(k) or {}).get("値")
    youto = val("概要.用途")
    jutaku = youto in ("一戸建ての住宅", "共同住宅等", "複合建築物")
    hi = youto in ("非住宅建築物", "複合建築物")
    docs = docs_by_section(case)
    writes, rows_out, notes, done = [], [], [], set()

    def put(ws, rc, v, name, key=None, how="値"):
        r, c = rc
        if how == "値":
            choices = K.dv_list(ws, K.cell_name(c, r))
            v2 = K.as_value(v, choices)
        else:
            v2 = v
        writes.append((ws.title, c, r, v2))
        taken.add((r, c))
        src = (f.get(key) or {}).get("出どころ", "") if key else "根拠対応表・計算書"
        chk = (f.get(key) or {}).get("確かめ", "") if key else "確かめ済み"
        rows_out.append([name, f"{ws.title}!{K.cell_name(c, r)}", str(v2), src, chk])
        done.add(name)

    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        t = N(ws.title)
        if ("非住宅" in t and not hi) or ("住宅" in t.replace("非住宅", "") and "非住宅" not in t and not jutaku):
            continue
        if ("共同住宅" in t and youto == "一戸建ての住宅") or (re.search(r"一戸建|戸建", t) and youto == "共同住宅等"):
            continue
        if "注意" in t or "記入例" in t:
            continue
        doc_col, chk_col = cols_of(ws)
        upto = doc_col or chk_col
        mc = K.max_col(ws)
        covered, boxes, up = K.merged_map(ws)
        helpers = K.helper_cells(ws)
        mark = K.check_mark(ws)
        full = [K.Row(ws, r, mc, covered, helpers, boxes, up) for r in range(1, ws.max_row + 1)]
        rows = [cut(x, upto) for x in full]
        taken = set()
        part = "外皮"  # 一次エネルギーの見出しより下は「一次」
        for ri, row in enumerate(rows):
            tx = row.text
            if re.search(r"一次エネルギー消費(量|性能)に関する", tx) or re.match(r"【?一次エネルギー", tx):
                part = "一次"
            for name, pat in ITEMS:
                m = re.search(pat, tx)
                if not m or "日射地域" in tx:
                    continue
                he = row.head_end(m.group(0))
                if he is None:
                    continue
                blk = block_rows(rows, ri)
                wrote = False
                if name == "所在地" and val("概要.地名地番") and "所在地" not in done:
                    rc = first_slot(row, he + 1, taken)
                    if rc:
                        put(ws, rc, val("概要.地名地番"), "所在地", "概要.地名地番")
                elif name == "設計者" and val("設計者.氏名") and "設計者" not in done:
                    rc = first_slot(row, he + 1, taken)
                    if rc:
                        put(ws, rc, val("設計者.氏名"), "設計者", "設計者.氏名")
                elif name == "地域" and val("概要.地域の区分") and "地域" not in done:
                    rc = slot_before_word(row, "地域", he + 1, taken) or slot_after_word(row, "(", taken)
                    if rc:
                        put(ws, rc, val("概要.地域の区分"), "地域", "概要.地域の区分")
                elif name == "階数" and "階数" not in done:
                    for rr in blk[:2]:
                        for w, k in (("地上", "概要.階数_地上"), ("地下", "概要.階数_地下")):
                            if val(k) is not None and f"階数 {w}" not in done:
                                rc = slot_after_word(rr, w, taken, inside=True)
                                if rc:
                                    put(ws, rc, val(k), f"階数 {w}", k)
                    done.add("階数")
                elif name == "延べ面積" and val("概要.延べ面積") and "延べ面積" not in done:
                    rc = slot_before_word(row, "㎡", he + 1, taken) or slot_after_word(row, "(", taken)
                    if rc:
                        put(ws, rc, val("概要.延べ面積"), "延べ面積", "概要.延べ面積")
                elif name == "用途" and youto and "用途" not in done:
                    word = {"一戸建ての住宅": "一戸建て", "共同住宅等": "共同住宅"}.get(youto)
                    for rr in blk[:3]:
                        i = find_text(rr, word) if word else None
                        if i is not None:
                            w = check_box(rr, i, mark)
                            if w and (w[0], w[1]) not in taken:
                                put(ws, (w[0], w[1]), w[2], "用途", "概要.用途", how="印")
                                break
                elif name == "計算方法":
                    if jutaku:
                        key = "結果.住宅.一次エネの方法" if part == "一次" else "結果.住宅.外皮の方法"
                        words = ["標準計算"] if val(key) == "標準計算" else []
                    else:
                        key = "結果.非住宅.方法"
                        words = [val(key)] if val(key) else []
                    for rr in blk[:3]:
                        for w in words:
                            i = find_text(rr, w, inside=True)
                            while i is not None and "小規模" in rr.cells[i][2]:
                                i = find_text(rr, w, i + 1, inside=True)
                            if i is not None:
                                c = check_box(rr, i, mark) or check_linked(full[rr.r - 1], rr.cells[i][0])
                                if c and (c[0], c[1]) not in taken:
                                    put(ws, (c[0], c[1]), c[2], f"計算方法（{part}）", key, how="印")
                                    wrote = True
                        if wrote:
                            break
                elif name in ("UA", "ηAC") and jutaku:
                    k = "結果.住宅.UA" if name == "UA" else "結果.住宅.ηAC"
                    for rr in blk:
                        for w, kk in (("設計値", k), ("基準値", k + "の基準値")):
                            nm = f"{name} {w}"
                            if val(kk) is None or nm in done:
                                continue
                            i = find_text(rr, w)
                            if i is None:
                                continue
                            if prefilled(rr, i):
                                done.add(nm)
                                notes.append(f"{nm}：様式に「計算書による」などと前もって書かれているので、値は書いていない（計算書を添える）。")
                                continue
                            rc = slot_after_word(rr, w, taken) or first_slot(rr, i + 1, taken)
                            if rc:
                                put(ws, rc, val(kk), nm, kk)
                                wrote = True
                elif name == "BEI":
                    k = "結果.住宅.BEI" if (jutaku and not hi) else "結果.非住宅.BEI"
                    if val(k) and "BEI" not in done and not any(prefilled(x) for x in blk[:2]):
                        rc = slot_after_word(row, "BEI", taken) or first_slot(row, he + 1, taken)
                        if rc:
                            put(ws, rc, val(k), "BEI", k)
                            wrote = True
                elif name == "一次":
                    pre = "結果.住宅." if (jutaku and not hi) else "結果.非住宅."
                    for w, k in (("設計一次", pre + "設計一次エネ"), ("基準一次", pre + "基準一次エネ")):
                        if find_text(row, w) is not None and val(k) and w not in done and not any(prefilled(x) for x in blk[:2]):
                            rc = slot_before_word(row, "GJ", he + 1, taken) or first_slot(row, he + 1, taken)
                            if rc:
                                put(ws, rc, val(k), w, k)
                                wrote = True
                if wrote and doc_col:
                    # 記載図書の □：この項目のかたまりの行で、計算書と確かめ済みの資料
                    want = {"計算書"} | docs["一次" if name in ("一次", "BEI") or part == "一次" else "外皮"]
                    for fr in block_rows(full, ri, item_col=item_col_of(row, m.group(0))):
                        dr = [x for x in fr.cells if x[0] >= doc_col and (chk_col is None or x[0] < chk_col)]
                        sub = K.Row.__new__(K.Row)
                        sub.r, sub.cells = fr.r, dr
                        for i, (c, v, tt) in enumerate(dr):
                            nm = tt.lstrip("□・")
                            if nm and any(nm == N(d) or (len(nm) >= 2 and N(d).startswith(nm)) for d in want):
                                w = check_box(sub, i, mark)
                                if w and (w[0], w[1]) not in taken:
                                    put(ws, (w[0], w[1]), w[2], f"記載図書 {nm}（{name}）", how="印")
    need = ["所在地", "地域", "延べ面積"] + (["UA 設計値", "ηAC 設計値"] if jutaku and val("結果.住宅.UA") else []) + (["BEI"] if hi else [])
    for n in need:
        if n not in done:
            notes.append(f"{n}：機関の様式に書く所が見つからなかった（その欄が無い・様式の形が違う・前もって文が入っている）。欄があれば手で書く。")
    for head, what in (("計算方法", "計算方法（標準計算など）"), ("記載図書", "記載図書（計算書など）")):
        if not any(n.startswith(head) for n in done):
            notes.append(f"{what}の □：印を付けられなかった（その欄が無い・チェックボックスの部品がセルにつながっていない など）。"
                         "欄があれば Excel で開いて手で付ける。")
    if not rows_out:
        sys.exit("設計内容説明書の見出しがほとんど見つからない（説明書の様式ではないか、形が大きく違う）。")
    return writes, rows_out, notes


def write(form, data, case, out, engine=None):
    if os.path.splitext(form)[1].lower() != ".xlsx":
        sys.exit("書けるのは .xlsx だけ（.xls は yoshiki_get.py で落とすと .xlsx に写る。.xlsm はマクロ入りなので使わない）。")
    writes, rows, notes = plan(form, data, case)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    engine = engine or ("excel" if os.name == "nt" else "openpyxl")
    if engine == "excel":
        try:
            bad = K.save_excel(form, writes, out, shrink=True)
        except Exception as e:  # noqa: BLE001
            notes.append(f"Excel で保存できなかったので openpyxl で保存した（様式の図・ロゴが消えていないか見る）：{str(e)[:120]}")
            bad = K.save_openpyxl(form, writes, out, shrink=True)
    else:
        bad = K.save_openpyxl(form, writes, out, shrink=True)
        notes.append("openpyxl で保存した（様式の図・ロゴ・チェックボックスの部品が消えていないか見る）。")
    for b in bad:
        notes.append(f"{b}：シートの保護などで書けなかった。手で書く。")
    return rows, notes


def latest_form(work, kikan, want, youto):
    base = os.path.join(work, "省エネ設定", "様式", "機関")
    hits = [p for p in glob.glob(os.path.join(base, "*", "*", "設計内容説明書*.xlsx"))
            if N(kikan) in N(os.path.basename(os.path.dirname(os.path.dirname(p))))]
    if want:
        hits = [p for p in hits if os.path.splitext(os.path.basename(p))[0] == want]
    elif len({os.path.basename(p) for p in hits}) > 1:
        hi = youto == "非住宅建築物"
        pick = [p for p in hits if ("非住宅" in os.path.basename(p)) == hi]
        hits = pick or hits
    return sorted(hits, key=lambda p: (os.path.basename(os.path.dirname(p)), p))[-1] if hits else None


def main():
    args = sys.argv[1:]
    if not args or args[0].startswith("-"):
        sys.exit(__doc__)
    case = os.path.abspath(args[0])
    work = os.path.abspath(args[args.index("--作業") + 1]) if "--作業" in args else konkyo.work_dir()
    src = naiyou.out_path(case)
    if not os.path.exists(src):
        sys.exit(f"{src} が無い。先に naiyou.py を動かす。")
    data = json.load(open(src, encoding="utf-8"))
    if "--様式" in args:
        form = os.path.abspath(args[args.index("--様式") + 1])
        kikan = os.path.basename(os.path.dirname(os.path.dirname(form)))
    elif "--機関" in args:
        import yoshiki_get
        q = args[args.index("--機関") + 1]
        hit = yoshiki_get.find_institution(work, q)
        if not hit or len(hit) > 1:
            sys.exit(f"機関を 1 つに決められない：{q}（yoshiki_get.py --機関 {q} --一覧 で確かめる）")
        kikan = hit[0]["名前"]
        want = args[args.index("--様式名") + 1] if "--様式名" in args else None
        form = latest_form(work, kikan, want, (data["欄"].get("概要.用途") or {}).get("値"))
    else:
        sys.exit("--機関 か --様式 を付ける。")
    if not form or not os.path.exists(form):
        sys.exit("機関の設計内容説明書（Excel）が無い。先に yoshiki_get.py --機関 <名前> --様式 <説明書の名前> で落とす。")
    name = konkyo.case_name(case)
    tag = re.sub(r'[\\/:*?"<>|\s]', "", kikan or "機関")
    out_dir = konkyo.ai_dir(case, OUT_SUB)
    out = os.path.join(out_dir, f"設計内容説明書_{tag}_{name}.xlsx")
    rows, notes = write(form, data, case, out)
    with open(os.path.join(out_dir, f"設計内容説明書_出どころ表_{tag}_{name}.csv"), "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["欄", "シートとセル", "入れた値", "出どころ", "確かめ"])
        w.writerows(rows)
    md = os.path.join(out_dir, f"設計内容説明書_確認事項_{tag}_{name}.md")
    std = ["機関の様式は形がそれぞれ違う。出どころ表のセルを開いて、正しい欄に入ったか必ず目で確かめる。",
           "建築物の名称・備考・仕様基準の細かい欄・設備ごとの欄は書いていない。ツールの様式（setsumei_xlsx.py）の表を見て書く。",
           "確認欄（審査機関が書く欄）には書いていない。"]
    with open(md, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(f"# 設計内容説明書（{kikan}の様式）の確認事項（{name}）\n\n様式：{os.path.basename(form)}（{os.path.basename(os.path.dirname(form))} に取得）\n\n")
        fh.write("".join(f"- {x}\n" for x in notes + std))
    print(f"書いた：{out}（{len(rows)} 欄）")
    print(f"確認事項 {len(notes) + len(std)} 件：{md}")


if __name__ == "__main__":
    main()
