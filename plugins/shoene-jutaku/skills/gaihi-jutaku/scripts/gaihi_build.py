# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""集計表入力.yaml から、住宅の外皮計算用の集計表（Excel）と WEBプログラム入力一覧（CSV）を作る。

特定の計算ソフトや社内様式には依存しない。Excel は新しく作る（様式の写しは使わない）。
集計表には式を残し（どの値から出たか追えるように）、CSV には計算済みの数値を書く（WEBプログラムへの入力用）。

使い方:
  python -I gaihi_build.py <集計表入力.yaml> <出力.xlsx>            集計表と、同じ場所に <出力>_WEB入力一覧.csv を作る
  python -I gaihi_build.py <集計表入力.yaml> <出力.xlsx> --check    書き方の誤りだけ確かめる（ファイルは作らない）

決まり:
  - 出力先に同名があれば止まる（上書きしない。_v2 を付ける）。
  - U・η・ψ が空の部位は計算しない（推測で埋めない）。外皮平均熱貫流率の概算は、空きがあれば出さない。
  - 概算は確かめ用。正式な値は WEBプログラム（住宅・住戸の外皮性能の計算プログラム）で出す。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import ast
import csv
import operator
import os
import sys

import yaml

HOI = ["北", "北東", "東", "南東", "南", "南西", "西", "北西"]
errors, notes = [], []


def num(v, where):
    """数か "=式"（四則演算と括弧だけ）を数にする。空は None。"""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().lstrip("=")
    ops = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv,
           ast.USub: operator.neg, ast.UAdd: operator.pos}

    def ev(n):
        if isinstance(n, ast.Expression):
            return ev(n.body)
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return float(n.value)
        if isinstance(n, ast.BinOp) and type(n.op) in ops:
            return ops[type(n.op)](ev(n.left), ev(n.right))
        if isinstance(n, ast.UnaryOp) and type(n.op) in ops:
            return ops[type(n.op)](ev(n.operand))
        raise ValueError
    try:
        return ev(ast.parse(s, mode="eval"))
    except Exception:
        errors.append(f"{where}: 数か四則演算の式でない → {v!r}")
        return None


def fx(v):
    """Excel に書く値（式はそのまま、数は数）。"""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return v
    s = str(v).strip()
    return s if s.startswith("=") else ("=" + s if any(c in s for c in "+-*/") else num(s, "値"))


def parse(d):
    """集計表入力（YAML を読んだ dict）を、開口部・外壁・床・屋根・土間床外周に分けて数にする。
    誤りは errors、確かめることは notes に足す。外皮計算書（gaihi_keisansho.py）もこれを使う。"""
    spec = d.get("仕様") or {}
    kihon = d.get("基本情報") or {}

    def spec_val(name, key, where):
        if not name:
            return None
        if name not in spec:
            notes.append(f"{where}: 仕様「{name}」が 仕様: に無い（{key} は空）")
            return None
        return num((spec[name] or {}).get(key), f"仕様 {name} の {key}")

    # ---- 開口部 ----
    opn = {}
    for i, o in enumerate(d.get("開口部") or []):
        k = str(o.get("記号", "")).strip()
        if not k:
            errors.append(f"開口部 {i + 1} 行目: 記号が無い"); continue
        if k in opn:
            errors.append(f"開口部: 記号 {k} が2回ある")
        w, h = num(o.get("W"), f"開口部 {k} W"), num(o.get("H"), f"開口部 {k} H")
        opn[k] = dict(o, 記号=k, A=None if w is None or h is None else round(w * h, 2),
                      U=num(o.get("U"), f"開口部 {k} U"), η=num(o.get("η"), f"開口部 {k} η"))
        if opn[k]["U"] is None:
            notes.append(f"開口部 {k}: U が空")
        if o.get("種別", "窓") == "窓" and opn[k]["η"] is None:
            notes.append(f"開口部 {k}: η が空" + ("（ηg はある。外皮計算書は ηg×枠の係数で計算する）" if o.get("ηg") not in (None, "") else ""))
    used = {k: 0 for k in opn}

    def split_open(s, where):
        out = []
        for p in str(s or "").replace(",", "+").split("+"):
            p = p.strip()
            if not p:
                continue
            if p not in opn:
                errors.append(f"{where}: 開口部 {p} が 開口部: に無い")
            else:
                used[p] += 1
            out.append(p)
        return out

    # ---- 外壁 ----
    walls = []
    for i, w in enumerate(d.get("壁") or []):
        where = f"壁 {i + 1} 行目"
        if w.get("方位") not in HOI:
            errors.append(f"{where}: 方位が {w.get('方位')!r}（{'/'.join(HOI)} のどれか）")
        L, H = num(w.get("長さ"), where + " 長さ"), num(w.get("高さ"), where + " 高さ")
        ops = split_open(w.get("開口部"), where)
        A_ = num(w.get("面積"), where + " 面積")    # CAD求積などの面積をそのまま（長さ×高さより先）
        gross = round(A_, 2) if A_ is not None else (None if L is None or H is None else round(L * H, 2))
        oa = sum(opn[p]["A"] or 0 for p in ops if p in opn)
        walls.append(dict(w, _L=L, _H=H, _gross=gross, _open=ops, _oa=round(oa, 2),
                          _net=None if gross is None else round(gross - oa, 2),
                          _C=num(w.get("C", 1.0), where + " C"), _U=spec_val(w.get("仕様"), "U", where)))
        if gross is not None and oa > gross:
            errors.append(f"{where}: 開口部の面積 {oa:.2f} が壁の面積 {gross:.2f} より大きい")
    walls.sort(key=lambda w: (str(w.get("住戸", "A")), str(w.get("階", "")),
                              HOI.index(w["方位"]) if w.get("方位") in HOI else 99))

    # ---- 床・屋根・外気床・土間床外周・居室 ----
    floors = []
    for i, g in enumerate(d.get("床") or []):
        for part, cdef in (("床断熱", 0.7), ("外気床", 1.0), ("土間床", None), ("界床", None)):
            if g.get(part) in (None, ""):
                continue
            where = f"床 {i + 1} 行目 {part}"
            sp = g.get(f"{part}の仕様")
            floors.append(dict(住戸=g.get("住戸", "A"), 階=g.get("階"), 区分=part, 式=g[part], _A=num(g[part], where),
                               _C=num(g.get(f"{part}のC", cdef), where + " C"), 仕様=sp,
                               _U=spec_val(sp, "U", where) if part in ("床断熱", "外気床") else None,
                               出どころ=g.get("出どころ", "")))
            if part == "界床":
                notes.append(f"{where}: 界床は扱い（温度差係数）を確かめる")
    for i, g in enumerate(d.get("外気床") or []):
        where = f"外気床 {i + 1} 行目"
        W, Hh = num(g.get("W"), where), num(g.get("H"), where)
        floors.append(dict(住戸=g.get("住戸", "A"), 階=g.get("階"), 区分="外気床", 式=f"={g.get('W')}*{g.get('H')}",
                           _A=None if W is None or Hh is None else round(W * Hh, 2), _C=1.0, 仕様=g.get("仕様"),
                           _U=spec_val(g.get("仕様"), "U", where), 出どころ=g.get("出どころ", "")))
    roofs = []
    for i, g in enumerate(d.get("屋根") or []):
        where = f"屋根 {i + 1} 行目"
        sky = split_open(g.get("窓"), where)
        if g.get("屋根") not in (None, ""):
            sp = g.get("屋根の仕様")
            roofs.append(dict(住戸=g.get("住戸", "A"), 階=g.get("階"), 種別=g.get("屋根の種別", "屋根"), 式=g["屋根"],
                              _A=num(g["屋根"], where), _C=num(g.get("屋根のC", 1.0), where + " C"), 仕様=sp,
                              _U=spec_val(sp, "U", where), _sky=sky, 出どころ=g.get("出どころ", "")))
        if g.get("界床") not in (None, ""):
            notes.append(f"{where}: 界床（上階の住戸）は扱いを確かめる")
    perims = []
    for i, g in enumerate(d.get("土間床外周") or []):
        where = f"土間床外周 {i + 1} 行目"
        ls = [num(x, where) for x in (g.get("長さ") or [])]
        adj = str(g.get("隣接", ""))
        if adj == "住戸":
            continue
        c = 1.0 if "1.0" in adj else 0.7 if "0.7" in adj else num(g.get("C"), where + " C")
        perims.append(dict(住戸=g.get("住戸", "A"), 隣接=adj, 長さ=g.get("長さ") or [],
                           _L=round(sum(x or 0 for x in ls), 3), _C=c,
                           _psi=spec_val(g.get("仕様", "土間床外周"), "psi", where), 出どころ=g.get("出どころ", "")))

    for k, n in used.items():
        if n == 0:
            notes.append(f"開口部 {k}: どの壁・屋根にも付いていない")

    return kihon, spec, opn, walls, floors, roofs, perims


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    check = "--check" in sys.argv
    if len(args) < 1 or (not check and len(args) < 2):
        sys.exit(__doc__)
    d = yaml.safe_load(open(args[0], encoding="utf-8")) or {}
    kihon, spec, opn, walls, floors, roofs, perims = parse(d)

    if errors:
        print("誤り:"); [print("  " + e) for e in errors]
    if notes:
        print("要確認（自動）:"); [print("  " + e) for e in notes]
    if check:
        print("書き方の確認:", "OK" if not errors else f"誤り {len(errors)} 件")
        sys.exit(1 if errors else 0)
    if errors:
        sys.exit("誤りを直してから作る")

    out = args[1]
    csv_out = os.path.splitext(out)[0] + "_WEB入力一覧.csv"
    for f in (out, csv_out):
        if os.path.exists(f):
            sys.exit(f"保存先が既にある（上書きしない。_v2 を付ける）: {f}")
    build_xlsx(out, d, kihon, spec, opn, walls, floors, roofs, perims)
    build_csv(csv_out, opn, walls, floors, roofs, perims)
    print("保存:", out); print("保存:", csv_out)


def mono_font(wb, name="游ゴシック"):
    """色は白黒だけ・字は游ゴシック（太字なし）。見出しの塗りは灰色 217（D9D9D9）だけ残す。"""
    from openpyxl.styles import Font
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None or c.has_style:
                    f = c.font
                    c.font = Font(name=name, size=f.size or 11, bold=False, italic=f.italic, underline=f.underline)


def build_xlsx(out, d, kihon, spec, opn, walls, floors, roofs, perims):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    head = PatternFill("solid", fgColor="D9D9D9")   # 見出しは灰色 217（色は白黒だけ）
    bold = Font(name="游ゴシック", bold=False)

    def sheet(name, cols, widths=None, first=False):
        ws = wb.active if first else wb.create_sheet(name)
        ws.title = name
        ws.append(cols)
        for c in ws[1]:
            c.fill, c.font, c.alignment = head, bold, Alignment(wrap_text=True, vertical="center")
        for i, wdt in enumerate(widths or [12] * len(cols)):
            ws.column_dimensions[get_column_letter(i + 1)].width = wdt
        ws.freeze_panes = "A2"
        return ws

    ws = sheet("基本情報", ["項目", "値"], [18, 50], first=True)
    ws.append(["案件", d.get("案件", "")])
    for k, v in kihon.items():
        ws.append([k, v])
    ws.append([])
    ws.append(["仕様", "U（W/㎡K）", "ψ（W/mK）", "出どころ"])
    for k, v in spec.items():
        v = v or {}
        ws.append([k, v.get("U"), v.get("psi"), v.get("出どころ", "")])
    ws.append([])
    ws.append(["注", "この集計表は外皮計算の下書き。正式な値は WEBプログラム（住宅・住戸の外皮性能の計算プログラム）で出す。"])

    ws = sheet("開口部", ["種別", "記号", "W", "H", "面積A", "U", "η", "出どころ"], [8, 10, 8, 8, 9, 8, 8, 40])
    orow = {}
    for o in opn.values():
        r = ws.max_row + 1
        orow[o["記号"]] = r
        ws.append([o.get("種別", "窓"), o["記号"], num(o.get("W"), ""), num(o.get("H"), ""), f"=ROUND(C{r}*D{r},2)",
                   o["U"], o["η"], o.get("出どころ", "")])

    def oref(ops):
        return "=" + "+".join(f"開口部!E{orow[p]}" for p in ops) if ops else 0

    ws = sheet("外壁", ["住戸", "方位", "階", "仕様", "C(H)", "長さ", "高さ", "総面積", "開口部", "開口面積", "正味面積", "U", "出どころ"],
               [6, 6, 6, 12, 6, 8, 8, 9, 16, 9, 9, 7, 40])
    wrow = []
    for w in walls:
        r = ws.max_row + 1
        wrow.append(r)
        ws.append([w.get("住戸", "A"), w["方位"], w.get("階"), w.get("仕様"), w["_C"], w["_L"], w["_H"],
                   f"=ROUND(F{r}*G{r},2)", "+".join(w["_open"]), oref(w["_open"]), f"=H{r}-J{r}", w["_U"], w.get("出どころ", "")])

    ws = sheet("床", ["住戸", "階", "区分", "面積", "C(H)", "仕様", "U", "出どころ"], [6, 6, 8, 12, 6, 12, 7, 40])
    frow = []
    for f in floors:
        frow.append(ws.max_row + 1)
        ws.append([f["住戸"], f["階"], f["区分"], fx(f["式"]), f["_C"] if f["区分"] in ("床断熱", "外気床") else None,
                   f["仕様"], f["_U"], f["出どころ"]])

    ws = sheet("屋根・天井", ["住戸", "階", "種別", "面積", "C(H)", "仕様", "U", "天窓", "出どころ"], [6, 6, 6, 12, 6, 12, 7, 14, 40])
    rrow = []
    for g in roofs:
        rrow.append(ws.max_row + 1)
        ws.append([g["住戸"], g["階"], g["種別"], fx(g["式"]), g["_C"], g["仕様"], g["_U"], "+".join(g["_sky"]), g["出どころ"]])

    ws = sheet("土間床外周", ["住戸", "隣接", "長さ", "式", "C(H)", "ψ", "出どころ"], [6, 8, 9, 24, 6, 7, 40])
    prow = []
    for g in perims:
        r = ws.max_row + 1
        prow.append(r)
        ws.append([g["住戸"], g["隣接"], "=" + "+".join(str(x) for x in (g["長さ"] or [0])), "+".join(str(x) for x in g["長さ"]),
                   g["_C"], g["_psi"], g["出どころ"]])

    ws = sheet("居室", ["住戸", "種別", "面積", "式", "出どころ"], [6, 12, 10, 30, 40])
    for g in d.get("居室") or []:
        f = str(g.get("式", ""))
        ws.append([g.get("住戸", "A"), g.get("種別"), f if f.startswith("=") else "=" + f, f.lstrip("="), g.get("出どころ", "")])

    # 外皮入力一覧（WEBプログラムに入れる順。値は各シートへの参照）
    ws = sheet("外皮入力一覧", ["区分", "部位", "方位", "面積・長さ", "H", "U・ψ", "η", "A×U×H", "参照"],
               [10, 14, 6, 11, 6, 7, 7, 10, 22])

    def row(kind, part, hoi, a, h, u, eta, ref ):
        r = ws.max_row + 1
        ws.append([kind, part, hoi, a, h, u, eta, f'=IF(OR(D{r}="",E{r}="",F{r}=""),"",D{r}*E{r}*F{r})', ref])

    for f, r in zip(floors, frow):
        if f["区分"] == "土間床":
            row("土間床", "土間床（面積）", "", f"=床!D{r}", None, None, None, f"床!{r}行")
        elif f["区分"] in ("床断熱", "外気床"):
            row("床", f"{f['区分']}（{f['仕様']}）" if f['仕様'] else f['区分'], "", f"=床!D{r}", f"=床!E{r}", f"=床!G{r}", None, f"床!{r}行")
    for g, r in zip(roofs, rrow):
        row(g["種別"], g["仕様"] or g["種別"], "上面", f"=屋根・天井!D{r}", f"=屋根・天井!E{r}", f"=屋根・天井!G{r}", None, f"屋根・天井!{r}行")
        for p in g["_sky"]:
            o = orow[p]
            row("窓（天窓）", p, "上面", f"=開口部!E{o}", f"=屋根・天井!E{r}", f"=開口部!F{o}", f"=開口部!G{o}", f"開口部!{o}行")
    for w, r in zip(walls, wrow):
        row("外壁", w.get("仕様"), w["方位"], f"=外壁!K{r}", f"=外壁!E{r}", f"=外壁!L{r}", None, f"外壁!{r}行")
        for p in w["_open"]:
            o = orow[p]
            kind = "ドア" if opn[p].get("種別") == "ドア" else "窓"
            row(kind, p, w["方位"], f"=開口部!E{o}", f"=外壁!E{r}", f"=開口部!F{o}", f"=開口部!G{o}" if kind == "窓" else None, f"開口部!{o}行")
    last_area = ws.max_row
    for g, r in zip(perims, prow):
        row("土間床外周", g["隣接"], "", f"=土間床外周!C{r}", f"=土間床外周!E{r}", f"=土間床外周!F{r}", None, f"土間床外周!{r}行")
    n = ws.max_row
    ws.append([])
    ws.append(["外皮面積の合計", "", "", f"=SUM(D2:D{last_area})"])
    s1 = ws.max_row
    ws.append(["熱損失の合計", "", "", f"=SUM(H2:H{n})"])
    s2 = ws.max_row
    ws.append(["空きのある行", "", "", f'=COUNTIF(H2:H{n},"")-COUNTIFS(A2:A{n},"土間床")'])
    s3 = ws.max_row
    ws.append(["UA 概算（確かめ用）", "", "", f'=IF(D{s3}>0,"U・ψ に空きあり（概算なし）",ROUND(D{s2}/D{s1},2))'])
    for r in range(s1, ws.max_row + 1):
        ws.cell(r, 1).font = bold
    ws.append(["", "正式な UA・ηAC は WEBプログラムで出す。ηAC は付属部材・庇の条件が要るので、ここでは出さない。"])

    ws = sheet("要確認", ["番号", "内容"], [6, 90])
    for i, s in enumerate(list(d.get("要確認") or []) + notes):
        ws.append([i + 1, s])
    mono_font(wb)
    wb.save(out)


def build_csv(out, opn, walls, floors, roofs, perims):
    rows = [["区分", "部位", "方位", "面積・長さ", "H", "U・ψ", "η", "参照"]]
    for f in floors:
        if f["区分"] == "土間床":
            rows.append(["土間床", "土間床（面積）", "", f["_A"], "", "", "", f["出どころ"]])
        elif f["区分"] in ("床断熱", "外気床"):
            rows.append(["床", f"{f['区分']}（{f['仕様']}）" if f['仕様'] else f['区分'], "", f["_A"], f["_C"], f["_U"], "", f["出どころ"]])
    for g in roofs:
        rows.append([g["種別"], g["仕様"] or g["種別"], "上面", g["_A"], g["_C"], g["_U"], "", g["出どころ"]])
        for p in g["_sky"]:
            rows.append(["窓（天窓）", p, "上面", opn[p]["A"], g["_C"], opn[p]["U"], opn[p]["η"], opn[p].get("出どころ", "")])
    for w in walls:
        rows.append(["外壁", w.get("仕様"), w["方位"], w["_net"], w["_C"], w["_U"], "", w.get("出どころ", "")])
        for p in w["_open"]:
            kind = "ドア" if opn[p].get("種別") == "ドア" else "窓"
            rows.append([kind, p, w["方位"], opn[p]["A"], w["_C"], opn[p]["U"], opn[p]["η"] if kind == "窓" else "", opn[p].get("出どころ", "")])
    for g in perims:
        rows.append(["土間床外周", g["隣接"], "", g["_L"], g["_C"], g["_psi"], "", g["出どころ"]])
    with open(out, "w", encoding="utf-8-sig", newline="") as fp:
        csv.writer(fp).writerows([["" if v is None else (round(v, 3) if isinstance(v, float) else v) for v in r] for r in rows])


if __name__ == "__main__":
    main()
