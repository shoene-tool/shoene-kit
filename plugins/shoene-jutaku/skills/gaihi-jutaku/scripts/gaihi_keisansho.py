# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""集計表入力.yaml から、オリジナルの外皮計算書（Excel。式が残る）を作り、印刷した形の PDF にする。

使い方:
  python -I gaihi_keisansho.py tsukuru <集計表入力.yaml> <外皮計算書.xlsx>     Excel を作る（同名があれば止まる）
  python -I gaihi_keisansho.py pdf <外皮計算書.xlsx> <外皮計算書.pdf>          Excel で計算し直して PDF にし、UA・ηAC・判定を出す
  python -I gaihi_keisansho.py tsukuru <yaml> <xlsx> --pdf <pdf>              続けて PDF も
  （pdf は表紙の 物件名・建築地・地域の区分・設計者・作成日 が空なら止まる。下書きで出すときだけ --shitagaki）

できるもの:
  - 表紙・結果一覧（基準値と判定）・部位別の熱貫流率・部位リスト（構造ごと・基礎）・熱橋リスト・開口部リスト・住戸ごとの計算書。
  - 計算は Excel の式（評価方法2024 の標準計算ルート。丸めも同じ）。PDF は使ったシート・使った行だけ。
    住戸ごとの計算書は A3 横、ほかは A4 縦。白黒・游ゴシック・太字なし。
  - PDF には Microsoft Excel が要る（Excel で計算し直してから印刷する）。

決まり:
  - U・η・ψ が空の部位は空のまま（推測で埋めない）。計算書の右端に × が出て、判定は「確認」になる。
  - 仕様に層（材料・λ・厚さ）を書けば、部位リストで U を計算する。書かなければ U の値を「U（仕様書・カタログの値）」の欄に入れる。
  - 表紙の 建築地・設計者（資格・登録番号・氏名）・作成日 は、集計表入力の「表紙:」（無ければ「基本情報:」）から入れる。
    無ければ案件の .data/書類入力データ.md の同じ名前の行（「建築地：…」など）から。作成日が無ければ今日。
    それでも空の欄は「要確認」に出す（計算表紙の様式＝確認申請書の設計者と同じものを入れる。推測で埋めない）。
  - 集計表入力の書き方は gaihi_build.py と同じ（同じ読み方 parse を使う）。仕様には次も書ける：
      構造: RC造／鉄骨造／木造（無ければ 基本情報 の構造）　外気側: 外気／通気層／小屋裏／床下　層: [[材料, λ, 厚さmm], ...]
  - 壁は 長さ・高さ（計算書で 幅×高さ）か、面積（CAD求積の面積をそのまま。出どころに求積図の頁を書く）。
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


COVER = [("D8", "建築地", ("建築地", "建設地", "建築場所")), ("D13", "設計者　資格", ("設計者資格", "設計者の資格")),
         ("D14", "設計者　登録番号", ("設計者登録番号", "設計者の登録番号")), ("D15", "設計者　氏名", ("設計者氏名", "設計者の氏名", "設計者")),
         ("D17", "作成日", ("作成日",))]
COVER_MUST = [("D7", "物件名"), ("D8", "建築地"), ("D9", "地域の区分"), ("D13", "設計者　資格"), ("D14", "設計者　登録番号"),
              ("D15", "設計者　氏名"), ("D17", "作成日")]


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


def waku(s):
    s = str(s or "")
    if "木" in s or "樹脂" in s and "複合" not in s:
        return "木製・樹脂製"
    if "金属" in s or "アルミ" in s or "複合" in s:
        return "複合・金属製"
    return ""


def tsukuru(yaml_path, out):
    if os.path.exists(out):
        sys.exit(f"保存先が既にある（上書きしない。_v2 を付ける）: {out}")
    d = yaml.safe_load(open(yaml_path, encoding="utf-8")) or {}
    kihon, spec, opn, walls, floors, roofs, perims = gb.parse(d)
    if gb.errors:
        print("誤り:")
        for e in gb.errors:
            print("  " + e)
        sys.exit("誤りを直してから作る（gaihi_build.py --check と同じ誤り）")
    units = []
    for x in walls + floors + roofs + perims:
        u = str(x.get("住戸", "A"))
        if u not in units:
            units.append(u)
    units = units or ["A"]
    wb, shape = gh.make(units)
    base = kouzou(kihon.get("構造"))

    # ---- 表紙 ----
    cov = wb["表紙"]
    cov["D7"] = d.get("案件", "")
    cov["D9"] = gb.num(kihon.get("地域区分"), "地域区分")
    if cov["D9"].value is not None:
        cov["D9"] = int(cov["D9"].value)
    cov["D10"] = kihon.get("構造", "")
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
            ws[f"B{v}"], ws[f"F{v}"], ws[f"J{v}"] = name, kind, sp.get("外気側") or out_side
            for j, lay in enumerate(layers[:gh.NL]):
                r = b + 4 + j
                ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"N{r}"] = lay[0], lay[1], lay[2], src
            if u is not None and not layers:
                ud = b + 3 + gh.NL + 6
                ws[f"E{ud}"], ws[f"N{ud}"] = u, src
        else:
            ws = wb["部位リスト_" + st]
            b = gh.B0 + (k - 1) * gh.BH
            v = b + 1
            ws[f"B{v}"], ws[f"C{v}"], ws[f"D{v}"] = name, kind, sp.get("外気側") or out_side
            for j, lay in enumerate(layers[:gh.NL]):
                r = b + 3 + j
                ws[f"B{r}"], ws[f"C{r}"], ws[f"D{r}"], ws[f"G{r}"] = lay[0], lay[1], lay[2], src
            if u is not None and not layers:
                ud = b + 2 + gh.NL + 6
                ws[f"F{ud}"], ws[f"G{ud}"] = u, src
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
        wf[f"B{r}"], wf[f"C{r}"], wf[f"G{r}"] = nm, "土間床の外周部", "ψ（土間床の外周部）"
        psi = gb.num(sp.get("psi"), f"仕様 {nm} の psi")
        if psi is not None:
            wf[f"H{r}"] = psi
        wf[f"M{r}"] = str(sp.get("出どころ", "") or "")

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
                wo[f"K{r}"] = o["η"]          # 窓の ηd（印刷では ηd（採用）の列に出る）
            elif eg is not None:
                wo[f"J{r}"] = eg
                wk = waku(o.get("枠"))
                if wk:
                    wo[f"I{r}"] = wk
                else:
                    gb.notes.append(f"開口部 {o['記号']}: ηg はあるが 枠（木製・樹脂製／複合・金属製）が無い（係数 1 で計算している。枠を書く）")
        wo[f"U{r}"] = str(o.get("出どころ", "") or "")

    # ---- 住戸ごとの計算書 ----
    room = {}
    for g in d.get("居室") or []:
        if g.get("種別") == "住戸面積":
            room[str(g.get("住戸", "A"))] = gb.num(g.get("式"), "居室 住戸面積")
    for unit, sheet in zip(units, shape["calc_names"]):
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
                add(B="H(下)", C="基礎等", D="土間床（面積）", E="土間床の面積（熱損失は外周の ψ）", G=1.0, K=f["_A"], U=0, AH=f.get("出どころ", ""))
            elif f["区分"] == "界床":
                gb.notes.append(f"住戸 {unit} 界床 {f.get('階', '')}: 計算書に入れていない（扱いを確かめて行を足す）")
        for g in [x for x in perims if str(x.get("住戸", "A")) == unit]:
            add(C="基礎等", D=g.get("仕様") or "土間床外周", E="土間床の外周部 " + str(g.get("隣接", "")), G=g["_C"], S=g["_L"], X="×", AH=g.get("出どころ", ""))
        if len(rows) > gh.N1 - gh.N0 + 1:
            sys.exit(f"住戸 {unit}: 行が {gh.N1 - gh.N0 + 1} を超えた")
        for i, kw in enumerate(rows):
            r = gh.N0 + i
            for col, val in kw.items():
                if val is not None and val != "":
                    wc[f"{col}{r}"] = val
    wb.save(out)
    print("保存:", out, "（住戸", len(units), "・計算書のシート", "・".join(shape["calc_names"]), "）")
    if gb.notes:
        print("要確認（自動）:")
        for e in gb.notes:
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
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps1,
                        "-In", os.path.abspath(xlsx), "-Out", os.path.abspath(out_pdf), "-Json", os.path.abspath(js)],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0 or not os.path.exists(out_pdf):
        sys.exit("PDF にできなかった（Microsoft Excel が要る）:\n" + (r.stdout + r.stderr)[-1500:])
    vals = json.load(open(js, encoding="utf-8-sig"))
    os.remove(js)
    print("保存:", out_pdf)
    for v in vals:
        print(f"  {v['住戸']}：UA {v['UA']}（{v['UA判定']}）・ηAC {v['ηAC']}（{v['ηAC判定']}）・ηAH {v['ηAH']}（参考）・引き当てできない行 {v['確認']}")
    return vals


def main():
    a = sys.argv[1:]
    if len(a) >= 3 and a[0] == "tsukuru":
        tsukuru(a[1], a[2])
        if "--pdf" in a:
            pdf(a[2], a[a.index("--pdf") + 1], "--shitagaki" in a)
    elif len(a) >= 3 and a[0] == "pdf":
        pdf(a[1], a[2], "--shitagaki" in a)
    else:
        sys.exit(__doc__)


if __name__ == "__main__":
    main()
