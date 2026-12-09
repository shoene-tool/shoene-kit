# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""拾いを始める前に、外皮が仕様基準に当てはまるかを自動で判定する（仕様基準の下見）。

仕様基準なら部位の面積の拾いは要らない（外皮は仕様基準の判定書で済む）。だから拾い図を作る前に、まずこれを行う。
先に依頼の目的と設計図書（確認申請書・設計内容説明書・依頼のメール）でルートの指定を見る。
  BELS・ZEH・長期優良住宅・低炭素建築物・住宅性能表示（断熱等性能等級5以上）・フラット35 の一部など UA・ηAC の値が要る依頼、または確認申請書・設計内容説明書・依頼のメールで外皮計算書（UA・ηAC）を求めている → 性能基準（下見の結果は参考として申し送りに書くだけ）。
  設計者が仕様基準と決めている → 仕様基準。この指定は下見の入力の 指定: に書く（わけ・出どころも）。
指定が何も無いときだけ、判定の結果でルートを決める（人に「性能か仕様か」を選ばせない）。申し送りシート_外皮計算.xlsx の外皮ルートの欄が空なら書き入れる。

使い方:
  python -I shiyou_shitami.py hinagata <案件>        下見の入力 <案件>/.data/仕様基準の下見.yaml の雛形を作る（あれば作らない）
  python -I shiyou_shitami.py hantei <案件> [--書かない]
      下見の入力から、仕様基準の 2 つのルート（熱貫流率／断熱材の熱抵抗）で判定シートを作って Excel で計算し、判定を出す。
      どちらかが「適合」→ 外皮は仕様基準（適合したルート。両方なら熱貫流率）。どちらも「不適合」→ 性能基準（拾い図へ進む）。
      「確認」（値が足りない）→ 足りない値を仕様書・矩計図・建具表で埋めて、もう一度（推測で埋めない）。
      結果は <案件>/.data/仕様基準の下見/結果.json と、人間⇔AI申し送り.md の「AI から人へ」に 1 行。
      申し送りシート_外皮計算.xlsx の住戸一覧で外皮ルートが空の住戸に、決まったルートを書く（--書かない なら書かない。人が書いた欄は変えない）。

下見の入力（集計表入力と同じ書き方の 仕様: と 開口部:。面積・寸法は要らない）:
  基本情報: {地域区分: 6, 構造: 木造, 建て方: 戸建}
  仕様: {外壁A: {断熱材: 高性能グラスウール16K, λ: 0.038, 厚さ: 105, 施工法: 充填断熱, 出どころ: 矩計図 A-05}, ...}
  部位: [{種別: 外壁, 仕様: 外壁A}, {種別: 天井, 仕様: 天井A}, {種別: 床断熱, 仕様: 床A}, {種別: 土間床外周, 仕様: 基礎A}]
        種別は 外壁・屋根・天井・床断熱・外気床・土間床外周
  開口部: [{記号: AW1, 種別: 窓, U: 2.33, η: 0.43, 枠: 複合, 出どころ: 建具表 A-12}, {記号: SD1, 種別: ドア, U: 2.33}, {記号: TL1, 天窓: true, ...}]
  住戸: {住戸タイプ名: …, 構造熱橋部: {有無, 施工法, 範囲, R}}（RC 造等のとき）
  指定: {ルート: 性能／仕様, 仕様基準のルート: 熱貫流率／断熱材の熱抵抗, わけ: BELS の依頼, 出どころ: 依頼のメール 12/9}（指定があるときだけ）
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import datetime
import json
import os
import shutil
import sys

import yaml

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
IN = os.path.join(".data", "仕様基準の下見.yaml")
OUT = os.path.join(".data", "仕様基準の下見")
ROUTES = ("熱貫流率", "断熱材の熱抵抗")
SHUBETSU = ("外壁", "屋根", "天井", "床断熱", "外気床", "土間床外周")

HINAGATA = """# 仕様基準の下見の入力（拾いの前に、仕様書・矩計図・建具表から書く。面積・寸法は要らない。分からない値は空のまま。推測で埋めない）
基本情報:
  地域区分:        # 1〜8
  構造:            # 木造／RC造／鉄骨造
  建て方:          # 戸建／共同住宅
仕様:
  外壁A: {断熱材: , λ: , 厚さ: , 施工法: , 出どころ: }
  天井A: {断熱材: , λ: , 厚さ: , 施工法: , 出どころ: }
  床A: {断熱材: , λ: , 厚さ: , 施工法: , 出どころ: }
部位:
  - {種別: 外壁, 仕様: 外壁A}
  - {種別: 天井, 仕様: 天井A}
  - {種別: 床断熱, 仕様: 床A}
開口部:
  - {記号: , 種別: 窓, U: , η: , 枠: , 出どころ: }
# ルートの指定（先に依頼の目的と確認申請書・設計内容説明書を見る。BELS・ZEH・長期優良・低炭素・性能表示の断熱等級5以上・フラット35 の一部など
# UA・ηAC の値が要る依頼や、外皮計算書を求められているときは ルート: 性能。指定が無ければ書かない＝下見の結果で決める）
# 指定: {ルート: 性能, わけ: , 出どころ: }
"""


def to_input(d, route):
    """下見の入力を、外皮計算書の道具が読む集計表入力の形にする（面積は判定に使わないので 1 を入れる）。"""
    ops = [dict(o, W=1, H=1) for o in (d.get("開口部") or []) if o.get("記号")]
    sky = [o["記号"] for o in ops if o.get("天窓")]
    wall_ops = [o["記号"] for o in ops if not o.get("天窓")]
    out = {"基本情報": dict(d.get("基本情報") or {}), "仕様": dict(d.get("仕様") or {}),
           "開口部": [{k: v for k, v in o.items() if k != "天窓"} for o in ops],
           "壁": [], "屋根": [], "床": [], "外気床": [], "土間床外周": []}
    for i, b in enumerate(d.get("部位") or []):
        sh, sp = str(b.get("種別", "")).strip(), b.get("仕様")
        if sh == "外壁":
            out["壁"].append({"方位": "南", "長さ": 10, "高さ": 10, "仕様": sp,
                             "開口部": "+".join(wall_ops) if not out["壁"] else ""})
        elif sh in ("屋根", "天井"):
            out["屋根"].append({"屋根": 1, "屋根の種別": sh, "屋根の仕様": sp, "窓": "+".join(sky) if not out["屋根"] else ""})
        elif sh == "床断熱":
            out["床"].append({"床断熱": 1, "床断熱の仕様": sp})
        elif sh == "外気床":
            out["外気床"].append({"W": 1, "H": 1, "仕様": sp})
        elif sh == "土間床外周":
            out["土間床外周"].append({"長さ": [1], "隣接": "外気(1.0)", "仕様": sp})
    if wall_ops and not out["壁"]:
        out["壁"].append({"方位": "南", "長さ": 10, "高さ": 10, "開口部": "+".join(wall_ops)})
    if sky and not out["屋根"]:
        out["屋根"].append({"屋根": 1, "窓": "+".join(sky)})
    u = dict(d.get("住戸") or {})
    u.update({"住戸": "A", "外皮ルート": "仕様", "仕様基準のルート": route})
    out["住戸"] = [u]
    return {k: v for k, v in out.items() if v not in ([], {})}


def problems(d):
    """入力の足りない所（判定の前に人・AI が埋める所）"""
    out = []
    kh = d.get("基本情報") or {}
    for k in ("地域区分", "構造", "建て方"):
        if kh.get(k) in (None, ""):
            out.append(f"基本情報 の {k} が空")
    if not d.get("部位"):
        out.append("部位 が無い（外壁・屋根か天井・床か基礎）")
    for b in d.get("部位") or []:
        if str(b.get("種別", "")).strip() not in SHUBETSU:
            out.append(f"部位 の種別「{b.get('種別')}」は {'・'.join(SHUBETSU)} のどれか")
        if b.get("仕様") not in (d.get("仕様") or {}):
            out.append(f"部位 の仕様「{b.get('仕様')}」が 仕様: に無い")
    return out


def decide(res):
    """{ルート: 判定} から（決まったルート, 文）"""
    ok = [r for r in ROUTES if res.get(r) == "適合"]
    if ok:
        return ("仕様", ok[0]), f"仕様基準に適合（{ok[0]}のルート）→ 外皮は仕様基準の判定書で進める（部位の面積の拾いは要らない）"
    if all(res.get(r) == "不適合" for r in ROUTES):
        return ("性能", ""), "仕様基準に適合しない（両方のルートで不適合）→ 外皮は性能基準（拾い図を作って外皮計算書）"
    return None, "判定できない（値が足りない：「確認」）→ 足りない値を仕様書・矩計図・建具表で埋めて、もう一度 hantei（推測で埋めない）"


def write_sheet(case, route):
    """申し送りシート_外皮計算.xlsx の住戸一覧で、外皮ルートが空の行に決まったルートを書く。書いた住戸のリスト"""
    import gaihi_keisansho as gk
    p = gk.find_moushiokuri(os.path.join(case, "x"))
    if not p:
        return []
    import openpyxl
    wb = openpyxl.load_workbook(p)
    if "住戸一覧" not in wb.sheetnames:
        return []
    ws, done = wb["住戸一覧"], []
    for r in range(8, ws.max_row + 1):  # 7 行目は記入例
        name = str(ws[f"A{r}"].value or "").strip()
        if not name or str(ws[f"B{r}"].value or "").strip():
            continue
        ws[f"B{r}"] = route[0]
        if route[0] == "仕様" and not str(ws[f"C{r}"].value or "").strip():
            ws[f"C{r}"] = route[1]
        done.append(name)
    if done:
        wb.save(p)
    return done


def note(case, text):
    p = os.path.join(case, "人間⇔AI申し送り.md")
    if not os.path.exists(p):
        return
    s = open(p, encoding="utf-8").read()
    line = f"- {datetime.date.today():%y%m%d} 仕様基準の下見：{text}"
    if line in s:
        return
    k = s.find("AI から人へ")
    if k >= 0:
        e = s.find("\n", k)
        s = s[:e + 1] + line + "\n" + s[e + 1:]
    else:
        s = s.rstrip("\n") + "\n" + line + "\n"
    open(p, "w", encoding="utf-8", newline="\n").write(s)


def apply_shitei(sh, ref=""):
    """指定のルートにする（下見の結果は参考）。(ルート, 文)"""
    fixed = str(sh.get("ルート")).strip()
    rt = str(sh.get("仕様基準のルート") or "").strip() if fixed == "仕様" else ""
    why = "・".join(str(x) for x in (sh.get("わけ"), sh.get("出どころ")) if x)
    text = f"ルートの指定（{why or 'わけが空'}）により外皮は{'性能基準' if fixed == '性能' else '仕様基準'}"
    if ref:
        text += f"（参考：下見では {ref.split('→')[0].strip()}）"
    return (fixed, rt), text


def shitei_stop(sh, res):
    """仕様基準の指定なのに、下見で合わない（不適合）・値が足りない（確認）とき、担当に知らせる文。進めてよければ空。"""
    rt = str(sh.get("仕様基準のルート") or "").strip()
    look = [rt] if rt in ROUTES else list(ROUTES)
    got = [res.get(r) for r in look]
    if "適合" in got:
        return ""
    pdfs = "・".join(f"仕様基準_{r}.pdf" for r in look)
    if "確認" in got or "" in got or None in got:
        return ("仕様基準の指定ですが、値が足りず仕様基準に合うかを確かめられません。足りない値を仕様書・矩計図・建具表で埋めてから、もう一度判定します"
                f"（図面に無ければ設計者様への確かめに入れる。どの値かは .data/仕様基準の下見/ の {pdfs} の「未入力」の行）")
    return ("仕様基準の指定ですが、仕様基準に合わない部位があります（.data/仕様基準の下見/ の " + pdfs + " の「否」の行）。"
            "設計者様に改善の案（3 つ）を出すか、性能基準で計算するかを担当の方が決めてください")


def shitei_only(case, d, sh, write):
    route, text = apply_shitei(sh)
    out = os.path.join(case, OUT)
    os.makedirs(out, exist_ok=True)
    rec = {"日": f"{datetime.datetime.now():%Y-%m-%d %H:%M}", "判定": {}, "外皮ルート": route[0], "仕様基準のルート": route[1], "文": text}
    json.dump(rec, open(os.path.join(out, "結果.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("結論：" + text)
    note(case, text)
    if write:
        done = write_sheet(case, route)
        if done:
            print("申し送りシート_外皮計算.xlsx の外皮ルートが空だった住戸に書いた：" + "・".join(done))
    return rec


def hantei(case, write=True, run=None):
    src = os.path.join(case, IN)
    if not os.path.exists(src):
        sys.exit(f"下見の入力が無い：{src}（先に hinagata で作り、仕様書・矩計図・建具表から書く）")
    d = yaml.safe_load(open(src, encoding="utf-8")) or {}
    sh = d.get("指定") or {}
    fixed = str(sh.get("ルート") or "").strip()
    if fixed and fixed not in ("性能", "仕様"):
        sys.exit("指定: の ルート は 性能 か 仕様")
    pr = problems(d)
    if pr and fixed == "仕様":
        print("入力の足りない所:")
        for x in pr:
            print("  " + x)
        sys.exit("仕様基準の指定でも、仕様基準に合うかを確かめてから進める（足りない所を埋めてから判定する。推測で埋めない）")
    if pr and fixed:
        rec = shitei_only(case, d, sh, write)
        print("（下見の入力が足りないので判定はしていない：" + "・".join(pr) + "）")
        return rec
    if pr:
        print("入力の足りない所:")
        for x in pr:
            print("  " + x)
        sys.exit("足りない所を埋めてから判定する（推測で埋めない）")
    out = os.path.join(case, OUT)
    shutil.rmtree(out, ignore_errors=True)
    os.makedirs(out)
    import gaihi_keisansho as gk
    res = {}
    for r in ROUTES:
        y = os.path.join(out, f"入力_{r}.yaml")
        yaml.safe_dump(to_input(d, r), open(y, "w", encoding="utf-8"), allow_unicode=True, sort_keys=False)
        x = os.path.join(out, f"仕様基準_{r}.xlsx")
        if run:
            res[r] = run(y, x, r)
            continue
        gk.tsukuru(y, x)  # 申し送りシートがあれば断熱材・工法を読む（ルートは下見の入力が先）
        vals = gk.pdf(x, os.path.join(out, f"仕様基準_{r}.pdf"), True)
        res[r] = next((v.get("判定", "") for v in vals if v.get("ルート") is not None), "")
    route, text = decide(res)
    stop = shitei_stop(sh, res) if fixed == "仕様" else ""
    if stop:
        json.dump({"日": f"{datetime.datetime.now():%Y-%m-%d %H:%M}", "判定": res, "外皮ルート": "", "仕様基準のルート": "", "文": stop},
                  open(os.path.join(out, "結果.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        note(case, stop)
        print("判定：" + "・".join(f"{r} {res.get(r) or '—'}" for r in ROUTES))
        sys.exit("止めた：" + stop)
    if fixed:
        route, text = apply_shitei(sh, text)
    rec = {"日": f"{datetime.datetime.now():%Y-%m-%d %H:%M}", "判定": res, "外皮ルート": route[0] if route else "",
           "仕様基準のルート": route[1] if route else "", "文": text}
    json.dump(rec, open(os.path.join(out, "結果.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("判定：" + "・".join(f"{r} {res.get(r) or '—'}" for r in ROUTES))
    print("結論：" + text)
    note(case, text)
    if route and write:
        done = write_sheet(case, route)
        if done:
            print("申し送りシート_外皮計算.xlsx の外皮ルートが空だった住戸に書いた：" + "・".join(done))
    return rec


def main():
    a = sys.argv[1:]
    if len(a) >= 2 and a[0] == "hinagata":
        p = os.path.join(a[1], IN)
        if os.path.exists(p):
            print("もうある：" + p)
            return
        os.makedirs(os.path.dirname(p), exist_ok=True)
        open(p, "w", encoding="utf-8", newline="\n").write(HINAGATA)
        print("作った：" + p)
    elif len(a) >= 2 and a[0] == "hantei":
        hantei(a[1], "--書かない" not in a)
    else:
        sys.exit(__doc__)


if __name__ == "__main__":
    main()
