# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""計画書・設計内容説明書に入れる「中身」を、1 案件ぶん集めて JSON にする（様式への書き込みはしない）。

集める先（どれも案件フォルダ <案件> の中か、作業フォルダの 省エネ設定/ の中だけ）:
  <案件>/.data/計画書入力.yaml          建物の概要・建築主・確認の申請・計算の結果（どの値にも「出どころ」を書く）
  省エネ設定/事務所情報.yaml            設計者・代理者・提出者（事務所で 1 回書く。案件の側に書けばそちらを先に使う）
  <案件>/.data/拾い図読み取り/*.yaml    地域の区分・構造・延べ面積など（計画書入力に無いときだけ使う）
  <案件>/【AI出力】02_設計図書/根拠対応表.csv   作成した設計図書（確かめ済みの行の資料の名前）
  <案件>/【AI出力】03_〜・04_イチエネ計算書/   計算の結果の出どころ（計算書のファイル）

決まり:
  - 出どころの無い値・空の値は入れない（空けて確認事項に書く）。推測では埋めない。
  - 計算の結果（UA・ηAC・一次エネ・BEI など）は、出どころに計算書のフォルダ（【AI出力】03_・04_）の計算書のファイル名を書く。
    そのファイルが無い・PDF の中にその値が見つからないときは入れない（確認事項に書く）。
  - BEI は様式の注意のとおり、小数点第二位未満を切り上げる（計算書の値が 2 桁より細かいときだけ。確認事項にも書く）。

使い方:
  python -I naiyou.py <案件フォルダ> [--作業 <作業フォルダ>]
    → <案件>/.data/計画書/中身.json を書き、確認事項を画面に出す。終わりの番号：0＝そろった、3＝確認事項あり。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import datetime
import decimal
import json
import os
import re
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.normpath(os.path.join(HERE, "..", "..", "..", "scripts")))
import konkyo  # noqa: E402

# ---- 欄の名前（中身の側）。様式の欄との対応は kaku_docx.py の表で決める ----
YOUTO = ("非住宅建築物", "一戸建ての住宅", "共同住宅等", "複合建築物")
KOUJI = ("新築", "増築", "改築")
KAKUNIN = ("申請済", "未申請")
CHOICES = {"概要.用途": YOUTO, "概要.工事種別": KOUJI, "確認の申請.状態": KAKUNIN,
           "結果.非住宅.方法": ("標準入力法", "モデル建物法"),
           "結果.住宅.外皮の方法": ("標準計算",), "結果.住宅.一次エネの方法": ("標準計算",)}
# 計算の結果（計算書のフォルダの計算書が出どころでなければ入れない）
RESULT_KEYS = ("結果.非住宅.基準一次エネ", "結果.非住宅.設計一次エネ", "結果.非住宅.BEI", "結果.非住宅.BEIの基準値",
               "結果.住宅.UA", "結果.住宅.UAの基準値", "結果.住宅.ηAC", "結果.住宅.ηACの基準値",
               "結果.住宅.基準一次エネ", "結果.住宅.設計一次エネ", "結果.住宅.BEI")
BEI_KEYS = ("結果.非住宅.BEI", "結果.住宅.BEI")
NUM_KEYS = ("概要.敷地面積", "概要.建築面積", "概要.延べ面積", "概要.階数_地上", "概要.階数_地下", "概要.地域の区分",
            "概要.住戸の数", "床面積.床面積", "床面積.開放部分を除く", "床面積.開放部分と共用部分を除く") + RESULT_KEYS
# 用途ごとに要る欄（無ければ確認事項）
NEED_ALL = ("概要.地名地番", "概要.延べ面積", "概要.階数_地上", "概要.用途", "概要.工事種別", "概要.構造", "概要.地域の区分",
            "建築主.氏名", "建築主.住所", "設計者.氏名", "設計者.事務所名", "確認の申請.状態", "床面積.床面積")
NEED_BY_YOUTO = {
    "非住宅建築物": ("概要.非住宅部分の用途", "結果.非住宅.方法", "結果.非住宅.BEI"),
    "一戸建ての住宅": ("結果.住宅.UA", "結果.住宅.ηAC", "結果.住宅.BEI"),
    "共同住宅等": ("概要.住戸の数", "床面積.開放部分を除く", "床面積.開放部分と共用部分を除く", "結果.住宅.BEI"),
    "複合建築物": ("概要.非住宅部分の用途", "概要.住戸の数", "結果.非住宅.BEI", "結果.住宅.BEI"),
}
NONE_SRC = re.compile(r"^\s*(要確認|不明|推測)?\s*$")


def flat(node, path="", out=None):
    """{値, 出どころ} の葉を「親.子」の名前で平らにする。"""
    out = {} if out is None else out
    if isinstance(node, dict):
        if "値" in node and not any(isinstance(v, dict) for v in node.values()):
            out[path] = {"値": node.get("値"), "出どころ": node.get("出どころ")}
            return out
        for k, v in node.items():
            if k in ("案件", "要確認"):
                continue
            flat(v, f"{path}.{k}" if path else str(k), out)
    return out


def norm_value(v):
    if v is None:
        return ""
    if isinstance(v, float):
        s = repr(v)
        return s[:-2] if s.endswith(".0") else s
    return str(v).strip()


def ceil2(s):
    d = decimal.Decimal(s)
    return str(d.quantize(decimal.Decimal("0.01"), rounding=decimal.ROUND_CEILING))


def calc_files(case):
    out = []
    for d in [konkyo.ai_dir(case, st) for st in konkyo.CALC_STAGES]:
        if os.path.isdir(d):
            out += [os.path.join(d, f) for f in sorted(os.listdir(d)) if os.path.isfile(os.path.join(d, f))]
    return out


def pdf_has(path, value):
    """PDF の文字の中に値があるか。読めないときは None。"""
    try:
        import fitz
    except ImportError:
        return None
    try:
        doc = fitz.open(path)
        text = "".join(p.get_text() for p in doc)
    except Exception:
        return None
    text = text.replace(",", "")
    return any(re.search(r"(?<![0-9.])" + re.escape(w) + r"(?![0-9])", text) for w in same_number(value))


def same_number(v):
    """同じ数を表す書き方だけ（丸めた別の数は入れない：0.87 に 0.9 は当てない）。"""
    out = [v]
    try:
        d = decimal.Decimal(v)
    except decimal.InvalidOperation:
        return out
    for n in range(0, 4):
        s = f"{d:.{n}f}"
        if decimal.Decimal(s) == d and s not in out:
            out.append(s)
    return out


def check_result(case, key, value, src, notes):
    """計算の結果の値を、出どころの計算書で照らす。入れてよければ (値, 確かめ) を返す。"""
    files = calc_files(case)
    hit = [f for f in files if os.path.basename(f) in (src or "") or (src and os.path.splitext(os.path.basename(f))[0] in src)]
    if not hit:
        notes.append(f"{key}：出どころ（{src or '空'}）に、計算書のフォルダ（【AI出力】03_・04_）の計算書のファイル名が無い。計算書のファイル名を書く。")
        return None
    pdfs = [f for f in hit if f.lower().endswith(".pdf")]
    if not pdfs:
        notes.append(f"{key}：出どころの計算書が PDF ではないため、値を照らせない（計算書の PDF を出どころに書く）。")
        return None
    for f in pdfs:
        r = pdf_has(f, value)
        if r:
            return value, f"自動OK（{os.path.basename(f)}）"
        if r is None:
            notes.append(f"{key}：PDF を読む部品（pymupdf）が無い・読めないため、値を照らせない。")
            return None
    notes.append(f"{key}：{value} が計算書（{'・'.join(os.path.basename(f) for f in pdfs)}）の中に見つからない。計算書の値を写し直す。")
    return None


def load_text_yaml(p):
    """値を文字のまま読む（郵便番号・登録番号の頭の 0、面積の 165.30 などを変えない）。"""
    try:
        import yaml
    except ImportError:
        return json.load(open(p, encoding="utf-8"))
    return yaml.load(open(p, encoding="utf-8"), Loader=yaml.BaseLoader) or {}


def defaults_from_inputs(case):
    """拾い図読み取りの YAML から取れる概要（計画書入力に無いときだけ使う）。"""
    d = os.path.join(case, ".data", "拾い図読み取り")
    out = {}

    def take(name, getter, key):
        p = os.path.join(d, name)
        if key in out or not os.path.exists(p):
            return
        try:
            v = getter(konkyo.load_yaml(p))
        except Exception:
            return
        if isinstance(v, dict):
            src = v.get("出どころ")
            v = v.get("値")
        else:
            src = None
        if v not in (None, ""):
            out[key] = {"値": v, "出どころ": f"{name}（{src}）" if src else name}

    for name in konkyo.INPUTS:
        take(name, lambda y: y["基本情報"]["地域区分"], "概要.地域の区分")
    take("集計表入力.yaml", lambda y: y["基本情報"]["構造"], "概要.構造")
    take("非住宅入力.yaml", lambda y: y["基本情報"]["延べ面積"], "概要.延べ面積")
    take("非住宅入力.yaml", lambda y: y["基本情報"]["階数（地上）"], "概要.階数_地上")
    return out


def design_docs(case):
    """根拠対応表で確かめ済み（自動OK・人）の行の資料の名前。"""
    names = []
    for r in konkyo.read_table(case):
        if r.get("結果") in konkyo.OK_RESULTS:
            n = (r.get("資料") or "").strip()
            if n and n not in names:
                names.append(n)
    return names


def collect(case, work):
    notes = []
    p = os.path.join(case, ".data", "計画書入力.yaml")
    if not os.path.exists(p):
        sys.exit(f"{p} が無い。計画書入力_例.yaml を写して、資料から書く（値ごとに出どころ）。")
    raw = load_text_yaml(p) or {}
    items = {}
    office = os.path.join(work, "省エネ設定", "事務所情報.yaml") if work else ""
    if office and os.path.exists(office):
        for k, v in flat(load_text_yaml(office) or {}).items():
            items[k] = dict(v, 出どころ=v.get("出どころ") or "事務所情報.yaml")
    for k, v in defaults_from_inputs(case).items():
        items.setdefault(k, v)
    for k, v in flat(raw).items():
        if norm_value(v.get("値")) != "" or k not in items:
            items[k] = v

    fields = {}
    for k, v in sorted(items.items()):
        val, src = norm_value(v.get("値")), norm_value(v.get("出どころ"))
        if val == "":
            continue
        if NONE_SRC.match(src):
            notes.append(f"{k}：出どころが無い（{src or '空'}）ため入れない。資料の名前と頁を書く。")
            continue
        if k in CHOICES and val not in CHOICES[k]:
            notes.append(f"{k}：「{val}」は選べる値（{'／'.join(CHOICES[k])}）にない。")
            continue
        if k in NUM_KEYS:
            try:
                decimal.Decimal(val.replace(",", ""))
                val = val.replace(",", "")
            except decimal.InvalidOperation:
                notes.append(f"{k}：「{val}」が数ではない。")
                continue
        check = "資料"
        if k in RESULT_KEYS:
            r = check_result(case, k, val, src, notes)
            if not r:
                continue
            val, check = r
            if k in BEI_KEYS and "." in val and len(val.split(".")[1]) > 2:
                up = ceil2(val)
                notes.append(f"{k}：計算書の値 {val} を、様式の注意のとおり小数点第二位未満を切り上げて {up} にした。")
                val = up
        fields[k] = {"値": val, "出どころ": src, "確かめ": check}

    docs = design_docs(case)
    if docs and "設計者.作成した設計図書" not in fields:
        fields["設計者.作成した設計図書"] = {"値": "、".join(docs), "出どころ": "根拠対応表.csv（確かめ済みの行の資料）", "確かめ": "根拠対応表"}

    dwellings = collect_dwellings(case, raw.get("住戸") or [], fields, notes)

    youto = fields.get("概要.用途", {}).get("値")
    if youto in ("共同住宅等", "複合建築物") and not dwellings:
        notes.append("住戸：共同住宅等・複合のときは、住戸ごとの結果（計画書入力.yaml の「住戸」）を書く（第五面の集約版に入る）。")
    need = list(NEED_ALL) + list(NEED_BY_YOUTO.get(youto, ()))
    for k in need:
        if k not in fields and not any(n.startswith(k + "：") for n in notes):
            notes.append(f"{k}：空いている（資料を見て計画書入力.yaml に書く）。")
    for n in raw.get("要確認") or []:
        notes.append(f"計画書入力の要確認：{n}")
    return {"案件": konkyo.case_name(case), "作った日": datetime.date.today().isoformat(), "欄": fields, "住戸": dwellings, "確認事項": notes}


# 住戸ごとの結果（共同住宅等・複合。第五面の集約版に入る）
DW_TEXT = ("番号", "タイプ")
DW_NUM = ("階", "床面積")
DW_RESULT = ("UA", "ηAC", "設計一次エネMJ", "基準一次エネMJ", "その他一次エネMJ")


def collect_dwellings(case, rows, fields, notes):
    """住戸の一覧。計算の値（UA・ηAC・一次エネ）は、その住戸の出どころの計算書の中にあるものだけ入れる。
    判定（○）は、UA・ηAC が基準値以下のときだけ（基準値が中身にあるとき）。"""
    out = []
    ua_k = fields.get("結果.住宅.UAの基準値", {}).get("値")
    eta_k = fields.get("結果.住宅.ηACの基準値", {}).get("値")
    for i, r in enumerate(rows, 1):
        if not isinstance(r, dict):
            continue
        name = norm_value(r.get("番号")) or f"{i} 行目"
        src = norm_value(r.get("出どころ"))
        if NONE_SRC.match(src):
            notes.append(f"住戸 {name}：出どころが無いため入れない。")
            continue
        d = {"出どころ": src}
        for k in DW_TEXT:
            if norm_value(r.get(k)):
                d[k] = norm_value(r.get(k))
        for k in DW_NUM + DW_RESULT:
            v = norm_value(r.get(k)).replace(",", "")
            if v == "":
                continue
            try:
                decimal.Decimal(v)
            except decimal.InvalidOperation:
                notes.append(f"住戸 {name}：{k}「{v}」が数ではない。")
                continue
            if k in DW_RESULT:
                if not check_result(case, f"住戸 {name} の {k}", v, src, notes):
                    continue
            d[k] = v
        if ua_k and eta_k and "UA" in d and "ηAC" in d:
            ok = decimal.Decimal(d["UA"]) <= decimal.Decimal(ua_k) and decimal.Decimal(d["ηAC"]) <= decimal.Decimal(eta_k)
            d["判定"] = "○" if ok else "×"
            if not ok:
                notes.append(f"住戸 {name}：UA または ηAC が基準値を超えている（判定×）。計算を確かめる。")
        else:
            notes.append(f"住戸 {name}：判定（○）は空けた（UA・ηAC と、その基準値がそろわない）。")
        out.append(d)
    return out


def out_path(case):
    return os.path.join(case, ".data", "計画書", "中身.json")


def main():
    args = sys.argv[1:]
    if not args or args[0].startswith("-"):
        sys.exit(__doc__)
    case = os.path.abspath(args[0])
    work = None
    if "--作業" in args:
        work = os.path.abspath(args[args.index("--作業") + 1])
    else:
        try:
            work = konkyo.work_dir()
        except Exception:
            work = None
    import saishin_zumen
    stale = saishin_zumen.state_problems(case)
    if stale:
        print("【最新図の確認が通っていない】書類の段に進めません：\n" + "\n".join("・" + x for x in stale))
        sys.exit(4)
    data = collect(case, work)
    p = out_path(case)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8", newline="\n") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    print(f"中身を書いた：{p}（欄 {len(data['欄'])}）")
    if data["確認事項"]:
        print("確認事項：")
        for n in data["確認事項"]:
            print("  -", n)
        sys.exit(3)
    print("確認事項なし")


if __name__ == "__main__":
    main()
