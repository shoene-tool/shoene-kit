# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""段の止め：作業の順番どおりの出力資料がそろうまで、計算（WEBプログラム）に進ませない。

作業の順番（どの段も、前の段の出力資料が決まったフォルダに無ければ次に進まない）：
  1. 拾い図            【AI出力】05_拾い図/        拾い図の PDF（と集計表の xlsx）
  2. 設計図書の根拠の頁 【AI出力】02_設計図書/      設計図書根拠資料_<案件名>.pdf ＋ 根拠対応表.csv
  3. 赤枠の仕様書      【AI出力】06_仕様書/        仕様書_<案件名>.pdf（仕様書・カタログから取った値があるとき）
  4. 計算              WEBプログラムに入力 → 【AI出力】03_外皮計算書／03_モデル建物法計算書／03_標準入力法計算書／04_イチエネ計算書
  5. 書類              【AI出力】01_書類/（計画書など。計算書から入れる）
案件フォルダの形（直下）は STAGES の名前の【AI出力】フォルダ・.data・ショートカットだけ（case_folder.py が作る・点検する）。
計算に使う数値（入力の YAML に書いた値）ごとに、根拠の資料・頁があり、その頁にその値が載っているかをプログラムで照らす。

使い方（<案件> は案件フォルダ。入力の YAML は <案件>/.data/拾い図読み取り/ の 集計表入力・設備入力・非住宅入力）:
  python -I konkyo.py list  <案件>    根拠が要る値の一覧を 根拠対応表.csv に書き出す（前に埋めた行は残す）
        → Claude が各行の「資料・ファイル・頁」（必要なら「探す文字」）を埋める
  python -I konkyo.py make  <案件>    根拠の頁を抜き出し、値に赤枠を付けて 02_設計図書／06_仕様書 の PDF を作る
  python -I konkyo.py check <案件>    段がそろっているかを照らす。そろっていれば、計算に進む通行証を出す
  python -I konkyo.py dekita <案件>   「できた」と知らせる前に、段の飛ばしが無いかを照らす（後の段の資料があるのに前の段が無ければ止める）
make のあとに最新図の確認（saishin_zumen.py check：使った図面が元資料の中でいちばん新しい版か）が自動で動く。
check は、最新図の確認が通っていない・確認のあとに元資料へ新しい資料が届いたときも止める。
通行証が無い・入力の値が変わったあとは、ガード（license_guard.py）がブラウザの操作（WEBプログラム）と計算書のフォルダ（03・04）への書き込みを止める。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import csv
import datetime
import hashlib
import json
import os
import re
import shutil
import sys

sys.dont_write_bytecode = True

INPUTS = ("集計表入力.yaml", "設備入力.yaml", "非住宅入力.yaml")
EVID_FIELDS = {"U", "psi", "η", "値", "品番", "区分", "容量kW", "比消費電力", "厚さ", "断熱材", "建具", "ガラス", "方式",
               "LED", "多灯分散", "調光", "人感", "高断熱浴槽", "台所", "浴室シャワー", "洗面", "有無", "傾斜"}
SIZE_FIELDS = {"W", "H"}  # 建具表などから取ったときだけ根拠が要る（拾い図から測ったものは拾い図が根拠）
# 性能の値・機器の値は、出どころに何と書いてあっても根拠の頁が要る（拾い図や担当者からは出てこない値）
STRICT = {"U", "psi", "η", "品番", "区分", "容量kW", "比消費電力", "厚さ", "断熱材", "建具", "ガラス"}
NO_EVID_SRC = re.compile(r"拾い図|集計表|外皮計算|WEB|担当者|同上")
TBD_SRC = re.compile(r"要確認")
NONE_VALUES = {"なし", "無", "無し", "-", "－", "ー"}
SPEC_SRC = re.compile(r"仕様書|カタログ|メーカー|性能表|認定書")
COLS = ["入力", "項目", "値", "出どころ（入力）", "資料", "ファイル", "頁", "探す文字", "枠", "確認", "結果"]
OK_RESULTS = ("自動OK", "人")


# ---- 場所 ----
AI = "【AI出力】"
# 案件フォルダの直下に並べる段のフォルダ（名前は「【AI出力】」＋下の名前。番号は納品の書類の番号とそろえる）
STAGES = ("01_書類", "02_設計図書", "03_外皮計算書", "03_モデル建物法計算書", "03_標準入力法計算書",
          "04_イチエネ計算書", "05_拾い図", "06_仕様書")
CALC_STAGES = ("03_外皮計算書", "03_モデル建物法計算書", "03_標準入力法計算書", "04_イチエネ計算書")
HIROI, SEKKEI, SHIYOU = "05_拾い図", "02_設計図書", "06_仕様書"


def ai_dir(case, sub):
    return os.path.join(case, AI + sub)


def table_path(case):
    return os.path.join(ai_dir(case, SEKKEI), "根拠対応表.csv")


def mark_path(case):
    return os.path.join(case, ".data", "根拠資料の指紋.json")


def pass_path(work):
    return os.path.join(work, "省エネ設定", ".保護", "通行証.json")


def case_name(case):
    return os.path.basename(os.path.normpath(case))


# ---- 入力を読む ----
def _yaml():
    try:
        import yaml
        return yaml
    except ImportError:  # 部品が利用者ごとの場所にあると -I では読まれないので、そこも見る
        import site
        p = site.getusersitepackages()
        if p not in sys.path:
            sys.path.append(p)
        try:
            import yaml
            return yaml
        except ImportError:
            return None


def load_yaml(p):
    yaml = _yaml()
    if yaml:
        return yaml.safe_load(open(p, encoding="utf-8")) or {}
    return json.load(open(p, encoding="utf-8"))


def label(node, key):
    for k in ("記号", "名称", "項目"):
        if isinstance(node, dict) and node.get(k):
            return f"{key}[{node[k]}]"
    return key


def walk(node, path, out, tbd=None):
    if isinstance(node, list):
        for i, x in enumerate(node):
            walk(x, label(x, f"{path}[{i}]") if not (isinstance(x, dict) and any(x.get(k) for k in ("記号", "名称", "項目"))) else label(x, path), out, tbd)
        return
    if not isinstance(node, dict):
        return
    src = node.get("出どころ")
    if src is not None:
        src = str(src)
        if TBD_SRC.search(src) and tbd is not None:
            tbd.append(f"{path}（出どころ：{src}）")
        for f, v in node.items():
            if f == "出どころ" or v is None or v == "" or isinstance(v, (dict, list)):
                continue
            if str(v).strip() in NONE_VALUES:
                continue
            need = f in EVID_FIELDS or (f in SIZE_FIELDS and re.search(r"建具表|仕様書|カタログ", src))
            if need and (f in STRICT or not (NO_EVID_SRC.search(src) or TBD_SRC.search(src))):
                out.append((f"{path}.{f}" if path else f, str(v).strip(), src))
    for k, v in node.items():
        if isinstance(v, (dict, list)):
            walk(v, f"{path}.{k}" if path else str(k), out, tbd)


def required(case, tbd=None):
    """[(入力, 項目, 値, 出どころ)] と、見つかった入力のファイル名。tbd に「要確認」の行を集める。"""
    d = os.path.join(case, ".data", "拾い図読み取り")
    rows, found = [], []
    for name in INPUTS:
        p = os.path.join(d, name)
        if os.path.exists(p):
            found.append(name)
            out, t = [], []
            walk(load_yaml(p), "", out, t)
            rows += [(name, k, v, s) for k, v, s in out]
            if tbd is not None:
                tbd += [f"{name}：{x}" for x in t]
    return rows, found


def has_file(case, sub, exts):
    d = ai_dir(case, sub)
    return os.path.isdir(d) and any(f.lower().endswith(exts) for f in os.listdir(d))


# ---- 根拠対応表 ----
def read_table(case):
    p = table_path(case)
    if not os.path.exists(p):
        return []
    with open(p, encoding="utf-8-sig", newline="") as f:
        return [dict(r) for r in csv.DictReader(f)]


def write_table(case, rows):
    p = table_path(case)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=COLS)
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in COLS})


def cmd_list(case):
    req, found = required(case)
    if not found:
        sys.exit(f"入力の YAML が無い（{os.path.join(case, '.data', '拾い図読み取り')} に {'・'.join(INPUTS)} のどれか）。先に拾い図から作る。")
    old = {(r["入力"], r["項目"]): r for r in read_table(case)}
    rows = []
    for inp, k, v, src in req:
        r = dict(old.get((inp, k), {}))
        if r and r.get("値") != v:
            r.update({"結果": "値が変わった（作り直す）"})
        r.update({"入力": inp, "項目": k, "値": v, "出どころ（入力）": src})
        if not r.get("資料"):
            r["資料"] = "仕様書" if SPEC_SRC.search(src) else "設計図書"
        rows.append(r)
    write_table(case, rows)
    left = sum(1 for r in rows if not (r.get("ファイル") and r.get("頁")))
    print(f"根拠が要る値：{len(rows)} 個（{table_path(case)}）。資料・ファイル・頁がまだの行：{left} 個。")
    print("各行に、資料（設計図書／仕様書）・ファイル（案件フォルダからの場所か、絶対の場所）・頁（1 から）を書く。"
          "値が短い（3 文字未満）ときや、頁の書き方が違うときは「探す文字」にその頁にある文字を書く（値を含めて）。")


# ---- 根拠の頁を作る ----
def variants(v):
    out = [v]
    try:
        f = float(v)
        for s in (f"{f:g}", f"{f:.2f}", f"{f:.3f}", f"{f:.1f}"):
            out.append(s)
            if s.startswith("0."):
                out.append(s[1:])
    except ValueError:
        pass
    seen, res = set(), []
    for s in out:
        if s not in seen:
            seen.add(s)
            res.append(s)
    return res


def resolve(case, f):
    return f if os.path.isabs(f) else os.path.join(case, f)


def find_on_page(page, row):
    """(枠のリスト, 結果)。探す文字が値を含まない・枠を手で書いたときは「人」。"""
    import fitz
    v = row["値"]
    key = (row.get("探す文字") or "").strip()
    if row.get("枠"):
        try:
            x0, y0, x1, y1 = [float(t) for t in re.split(r"[,\s]+", row["枠"].strip()) if t]
            return [fitz.Rect(x0, y0, x1, y1)], "人"
        except ValueError:
            return [], "NG 枠の書き方が違う（x0,y0,x1,y1）"
    if not key and len(v) < 3:
        return [], "NG 値が短いので「探す文字」を書く（値を含めて 3 文字以上）"
    words = [key] if key else variants(v)
    for w in words:
        hits = page.search_for(w)
        if hits:
            if key and not any(x in key for x in variants(v)):
                return hits, "人"  # 探す文字に値が入っていない → 人が確かめる
            return hits, "自動OK"
    return [], "NG 頁に値が見つからない（頁の場所・探す文字を確かめる）"


def move_old(path):
    if os.path.exists(path):
        stamp = datetime.datetime.now().strftime("%y%m%d_%H%M")
        d = os.path.join(os.path.dirname(path), "old", stamp)
        os.makedirs(d, exist_ok=True)
        shutil.move(path, os.path.join(d, os.path.basename(path)))


def cmd_make(case):
    import fitz
    rows = read_table(case)
    if not rows:
        sys.exit("根拠対応表が無い。先に list を実行して埋める。")
    req, _ = required(case)
    want = {(i, k): v for i, k, v, _ in req}
    books = {"設計図書": fitz.open(), "仕様書": fitz.open()}
    index = {"設計図書": [], "仕様書": []}
    for n, r in enumerate(rows, 1):
        if want.get((r["入力"], r["項目"])) != r["値"]:
            r["結果"] = "NG 入力の値と違う（list をやり直す）"
            continue
        kind = "仕様書" if r.get("資料") == "仕様書" else "設計図書"
        if not (r.get("ファイル") and r.get("頁")):
            r["結果"] = "NG 資料・頁がまだ"
            continue
        src = resolve(case, r["ファイル"])
        if not os.path.exists(src):
            r["結果"] = "NG ファイルが無い"
            continue
        try:
            pno = int(r["頁"]) - 1
            doc = fitz.open(src)
            if not 0 <= pno < doc.page_count:
                r["結果"] = f"NG 頁が無い（全 {doc.page_count} 頁）"
                continue
            rects, res = find_on_page(doc[pno], r)
        except Exception as e:
            r["結果"] = f"NG 開けない（{e}）"
            continue
        r["結果"] = res
        if not res.startswith(("自動OK", "人")):
            continue
        out = books[kind]
        out.insert_pdf(doc, from_page=pno, to_page=pno)
        pg = out[-1]
        for rc in rects:
            pg.draw_rect(rc + (-2, -2, 2, 2), color=(1, 0, 0), width=1.8)
        tag = f"根拠 {n}：{r['項目']} ＝ {r['値']}（{os.path.basename(src)} {r['頁']} 頁）" + ("　※人が確かめる" if res == "人" else "")
        pg.insert_text((24, 18), tag, fontname="japan", fontsize=8, color=(1, 0, 0))
        index[kind].append(tag)
    write_table(case, rows)
    made = []
    for kind, sub, title in (("設計図書", SEKKEI, "設計図書根拠資料"), ("仕様書", SHIYOU, "仕様書")):
        if not index[kind]:
            continue
        out = books[kind]
        cover = out.new_page(0)
        text = f"{title}（{case_name(case)}）　作成 {datetime.date.today().isoformat()}\n\n" + "\n".join(index[kind])
        cover.insert_textbox(fitz.Rect(36, 36, cover.rect.width - 36, cover.rect.height - 36), text, fontname="japan", fontsize=9)
        p = os.path.join(ai_dir(case, sub), f"{title}_{case_name(case)}.pdf")
        os.makedirs(os.path.dirname(p), exist_ok=True)
        move_old(p)
        out.save(p)
        made.append(p)
    json.dump({"指紋": fingerprint(case), "作った日時": datetime.datetime.now().isoformat(timespec="seconds"), "ファイル": made},
              open(mark_path(case), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    ng = [r for r in rows if not r.get("結果", "").startswith(OK_RESULTS)]
    print(f"作った：{'・'.join(made) or '（なし）'}")
    print(f"根拠の行 {len(rows)} 個のうち NG {len(ng)} 個" + ("" if not ng else "：\n" + "\n".join(f"  {r['項目']}＝{r['値']}：{r['結果']}" for r in ng[:20])))
    latest_check(case)


def latest_check(case):
    """最新図の確認（saishin_zumen.py）。make のあとに続けて動かす。"""
    import saishin_zumen
    if not saishin_zumen.needed(case):
        return
    print("最新図の確認（使った図面が元資料の中でいちばん新しい版か）：")
    try:
        ok, lines, lp = saishin_zumen.check(case)
    except Exception as e:
        print(f"  できなかった（{e}）。saishin_zumen.py check を動かす")
        return
    print("\n".join("  " + x for x in lines))
    if lp:
        print("  一覧：" + lp)
    if not ok:
        print("  → 最新でない図・確かめられない図がある。新しい版で根拠対応表を埋め直して make をやり直す")


# ---- 照らす ----
def fingerprint(case):
    req, _ = required(case)
    h = hashlib.sha256()
    for i, k, v, _ in sorted(req):
        h.update(f"{i}|{k}|{v}\n".encode("utf-8"))
    p = table_path(case)
    if os.path.exists(p):
        h.update(open(p, "rb").read())
    # 根拠対応表が指す資料（図面・仕様書）の大きさと更新日時：同じ名前のまま新しい版に替わっても印が変わる
    seen = set()
    for r in read_table(case):
        f = (r.get("ファイル") or "").strip()
        if not f or f in seen:
            continue
        seen.add(f)
        try:
            st = os.stat(resolve(case, f))
            h.update(f"資料|{f}|{st.st_size}|{st.st_mtime_ns}\n".encode("utf-8"))
        except OSError:
            h.update(f"資料|{f}|無い\n".encode("utf-8"))
    return h.hexdigest()[:24]


def problems(case):
    """段がそろっていなければ、足りないものの一覧を返す。"""
    ng = []
    if not has_file(case, HIROI, (".pdf",)):
        ng.append(f"段 1（拾い図）：{AI}{HIROI}/ に拾い図の PDF が無い")
    tbd = []
    req, found = required(case, tbd)
    if not found:
        ng.append("入力の YAML が無い（拾い図から 集計表入力・設備入力・非住宅入力 を作る）")
        return ng
    if "集計表入力.yaml" in found:
        if not has_file(case, HIROI, (".xlsx",)):
            ng.append(f"段 1（集計表）：{AI}{HIROI}/ に集計表の xlsx が無い")
    if tbd:
        ng.append(f"出どころが「要確認」のままの値が {len(tbd)} 個（担当者に確かめて埋める。推測で埋めない）：\n    " + "\n    ".join(tbd[:15]))
    rows = {(r["入力"], r["項目"]): r for r in read_table(case)}
    if req and not rows:
        ng.append("段 2（設計図書の根拠の頁）：根拠対応表が無い（konkyo.py list → 埋める → make）")
        return ng
    miss = []
    for i, k, v, _ in req:
        r = rows.get((i, k))
        if not r:
            miss.append(f"{k}＝{v}：根拠対応表に無い")
        elif r.get("値") != v:
            miss.append(f"{k}＝{v}：根拠対応表の値（{r.get('値')}）と違う")
        elif not r.get("結果", "").startswith(OK_RESULTS):
            miss.append(f"{k}＝{v}：{r.get('結果') or 'まだ make していない'}")
    if miss:
        ng.append(f"計算に使う値のうち {len(miss)} 個に根拠の頁が無い：\n    " + "\n    ".join(miss[:15]) + ("\n    ほか" if len(miss) > 15 else ""))
    kinds = {("仕様書" if rows[(i, k)].get("資料") == "仕様書" else "設計図書") for i, k, _, _ in req if (i, k) in rows}
    for kind, sub, title in (("設計図書", SEKKEI, "設計図書根拠資料"), ("仕様書", SHIYOU, "仕様書")):
        if kind in kinds and not os.path.exists(os.path.join(ai_dir(case, sub), f"{title}_{case_name(case)}.pdf")):
            ng.append(f"段 {'2' if kind == '設計図書' else '3'}（{title}）：{AI}{sub}/{title}_{case_name(case)}.pdf が無い（make）")
    if req:
        try:
            m = json.load(open(mark_path(case), encoding="utf-8"))
        except Exception:
            m = {}
        if m.get("指紋") != fingerprint(case):
            ng.append("入力の値か根拠対応表が、根拠資料を作ったあとに変わった（make をやり直す）")
        else:
            import saishin_zumen
            ng += ["最新図の確認：" + x for x in saishin_zumen.state_problems(case)]
    return ng


def work_dir():
    w = os.environ.get("CLAUDE_PROJECT_DIR") or os.getcwd()
    return w


def cmd_check(case, work):
    ng = problems(case)
    passes = load_passes(work)
    key = case_key(case)
    if ng:
        passes.pop(key, None)
        save_passes(work, passes)
        print(f"【段がそろっていない】{case_name(case)}：計算（WEBプログラム）には進めません。")
        print("\n".join("・" + x for x in ng))
        sys.exit(2)
    passes[key] = {"案件": os.path.abspath(case), "指紋": fingerprint(case), "日時": datetime.datetime.now().isoformat(timespec="seconds")}
    save_passes(work, passes)
    rows = read_table(case)
    hito = [r for r in rows if r.get("結果") == "人"]
    print(f"【段がそろった】{case_name(case)}：拾い図・設計図書の根拠の頁・仕様書がそろい、計算に使う値すべてに根拠の頁があり、使っている図面は最新。計算に進めます。")
    if hito:
        print(f"※ 人が確かめる根拠が {len(hito)} 個（探す文字に値が無い・枠を手で書いた）：" + "、".join(r["項目"] for r in hito[:10]))
    print(f"使っている図面はすべて最新（{os.path.basename(os.path.dirname(table_path(case)))}/使用図面一覧_{case_name(case)}.xlsx）。")


def case_key(case):
    # realpath：Windows の短い名前（RINME_~1 など）と長い名前を同じに扱う
    return os.path.normcase(os.path.realpath(case))


def load_passes(work):
    try:
        return json.load(open(pass_path(work), encoding="utf-8"))
    except Exception:
        return {}


def save_passes(work, d):
    p = pass_path(work)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    json.dump(d, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def valid_passes(work):
    """今も有効な通行証（入力・根拠対応表が変わっていないもの）の案件の一覧。"""
    out = []
    for key, e in load_passes(work).items():
        case = e.get("案件", "")
        try:
            if os.path.isdir(case) and e.get("指紋") == fingerprint(case) and not problems(case):
                out.append(case_key(case))
        except Exception:
            continue
    return out


def cmd_dekita(case):
    """「できた」の知らせの前の止め：後の段の資料があるのに、前の段の資料が無ければ止める（終了コード 1）。"""
    exts = (".pdf", ".xlsx", ".xls", ".csv", ".docx", ".lnk", ".url")
    have = {s: has_file(case, s, exts) for s in STAGES}
    calc = any(have[s] for s in CALC_STAGES)
    bad = []
    if (calc or have["01_書類"]) and not have[HIROI]:
        bad.append("拾い図（05_拾い図）")
    if (calc or have["01_書類"]) and not have[SEKKEI]:
        bad.append("設計図書の根拠の頁（02_設計図書）")
    if have["01_書類"] and not calc:
        bad.append("計算書（03・04）")
    for s in STAGES:
        print(("ある　" if have[s] else "無い　") + AI + s)
    if bad:
        print("止めた：後の段の資料があるのに、前の段の資料が無い：" + "・".join(bad))
        print("前の段を作るか、元の資料（担当の方の資料）へのショートカットを置いてから「できた」と知らせる。")
        sys.exit(1)
    print("OK：段の飛ばしは無い（仕様書 06 は、仕様書・カタログから取った値があるときだけ要る）")


def main():
    a = sys.argv[1:]
    if len(a) < 2 or a[0] not in ("list", "make", "check", "dekita"):
        sys.exit(__doc__)
    case = os.path.abspath(a[1])
    if not os.path.isdir(case):
        sys.exit(f"案件フォルダが無い：{case}")
    if a[0] == "list":
        cmd_list(case)
    elif a[0] == "make":
        cmd_make(case)
    elif a[0] == "dekita":
        cmd_dekita(case)
    else:
        cmd_check(case, work_dir())


if __name__ == "__main__":
    main()
