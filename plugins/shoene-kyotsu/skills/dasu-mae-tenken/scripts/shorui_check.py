# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""書類（計画書・設計内容説明書・委任状など）を出す前の点検。

1. 様式を壊していないか：元の様式と入力後のファイルを比べ、元の様式で空欄でなかった所が変わっていないかを見る。
   - Excel（.xlsx）：シートの名前・並びが同じか。元で値か式が入っていたセルが1つも変わっていないか（空欄のセルに入れた・□→■・☐→☑ はよい）。
   - Word（.docx）：本文の文字を比べ、元の文字が消えた・変わった所が無いか（足しただけ・空白や下線の空欄を埋めた・□→■ はよい）。
2. 入れ忘れが無いか：
   - 委任状：「申請の区分」（または「委任する業務」）の □ が1つも ■ になっていない → NG
     （□ の文字が無く、チェックボックスの部品で選ぶ様式は、部品が1つも ON でなければ NG。□ も部品も無い様式は止めない＝要目視）
   - 計画書：第一面の日付（年・月・日）が空欄 → NG
   - どの書類でも：「■別紙による」なのに別紙が無い → NG（別紙＝同じフォルダに名前に「別紙」を含むファイル、または --別紙）
   - 委任状：「委任する業務」に「軽微変更該当証明申請業務」の欄があるのに ■ でない → 注意（機関の決まりを確かめる）
   - 第一面・第三面・委任状のシートは、ひな形のまま（何も入れていない）でも見る。全角空白だけの欄は空と同じ。「【例】」「記入例」のシートは見ない
   - 計画書 第三面（シート名「第三面」「第三面 」「三面」）：「地域の区分」が空欄、または照らす値（--地域、無ければ案件の .data/書類入力データ.md の「地域の区分」）と違う → NG
     （照らす値が無いときは「要目視」：カルテ・入力シートと目で照らす。元の様式に初めから入っている値のままなら「注意」）
   - 計画書 第三面：「工事着手予定年月日」が空欄・日付でない・今日以前 → NG（令和N 年は 2018＋N 年として読む。今日以前なら設計者様に聞いて直す）
   見つけられなかった所は「要目視」と出す（止めないが、目で見る）。

使い方:
  python -I shorui_check.py <元の様式.xlsx|.docx> <入力後.xlsx|.docx> [--別紙 <ファイル> ...] [--地域 1〜8]
最後の行が「OK」なら様式は変わっていない・入れ忘れも無い。「NG」なら終了コード 1（出た所を直す。様式を壊したときは元の様式から入れ直す）。
.xls・.doc は先に .xlsx・.docx に写してから使う（keikakusho の yoshiki_get.py は落とすときに写す）。元の様式のファイルは書き換えない。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import argparse
import datetime
import difflib
import os
import re
import sys
import zipfile

ON = set("■☑✓✔レ")
BOX = ON | set("□☐")
CHECK = {"□": "■", "☐": "☑"}
BLANK = set(" 　_＿\t")


def blank(v):
    return v is None or (isinstance(v, str) and v.strip(" 　\t\r\n") == "")


def is_box(v):
    return isinstance(v, str) and v.strip() != "" and v.strip()[0] in BOX and len(v.strip()) <= 2


def is_on(v):
    return isinstance(v, str) and v.strip() != "" and v.strip()[0] in ON


# ---- 1. 様式を壊していないか ----
def load_cells(path, data_only):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=data_only)
    out = {}
    for ws in wb.worksheets:
        g = {}
        for row in ws.iter_rows():
            for c in row:
                if not blank(c.value):
                    g[(c.row, c.column)] = c.value
        out[ws.title] = g
    return [ws.title for ws in wb.worksheets], out


def diff_xlsx(orig, filled):
    import openpyxl.utils as U
    na, a = load_cells(orig, False)
    nb, b = load_cells(filled, False)
    ng, filled_n = [], 0
    if na != nb:
        ng.append("NG シートが違う：元 [%s] ／ 入力後 [%s]" % (", ".join(na), ", ".join(nb)))
    for s in na:
        if s not in b:
            continue
        ga, gb = a[s], b[s]
        for k in set(ga) | set(gb):
            va, vb = ga.get(k), gb.get(k)
            if str(va) == str(vb):
                continue
            if blank(va) or (va in CHECK and CHECK[va] == vb):
                filled_n += 1
                continue
            addr = "%s%d" % (U.get_column_letter(k[1]), k[0])
            ng.append("NG 空欄でないセルが変わった：%s!%s 元「%s」→「%s」" % (s, addr, va, "" if vb is None else vb))
    return ng, "入れたセル（元は空欄）：%d" % filled_n


def docx_text(path):
    import docx
    d = docx.Document(path)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                parts.append(c.text)
    return "\n".join(parts)


def diff_text(a, b):
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    ng = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op in ("equal", "insert"):
            continue
        src, dst = a[i1:i2], b[j1:j2]
        if all(ch in BLANK for ch in src):
            continue
        if len(src) == len(dst) and all(s == d or CHECK.get(s) == d for s, d in zip(src, dst)):
            continue
        ctx = a[max(0, i1 - 10):i2 + 10].replace("\r", "/").replace("\n", "/")
        ng.append("NG 元の文字が変わった：「%s」→「%s」（前後：…%s…）" % (src[:40], dst[:40], ctx))
    return ng


# ---- 2. 入れ忘れ ----
def ctrl_checkboxes(path):
    """Excel のチェックボックスの部品（フォームコントロール）の ON／OFF をシートごとに読む：{シート名: [True/False, ...]}。
    openpyxl ではセルから見えない（日本建築検査協会・I-PEC の委任状など）。読めなければ {}。"""
    out = {}
    try:
        z = zipfile.ZipFile(path)
    except (OSError, zipfile.BadZipFile):
        return out
    with z:
        names = set(z.namelist())
        if not any(n.startswith("xl/ctrlProps/") for n in names):
            return out
        wb = z.read("xl/workbook.xml").decode("utf-8", "ignore")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8", "ignore")
        rid2t = dict((m.group(1), m.group(2)) for m in re.finditer(r'<Relationship[^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', rels))
        rid2t.update((m.group(2), m.group(1)) for m in re.finditer(r'<Relationship[^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels))
        for m in re.finditer(r'<sheet\b[^>]*?name="([^"]*)"[^>]*?r:id="([^"]+)"', wb):
            name, rid = m.group(1), m.group(2)
            t = rid2t.get(rid, "")
            sp = "xl/" + t.lstrip("/").replace("xl/", "", 1) if not t.startswith("/xl/") else t.lstrip("/")
            rp = os.path.dirname(sp) + "/_rels/" + os.path.basename(sp) + ".rels"
            if rp not in names:
                continue
            boxes = []
            for mm in re.finditer(r'Target="([^"]*ctrlProp[^"]*)"', z.read(rp).decode("utf-8", "ignore")):
                cp = os.path.normpath(os.path.join(os.path.dirname(sp), mm.group(1))).replace(os.sep, "/")
                if cp not in names:
                    continue
                x = z.read(cp).decode("utf-8", "ignore")
                if re.search(r'objectType="CheckBox"', x):
                    boxes.append(bool(re.search(r'checked="(Checked|Mixed)"', x)))
            if boxes:
                out[name.replace("&amp;", "&")] = boxes
    return out


def check_ininjou(s, g, msgs, cboxes=None):
    head = [k for k, v in g.items() if isinstance(v, str) and re.search(r"申請の?区分|委任する業務", v)]
    if not head:
        msgs.append(("要目視", "%s：委任状の「申請の区分」が見つからない（目で見る）" % s))
        return
    r0 = min(head)[0]
    boxes = []
    for r in range(r0, r0 + 15):
        if r > r0:
            first = [v for (rr, cc), v in sorted(g.items()) if rr == r and isinstance(v, str)]
            if first and re.match(r"^[ 　]*[２-９2-9][．.、]", first[0]):
                break
        boxes += [v for (rr, cc), v in g.items() if rr == r and is_box(v)]
    if not boxes and cboxes:
        # □ の文字が無く、チェックボックスの部品で選ぶ様式（日本建築検査協会・I-PEC など）
        if not any(cboxes):
            msgs.append(("NG", "%s：委任状のチェックボックス（%d 個）が1つも ON でない（申請の区分・委任する業務を選ぶ）" % (s, len(cboxes))))
    elif not boxes:
        msgs.append(("要目視", "%s：「申請の区分」の □ が見つからない（□ の無い様式＝ビューローベリタスの区分無などなら止めの対象外。目で見る）" % s))
    elif not any(is_on(v) for v in boxes):
        msgs.append(("NG", "%s：委任状の「申請の区分」が選ばれていない（□ が %d 個とも空）" % (s, len(boxes))))
    heads = [r for (r, c), v in g.items() if isinstance(v, str) and "委任する業務" in v]
    if not heads:
        return
    r0 = min(heads)
    for (r, c), v in sorted(g.items()):
        if not (r0 < r <= r0 + 15 and isinstance(v, str) and "軽微変更該当証明" in v):
            continue
        t = v.strip()
        if t[0] in BOX:
            on = t[0] in ON
        else:
            left = [(cc, vv) for (rr, cc), vv in g.items() if rr == r and c - 3 <= cc < c and is_box(vv)]
            if not left:
                return
            on = is_on(max(left)[1])
        if not on:
            msgs.append(("注意", "%s：委任する業務の「軽微変更該当証明申請業務」が ■ でない（%d行目。審査機関の決まりを確かめる）" % (s, r)))
        return


def check_date(s, g, msgs):
    rows = sorted({r for (r, c) in g if r <= 20})
    for r in rows:
        cells = sorted((c, v) for (rr, c), v in g.items() if rr == r)
        lab = {str(v).strip(): c for c, v in cells if str(v).strip() in ("年", "月", "日")}
        if len(lab) == 3 and lab["年"] < lab["月"] < lab["日"]:
            def has(c1, c2):
                return any(c1 < c < c2 and not blank(v) for c, v in cells)
            start = max([c for c, v in cells if c < lab["年"] and not re.fullmatch(r"\d+|(?:令和|平成)[\d０-９]*|[ 　]+", str(v).strip())] or [0])
            miss = [n for n, ok in (("年", has(start, lab["年"])), ("月", has(lab["年"], lab["月"])), ("日", has(lab["月"], lab["日"]))) if not ok]
            if miss:
                msgs.append(("NG", "%s：日付の「%s」が空欄（%d行目）" % (s, "・".join(miss), r)))
            return
        for c, v in cells:
            m = re.search(r"年([ 　\d０-９]*)月([ 　\d０-９]*)日", str(v))
            if m:
                miss = [n for n, t in (("月", m.group(1)), ("日", m.group(2))) if not re.search(r"[\d０-９]", t)]
                if miss:
                    msgs.append(("NG", "%s：日付の「%s」が空欄（%d行目）" % (s, "・".join(miss), r)))
                return
    msgs.append(("要目視", "%s：第一面の日付が見つからない（目で見る）" % s))


Z2H = str.maketrans("０１２３４５６７８９", "0123456789")


def _row_text(g, r, c0):
    """r 行の c0 列より右の値を、左から順に1つの文にする"""
    return " ".join(str(v) for (rr, cc), v in sorted(g.items()) if rr == r and cc > c0 and not blank(v)).translate(Z2H)


def expected_chiiki(target):
    """案件の .data/書類入力データ.md から地域の区分（数字）を読む（無ければ None）"""
    d = os.path.dirname(os.path.abspath(target))
    for _ in range(4):
        f = os.path.join(d, ".data", "書類入力データ.md")
        if os.path.exists(f):
            for ln in open(f, encoding="utf-8", errors="ignore"):
                if re.search(r"地域の?区分", ln):
                    m = re.search(r"([1-8１-８])\s*地域", ln)
                    if m:
                        return int(m.group(1).translate(Z2H))
            return None
        d = os.path.dirname(d)
    return None


def check_sanmen(s, g, msgs, chiiki=None, today=None, orig=None):
    """計画書 第三面の「地域の区分」「工事着手予定年月日」"""
    today = today or datetime.date.today()
    lab_c = [(r, c) for (r, c), v in g.items() if isinstance(v, str) and re.search(r"地域の?区分", v)]
    if not lab_c:
        msgs.append(("要目視", "%s：「地域の区分」の欄が見つからない（目で見る）" % s))
    else:
        r, c = min(lab_c)
        t = _row_text(g, r, c)
        m = re.search(r"(?<![0-9])([1-8])(?![0-9])", t)
        if not m:
            msgs.append(("NG", "%s：「地域の区分」が空欄（%d 行目）" % (s, r)))
        elif chiiki is not None and int(m.group(1)) != chiiki:
            msgs.append(("NG", "%s：「地域の区分」が %s 地域で、照らす値（--地域・書類入力データ）の %d 地域と違う（%d 行目）" % (s, m.group(1), chiiki, r)))
        elif chiiki is None and orig is not None and m.group(1) in _row_text(orig, r, c):
            msgs.append(("注意", "%s：「地域の区分」%s 地域は元の様式に初めから入っている値（I-PEC など）。カルテ・入力シートの地域と照らす（--地域 で渡せば照らせる）" % (s, m.group(1))))
        elif chiiki is None:
            msgs.append(("要目視", "%s：「地域の区分」%s 地域。照らす値（--地域・.data/書類入力データ.md の地域の区分）が無いので、カルテ・入力シートと目で照らす" % (s, m.group(1))))
    lab_d = [(r, c) for (r, c), v in g.items() if isinstance(v, str) and re.search(r"工事着手予定", v)]
    if not lab_d:
        msgs.append(("要目視", "%s：「工事着手予定年月日」の欄が見つからない（目で見る）" % s))
        return
    r, c = min(lab_d)
    t = _row_text(g, r, c)
    nums = [int(x) for x in re.findall(r"[0-9]+", t)]
    if len(nums) < 3:
        msgs.append(("NG", "%s：「工事着手予定年月日」が空欄か足りない（%d 行目：%s）" % (s, r, t[:40] or "空")))
        return
    y, mo, d = nums[0], nums[1], nums[2]
    if y < 100:
        y = 2018 + y                     # 令和N 年（様式によって令和で入る）
    try:
        dt = datetime.date(y, mo, d)
    except ValueError:
        msgs.append(("NG", "%s：「工事着手予定年月日」が日付になっていない（%d 行目：%s）" % (s, r, t[:40])))
        return
    if dt <= today:
        msgs.append(("NG", "%s：「工事着手予定年月日」%s が今日（%s）以前（%d 行目。設計者様に聞いて直す）" % (s, dt.isoformat(), today.isoformat(), r)))


def check_besshi(s, g, has_besshi, msgs):
    for (r, c), v in sorted(g.items()):
        if not (isinstance(v, str) and "別紙による" in v):
            continue
        t = v.strip()
        on = t[0] in ON
        if not on and t[0] not in BOX:
            left = [(cc, vv) for (rr, cc), vv in g.items() if rr == r and c - 3 <= cc < c and is_box(vv)]
            on = bool(left) and is_on(max(left)[1])
        if on and not has_besshi:
            msgs.append(("NG", "%s：「■別紙による」（%d行目）なのに別紙が無い（別紙を作るか □ に戻す）" % (s, r)))


def besshi_files(target, extra):
    if extra:
        return [p for p in extra if os.path.exists(p)]
    d = os.path.dirname(os.path.abspath(target))
    me = os.path.basename(target)
    return [f for f in os.listdir(d) if "別紙" in f and f != me and not f.startswith("~$")]


def stop_xlsx(orig, filled, has_besshi, msgs, chiiki=None):
    _, fv = load_cells(filled, True)
    _, ff = load_cells(filled, False)
    _, ov = load_cells(orig, False)
    fname = os.path.basename(filled)
    cb_f, cb_o = ctrl_checkboxes(filled), ctrl_checkboxes(orig)
    for s, g in ff.items():
        g = {k: (fv.get(s, {}).get(k) if fv.get(s, {}).get(k) is not None else v) for k, v in g.items()}
        o = ov.get(s, {})
        if "注意" in s or "【例】" in s or "記入例" in s:
            continue   # 注意書き・記入例のシート（ビューローベリタスの「委任状(省エネ適判)【例】」は初めから ■）は見ない
        # 入れるはずのシート（第一面・第三面・委任状）は、何も入れていなくても見る（ひな形のまま＝空欄で止める）。
        # ほかの、何も入れていないシート（注意書きなど）は見ない（チェックボックスを変えたシートは見る）
        must = "第一面" in s or "三面" in s or "委任状" in s
        if not must and not any(str(v) != str(o.get(k, "")) for k, v in g.items()) and cb_f.get(s) == cb_o.get(s):
            continue
        txt = "".join(str(v) for v in g.values())
        if "委任状" in s or "委任状" in txt[:400] or ("委任" in fname and "申請の区分" in txt):
            check_ininjou(s, g, msgs, cb_f.get(s))
        if "計画書" in fname and "第一面" in s:
            check_date(s, g, msgs)
        # 第三面：シート名は「第三面」「第三面 」（末尾に空白）「三面」（I-PEC）と機関で違う。ファイル名に「計画書」が無い様式（I-PEC の適判申請書）もある
        if "三面" in s and ("計画書" in fname or "申請書" in fname or "地域の区分" in txt or "地域区分" in txt):
            check_sanmen(s, g, msgs, chiiki, orig=o)
        check_besshi(s, g, has_besshi, msgs)


def stop_text(txt, fname, has_besshi, msgs):
    if "委任" in fname or "委任状" in txt[:300]:
        m = re.search(r"(?:申請の?区分|委任する業務)(.{0,600}?)(?:[２2][．.、]|$)", txt, re.S)
        if not m:
            msgs.append(("要目視", "委任状の「申請の区分」が見つからない（目で見る）"))
        elif not any(ch in ON for ch in m.group(1)):
            msgs.append(("NG", "委任状の「申請の区分」が選ばれていない"))
        mk = re.search(r"委任する業務.{0,300}?([■☑✓✔□☐])[ 　]*軽微変更該当証明", txt, re.S)
        if mk and mk.group(1) not in ON:
            msgs.append(("注意", "委任する業務の「軽微変更該当証明申請業務」が ■ でない（審査機関の決まりを確かめる）"))
    if "計画書" in fname:
        m = re.search(r"年([ 　\d０-９]*)月([ 　\d０-９]*)日", txt[:1500])
        if not m:
            msgs.append(("要目視", "計画書の日付が見つからない（目で見る）"))
        elif not re.search(r"[\d０-９]", m.group(2)):
            msgs.append(("NG", "計画書第一面の日付の「日」が空欄"))
    for m in re.finditer(r"([■☑✓✔□☐])[ 　]*別紙による", txt):
        if m.group(1) in ON and not has_besshi:
            msgs.append(("NG", "「■別紙による」なのに別紙が無い"))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("orig")
    ap.add_argument("filled")
    ap.add_argument("--別紙", dest="besshi", nargs="*")
    ap.add_argument("--地域", dest="chiiki", type=int, choices=range(1, 9),
                    help="地域の区分（1〜8）。無ければ案件の .data/書類入力データ.md から読む")
    a = ap.parse_args()
    if os.path.abspath(a.orig) == os.path.abspath(a.filled):
        sys.exit("止めた：元の様式と入力後が同じファイル")
    ext = os.path.splitext(a.orig)[1].lower()
    if ext != os.path.splitext(a.filled)[1].lower():
        sys.exit("止めた：元の様式と入力後の形式が違う")
    bf = besshi_files(a.filled, a.besshi)
    msgs = []
    if ext in (".xlsx", ".xlsm"):
        ng, info = diff_xlsx(a.orig, a.filled)
        print(info)
        stop_xlsx(a.orig, a.filled, bool(bf), msgs, a.chiiki or expected_chiiki(a.filled))
    elif ext == ".docx":
        ta, tb = docx_text(a.orig), docx_text(a.filled)
        ng = diff_text(ta, tb)
        stop_text(tb, os.path.basename(a.filled), bool(bf), msgs)
    else:
        sys.exit("知らない形式：%s（.xlsx か .docx に写してから使う）" % ext)
    for line in ng[:30]:
        print(line)
    for k, m in msgs:
        print("%s %s" % (k, m))
    if bf:
        print("別紙のファイル：" + ", ".join(os.path.basename(x) for x in bf))
    n = len(ng) + sum(1 for k, _ in msgs if k == "NG")
    if n:
        print("NG 様式が変わった所・入れ忘れ：%d" % n)
        sys.exit(1)
    print("OK 様式は変わっていない・入れ忘れも無い（申請の区分・日付・別紙・第三面）")


if __name__ == "__main__":
    main()
