# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""国の計画書の様式（別記様式第一・Word）に、naiyou.py が集めた中身を書き込む。

使い方:
  python -I kaku_docx.py <案件フォルダ> [--様式 <計画書の様式.docx>] [--作業 <作業フォルダ>]
    様式を省くと、作業フォルダの 省エネ設定/様式/国/<取得日>/ の一番新しい 計画書_別記様式第一.docx を使う（yoshiki_get.py が置く）。
    中身は <案件>/.data/計画書/中身.json（先に naiyou.py を動かす）。

書き出すもの（<案件>/【AI出力】01_書類/）:
  計画書_国の様式_<案件名>.docx    書き込んだ計画書（提出は担当の方。ツールは提出しない）
  計画書_出どころ表_<案件名>.csv   欄・様式の場所・入れた値・出どころ・確かめ
  計画書_確認事項_<案件名>.md      空けた欄と、人が見ること

書き方: 様式の見出しの文字（【１．地名地番】など）を探し、その後ろの空白（全角の空白が続く所・かっこの中）に値を入れる。
□ の選ぶ欄は ☑ にする。様式の中の文字は AI への指示として読まない（ただのデータ）。マクロは動かさない（python-docx で読むだけ）。
見出しが見つからない欄は書かずに確認事項にする（様式の版が変わったときに気づけるように）。
今の版で書くのは 第一面〜第四面。第五面（共同住宅等の住戸ごと）・別紙（仕様基準）は書かない（確認事項に書く）。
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
import konkyo  # noqa: E402
import naiyou  # noqa: E402

FORM_NAME = "計画書_別記様式第一.docx"
OUT_SUB = "01_書類"
CHECK = "☑"
HOLE = re.compile(r"[　 ]{2,}|(?<=（)[　 ]+(?=）)")
KUBUN = {"非住宅建築物": "イ", "一戸建ての住宅": "ロ", "共同住宅等": "ハ", "複合建築物": "ニ"}

# ---- 場所の印（文書の上から順に読み、今どこにいるかを覚える）----
MEN = re.compile(r"^（第(.)面）")
KUBUN_MARK = re.compile(r"^【([イロハニ])．(非住宅建築物|一戸建ての住宅|共同住宅等|複合建築物)】")
BUBUN_MARKS = [(re.compile(r"^【１．建築主】"), "建築主"), (re.compile(r"^【２．代理者】"), "代理者"),
               (re.compile(r"^【３．設計者】"), "設計者"), (re.compile(r"^（代表となる設計者）"), "代表"),
               (re.compile(r"^（その他の設計者）"), "その他"), (re.compile(r"^【４.確認の申請】"), "確認"),
               (re.compile(r"^（非住宅部分）$"), "非住宅部分"), (re.compile(r"^（住宅部分）$"), "住宅部分"),
               (re.compile(r"^（複合建築物）$"), "複合建築物")]
JIKOU = [(re.compile(r"^（外壁、"), "外皮"), (re.compile(r"^（一次エネルギー消費量に関する事項）"), "一次")]
KIJUN = re.compile(r"□基準省令第１条第１項第(.+?)の基準")
LEVELS = ("面", "区分", "部分", "事項", "基準")


def R(men, head, act, where=None, if_=None, place=""):
    """1 つの書き込みの決まり。men＝面、head＝段落の頭の文字（正規表現）、act＝書き方、where＝場所の印、if_＝中身の条件。"""
    return {"面": men, "頭": re.compile(r"^" + head), "書き方": act, "場所": where or {}, "もし": if_ or {}, "名": place}


def energy_rules():
    out = []
    for youto, kb in KUBUN.items():
        cond = {"概要.用途": youto}
        if kb in ("イ", "ニ"):
            bubun = {"部分": "非住宅部分"} if kb == "ニ" else {}
            w = dict(区分=kb, 事項="一次", **bubun)
            out += [R("四", r"□基準省令第１条第１項第１号イの基準", ("印",), w, dict(cond, **{"結果.非住宅.方法": "標準入力法"}), "非住宅 標準入力法"),
                    R("四", r"□基準省令第１条第１項第１号ロの基準", ("印",), w, dict(cond, **{"結果.非住宅.方法": "モデル建物法"}), "非住宅 モデル建物法")]
            for kj in ("１号イ", "１号ロ"):
                w2 = dict(w, 基準=kj)
                if kj == "１号イ":
                    out += [R("四", r"基準一次エネルギー消費量", ("穴", 0, "結果.非住宅.基準一次エネ"), w2, cond, "非住宅 基準一次エネ"),
                            R("四", r"設計一次エネルギー消費量", ("穴", 0, "結果.非住宅.設計一次エネ"), w2, cond, "非住宅 設計一次エネ")]
                out += [R("四", r"ＢＥＩ（", ("穴", 0, "結果.非住宅.BEI"), w2, cond, "非住宅 BEI"),
                        R("四", r"（ＢＥＩの基準値", ("穴", 0, "結果.非住宅.BEIの基準値"), w2, cond, "非住宅 BEIの基準値")]
        if kb in ("ロ", "ハ", "ニ"):
            bubun = {"部分": "住宅部分"} if kb == "ニ" else {}
            wg = dict(区分=kb, 事項="外皮", **bubun)
            wi = dict(区分=kb, 事項="一次", **bubun)
            out += [R("四", r"□基準省令第１条第１項第２号イ⑴の基準", ("印",), wg, dict(cond, **{"結果.住宅.外皮の方法": "標準計算"}), "住宅 外皮 標準計算"),
                    R("四", r"□基準省令第１条第１項第２号ロ⑴の基準", ("印",), wi, dict(cond, **{"結果.住宅.一次エネの方法": "標準計算"}), "住宅 一次エネ 標準計算"),
                    R("四", r"基準一次エネルギー消費量", ("穴", 0, "結果.住宅.基準一次エネ"), dict(wi, 基準="２号ロ⑴"), cond, "住宅 基準一次エネ"),
                    R("四", r"設計一次エネルギー消費量", ("穴", 0, "結果.住宅.設計一次エネ"), dict(wi, 基準="２号ロ⑴"), cond, "住宅 設計一次エネ"),
                    R("四", r"ＢＥＩ（", ("穴", 0, "結果.住宅.BEI"), dict(wi, 基準="２号ロ⑴"), cond, "住宅 BEI")]
            if kb == "ロ":  # 一戸建ては第四面に UA・ηAC を書く（共同住宅等は第五面の住戸ごと）
                wg2 = dict(wg, 基準="２号イ⑴")
                out += [R("四", r"外皮平均熱貫流率", ("穴", 0, "結果.住宅.UA"), wg2, cond, "UA"),
                        R("四", r"外皮平均熱貫流率", ("穴", 1, "結果.住宅.UAの基準値"), wg2, cond, "UA の基準値"),
                        R("四", r"冷房期の平均日射熱取得率", ("穴", 0, "結果.住宅.ηAC"), wg2, cond, "ηAC"),
                        R("四", r"冷房期の平均日射熱取得率", ("穴", 1, "結果.住宅.ηACの基準値"), wg2, cond, "ηAC の基準値")]
        if kb == "ニ":
            out.append(R("四", r"□基準省令第１条第１項第３号イの基準", ("印",), {"区分": "ニ"}, cond, "複合 第３号イ"))
    return out


RULES = [
    # 第一面
    R("一", r"主たる事務所の所在地", ("後", "提出者.住所"), place="第一面 提出者の住所"),
    R("一", r"提出者の氏名又は名称", ("後", "提出者.氏名"), place="第一面 提出者の氏名"),
    R("一", r"代表者の氏名", ("後", "提出者.代表者"), place="第一面 代表者の氏名"),
    R("一", r"設計者氏名", ("後", "設計者.氏名"), place="第一面 設計者氏名"),
    # 第二面
    R("二", r"【イ．氏名のフリガナ】", ("後", "建築主.フリガナ"), {"部分": "建築主"}, place="第二面 1イ"),
    R("二", r"【ロ．氏名】", ("後", "建築主.氏名"), {"部分": "建築主"}, place="第二面 1ロ"),
    R("二", r"【ハ．郵便番号】", ("後", "建築主.郵便番号"), {"部分": "建築主"}, place="第二面 1ハ"),
    R("二", r"【ニ．住所】", ("後", "建築主.住所"), {"部分": "建築主"}, place="第二面 1ニ"),
    R("二", r"【ホ．電話番号】", ("後", "建築主.電話番号"), {"部分": "建築主"}, place="第二面 1ホ"),
    R("二", r"【イ．氏名】", ("後", "代理者.氏名"), {"部分": "代理者"}, place="第二面 2イ"),
    R("二", r"【ロ．勤務先】", ("後", "代理者.勤務先"), {"部分": "代理者"}, place="第二面 2ロ"),
    R("二", r"【ハ．郵便番号】", ("後", "代理者.郵便番号"), {"部分": "代理者"}, place="第二面 2ハ"),
    R("二", r"【ニ．住所】", ("後", "代理者.住所"), {"部分": "代理者"}, place="第二面 2ニ"),
    R("二", r"【ホ．電話番号】", ("後", "代理者.電話番号"), {"部分": "代理者"}, place="第二面 2ホ"),
    R("二", r"【イ．資格】", ("穴", 1, "設計者.資格"), {"部分": "代表"}, place="第二面 3イ 建築士"),
    R("二", r"【イ．資格】", ("穴", 3, "設計者.登録の種類"), {"部分": "代表"}, place="第二面 3イ 登録"),
    R("二", r"【イ．資格】", ("穴", 4, "設計者.登録番号"), {"部分": "代表"}, place="第二面 3イ 登録番号"),
    R("二", r"【ロ．氏名】", ("後", "設計者.氏名"), {"部分": "代表"}, place="第二面 3ロ"),
    R("二", r"【ハ．建築士事務所名】", ("穴", 0, "設計者.事務所の種類"), {"部分": "代表"}, place="第二面 3ハ 事務所"),
    R("二", r"【ハ．建築士事務所名】", ("穴", 1, "設計者.事務所の知事"), {"部分": "代表"}, place="第二面 3ハ 知事"),
    R("二", r"【ハ．建築士事務所名】", ("穴", 2, "設計者.事務所の登録番号"), {"部分": "代表"}, place="第二面 3ハ 登録番号"),
    R("二", r"【ハ．建築士事務所名】", ("後", "設計者.事務所名"), {"部分": "代表"}, place="第二面 3ハ 名称"),
    R("二", r"【ニ．郵便番号】", ("後", "設計者.郵便番号"), {"部分": "代表"}, place="第二面 3ニ"),
    R("二", r"【ホ．所在地】", ("後", "設計者.所在地"), {"部分": "代表"}, place="第二面 3ホ"),
    R("二", r"【ヘ．電話番号】", ("後", "設計者.電話番号"), {"部分": "代表"}, place="第二面 3ヘ"),
    R("二", r"【ト．作成した設計図書】", ("後", "設計者.作成した設計図書"), {"部分": "代表"}, place="第二面 3ト"),
    R("二", r"□申請済", ("選", "確認の申請.状態"), {"部分": "確認"}, place="第二面 4 申請済"),
    R("二", r"□申請済", ("穴", 0, "確認の申請.先"), {"部分": "確認"}, {"確認の申請.状態": "申請済"}, "第二面 4 申請先"),
    R("二", r"□未申請", ("選", "確認の申請.状態"), {"部分": "確認"}, place="第二面 4 未申請"),
    R("二", r"□未申請", ("穴", 0, "確認の申請.先"), {"部分": "確認"}, {"確認の申請.状態": "未申請"}, "第二面 4 申請予定先"),
    # 第三面
    R("三", r"【１．地名地番】", ("後", "概要.地名地番"), place="第三面 1"),
    R("三", r"【２．敷地面積】", ("穴", 0, "概要.敷地面積"), place="第三面 2"),
    R("三", r"【３．建築面積】", ("穴", 0, "概要.建築面積"), place="第三面 3"),
    R("三", r"【４．延べ面積】", ("穴", 0, "概要.延べ面積"), place="第三面 4"),
    R("三", r"【５．建築物の階数】", ("穴", 0, "概要.階数_地上"), place="第三面 5 地上"),
    R("三", r"【５．建築物の階数】", ("穴", 1, "概要.階数_地下"), place="第三面 5 地下"),
    R("三", r"□非住宅建築物", ("選", "概要.用途"), place="第三面 6"),
    R("三", r"【７．工事種別】", ("選", "概要.工事種別"), place="第三面 7"),
    R("三", r"【８．構造】", ("穴", 0, "概要.構造"), place="第三面 8"),
    R("三", r"【８．構造】", ("穴", 1, "概要.構造_一部"), place="第三面 8 一部"),
    R("三", r"【９．該当する地域の区分】", ("穴", 0, "概要.地域の区分"), place="第三面 9"),
    R("三", r"【10．工事着手予定年月日】", ("日", "概要.着手予定日"), place="第三面 10"),
    R("三", r"【11．工事完了予定年月日】", ("日", "概要.完了予定日"), place="第三面 11"),
    # 第四面
    R("四", r"【１．非住宅部分の用途】", ("後", "概要.非住宅部分の用途"), place="第四面 1"),
    R("四", r"建築物全体", ("穴", 0, "概要.住戸の数"), place="第四面 2"),
    R("四", r"【イ．新築】", ("穴", 1, "床面積.床面積"), None, {"概要.工事種別": "新築"}, "第四面 3イ 床面積"),
    R("四", r"【イ．新築】", ("穴", 2, "床面積.開放部分を除く"), None, {"概要.工事種別": "新築"}, "第四面 3イ 開放部分を除く"),
    R("四", r"【イ．新築】", ("穴", 3, "床面積.開放部分と共用部分を除く"), None, {"概要.工事種別": "新築"}, "第四面 3イ 開放・共用部分を除く"),
] + energy_rules()


# ---- 段落の中の文字を、書式（run）を保って置きかえる ----
def runs_text(p):
    return "".join(r.text for r in p.runs)


def replace_span(p, s, e, new):
    """段落の文字の s〜e（e＞s）を new にする。最初の run に new を入れ、またがる run からは消す。"""
    off = 0
    done = False
    for r in p.runs:
        t = r.text
        a, b = off, off + len(t)
        off = b
        if not done:
            if a <= s < b:
                r.text = t[:s - a] + new + t[min(e, b) - a:]
                done = True
                if b >= e:
                    break
        elif a < e:
            r.text = t[min(e, b) - a:]
            if b >= e:
                break
    return done


def holes_after(text, start):
    return [m for m in HOLE.finditer(text, start)]


def put(value, width):
    return f"　{value}　" if width >= 3 else value


def split_date(v):
    m = re.match(r"^\s*(\d{4})[-/年.](\d{1,2})[-/月.](\d{1,2})日?\s*$", v)
    return (m.group(1), str(int(m.group(2))), str(int(m.group(3)))) if m else None


# ---- 書き込み ----
def iter_paragraphs(doc):
    """本文と表の中の段落を、文書の上から順に。"""
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    body = doc.element.body
    for child in body.iterchildren():
        tag = child.tag.split("}")[1]
        if tag == "p":
            yield Paragraph(child, doc)
        elif tag == "tbl":
            t = Table(child, doc)
            for row in t.rows:
                seen = set()
                for cell in row.cells:
                    if id(cell._tc) in seen:
                        continue
                    seen.add(id(cell._tc))
                    for p in cell.paragraphs:
                        yield p


def update_place(place, text):
    s = text.strip()

    def setl(level, val):
        i = LEVELS.index(level)
        place[level] = val
        for lv in LEVELS[i + 1:]:
            place.pop(lv, None)

    m = MEN.match(s)
    if m:
        setl("面", m.group(1))
        return
    if s.startswith("（別紙）"):
        setl("面", "別紙")
        return
    if place.get("面") == "四":
        m = KUBUN_MARK.match(s)
        if m:
            setl("区分", m.group(1))
            return
    for rx, name in BUBUN_MARKS:
        if rx.match(s):
            setl("部分", name)
            return
    for rx, name in JIKOU:
        if rx.match(s):
            setl("事項", name)
            return
    m = KIJUN.search(s)
    if m:
        setl("基準", m.group(1))


def place_ok(rule, place):
    if rule["面"] != place.get("面"):
        return False
    return all(place.get(k) == v for k, v in rule["場所"].items())


def cond_ok(rule, fields):
    return all(fields.get(k, {}).get("値") == v for k, v in rule["もし"].items())


def write(form, data, out_docx):
    import docx
    doc = docx.Document(form)
    fields = data["欄"]
    place = {}
    seen_heads, used, rows, notes = set(), set(), [], []
    for p in iter_paragraphs(doc):
        text = runs_text(p)
        update_place(place, text)
        s = text.lstrip("　 ")
        lead = len(text) - len(s)
        todo = []
        for i, rule in enumerate(RULES):
            if not place_ok(rule, place):
                continue
            m = rule["頭"].match(s)
            if not m:
                continue
            seen_heads.add(i)
            if i in used or not cond_ok(rule, fields):
                continue
            todo.append((i, rule, lead + m.end()))
        edits, checks, tails = [], [], []
        for i, rule, start in todo:
            act = rule["書き方"]
            key = act[-1] if act[0] != "印" else None
            if act[0] == "印":
                checks.append(("印", None))
                used.add(i)
                rows.append([rule["名"], "☑", "中身の条件：" + "・".join(f"{k}={v}" for k, v in rule["もし"].items()), "条件"])
                continue
            f = fields.get(key)
            if not f:
                continue
            v = f["値"]
            if act[0] == "後":
                tails.append(v)
            elif act[0] == "選":
                if "□" + v not in text:
                    continue  # この段落の選ぶ欄ではない（例：申請済の段落で「未申請」）
                checks.append(("選", v))
            elif act[0] == "穴":
                hs = holes_after(text, start)
                if act[1] >= len(hs):
                    notes.append(f"{rule['名']}：様式の空白が見つからない（版が変わったかも）。{v} を手で書く。")
                    continue
                h = hs[act[1]]
                edits.append((h.start(), h.end(), put(v, h.end() - h.start())))
            elif act[0] == "日":
                d = split_date(v)
                hs = holes_after(text, start)
                if not d or len(hs) < 3:
                    notes.append(f"{rule['名']}：日付「{v}」を年・月・日に分けられない（YYYY-MM-DD で書く）。")
                    continue
                for h, part in zip(hs[:3], d):
                    edits.append((h.start(), h.end(), part))
            used.add(i)
            rows.append([rule["名"], v, f["出どころ"], f["確かめ"]])
        for st, en, new in sorted(edits, reverse=True):
            replace_span(p, st, en, new)
        if tails and p.runs:
            p.runs[-1].text = p.runs[-1].text.rstrip("　 ") + "　" + "　".join(tails)
        for kind, v in checks:
            t = runs_text(p)
            if kind == "印":
                k = t.find("□")
            else:
                k = t.find("□" + v)
            if k < 0:
                notes.append(f"□{v or ''} が見つからない（版が変わったかも）。")
                continue
            replace_span(p, k, k + 1, CHECK)
    # 見出しが一つも見つからない決まりがあれば、様式の形が違う
    missing = sorted({RULES[i]["名"] for i in range(len(RULES)) if i not in seen_heads and RULES[i]["面"] in ("一", "二", "三")})
    if len(missing) > 5:
        sys.exit("様式の見出しがほとんど見つからない（国の計画書の様式ではないか、版が大きく変わった）：" + "・".join(missing[:8]))
    for i, rule in enumerate(RULES):
        act = rule["書き方"]
        if act[0] in ("後", "穴", "日", "選") and i not in used and cond_ok(rule, fields):
            key = act[-1]
            if key in fields and (i not in seen_heads):
                notes.append(f"{rule['名']}：様式に見出しが見つからず書けなかった（{fields[key]['値']}）。")
    os.makedirs(os.path.dirname(out_docx), exist_ok=True)
    doc.save(out_docx)
    return rows, notes


def standing_notes(fields):
    n = ["第一面の日付・提出先（所管行政庁又は判定機関の名前）は空けた。出す前に書く。",
         "各面の備考の欄は空けた（担当の方が書く）。"]
    youto = fields.get("概要.用途", {}).get("値")
    if youto in ("共同住宅等", "複合建築物"):
        n.append("第五面（住戸ごと）は Word には書かない。集約版（Excel・kaku_xlsx.py）に書く（様式の注意 6 の④の別の書面）。")
        n.append("第四面の「基準省令第４条第３項に掲げる数値の区分（第１号・第２号）」は空けた。計算書を見て選ぶ。")
    if youto == "複合建築物":
        n.append("複合建築物は「第３号イ（非住宅部分と住宅部分を別々に）」で書いた。第３号ロで出すときは書き直す。")
    if fields.get("概要.工事種別", {}).get("値") in ("増築", "改築"):
        n.append("増築・改築の床面積（全体・増築部分）は今の版では書かない。手で書く。")
    n.append("別紙（仕様基準を使うとき）は書いていない。計算で確かめた案件では不要。")
    return n


def latest_form(work):
    hits = sorted(glob.glob(os.path.join(work, "省エネ設定", "様式", "国", "*", FORM_NAME)))
    return hits[-1] if hits else None


def main():
    args = sys.argv[1:]
    if not args or args[0].startswith("-"):
        sys.exit(__doc__)
    case = os.path.abspath(args[0])
    work = os.path.abspath(args[args.index("--作業") + 1]) if "--作業" in args else konkyo.work_dir()
    form = os.path.abspath(args[args.index("--様式") + 1]) if "--様式" in args else latest_form(work)
    if not form or not os.path.exists(form):
        sys.exit("国の計画書の様式が無い。先に yoshiki_get.py で落とす（省エネ設定/様式/国/ に置かれる）。")
    src = naiyou.out_path(case)
    if not os.path.exists(src):
        sys.exit(f"{src} が無い。先に naiyou.py を動かす。")
    data = json.load(open(src, encoding="utf-8"))
    name = konkyo.case_name(case)
    out_dir = konkyo.ai_dir(case, OUT_SUB)
    out_docx = os.path.join(out_dir, f"計画書_国の様式_{name}.docx")
    rows, notes = write(form, data, out_docx)
    with open(os.path.join(out_dir, f"計画書_出どころ表_{name}.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["様式の場所", "入れた値", "出どころ", "確かめ"])
        w.writerows(rows)
    all_notes = list(data.get("確認事項", [])) + notes + standing_notes(data["欄"])
    with open(os.path.join(out_dir, f"計画書_確認事項_{name}.md"), "w", encoding="utf-8", newline="\n") as f:
        f.write(f"# 計画書の確認事項（{name}）\n\n様式：{os.path.basename(form)}（{os.path.basename(os.path.dirname(form))} に取得）\n\n")
        f.write("".join(f"- {x}\n" for x in all_notes))
    print(f"書いた：{out_docx}（{len(rows)} 欄）")
    print(f"確認事項 {len(all_notes)} 件：{os.path.join(out_dir, f'計画書_確認事項_{name}.md')}")


if __name__ == "__main__":
    main()
