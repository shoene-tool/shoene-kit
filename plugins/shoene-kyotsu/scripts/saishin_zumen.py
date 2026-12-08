# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""最新図の確認：根拠資料に使った図面が、元資料（受け取った図面・資料のフォルダ）の中でいちばん新しい版かを確かめる。

使っている図面が古い版のまま計算・提出するのを止めるための道具。konkyo.py make のあとに自動で動き、
konkyo.py check（計算の段の通行証）と計画書の中身集め（naiyou.py・書類の段）は、確認が通っていなければ止まる。

使い方（<案件> は案件フォルダ。元資料の場所は case_folder.py 元資料 で覚えさせた所）：
  python -I saishin_zumen.py check <案件>    使用図面一覧を作り直し、最新かを確かめる（すべて最新なら 0、そうでなければ 1）

すること：
  1. 根拠対応表（【AI出力】02_設計図書/根拠対応表.csv）の、確かめ済みの行が指す資料の頁を 1 行ずつ並べる。
     案件フォルダの中の写しを指していれば、元資料の中から同じ頁を探す（文字が同じ → ほぼ同じ → 縮小した絵が同じ）。
  2. 元資料の全部の PDF の頁から、図番・作図日・受領日を拾う。Word・Excel の資料も文字で照らす。
     受領日は、元資料の中のフォルダ名の頭の YYMMDD → ファイル名の頭の YYMMDD → ファイルの更新日時 の順に取る。
  3. 1 行ごとに、同じ図番でもっと新しい図があれば ×。
     - 後の受領に、中身の違う同じ図番の図があれば ×（作図日を変えずに直した図も、これで見つかる）。
     - 同じ日の受領で、作図日が新しい同じ図番の図があれば ×。
     - 後の受領でも、ファイル名の頭の日付が使っている図の日付より古いものは、古い図の写しとみて × にせず
       「注意（後の受領だが中身は古い日付）」と書く。
     - 前の受領の方が作図日が新しいときは ○（後に届いた方を最新とする）にして、備考に「注意」と書く。
     - 図番が取れない頁：元のファイル名（頭の日付を除く）が同じで、後の受領に中身の似た頁があり、中身が違えば ×。
       ファイル名が違っても、表題欄の図名（矩計図01 など。「見積用図」のような用途の印は除く）の組が全部同じ頁が
       後の受領にあり、中身が違えば ×（似かたが 30% 未満なら × にせず注意）。
       無くても後の受領があれば「注意（目で確かめる）」と書く。
     - 同じ図番でも文字の重なりが 30% 未満なら別の図（設備と意匠で同じ番号など）とみて、× にせず「注意」と書く。
     - 元のファイル名・フォルダ名に「修正前」「旧」「見積」「検討」「参考」があれば「注意」と書く。
     - 元資料の中の「旧」「×」「参考」「old」「送信」のフォルダは見ない。
     - 元資料の中に同じ頁が見つからない設計図書の頁は「要確認」（NG に数える）。
       仕様書（メーカーのカタログなど、元資料の外から取ったもの）は ○ にして「注意（最新の版かは目で確かめる）」と書く。
     - 同じ図の中の書き方の違い（表記の統一）は、最新かとは別。
  4. 【AI出力】02_設計図書/使用図面一覧_<案件名>.xlsx を書く（1 行＝使った資料の 1 頁。元のファイルと受領フォルダは
     押すと開くリンク。一番上の行に「最新の確認：YYMMDD HH:MM　すべて最新」か「× n件」）。
  5. 結果を .data/最新図の確認.json に残す（Claude は作れない・書き換えられない。ガードが止める）。
     元資料のファイルが足された・変わったとき、根拠資料を作り直したときは、確認をやり直すまで次の段に進めない。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import datetime
import hashlib
import json
import os
import re
import sys
import unicodedata

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import konkyo  # noqa: E402

SRC_FILE = os.path.join(".data", "参照", "元資料の場所.txt")
STATE_NAME = "最新図の確認.json"
SKIPDIRS = {"送信", "old", "OLD", "_旧"}
OLDWORDS = ("修正前", "旧", "見積", "検討", "参考")
ZUMEI_RE = re.compile(r"[一-龥ぁ-んァ-ヶ]{1,12}図\s*[0-9\-]*")   # 表題欄の図名（矩計図01・平面図 など）
SAME_DRAWING = 0.3  # 同じ図番の2つの頁の文字の重なりがこれより少なければ、別の図（同じ番号）とみる
DOC_EXT = (".pdf", ".docx", ".xlsx")


def flat(t):
    return "".join(unicodedata.normalize("NFKC", t or "").split())


# ---- 場所 ----
def state_path(case):
    return os.path.join(case, ".data", STATE_NAME)


def list_path(case):
    return os.path.join(konkyo.ai_dir(case, konkyo.SEKKEI), f"使用図面一覧_{konkyo.case_name(case)}.xlsx")


def source_root(case):
    p = os.path.join(case, SRC_FILE)
    if os.path.exists(p):
        for line in open(p, encoding="utf-8"):
            if line.strip():
                return line.strip()
    return ""


def skip_dir(name):
    return name in SKIPDIRS or name.startswith((".", "~", "×")) or "旧" in name or "参考" in name


def walk_docs(root, exts=DOC_EXT):
    for r, dirs, files in os.walk(root):
        dirs[:] = sorted(x for x in dirs if not skip_dir(x))
        for f in sorted(files):
            if f.lower().endswith(exts) and not f.startswith(("~$", ".")):
                yield os.path.join(r, f)


def inside(path, root):
    try:
        a, b = os.path.normcase(os.path.realpath(path)), os.path.normcase(os.path.realpath(root))
    except OSError:
        return False
    return a == b or a.startswith(b.rstrip(os.sep) + os.sep)


def name_day(path):
    """ファイル名の頭の YYMMDD（260805給湯器.pdf → 260805）。"""
    m = re.match(r"^(\d{6})(?!\d)", unicodedata.normalize("NFKC", os.path.basename(path)))
    return m.group(1) if m else ""


def recv_info(root, path):
    """(受領日 YYMMDD, 受領フォルダ, 受領日の取り方)。"""
    rel = os.path.relpath(path, root).split(os.sep)
    folder = os.path.join(root, rel[0]) if len(rel) > 1 else root
    for i, part in enumerate(rel[:-1]):
        m = re.match(r"(\d{6})(?!\d)", unicodedata.normalize("NFKC", part))
        if m:
            return m.group(1), os.path.join(root, *rel[:i + 1]), "フォルダ名"
    d = name_day(path)
    if d:
        return d, folder, "ファイル名"
    try:
        d = datetime.datetime.fromtimestamp(os.path.getmtime(path)).strftime("%y%m%d")
    except OSError:
        d = ""
    return d, folder, "更新日時"


def source_fingerprint(case, extra=()):
    """元資料のファイル（名前・大きさ・更新日時）と、元資料の外で使った資料の指紋。足された・変わったら変わる。"""
    root = source_root(case)
    h = hashlib.sha256()
    if root and os.path.isdir(root):
        for p in walk_docs(root):
            try:
                st = os.stat(p)
            except OSError:
                continue
            h.update(f"{os.path.relpath(p, root)}|{st.st_size}|{int(st.st_mtime)}\n".encode("utf-8"))
    for p in sorted(set(extra)):
        try:
            st = os.stat(p)
            h.update(f"外|{p}|{st.st_size}|{int(st.st_mtime)}\n".encode("utf-8"))
        except OSError:
            h.update(f"外|{p}|無い\n".encode("utf-8"))
    return h.hexdigest()[:24]


# ---- 頁の図番・作図日 ----
ZUBAN_RE = re.compile(r"^([A-Z]{1,3})[-‐－ー_]?(\d{1,3})(?:[-‐－]\d{1,2})?$")
ZTOK = re.compile(r"^([A-Z]{1,3})-(\d{2,3})$")
ZBAD = {"FL", "GL", "SL", "CH", "W", "H", "D", "X", "Y", "NM", "QM", "RM", "P", "T"}
BADPRE = ZBAD | {"M", "R"}
PRE_RE = re.compile(r"^[A-Z]{1,3}[-‐－ー]?$")
NUM_RE = re.compile(r"^\d{1,3}$")
ZLABELS = ("図面番号", "図番", "図面No", "DWG")
DLABELS = ("作図日", "作成日", "日付", "年月日")
DATE_RES = [
    (re.compile(r"(20\d{2})[./年-](\d{1,2})[./月-](\d{1,2})"), "ymd"),
    (re.compile(r"[RＲ令和]{1,2}(\d{1,2})[./年](\d{1,2})[./月](\d{1,2})"), "rymd"),
    (re.compile(r"(20\d{2})[./年](\d{1,2})(?!\d)"), "ym"),
]


def norm_zuban(z):
    if not z:
        return ""
    z = unicodedata.normalize("NFKC", z).upper().replace(" ", "")
    m = re.match(r"^([A-Z]{1,3})[-‐－ー_]?0*(\d{1,3})", z)
    return "%s-%s" % (m.group(1), m.group(2)) if m else z


def zuban_from_name(fname):
    stem = unicodedata.normalize("NFKC", os.path.splitext(os.path.basename(fname))[0])
    m = re.match(r"^\s*([A-Z]{1,3})\s*[-‐－ー_]?\s*(\d{1,3})(?=[\s_\-‐．.（(]|$|[^\d])", stem)
    if not m:
        return "", stem
    rest = stem[m.end():].strip(" _-‐．.")
    return "%s-%s" % (m.group(1), m.group(2).zfill(2)), rest


def dates_in(text):
    out = []
    t = unicodedata.normalize("NFKC", text)
    for rx, kind in DATE_RES:
        for m in rx.finditer(t):
            try:
                if kind == "ymd":
                    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
                elif kind == "rymd":
                    y, mo, d = 2018 + int(m.group(1)), int(m.group(2)), int(m.group(3))
                else:
                    y, mo, d = int(m.group(1)), int(m.group(2)), 0
                if 2015 <= y <= 2040 and 1 <= mo <= 12 and 0 <= d <= 31:
                    out.append("%04d-%02d" % (y, mo) + ("-%02d" % d if d else ""))
            except ValueError:
                pass
    return out


def _c(w):
    return ((w[0] + w[2]) / 2, (w[1] + w[3]) / 2)


def _near(words, lab, r):
    cx, cy = _c(lab)
    out = []
    for w in words:
        if w is lab:
            continue
        x, y = _c(w)
        dd = ((x - cx) ** 2 + (y - cy) ** 2) ** 0.5
        if dd <= r:
            out.append((dd, unicodedata.normalize("NFKC", w[4]).strip(), w))
    return sorted(out, key=lambda t: t[0])


def zuban_by_label(words):
    """表題欄の「図面番号」「図番」の欄の近くの文字から図番を読む。(図番, 番号だけか)"""
    labs = [w for w in words if any(k in unicodedata.normalize("NFKC", w[4]) for k in ZLABELS)]
    for lab in labs:
        nb = _near(words, lab, 50)
        for dd, s, w in nb:
            if ZUBAN_RE.match(s) and "-" in s.replace("‐", "-").replace("－", "-"):
                return s, False
        pre = [s for dd, s, w in nb if PRE_RE.match(s)]
        num = [s for dd, s, w in nb if NUM_RE.match(s)]
        if pre and num:
            return pre[0].rstrip("-‐－ー") + "-" + num[0], False
        if num:
            return num[0], True
    return "", False


def date_by_label(words):
    labs = [w for w in words if any(k in unicodedata.normalize("NFKC", w[4]) for k in DLABELS)]
    for lab in labs:
        for dd, s, w in _near(words, lab, 60):
            ds = dates_in(s)
            if ds:
                return ds[0]
    return ""


def title_region(page, words):
    """回転を戻した向きで、右下（表題欄のあたり）の文字だけ。"""
    import pymupdf
    m = page.rotation_matrix
    r = page.rect * m
    W, H = abs(r.width) or 1, abs(r.height) or 1
    x0, y0 = min(r.x0, r.x1), min(r.y0, r.y1)
    out = []
    for w in words:
        p = pymupdf.Point(*_c(w)) * m
        fx, fy = (p.x - x0) / W, (p.y - y0) / H
        if fx > 0.6 or fy > 0.8:
            out.append(w)
    return out


def page_meta(page, fname, prefix_hint=""):
    """(図番, 図番の出どころ, 図名, 作図日)"""
    words = page.get_text("words")
    zub, src = "", ""
    z, numonly = zuban_by_label(words)
    if z and not numonly:
        zub, src = z, "表題欄の図番"
    else:
        cands = []
        for w in title_region(page, words):
            s = unicodedata.normalize("NFKC", w[4]).strip()
            m = ZUBAN_RE.match(s)
            if m and "-" in s and m.group(1) not in BADPRE:
                cands.append(s)
        if len(set(norm_zuban(c) for c in cands)) == 1:
            zub, src = cands[0], "表題欄のあたりの文字"
        elif z and numonly:
            if prefix_hint:
                zub, src = prefix_hint + "-" + z, "表題欄の番号（頭の文字は同じファイルのほかの頁から）"
            else:
                zub, src = z, "表題欄の番号（頭の文字が取れない）"
    fz, rest = zuban_from_name(fname)
    if fz and not zub:
        zub, src = fz, "ファイル名"
    d = date_by_label(words)
    if not d:
        tdates = dates_in(" ".join(w[4] for w in title_region(page, words)))
        if tdates:
            d = max(tdates)
    name = rest if fz else os.path.splitext(os.path.basename(fname))[0]
    return zub, src, name, d


def office_text(path):
    import zipfile
    try:
        z = zipfile.ZipFile(path)
        names = [n for n in z.namelist() if n == "word/document.xml" or n == "xl/sharedStrings.xml"]
        xml = "".join(z.read(n).decode("utf-8", "ignore") for n in names)
    except Exception:
        return ""
    return flat(re.sub(r"<[^>]+>", "", xml))


def ngram(t, n=3):
    return {t[i:i + n] for i in range(max(0, len(t) - n + 1))}


def thumb_of(page):
    import pymupdf
    z = 48.0 / max(page.rect.width, page.rect.height)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(z, z), colorspace=pymupdf.csGRAY, annots=False)
    return (pix.width, pix.height, bytes(pix.samples))


def thumb_diff(a, b):
    if a[0] != b[0] or a[1] != b[1]:
        return 999.0
    return sum(abs(x - y) for x, y in zip(a[2], b[2])) / max(1, len(a[2]))


class SourceIndex:
    """元資料の全部の頁（文字・図番・作図日・受領日）。図番と絵は要るときだけ作る。"""

    def __init__(self, root):
        import pymupdf
        self.root, self.pages, self.bad, self._fz = root, [], [], {}
        for path in walk_docs(root, (".pdf",)):
            day, folder, how = recv_info(root, path)
            try:
                doc = pymupdf.open(path)
            except Exception as e:
                self.bad.append((path, str(e)))
                continue
            for i in range(doc.page_count):
                pg = doc[i]
                self.pages.append(dict(path=path, pno=i, text=flat(pg.get_text()), day=day, folder=folder, dayhow=how,
                                       size=(round(pg.rect.width), round(pg.rect.height)), thumb=None, meta=None, ztok=None))
            doc.close()
        for path in walk_docs(root, (".docx", ".xlsx")):
            t = office_text(path)
            if t:
                day, folder, how = recv_info(root, path)
                self.pages.append(dict(path=path, pno=0, text=t, day=day, folder=folder, dayhow=how, size=None, thumb=None,
                                       meta=("", "", os.path.splitext(os.path.basename(path))[0], ""), ztok=set()))
        self.at = {(r["path"], r["pno"]): r for r in self.pages}

    def file_zubans(self, path, doc):
        if path not in self._fz:
            from collections import Counter
            c = Counter()
            for i in range(doc.page_count):
                z, numonly = zuban_by_label(doc[i].get_text("words"))
                if z and not numonly:
                    c[norm_zuban(z)] += 1
            self._fz[path] = c
        return self._fz[path]

    def meta(self, rec):
        if rec["meta"] is None:
            import pymupdf
            doc = pymupdf.open(rec["path"])
            m = page_meta(doc[rec["pno"]], rec["path"])
            if "頭の文字が取れない" in m[1]:
                pre = []
                for i in range(doc.page_count):
                    if i == rec["pno"]:
                        continue
                    z, numonly = zuban_by_label(doc[i].get_text("words"))
                    mm = ZUBAN_RE.match(unicodedata.normalize("NFKC", z)) if z and not numonly else None
                    if mm:
                        pre.append(mm.group(1))
                if pre:
                    m = page_meta(doc[rec["pno"]], rec["path"], max(set(pre), key=pre.count))
            if m[0] and m[1] != "ファイル名" and self.file_zubans(rec["path"], doc).get(norm_zuban(m[0]), 0) >= 3:
                m = ("", "同じ図番が同じファイルの 3 頁以上にある（ひな形の文字なので使わない）", m[2], m[3])
            rec["meta"] = m
            doc.close()
        return rec["meta"]

    def thumb(self, rec):
        if rec["thumb"] is None:
            import pymupdf
            doc = pymupdf.open(rec["path"])
            rec["thumb"] = thumb_of(doc[rec["pno"]])
            doc.close()
        return rec["thumb"]

    def ztokens(self, rec):
        """頁の図番らしい文字のうち、表題欄の角（回転を戻した右下）にいちばん近いもの。"""
        if rec["ztok"] is None:
            import pymupdf
            out = set()
            doc = pymupdf.open(rec["path"])
            pg = doc[rec["pno"]]
            m = pg.rotation_matrix
            r = pg.rect * m
            W, H = abs(r.width) or 1, abs(r.height) or 1
            x0, y0 = min(r.x0, r.x1), min(r.y0, r.y1)
            best = None
            for w in title_region(pg, pg.get_text("words")):
                t = unicodedata.normalize("NFKC", w[4]).strip().replace("‐", "-").replace("－", "-")
                mm = ZTOK.match(t)
                if mm and mm.group(1) not in ZBAD:
                    p = pymupdf.Point(*_c(w)) * m
                    sc = (p.x - x0) / W + (p.y - y0) / H
                    if best is None or sc > best[0]:
                        best = (sc, norm_zuban(t))
            if best:
                out.add(best[1])
            doc.close()
            rec["ztok"] = out
        return rec["ztok"]

    def zumei(self, rec):
        """表題欄の図名らしい文字の組（矩計図01・2階平面図 など）。「図名」「図番」の見出しと「見積用図」のような用途の印は除く。"""
        if rec.get("zmei") is None:
            out = set()
            if rec["size"] is not None:
                import pymupdf
                doc = pymupdf.open(rec["path"])
                pg = doc[rec["pno"]]
                for w in title_region(pg, pg.get_text("words")):
                    s = unicodedata.normalize("NFKC", w[4]).strip().replace(" ", "")
                    if ZUMEI_RE.fullmatch(s) and s not in ("図名", "図番") and not s.endswith("用図"):
                        out.add(s)
                doc.close()
            rec["zmei"] = out
        return rec["zmei"]

    def find(self, page):
        """案件フォルダの写しなど、元資料の外の頁と同じ頁を元資料から探す。(頁のリスト, 見つけ方)"""
        t = flat(page.get_text())
        size = (round(page.rect.width), round(page.rect.height))
        if len(t) >= 30:
            same = [r for r in self.pages if r["text"] == t]
            if same:
                return same, "文字が同じ"
            g = ngram(t)
            best, score = [], 0.0
            for r in self.pages:
                if len(r["text"]) < 30 or abs(len(r["text"]) - len(t)) > 0.3 * len(t):
                    continue
                s = len(g & ngram(r["text"])) / max(1, len(g | ngram(r["text"])))
                if s > score + 1e-9:
                    best, score = [r], s
                elif abs(s - score) <= 1e-9:
                    best.append(r)
            if score >= 0.9:
                return best, "文字がほぼ同じ（%.0f%%）" % (score * 100)
            offi = []
            for r in self.pages:
                if r["size"] is None and len(r["text"]) >= 30:
                    h = ngram(r["text"])
                    cov = len(g & h) / max(1, len(h))
                    if cov >= 0.9:
                        offi.append((cov, r))
            if offi:
                cov = max(c for c, r in offi)
                return [r for c, r in offi if c == cov], "Word・Excel の資料の文字を含む（%.0f%%）" % (cov * 100)
        th = thumb_of(page)
        best, score = [], 999.0
        for r in self.pages:
            if r["size"] is None or (r["size"] != size and r["size"] != size[::-1]):
                continue
            if len(t) >= 30 and len(r["text"]) >= 30:
                continue
            dlt = thumb_diff(th, self.thumb(r))
            if dlt < score - 1e-9:
                best, score = [r], dlt
            elif abs(dlt - score) <= 1e-9:
                best.append(r)
        if best and score <= 6.0:
            return best, "絵が同じ（差 %.1f）" % score
        return [], "見つからない"


def similarity(a, b):
    if len(a["text"]) < 30 or len(b["text"]) < 30:
        return None
    g, h = ngram(a["text"]), ngram(b["text"])
    return len(g & h) / max(1, len(g | h))


def differs(a, b):
    if a["text"] == b["text"]:
        return False
    if len(a["text"]) >= 30 and len(b["text"]) >= 30:
        return similarity(a, b) < 0.98
    return True


def stem_key(path):
    s = unicodedata.normalize("NFKC", os.path.splitext(os.path.basename(path))[0])
    s = re.sub(r"^[\d_\-\s.]+", "", s)
    return re.sub(r"[\s_]", "", s)


def ymd6(d):
    return d[2:4] + d[5:7] + d[8:10] if d and len(d) == 10 else ""


# ---- 使った頁 ----
def used_pages(case):
    """根拠対応表の確かめ済みの行が指す頁。[{file, page, kind, nums}]（同じ頁は 1 つにまとめる）。"""
    out, at = [], {}
    for n, r in enumerate(konkyo.read_table(case), 1):
        if not (r.get("結果") or "").startswith(konkyo.OK_RESULTS):
            continue
        if not (r.get("ファイル") and r.get("頁")):
            continue
        try:
            pg = int(r["頁"])
        except ValueError:
            continue
        f = os.path.abspath(konkyo.resolve(case, r["ファイル"]))
        kind = "仕様書" if r.get("資料") == "仕様書" else "設計図書"
        key = (os.path.normcase(f), pg)
        if key not in at:
            at[key] = dict(file=f, page=pg, kind=kind, nums=[])
            out.append(at[key])
        at[key]["nums"].append(str(n))
        if kind == "設計図書":
            at[key]["kind"] = "設計図書"
    return out


def compare(idx, me, row):
    """(newer[(rec, 理由)], warn[文字])"""
    newer, warn = [], []
    zub, _, _, date = idx.meta(me)
    if zub:
        for c in idx.pages:
            if c is me or c["size"] is None:
                continue
            cz = idx.meta(c)[0] if c["meta"] is None else c["meta"][0]
            if norm_zuban(cz) != norm_zuban(zub):
                continue
            cd = c["meta"][3]
            datecmp = bool(date and cd and len(date) == len(cd))
            sim = similarity(me, c)
            where = "%s %s p%d" % (c["day"], os.path.basename(c["path"]), c["pno"] + 1)
            if c["day"] > me["day"]:
                if not differs(me, c):
                    continue
                fd, rd = name_day(c["path"]), ymd6(date) or name_day(me["path"]) or me["day"]
                if fd and rd and fd < rd and not (cd and date and cd > date):
                    warn.append("注意（後の受領だが中身は古い日付）")
                    continue
                if sim is None or sim >= SAME_DRAWING:
                    newer.append((c, "後の受領で中身が違う" + ("（作図日 %s）" % cd if cd else "")))
                else:
                    warn.append("後の受領 %s に同じ図番で中身のまったく違う図がある（別の図の同じ番号か、目で確かめる）" % where)
            elif c["day"] == me["day"]:
                if datecmp and cd > date and (sim is None or sim >= SAME_DRAWING):
                    newer.append((c, "同じ日の受領で作図日が新しい（%s）" % cd))
            elif datecmp and cd > date and differs(me, c) and (sim is None or sim >= SAME_DRAWING):
                warn.append("前の受領 %s は作図日が新しい（%s）が、使っている図の方が後に届いたので、後に届いた方を最新とした" % (where, cd))
    else:
        k = stem_key(me["path"])
        later, same_name = set(), []
        for c in idx.pages:
            if c["day"] <= me["day"] or c["size"] is None:
                continue
            later.add(os.path.basename(c["folder"]))
            if stem_key(c["path"]) == k:
                same_name.append(c)
        best, bs = None, -1.0
        for c in same_name:
            sm = similarity(me, c) or 0.0
            if sm > bs:
                best, bs = c, sm
        mutual = False
        if best is not None:
            mine = [p for p in idx.pages if p["path"] == me["path"]]
            mutual = max(mine, key=lambda p: (similarity(best, p) or 0.0)) is me
        if best is not None and mutual:
            za, zb = idx.ztokens(me), idx.ztokens(best)
            if za and zb and not (za & zb):
                warn.append("後の受領 %s %s p%d は似ているが図番らしい文字が違う（%s と %s。別の図とみた）" % (
                    best["day"], os.path.basename(best["path"]), best["pno"] + 1, "・".join(sorted(za)), "・".join(sorted(zb))))
                mutual, bs = False, 1.0
        if best is not None and bs >= SAME_DRAWING and mutual and differs(me, best):
            newer.append((best, "同じ名前のファイルが後の受領にあり、中身の似た頁（%.0f%%）が違う（図番が取れないので受領日で比べた）" % (bs * 100)))
        elif same_name and best is not None and bs < SAME_DRAWING:
            warn.append("後の受領に同じ名前のファイル %s があるが、似た頁が無い（目で確かめる）" % os.path.basename(best["path"]))
        if not newer:
            # ファイル名が変わっていても、表題欄の図名の組が全部同じ頁が後の受領にあれば比べる
            # （「天井伏図」だけ同じ、のような別の図は除く）
            zm = idx.zumei(me)
            for c in (idx.pages if zm else []):
                if c["day"] <= me["day"] or c["size"] is None or idx.zumei(c) != zm or not differs(me, c):
                    continue
                sm = similarity(me, c)
                where = "%s %s p%d" % (c["day"], os.path.basename(c["path"]), c["pno"] + 1)
                if sm is None or sm >= SAME_DRAWING:
                    newer.append((c, "後の受領に表題欄の図名が同じ（%s）で中身の違う頁がある（図番が取れないので図名で比べた）" % "・".join(sorted(zm))))
                else:
                    warn.append("後の受領 %s に図名が同じ（%s）で中身のまったく違う頁がある（目で確かめる）" % (where, "・".join(sorted(zm))))
        if later and not newer:
            warn.append("図番が取れないので受領日で比べた。後の受領（%s）にこの図の新しい版が無いか、目で確かめる" % "・".join(sorted(later)))
    for word in OLDWORDS:
        if word in os.path.basename(me["path"]) or word in os.path.basename(me["folder"]):
            warn.append("元のファイル名・フォルダ名に「%s」とある（もっと新しい図が届く予定か、担当者に確かめる）" % word)
    if me.get("dayhow") == "更新日時":
        warn.append("受領日はファイルの更新日時から取った（フォルダ名・ファイル名に日付が無い）")
    return newer, warn


def check(case, write=True):
    """(ok, 出す行のリスト, 一覧のパス)"""
    import pymupdf
    case = os.path.abspath(case)
    root = source_root(case)
    if not root:
        return False, ["NG：元資料の場所が決まっていない（case_folder.py 元資料 <案件> <パス>）。最新図を確かめられない"], ""
    if not os.path.isdir(root):
        return False, [f"NG：元資料の場所が見えない：{root}"], ""
    used = used_pages(case)
    idx = SourceIndex(root)
    rows, outside, nx, nq = [], [], 0, 0
    for u in used:
        row = dict(nums="・".join(u["nums"]), kind=u["kind"], file=u["file"], page=u["page"], zuban="", name="", date="",
                   day="", folder="", src="", spage="", mark="", note=[])
        me = None
        if inside(u["file"], root):
            me = idx.at.get((os.path.abspath(u["file"]), u["page"] - 1))
            if me is None:
                for k, r in idx.at.items():
                    if os.path.normcase(k[0]) == os.path.normcase(u["file"]) and k[1] == u["page"] - 1:
                        me = r
                        break
            if me is None:
                row["note"].append("元資料の中だが読めなかった（見ないフォルダの中か、開けないファイル）")
        else:
            outside.append(u["file"])
            try:
                d = pymupdf.open(u["file"])
                hits, how = idx.find(d[u["page"] - 1])
                d.close()
            except Exception as e:
                hits, how = [], f"開けない（{e}）"
            if hits:
                me = sorted(hits, key=lambda r: (r["day"], r["path"]))[-1]
                row["note"].append("元資料の外の写しを使った。元資料の同じ頁と照らした（%s）" % how)
                if len(hits) > 1:
                    row["note"].append("同じ中身の頁が前の受領にもある（%s）" % "・".join(sorted({h["day"] or "?" for h in hits[:-1]})))
        if me is None:
            if u["kind"] == "仕様書":
                row["mark"] = "○"
                row["note"].append("注意（元資料の外の資料。最新の版かは目で確かめる）")
            else:
                row["mark"] = "要確認"
                row["note"].append("元資料の中に同じ頁が見つからない（確かめられない）")
                nq += 1
            rows.append(row)
            continue
        zub, zsrc, name, date = idx.meta(me)
        row.update(zuban=zub, name=name, date=date, day=me["day"], folder=me["folder"], src=me["path"], spage=me["pno"] + 1)
        if not zub:
            row["note"].append("図番が取れない（受領日で比べる）")
        elif zsrc != "表題欄の図番":
            row["note"].append("図番は" + zsrc)
        newer, warn = compare(idx, me, row) if me["size"] is not None else ([], [])
        if newer:
            nx += 1
            c, why = sorted(newer, key=lambda t: (t[0]["day"], t[0]["meta"][3] if t[0]["meta"] else ""))[-1]
            row["mark"] = "×"
            row["note"].append("もっと新しい図：%s %s p%d（受領 %s。%s）" % (
                os.path.relpath(c["folder"], root) if c["folder"] != root else "", os.path.basename(c["path"]), c["pno"] + 1, c["day"], why))
        else:
            row["mark"] = "○"
            row["note"] += [x if x.startswith("注意（") else "注意：" + x for x in sorted(set(warn))]
        rows.append(row)
    now = datetime.datetime.now().strftime("%y%m%d %H:%M")
    if nx or nq:
        status = "最新の確認：%s　× %d件" % (now, nx) + ("　要確認 %d件" % nq if nq else "")
    else:
        status = "最新の確認：%s　すべて最新" % now
    ok = not nx and not nq
    lines = [status]
    for r in rows:
        if r["mark"] != "○" or r["note"]:
            lines.append("  %s 根拠 %s（%s p%s）%s：%s" % (r["mark"], r["nums"], os.path.basename(r["file"]), r["page"],
                                                    " " + r["zuban"] if r["zuban"] else "", "。".join(r["note"])))
    for p, e in idx.bad:
        lines.append(f"  開けない PDF：{p}（{e}）")
    lp = ""
    if write:
        lp = write_xlsx(case, rows, status, root)
        save_state(case, ok, nx, nq, outside)
    return ok, lines, lp


def write_xlsx(case, rows, status, root):
    """使用図面一覧。全部の文字を游ゴシック・太字なし・黒、塗りなし。リンクも黒・下線なし。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side
    F = Font(name="游ゴシック", bold=False, color="000000")
    thin = Side(style="thin", color="000000")
    box = Border(top=thin, bottom=thin, left=thin, right=thin)
    wb = Workbook()
    ws = wb.active
    ws.title = "使用図面一覧"
    ws["A1"] = status
    ws["A2"] = "元資料：%s　／　作った日時：%s（saishin_zumen.py）" % (root, datetime.datetime.now().strftime("%y%m%d %H:%M"))
    ws["A1"].font = ws["A2"].font = F
    head = ["根拠の番号", "資料", "図番", "図名", "作図日・版", "受領日", "受領フォルダ", "元のファイル名", "元の頁", "使ったファイル（頁）", "最新か", "備考"]
    for c, h in enumerate(head, 1):
        cell = ws.cell(row=3, column=c, value=h)
        cell.font, cell.border = F, box
    for k, r in enumerate(rows):
        n = 4 + k
        folder = (os.path.relpath(r["folder"], root) if r["folder"] and r["folder"] != root else ("（直下）" if r["folder"] else ""))
        vals = [r["nums"], r["kind"], r["zuban"], r["name"], r["date"], r["day"], folder,
                os.path.basename(r["src"]) if r["src"] else "", r["spage"],
                "%s（%s）" % (os.path.basename(r["file"]), r["page"]), r["mark"], "。".join(r["note"])]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=n, column=c, value=v)
            cell.font, cell.border = F, box
            cell.alignment = Alignment(vertical="top", wrap_text=(c in (4, 12)))
        for col, target in ((7, r["folder"]), (8, r["src"]), (10, r["file"])):
            if target:
                ws.cell(row=n, column=col).hyperlink = "file:///" + target.replace(os.sep, "/")
                ws.cell(row=n, column=col).font = F
    for col, w in zip("ABCDEFGHIJKL", (10, 8, 10, 28, 12, 9, 24, 36, 7, 30, 8, 60)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"
    out = list_path(case)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    konkyo.move_old(out)
    tmp = out + ".tmp.xlsx"
    wb.save(tmp)
    os.replace(tmp, out)
    return out


# ---- 結果を残す・照らす ----
def save_state(case, ok, nx=0, nq=0, outside=()):
    data = {"ok": bool(ok), "日時": datetime.datetime.now().isoformat(timespec="seconds"), "×": nx, "要確認": nq,
            "元資料の場所": source_root(case), "外の資料": sorted(set(outside)),
            "根拠の指紋": konkyo.fingerprint(case), "元資料の指紋": source_fingerprint(case, outside)}
    with open(state_path(case), "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    return data


def needed(case):
    """確かめる頁がある（根拠対応表に確かめ済みの行がある）か。"""
    return any((r.get("結果") or "").startswith(konkyo.OK_RESULTS) and r.get("ファイル") for r in konkyo.read_table(case))


def state_problems(case):
    """最新図の確認が今も効いているか。効いていなければ理由の一覧（効いていれば空）。"""
    if not needed(case):
        return []
    how = "python -I ${CLAUDE_PLUGIN_ROOT}/scripts/saishin_zumen.py check <案件>"
    try:
        st = json.load(open(state_path(case), encoding="utf-8"))
    except Exception:
        return [f"最新図の確認がまだ（{how}。konkyo.py make のあとに自動で動く）"]
    if st.get("根拠の指紋") != konkyo.fingerprint(case):
        return [f"根拠資料・入力の値が、最新図の確認のあとに変わった（{how} をやり直す）"]
    if st.get("元資料の場所") != source_root(case):
        return [f"元資料の場所が、最新図の確認のあとに変わった（{how} をやり直す）"]
    if st.get("元資料の指紋") != source_fingerprint(case, st.get("外の資料") or ()):
        return [f"元資料に新しい資料が届いたか、資料が変わった（{how} をやり直し、新しい版なら根拠資料を作り直す）"]
    if not st.get("ok"):
        return [f"使っている図面に、最新でない図（× {st.get('×', 0)} 件）か確かめられない図（要確認 {st.get('要確認', 0)} 件）がある"
                f"（使用図面一覧_{konkyo.case_name(case)}.xlsx を見て、新しい版で根拠資料を作り直す）"]
    return []


def main():
    a = sys.argv[1:]
    if len(a) != 2 or a[0] != "check":
        sys.exit(__doc__)
    case = os.path.abspath(a[1])
    if not os.path.isdir(case):
        sys.exit(f"案件フォルダが無い：{case}")
    ok, lines, lp = check(case)
    print("\n".join(lines))
    if lp:
        print("一覧：" + lp)
    print("OK：使っている図面はすべて最新" if ok else "NG：最新でない図・確かめられない図がある（新しい版で根拠資料を作り直すか、確かめてから進む）")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
