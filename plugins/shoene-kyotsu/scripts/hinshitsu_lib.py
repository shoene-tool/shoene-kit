# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""仕事の質を守る道具の共通の部品（読むだけ）。
- ファイルの文字を取り出す（md・txt・csv・json・yaml・docx・xlsx・pdf）
- 案件フォルダの場所（段のフォルダ・.data・元資料）
- 日付の読み取り
"""
import csv
import datetime
import hashlib
import json
import os
import re
import site as _site
import sys
import zipfile

sys.dont_write_bytecode = True
if _site.getusersitepackages() not in sys.path:
    sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import konkyo  # noqa: E402

AI = konkyo.AI
STAGES = konkyo.STAGES
TEXT_EXT = (".md", ".txt", ".csv", ".json", ".yaml", ".yml", ".jsonl")
READ_EXT = TEXT_EXT + (".docx", ".xlsx", ".pdf")
SRC_FILE = os.path.join(".data", "参照", "元資料の場所.txt")
DAICHO = os.path.join(".data", "台帳")


def now():
    return datetime.datetime.now()


def today():
    e = os.environ.get("SHOENE_TODAY", "")
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", e):
        return datetime.date.fromisoformat(e)
    return datetime.date.today()


def md5(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def read_text(path):
    """ファイルの文字（読めなければ例外）。pdf は頁ごとに「\f」で区切る。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in TEXT_EXT:
        raw = open(path, "rb").read()
        for enc in ("utf-8-sig", "cp932"):
            try:
                return raw.decode(enc)
            except UnicodeDecodeError:
                pass
        return raw.decode("utf-8", errors="replace")
    if ext == ".docx":
        with zipfile.ZipFile(path) as z:
            out = []
            for n in z.namelist():
                if n.startswith("word/") and n.endswith(".xml") and ("document" in n or "header" in n or "footer" in n):
                    x = z.read(n).decode("utf-8", errors="replace")
                    x = re.sub(r"</w:p>", "\n", x)
                    out.append(re.sub(r"<[^>]+>", "", x))
            return "\n".join(out)
    if ext == ".xlsx":
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        out = []
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                cells = [str(v) for v in row if v not in (None, "")]
                if cells:
                    out.append(" ".join(cells))
        wb.close()
        return "\n".join(out)
    if ext == ".pdf":
        try:
            import pymupdf as fitz
        except ImportError:
            try:
                import fitz
            except ImportError:
                fitz = None
        if fitz:
            doc = fitz.open(path)
            if doc.needs_pass:
                raise ValueError("パスワードがかかっている")
            t = "\f".join(p.get_text() for p in doc)
            doc.close()
            return t
        from pypdf import PdfReader
        r = PdfReader(path)
        if r.is_encrypted:
            raise ValueError("パスワードがかかっている")
        return "\f".join((p.extract_text() or "") for p in r.pages)
    raise ValueError("読めない種類")


def files_under(paths, exts=READ_EXT):
    """パス（ファイルかフォルダ）の中の、読める種類のファイル。old・.data・~$ の一時ファイルは除く。"""
    out = []
    for p in paths:
        if os.path.isfile(p):
            out.append(p)
            continue
        for dp, dn, fn in os.walk(p):
            dn[:] = [d for d in dn if d not in ("old", "__pycache__") and not d.startswith(".")]
            for f in sorted(fn):
                if f.startswith("~$"):
                    continue
                if os.path.splitext(f)[1].lower() in exts:
                    out.append(os.path.join(dp, f))
    return out


def stage_dir(case, st):
    return os.path.join(case, AI + st)


def stage_files(case, st):
    """段のフォルダの直下の最新のファイル（old は除く）。"""
    d = stage_dir(case, st)
    if not os.path.isdir(d):
        return []
    return [os.path.join(d, f) for f in sorted(os.listdir(d))
            if os.path.isfile(os.path.join(d, f)) and not f.startswith("~$")]


def newest(files):
    return max((os.path.getmtime(f) for f in files), default=0.0)


def src_dir(case):
    p = os.path.join(case, SRC_FILE)
    try:
        s = open(p, encoding="utf-8").readline().strip()
    except OSError:
        return ""
    return s if s and os.path.isdir(s) else ""


def daicho(case, *name):
    d = os.path.join(case, DAICHO)
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, *name)


def read_csv(path):
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def write_csv(path, rows, cols):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore", lineterminator="\n")
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in cols})


def read_json(path, default=None):
    try:
        return json.load(open(path, encoding="utf-8"))
    except Exception:
        return {} if default is None else default


def write_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
        f.write("\n")


_ERA = {"令和": 2018, "平成": 1988}


def find_dates(text):
    """文の中の日付 [(元の文字, date)]。西暦（2026-12-08・2026/12/8・2026年12月8日）と令和・平成。"""
    out = []
    for m in re.finditer(r"(?<!\d)(20\d{2}|19\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", text):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            out.append((m.group(0), datetime.date(y, mo, d)))
        except ValueError:
            pass
    for m in re.finditer(r"(令和|平成)\s*(元|\d{1,2})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", text):
        y = _ERA[m.group(1)] + (1 if m.group(2) == "元" else int(m.group(2)))
        try:
            out.append((m.group(0), datetime.date(y, int(m.group(3)), int(m.group(4)))))
        except ValueError:
            pass
    return out


def work_of(case):
    """案件フォルダから作業フォルダ（省エネ設定 のあるところ）を上にたどって探す。"""
    p = os.path.abspath(case)
    for _ in range(8):
        if os.path.isdir(os.path.join(p, "省エネ設定")):
            return p
        q = os.path.dirname(p)
        if q == p:
            break
        p = q
    return ""


def cases_of(work):
    """作業フォルダの中の案件フォルダ（担当/<名前>/案件/<案件>）。"""
    out = []
    base = os.path.join(work, "担当")
    if not os.path.isdir(base):
        return out
    for n in sorted(os.listdir(base)):
        d = os.path.join(base, n, "案件")
        if os.path.isdir(d):
            out += [os.path.join(d, c) for c in sorted(os.listdir(d)) if os.path.isdir(os.path.join(d, c))]
    return out
