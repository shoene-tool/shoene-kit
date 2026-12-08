# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""国の様式（国土交通省の公開ページ）と、審査機関の様式（台帳で確かめた公式ページ）を、決まりを守って落とす。

使い方:
  python -I yoshiki_get.py [--作業 <作業フォルダ>] [--様式 計画書_別記様式第一]
    → 省エネ設定/様式/国/<取得日>/ に、元のファイル・書き込み用のファイル・取得記録_<様式>.json を置く。
  python -I yoshiki_get.py --機関 <名前の一部か登録番号> --一覧
    → その機関の公式ページと、台帳にある様式を出す（落とさない）。
  python -I yoshiki_get.py --機関 <名前の一部か登録番号> [--様式 計画書]
    → 省エネ設定/様式/機関/<機関名>/<取得日>/ に置く。台帳は 事務所の台帳（省エネ設定/様式台帳.yaml）→ 配布元の台帳 の順に見る。

守り（設計案 4 章）:
  - https で、台帳の「許すドメイン」（国土交通省、またはその機関の公式サイト）からだけ。リダイレクトで別のドメインに行ったら止める。
  - 種類は .doc／.docx／.xls／.xlsx／.pdf だけ。大きさは 20MB まで。マクロ入り（.docm・.xlsm・中に VBA があるもの）は落とさない・保存しない。
  - 指紋（SHA-256）が台帳と違えば「版が変わったかも」と知らせる（書き込みの前に kaku_docx.py が見出しを照らす）。
  - .doc は Word でマクロを止めたまま開き（読むだけ）、.docx に写す。Word が無ければ止まる。
  - 中身は信用しない（リンクを開かない・マクロを動かさない）。
"""
import datetime
import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.parse
import urllib.request

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.normpath(os.path.join(HERE, "..", "..", "..", "scripts")))
import konkyo  # noqa: E402
import hidden_desk  # noqa: E402  見えないデスクトップで Office を動かす（「発行中…」の窓を出さない）

LEDGER = os.path.normpath(os.path.join(HERE, "..", "様式台帳.yaml"))
EXTS = (".doc", ".docx", ".xls", ".xlsx", ".pdf")
MAX = 20 * 1024 * 1024
UA = "shoene-kit-yoshiki-get/1.0"


def host_ok(url, domains):
    u = urllib.parse.urlparse(url)
    h = (u.hostname or "").lower()
    return u.scheme == "https" and any(h == d or h.endswith("." + d) for d in domains)


class Guard(urllib.request.HTTPRedirectHandler):
    def __init__(self, domains):
        self.domains = domains

    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if not host_ok(newurl, self.domains):
            raise RuntimeError(f"リダイレクトで許していない場所に行こうとしたので止めた：{newurl}")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def has_macro(data, ext):
    if ext in (".docx", ".xlsx"):
        import io
        import zipfile
        try:
            names = zipfile.ZipFile(io.BytesIO(data)).namelist()
        except zipfile.BadZipFile:
            return True  # 形が違うものは信用しない
        return any("vbaProject" in n for n in names)
    if ext in (".doc", ".xls"):
        if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
            return True
        return any(w.encode("utf-16-le") in data for w in ("Macros", "_VBA_PROJECT", "VBA"))
    if ext == ".pdf":
        return data[:5] != b"%PDF-"
    return True


def fetch(url, domains):
    if not host_ok(url, domains):
        raise RuntimeError(f"許していない場所：{url}")
    ext = os.path.splitext(urllib.parse.urlparse(url).path)[1].lower()
    if ext not in EXTS:
        raise RuntimeError(f"落とさない種類：{ext}")
    op = urllib.request.build_opener(Guard(domains))
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with op.open(req, timeout=60) as r:
        if not host_ok(r.geturl(), domains):
            raise RuntimeError(f"許していない場所に着いた：{r.geturl()}")
        n = int(r.headers.get("Content-Length") or 0)
        if n > MAX:
            raise RuntimeError(f"大きすぎる（{n} バイト）")
        data = r.read(MAX + 1)
    if len(data) > MAX:
        raise RuntimeError("大きすぎる（20MB を超えた）")
    if has_macro(data, ext):
        raise RuntimeError("マクロ入り、または形の分からないファイルなので保存しない")
    return data, ext


PS_CONVERT = (
    "& { param($s, $o) $w = New-Object -ComObject Word.Application; $w.Visible = $false; "
    "$w.AutomationSecurity = 3; try { $d = $w.Documents.Open($s, $false, $true); $d.SaveAs2($o, 16); $d.Close($false) } "
    "finally { $w.Quit() } }"
)


PS_CONVERT_XLS = (
    "& { param($s, $o) $x = New-Object -ComObject Excel.Application; $x.Visible = $false; $x.DisplayAlerts = $false; "
    "$x.AutomationSecurity = 3; try { $b = $x.Workbooks.Open($s, 0, $true); $b.SaveAs($o, 51); $b.Close($false) } "
    "finally { $x.Quit() } }"
)


def to_xlsx(src, dst):
    """古い .xls を Excel で .xlsx に写す（マクロは動かさない）。"""
    r = hidden_desk.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", PS_CONVERT_XLS, src, dst],
                       capture_output=True, timeout=180)
    if r.returncode != 0 or not os.path.exists(dst):
        err = r.stderr.decode("cp932", "replace")[-300:]
        raise RuntimeError("Excel で .xlsx に写せなかった（Excel が入っているか確かめる）：" + err)


def to_docx(src, dst):
    r = hidden_desk.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", PS_CONVERT, src, dst],
                       capture_output=True, timeout=180)
    if r.returncode != 0 or not os.path.exists(dst):
        err = r.stderr.decode("cp932", "replace")[-300:]
        raise RuntimeError("Word で .docx に写せなかった（Word が入っているか確かめる）：" + err)


def _norm(s):
    import unicodedata
    s = unicodedata.normalize("NFKC", str(s)).upper()
    return re.sub(r"\s|\(株\)|株式会社|一般財団法人|一般社団法人|公益財団法人", "", s)


def institutions(work):
    """事務所の台帳（省エネ設定/様式台帳.yaml）の機関を先に、配布元の台帳の機関をあとに並べる（同じ名前は事務所が勝つ）。"""
    out, seen = [], set()
    office = os.path.join(work, "省エネ設定", "様式台帳.yaml")
    for path, who in ((office, "事務所の台帳"), (LEDGER, "配布元の台帳")):
        if not os.path.exists(path):
            continue
        for e in (konkyo.load_yaml(path) or {}).get("審査機関") or []:
            if not isinstance(e, dict) or not e.get("名前") or _norm(e["名前"]) in seen:
                continue
            seen.add(_norm(e["名前"]))
            out.append(dict(e, 台帳=who))
    return out


def find_institution(work, q):
    """名前の一部か、登録番号（例「25」「国土交通大臣 25」）で機関を探す。1 つに決まらなければ候補を返す。"""
    qn = _norm(q)
    lst = institutions(work)
    num = re.fullmatch(r"(?:国土交通大臣)?(\d+)", qn)
    if num:
        hit = [e for e in lst if re.search(r"(\d+)$", _norm(e.get("登録", ""))) and
               re.search(r"(\d+)$", _norm(e.get("登録", ""))).group(1) == num.group(1) and "国土交通大臣" in str(e.get("登録", ""))]
    else:
        hit = [e for e in lst if qn and qn in _norm(e["名前"])]
        exact = [e for e in hit if _norm(e["名前"]) == qn]
        hit = exact or hit
    return hit


def save(work, item, data, ext, sub, want, page):
    day = datetime.date.today().isoformat()
    out = os.path.join(work, "省エネ設定", "様式", *sub, day)
    os.makedirs(out, exist_ok=True)
    orig = os.path.join(out, "元_" + os.path.basename(urllib.parse.unquote(urllib.parse.urlparse(item["URL"]).path)))
    with open(orig, "wb") as f:
        f.write(data)
    sha = hashlib.sha256(data).hexdigest()
    dst = os.path.join(out, item["書き込み用の名前"])
    want_ext = os.path.splitext(dst)[1].lower()
    if ext == want_ext:
        with open(dst, "wb") as f:
            f.write(data)
    elif ext == ".doc" and want_ext == ".docx":
        to_docx(orig, dst)
    elif ext == ".xls" and want_ext == ".xlsx":
        to_xlsx(orig, dst)
    else:
        sys.exit(f"{ext} を {want_ext} に写す方法がまだ無い（台帳の「書き込み用の名前」を確かめる）。")
    fp = item.get("指紋") or ""
    rec = {"様式": want, "URL": item["URL"], "公式ページ": page, "取得日": day, "指紋": sha,
           "大きさ": len(data), "台帳の指紋と同じ": (sha == fp) if fp else None, "書き込み用": os.path.basename(dst)}
    with open(os.path.join(out, f"取得記録_{want}.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(rec, f, ensure_ascii=False, indent=1)
    return dst, sha, fp


def main_institution(args, work):
    q = args[args.index("--機関") + 1]
    hit = find_institution(work, q)
    if not hit:
        sys.exit(f"台帳に無い機関：{q}\n→ 担当の方に機関の公式ページを確かめてもらい、作業フォルダの 省エネ設定/様式台帳.yaml に書く（SKILL.md 6）。")
    if len(hit) > 1:
        sys.exit("機関が 1 つに決まらない。どれかを名前か登録番号で指す：\n" + "\n".join(f"  - {e['名前']}（{e.get('登録', '')}）" for e in hit))
    e = hit[0]
    forms = e.get("様式") or {}
    page = e.get("公式ページ") or ""
    if "--一覧" in args or not forms:
        print(f"{e['名前']}（{e.get('登録', '')}・{e['台帳']}）")
        print(f"  公式ページ：{page or '（台帳に無い）'}")
        for k, v in forms.items():
            print(f"  - {k}：{v.get('URL')}" + ("" if v.get("指紋") else "（配布元はまだ中身を開いていない）"))
        if e.get("メモ"):
            print(f"  メモ：{e['メモ']}")
        if not forms:
            sys.exit("この機関の様式は、このプログラムでは落とさない（台帳に様式が無い）。計画書は国の様式で作るか、担当の方に公式ページから落としてもらう。")
        return
    want = args[args.index("--様式") + 1] if "--様式" in args else "計画書"
    item = forms.get(want)
    if not item:
        sys.exit(f"{e['名前']} の台帳に無い様式：{want}（{'・'.join(forms)}）")
    doms = e.get("許すドメイン") or []
    if not doms:
        sys.exit("台帳に「許すドメイン」が無いので落とさない。")
    try:
        data, ext = fetch(item["URL"], doms)
    except Exception as ex:
        sys.exit(f"落とせなかった：{ex}\n→ 公式ページ（{page}）を担当の方に開いてもらい、様式の場所が変わっていないか確かめる。")
    name = re.sub(r'[\\/:*?"<>|]', "_", e["名前"])
    dst, sha, fp = save(work, item, data, ext, ("機関", name), want, page)
    print(f"{e['名前']} の様式（{want}）を落とした：{dst}")
    if not fp:
        print("【配布元が中身を開いていない様式】書き込む前に見出しを照らし、合わない欄は確認事項にする。")
    elif sha != fp:
        print("【版が変わったかも】配布元が確かめた版と指紋が違う。書き込みのときに見出しを照らし、合わない欄は確認事項にする。配布元にも知らせる。")


def main():
    args = sys.argv[1:]
    if "-h" in args or "--help" in args:
        sys.exit(__doc__)
    work = os.path.abspath(args[args.index("--作業") + 1]) if "--作業" in args else konkyo.work_dir()
    if "--機関" in args:
        return main_institution(args, work)
    want = args[args.index("--様式") + 1] if "--様式" in args else "計画書_別記様式第一"
    led = konkyo.load_yaml(LEDGER)["国"]
    item = led["様式"].get(want)
    if not item:
        sys.exit(f"台帳に無い様式：{want}（{'・'.join(led['様式'])}）")
    day = datetime.date.today().isoformat()
    out = os.path.join(work, "省エネ設定", "様式", "国", day)
    try:
        data, ext = fetch(item["URL"], led["許すドメイン"])
    except Exception as e:
        sys.exit(f"落とせなかった：{e}\n→ ネットにつながらないときは、前に落とした様式（省エネ設定/様式/国/ の一番新しい日）で作り、「最新か確かめられなかった」と伝える。")
    os.makedirs(out, exist_ok=True)
    orig = os.path.join(out, os.path.basename(urllib.parse.urlparse(item["URL"]).path))
    with open(orig, "wb") as f:
        f.write(data)
    sha = hashlib.sha256(data).hexdigest()
    dst = os.path.join(out, item["書き込み用の名前"])
    want_ext = os.path.splitext(dst)[1].lower()
    if ext == want_ext:
        with open(dst, "wb") as f:
            f.write(data)
    elif ext == ".doc" and want_ext == ".docx":
        to_docx(orig, dst)
    elif ext == ".xls" and want_ext == ".xlsx":
        to_xlsx(orig, dst)
    else:
        sys.exit(f"{ext} を {want_ext} に写す方法がまだ無い（台帳の「書き込み用の名前」を確かめる）。")
    same = sha == item.get("指紋")
    rec = {"様式": want, "URL": item["URL"], "公式ページ": led["公式ページ"], "取得日": day, "指紋": sha,
           "大きさ": len(data), "台帳の指紋と同じ": same, "書き込み用": os.path.basename(dst)}
    with open(os.path.join(out, f"取得記録_{want}.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(rec, f, ensure_ascii=False, indent=1)
    print(f"国の様式（{want}）を落とした：{dst}")
    if not same:
        print("【版が変わったかも】配布元が確かめた版と指紋が違う。書き込みのときに見出しを照らし、合わない欄は確認事項にする。配布元にも知らせる。")


if __name__ == "__main__":
    main()
