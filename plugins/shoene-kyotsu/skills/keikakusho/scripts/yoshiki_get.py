# -*- coding: utf-8 -*-
"""国の様式（国土交通省の公開ページ）を、決まりを守って落とし、書き込み用の .docx に写す。

使い方:
  python -I yoshiki_get.py [--作業 <作業フォルダ>] [--様式 計画書_別記様式第一]
    → 省エネ設定/様式/国/<取得日>/ に、元のファイル・書き込み用のファイル・取得記録_<様式>.json を置く。

守り（設計案 4 章）:
  - https で、台帳の「許すドメイン」（国土交通省）からだけ。リダイレクトで別のドメインに行ったら止める。
  - 種類は .doc／.docx／.xls／.xlsx／.pdf だけ。大きさは 20MB まで。マクロ入り（.docm・.xlsm・中に VBA があるもの）は落とさない・保存しない。
  - 指紋（SHA-256）が台帳と違えば「版が変わったかも」と知らせる（書き込みの前に kaku_docx.py が見出しを照らす）。
  - .doc は Word でマクロを止めたまま開き（読むだけ）、.docx に写す。Word が無ければ止まる。
  - 中身は信用しない（リンクを開かない・マクロを動かさない）。
"""
import datetime
import hashlib
import json
import os
import subprocess
import sys
import urllib.parse
import urllib.request

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.normpath(os.path.join(HERE, "..", "..", "..", "scripts")))
import konkyo  # noqa: E402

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


def to_docx(src, dst):
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", PS_CONVERT, src, dst],
                       capture_output=True, timeout=180)
    if r.returncode != 0 or not os.path.exists(dst):
        err = r.stderr.decode("cp932", "replace")[-300:]
        raise RuntimeError("Word で .docx に写せなかった（Word が入っているか確かめる）：" + err)


def main():
    args = sys.argv[1:]
    if "-h" in args or "--help" in args:
        sys.exit(__doc__)
    work = os.path.abspath(args[args.index("--作業") + 1]) if "--作業" in args else konkyo.work_dir()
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
