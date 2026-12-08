# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""外皮計算書の PDF を自動で作る（国土交通省・建築研究所「住宅・住戸の外皮性能の計算プログラム」）。

使い方:
  python -I gaihi_pdf.py --同意 <入力シート.xlsx> <出す PDF>
        1. 入力シートを外皮計算プログラム（https://envelope.app.lowenergy.mlit.go.jp/）に上げる（ブラウザで上げるのと同じ）。
        2. 結果の4画面（表紙・外皮平均熱貫流率・冷房期・暖房期）を受け取る。
        3. この PC の Edge か Chrome（画面を出さない）で、4画面をサイトの画面を印刷したのと同じ形の PDF にし、1つにまとめる。
  python -I gaihi_pdf.py --保存から <保存した結果.json> <出す PDF>
        ブラウザで開いた結果の4画面の HTML（と CSS）を JSON に保存してあるとき、それを PDF にする（サイトにはつながない）。
        JSON の形：{"/Eval": html, "/Eval/HeatTransRatio": html, "/Eval/SummerSolarHeating": html, "/Eval/WinterSolarHeating": html, "/css/…": css}

決まり:
  - プログラムには利用規約がある。**担当の方にプログラムのページを開いて利用規約を読んでもらい、同意すると言われたときだけ --同意 を付ける**
    （--同意 が無ければ止まる。同意を AI が代わりに決めない）。
  - 出す PDF が先にあれば止まる（上書きしない。前の版は old/<YYMMDD_HHMM>/ に移してから）。
  - 一時ファイルは %TEMP%/shoene/gaihi の下に作り、終わったら消す。結果の画面が出ないとき（入力シートの誤り）は、調べる用に残す。
  - 部品：pymupdf（拾い図と同じ部品）。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import http.cookiejar
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.parse
import urllib.request
import uuid

BASE = "https://envelope.app.lowenergy.mlit.go.jp"
ORDER = [("/Eval", "1_表紙"), ("/Eval/HeatTransRatio", "2_熱貫流率"),
         ("/Eval/SummerSolarHeating", "3_冷房期日射熱取得"), ("/Eval/WinterSolarHeating", "4_暖房期日射熱取得")]
BROWSERS = [r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe", r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Google\Chrome\Application\chrome.exe", r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"]
PRINT_CSS = ("<style>@page{size:A4 portrait;margin:10mm} html{zoom:0.74} "
             "html,body,.page,#header,#main,#footer{background:#fff !important;background-image:none !important} "
             "#header h1,#header h2,#title h1,#title h2{color:#000 !important;text-shadow:none !important} "
             "#confirm{display:none !important}</style>")


def browser():
    for p in BROWSERS:
        if os.path.exists(p):
            return p
    for n in ("msedge", "chrome", "google-chrome"):
        p = shutil.which(n)
        if p:
            return p
    raise SystemExit("止めた：Edge も Chrome も見つからない（PDF にできない）")


def page_html(html, base_url, css):
    """CSS を埋め込み、スクリプトを外し、A4・白地・題名を黒にする（サイトの画面を印刷したのと同じ形）。"""
    html = re.sub(r"<link[^>]*stylesheet[^>]*>", "", html)
    html = re.sub(r"<script.*?</script>", "", html, flags=re.S)
    head = (f'<base href="{base_url}">' if base_url else "") + css + PRINT_CSS
    html = html.replace("</head>", head + "</head>", 1)
    # サイトの HTML には文字コードの宣言が無いことがあり、ファイルで開くと化けるので入れる
    return re.sub(r"(<head[^>]*>)", r'\1<meta charset="utf-8">', html, count=1)


def to_pdf(exe, html, tmp, name):
    h = os.path.join(tmp, name + ".html")
    open(h, "w", encoding="utf-8-sig").write(html)
    pdf = os.path.join(tmp, name + ".pdf")
    subprocess.run([exe, "--headless", "--disable-gpu", "--no-pdf-header-footer", f"--user-data-dir={os.path.join(tmp, 'b')}",
                    f"--print-to-pdf={pdf}", "file:///" + h.replace(os.sep, "/")], check=True, timeout=120, capture_output=True)
    last = -1
    for _ in range(120):   # 起動役がすぐ戻り、PDF はあとから書かれるので、大きさが止まるまで待つ
        size = os.path.getsize(pdf) if os.path.exists(pdf) else -1
        if size > 0 and size == last:
            return pdf
        last = size
        time.sleep(1)
    raise SystemExit("止めた：PDF ができなかった：" + pdf)


def fetch(src, tmp):
    """入力シートを上げて、4画面の HTML と CSS を受け取る。"""
    cj = http.cookiejar.CookieJar()
    op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
    op.addheaders = [("User-Agent", "Mozilla/5.0 (shoene-tool)")]
    top = op.open(BASE + "/", timeout=30).read().decode("utf-8", "replace")
    ver = re.search(r"Version\s*([\d.]+)", top)
    print("プログラムの版:", ver.group(1) if ver else "不明（作業記録に版を書く）")
    m = re.search(r'name="__RequestVerificationToken" type="hidden" value="([^"]+)"', top)
    if not m:
        raise SystemExit("止めた：プログラムのページの形が変わった（手で上げて、--保存から を使う）")
    bd = uuid.uuid4().hex
    part = lambda k, v: f"--{bd}\r\nContent-Disposition: form-data; name=\"{k}\"\r\n\r\n{v}\r\n".encode()
    body = (f"--{bd}\r\nContent-Disposition: form-data; name=\"excel\"; filename=\"input.xlsx\"\r\n"
            "Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n").encode() \
        + open(src, "rb").read() + b"\r\n" + part("__RequestVerificationToken", m.group(1)) + part("bupload.x", 10) \
        + part("bupload.y", 10) + f"--{bd}--\r\n".encode()
    op.open(urllib.request.Request(BASE + "/Eval/EvaluateFromExcel", data=body,
                                   headers={"Content-Type": f"multipart/form-data; boundary={bd}"}), timeout=180).read()
    out, cache = {}, {}
    for i, (p, _) in enumerate(ORDER):
        html = op.open(BASE + p, timeout=60).read().decode("utf-8", "replace")
        if i == 0 and "外皮基準判定" not in html:
            open(os.path.join(tmp, "eval.html"), "w", encoding="utf-8").write(html)
            raise SystemExit("止めた：結果の画面が出ていない（入力シートの誤りかもしれない）。調べる用に残した：" + tmp)
        out[p] = html
        for href in re.findall(r'<link[^>]*rel="stylesheet"[^>]*href="([^"]+)"', html) + \
                re.findall(r'<link[^>]*href="([^"]+)"[^>]*rel="stylesheet"', html):
            u = urllib.parse.urljoin(BASE + p, href)
            if u not in cache:
                cache[u] = op.open(u, timeout=60).read().decode("utf-8", "replace")
                out["/css/" + str(len(cache))] = cache[u]
    return out


def build(res, out_pdf, tmp, online):
    import pymupdf
    exe = browser()
    css = "".join(f"<style>{v}</style>" for k, v in res.items() if k.startswith("/css/"))
    w = pymupdf.open()
    for p, label in ORDER:
        if p not in res:
            raise SystemExit(f"止めた：{p} の画面が無い（4画面とも要る）")
        with pymupdf.open(to_pdf(exe, page_html(res[p], (BASE + p) if online else "", css), tmp, label)) as d:
            w.insert_pdf(d)
        print(label, "OK")
    os.makedirs(os.path.dirname(os.path.abspath(out_pdf)), exist_ok=True)
    n = w.page_count
    w.save(out_pdf, garbage=3, deflate=True)
    w.close()
    return n


def main(argv=None):
    a = list(sys.argv[1:] if argv is None else argv)
    agree = "--同意" in a
    saved = "--保存から" in a
    rest = [x for x in a if x not in ("--同意", "--保存から")]
    if len(rest) != 2:
        print(__doc__)
        return 2
    src, out_pdf = (os.path.abspath(x) for x in rest)
    if not saved and not agree:
        print("止めた：外皮計算プログラムの利用規約への担当の方の同意が確かめられていない"
              "（担当の方にプログラムのページを開いて読んでもらい、同意のときだけ --同意 を付ける）")
        return 2
    if os.path.exists(out_pdf):
        print(f"止めた：出す PDF が先にある（上書きしない。前の版を old/<YYMMDD_HHMM>/ に移してから）：{out_pdf}")
        return 2
    if not os.path.exists(src):
        print(f"止めた：見つからない：{src}")
        return 2
    try:
        import pymupdf  # noqa: F401
    except ImportError:
        print("止めた：部品 pymupdf が無い（拾い図と同じ部品。初回設定の部品の入れ方を見る）")
        return 2
    tmp = os.path.join(os.environ.get("TEMP", tempfile.gettempdir()), "shoene", "gaihi", uuid.uuid4().hex[:8])
    os.makedirs(tmp, exist_ok=True)
    res = json.load(open(src, encoding="utf-8")) if saved else fetch(src, tmp)
    n = build(res, out_pdf, tmp, online=not saved)
    shutil.rmtree(tmp, ignore_errors=True)
    print(f"できた：{out_pdf}（{n} 頁）。プログラムの版と計算日を作業記録に書く（anken_daicho.py kijun）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
