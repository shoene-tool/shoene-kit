# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""Word（.docx・.doc・.rtf）を、画面を出さずに PDF にする（計画書・委任状・確認事項などを PDF で出すとき）。

使い方:
  python -I word_pdf.py <Word のファイル か フォルダ> [--出力 <PDF か フォルダ>] [--上書き]
        フォルダを渡すと、その中の Word を全部 PDF にする（下のフォルダは見ない。~$ で始まる一時ファイルは飛ばす）。
        --出力 が無いときは、元と同じフォルダに同じ名前の .pdf を作る。
        同じ名前の PDF が先にあるときは止まる（--上書き のときだけ、前の PDF を old/<YYMMDD_HHMM>/ に移してから作る）。

- 元の Word は読むだけで開き、保存せずに閉じる（元は書きかえない）。
- Word（Microsoft Word）を画面を出さずに動かす。Word が無い PC では LibreOffice（soffice）があればそれを使う。どちらも無ければ止まる。
- できた PDF の頁数を、Word の頁数と照らす（pymupdf か pypdf があるとき）。合わなければ NG（レイアウトの崩れのおそれ）。
- 終わりのコード：0＝全部できた、1＝できなかった・頁数が合わないものがある、2＝使い方の誤り・先に PDF がある。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())
import datetime
import glob
import os
import shutil
import subprocess
import sys
import tempfile
sys.path.insert(0, os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", "scripts")))
import hidden_desk  # noqa: E402  見えないデスクトップで Office を動かす（「発行中…」の窓を出さない）

sys.dont_write_bytecode = True

EXTS = (".docx", ".doc", ".rtf", ".docm")

PS = r"""
$ErrorActionPreference = 'Stop'
$src = $env:SHOENE_WORD_SRC
$dst = $env:SHOENE_WORD_DST
$w = $null
$d = $null
try {
  $w = New-Object -ComObject Word.Application
  $w.Visible = $false
  $w.DisplayAlerts = 0
  # 読むだけで開く（変換しない・最近使ったファイルに足さない）
  $d = $w.Documents.Open($src, $false, $true, $false)
  $pages = $d.ComputeStatistics(2)
  # 17 = PDF。0 = 印刷向きの画質。範囲は全部
  $d.ExportAsFixedFormat($dst, 17, $false, 0)
  Write-Output ("PAGES=" + $pages)
} finally {
  if ($d -ne $null) { $d.Close(0) | Out-Null }
  if ($w -ne $null) { $w.Quit() | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null }
}
"""


def pdf_pages(p):
    try:
        import pymupdf
        with pymupdf.open(p) as d:
            return d.page_count
    except Exception:
        pass
    try:
        import pypdf
        return len(pypdf.PdfReader(p).pages)
    except Exception:
        return None


def by_word(src, dst):
    """戻り：(できたか, Word の頁数 か None, 文)"""
    if os.name != "nt":
        return False, None, "Word は Windows だけ"
    env = dict(os.environ, SHOENE_WORD_SRC=os.path.abspath(src), SHOENE_WORD_DST=os.path.abspath(dst))
    try:
        r = hidden_desk.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", PS],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", env=env, timeout=300)
    except Exception as e:
        return False, None, f"Word を動かせない：{e}"
    pages = None
    for ln in (r.stdout or "").splitlines():
        if ln.startswith("PAGES="):
            try:
                pages = int(ln[6:])
            except ValueError:
                pass
    if r.returncode != 0 or not os.path.exists(dst):
        msg = (r.stderr or r.stdout or "").strip().splitlines()
        return False, None, "Word で PDF にできない：" + (msg[-1][:200] if msg else "わけが分からない")
    return True, pages, "Word"


def soffice():
    for name in ("soffice", "soffice.exe"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return ""


def by_libre(src, dst):
    exe = soffice()
    if not exe:
        return False, None, "Word も LibreOffice も無い"
    with tempfile.TemporaryDirectory() as t:
        try:
            subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", t, os.path.abspath(src)],
                           capture_output=True, timeout=300)
        except Exception as e:
            return False, None, f"LibreOffice を動かせない：{e}"
        out = os.path.join(t, os.path.splitext(os.path.basename(src))[0] + ".pdf")
        if not os.path.exists(out):
            return False, None, "LibreOffice で PDF にできない"
        shutil.move(out, dst)
    return True, None, "LibreOffice（Word と頁の割りが少し違うことがある。目で確かめる）"


def move_old(p):
    d = os.path.join(os.path.dirname(p), "old", datetime.datetime.now().strftime("%y%m%d_%H%M"))
    os.makedirs(d, exist_ok=True)
    shutil.move(p, os.path.join(d, os.path.basename(p)))
    return d


def targets(src):
    if os.path.isdir(src):
        return sorted(p for p in glob.glob(os.path.join(src, "*"))
                      if p.lower().endswith(EXTS) and not os.path.basename(p).startswith("~$"))
    return [src]


def main(argv=None):
    a = list(sys.argv[1:] if argv is None else argv)
    if not a or a[0].startswith("--"):
        print(__doc__)
        return 2
    src = os.path.abspath(a[0])
    out = ""
    if "--出力" in a and a.index("--出力") + 1 < len(a):
        out = os.path.abspath(a[a.index("--出力") + 1])
    over = "--上書き" in a
    if not os.path.exists(src):
        print(f"NG 見つからない：{src}")
        return 2
    files = targets(src)
    if not files:
        print(f"NG Word のファイルが無い：{src}")
        return 2
    bad = [f for f in files if not f.lower().endswith(EXTS)]
    if bad:
        print("NG Word のファイルではない：" + "、".join(os.path.basename(f) for f in bad))
        return 2
    plan = []
    for f in files:
        base = os.path.splitext(os.path.basename(f))[0] + ".pdf"
        if out and (os.path.isdir(out) or len(files) > 1 or not out.lower().endswith(".pdf")):
            os.makedirs(out, exist_ok=True)
            dst = os.path.join(out, base)
        else:
            dst = out or os.path.join(os.path.dirname(f), base)
        plan.append((f, dst))
    exists = [d for _, d in plan if os.path.exists(d)]
    if exists and not over:
        print("NG 同じ名前の PDF が先にある（前の版を消さないため止めた。作り直すなら --上書き。前の PDF は old/ に移す）：")
        for d in exists:
            print("  - " + d)
        return 2
    rc = 0
    for f, dst in plan:
        if os.path.exists(dst):
            print(f"前の PDF を移した → {move_old(dst)}")
        ok, pages, how = by_word(f, dst)
        if not ok:
            why = how
            ok, pages, how = by_libre(f, dst)
            if not ok:
                print(f"NG {os.path.basename(f)}：{why}／{how}")
                rc = 1
                continue
        n = pdf_pages(dst)
        if pages and n is not None and n != pages:
            print(f"NG {os.path.basename(f)} → {dst}：頁数が合わない（Word {pages}・PDF {n}）。レイアウトが崩れていないか目で確かめる")
            rc = 1
            continue
        tail = f"{n} 頁" if n is not None else "頁数は確かめられない（pymupdf・pypdf が無い）"
        print(f"OK {os.path.basename(f)} → {dst}（{tail}・{how}）")
    return rc


if __name__ == "__main__":
    sys.exit(main())
