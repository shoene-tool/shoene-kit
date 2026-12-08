# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""新しい PC で、拾い図の作業に要るものがそろっているかを確かめる。

使い方:  python -I check_env.py <作業フォルダの 省エネ設定/環境設定.md>
        python -I check_env.py --cad   このパソコンに入っている CAD を Windows の登録から探して見せる（初回設定で候補に出す）
環境設定.md に書いた PDF-XChange Editor の場所も確かめる（書いてあれば）。DXF を開ける CAD は人が使うものなので、名前が書いてあるかだけ見る。
"""
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import os
import re
import sys

CAD_NAMES = re.compile(r"Jw_?cad|DRA-?CAD|AutoCAD|DWG TrueView|IJCAD|BricsCAD|\bARES\b|DraftSight|GstarCAD|ZWCAD|LibreCAD|QCAD|"
                       r"Vectorworks|ARCHICAD|Archicad|Rebro|CADWe'?ll|Tfas|DWG ?Viewer|DXF ?Viewer|eDrawings|FreeCAD|AR-?CAD", re.IGNORECASE)


def find_cads():
    """Windows の「入っているアプリの一覧」（アンインストールの登録）から、DXF を開けそうな CAD を探す。[(名前, 場所)]"""
    if os.name != "nt":
        return []
    import winreg
    out, seen = [], set()
    keys = [(winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Uninstall"),
            (winreg.HKEY_LOCAL_MACHINE, "SOFTWARE\\WOW6432Node\\Microsoft\\Windows\\CurrentVersion\\Uninstall"),
            (winreg.HKEY_CURRENT_USER, "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Uninstall")]
    for root, path in keys:
        try:
            base = winreg.OpenKey(root, path)
        except OSError:
            continue
        with base:
            for i in range(winreg.QueryInfoKey(base)[0]):
                try:
                    with winreg.OpenKey(base, winreg.EnumKey(base, i)) as k:
                        name = str(winreg.QueryValueEx(k, "DisplayName")[0]).strip()
                        try:
                            loc = str(winreg.QueryValueEx(k, "InstallLocation")[0]).strip()
                        except OSError:
                            loc = ""
                except OSError:
                    continue
                if name and CAD_NAMES.search(name) and name not in seen:
                    seen.add(name)
                    out.append((name, loc))
    return sorted(out)


if "--cad" in sys.argv:
    cads = find_cads()
    if cads:
        print("このパソコンに入っている CAD（DXF を開けそうなもの）：")
        for n, loc in cads:
            print(f"  - {n}" + (f"（{loc}）" if loc else ""))
        print("利用者に、ふだん DXF を開くのに使うものを選択肢で選んでもらい、環境設定.md の「DXF を開ける CAD」の欄にその名前を書く。")
    else:
        print("入っている CAD が見つからない。利用者に、ふだん使っている CAD があるか聞く（無ければ references/必要な道具と入れ方.md の 7〜9 で入れ方を案内する）。")
    sys.exit(0)

ok_all = True


def show(ok, msg):
    global ok_all
    ok_all &= ok
    print(("OK  " if ok else "NG  ") + msg)


show(sys.version_info >= (3, 9), f"Python {sys.version.split()[0]}（3.9 以上）")
try:
    import pymupdf
    show(True, f"PyMuPDF {pymupdf.VersionBind}")
except Exception:
    show(False, "PyMuPDF が入っていない →  python -m pip install pymupdf")

for mod, pipname in (("yaml", "pyyaml"), ("openpyxl", "openpyxl"), ("docx", "python-docx")):
    try:
        __import__(mod)
        show(True, f"{pipname}（ツールの書き込みに使う）")
    except Exception:
        show(False, f"{pipname} が入っていない →  python -m pip install {pipname}")

if os.name == "nt":
    import subprocess
    r = subprocess.run(["powershell", "-NoProfile", "-Command",
                        "$x=New-Object -ComObject Excel.Application; $x.Version; $x.Quit()"], capture_output=True)
    show(r.returncode == 0 and r.stdout.strip() != b"", "Excel（非住宅の公式入力シートへの書き込みに使う）")

import shutil
show(shutil.which("git") is not None, "Git（プラグインの取得・更新の確認に使う）")
fontdir = os.environ.get("HIROI_FONT_DIR", r"C:\Windows\Fonts")
for f in ("YuGothM.ttc", "YuGothB.ttc"):
    show(os.path.exists(os.path.join(fontdir, f)), f"游ゴシック {f}（{fontdir}）")

def pdfx_registry():
    """好きな場所に入れた PDF-XChange Editor の場所を、Windows の登録（App Paths）から探す（無ければ ""）。"""
    if os.name != "nt":
        return ""
    import winreg
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for name in ("PDFXEdit.exe", "PDFXEdit10.exe", "PDFXEdit9.exe"):
            try:
                with winreg.OpenKey(root, "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\" + name) as k:
                    p = str(winreg.QueryValue(k, None) or "").strip().strip('"')
                if p and os.path.exists(p):
                    return p
            except OSError:
                pass
    return ""


def pdfx_store():
    """Microsoft Store 版の PDF-XChange Editor が入っていれば、そのパッケージの名前（無ければ ""）。
    Store 版は WindowsApps の中に入り、場所を開けないので、Windows の「入っているアプリの一覧」で確かめる。Lite は数えない。"""
    if os.name != "nt":
        return ""
    ps = ("Get-AppxPackage | Where-Object { ($_.Name + ' ' + $_.Publisher) -match 'PDF-?XChange|Tracker ?Software' "
          "-and $_.Name -notmatch 'Lite' } | Select-Object -First 1 -ExpandProperty Name")
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                           capture_output=True, timeout=30)
        return r.stdout.decode("cp932", "replace").strip()
    except (OSError, subprocess.SubprocessError):
        return ""


cfg = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.getcwd(), "省エネ設定", "環境設定.md")
if os.path.exists(cfg):
    txt = open(cfg, encoding="utf-8").read()
    m = re.search(r"DXF を開ける CAD[^\n|]*\|\s*`([^`]+)`", txt)
    cad_ok = bool(m) and "ここに" not in m.group(1) and m.group(1).strip() not in ("無し", "なし", "")
    if not cad_ok:
        found = find_cads()
        hint = ("。このパソコンで見つかった CAD：" + "・".join(n for n, _ in found) + "（ふだん使うものを環境設定.md に書く）") if found else ""
        show(False, "DXF を開ける CAD（人が確かめる用）：" + (m.group(1) if m else "環境設定.md に無い") + hint)
    else:
        show(True, "DXF を開ける CAD（人が確かめる用）：" + m.group(1))
    for key in ("Python", "PDF-XChange Editor"):
        m = re.search(re.escape(key) + r"[^\n|]*\|\s*`([^`]+)`", txt)
        if m and key == "PDF-XChange Editor" and "ストア" in m.group(1):
            name = pdfx_store()
            show(bool(name), f"{key}：Microsoft Store 版" + (f"（{name}）" if name else "が見つからない"))
        elif m and "ここに" not in m.group(1) and (os.path.exists(m.group(1)) or shutil.which(m.group(1))):
            show(True, f"{key}：{m.group(1)}")
        else:
            reg = pdfx_registry() if key == "PDF-XChange Editor" else (shutil.which("python") or "")
            if reg:
                show(True, f"{key}：{reg}（環境設定.md の場所を、この場所に書き直す）")
            else:
                show(False, f"{key}：" + (f"{m.group(1)} が見つからない" if m and "ここに" not in m.group(1) else "場所が 環境設定.md にまだ書かれていない"))
else:
    print("（環境設定.md が見つからないので、アプリの場所は確かめていない）")

print("結果:", "そろっています" if ok_all else "NG の項目を直してください")
