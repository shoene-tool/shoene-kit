# -*- coding: utf-8 -*-
"""新しい PC で、拾い図の作業に要るものがそろっているかを確かめる。

使い方:  python -I check_env.py <作業フォルダの 省エネ設定/環境設定.md>
環境設定.md に書いた PDF-XChange Editor の場所も確かめる（書いてあれば）。DXF を開ける CAD は人が使うものなので、名前が書いてあるかだけ見る。
"""
import os
import re
import sys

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

cfg = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.getcwd(), "省エネ設定", "環境設定.md")
if os.path.exists(cfg):
    txt = open(cfg, encoding="utf-8").read()
    m = re.search(r"DXF を開ける CAD[^\n|]*\|\s*`([^`]+)`", txt)
    show(bool(m) and "ここに" not in m.group(1), "DXF を開ける CAD（人が確かめる用）：" + (m.group(1) if m else "環境設定.md に無い"))
    for key in ("Python", "PDF-XChange Editor"):
        m = re.search(re.escape(key) + r"[^\n|]*\|\s*`([^`]+)`", txt)
        if m and "ここに" not in m.group(1):
            show(os.path.exists(m.group(1)), f"{key}：{m.group(1)}")
        else:
            show(False, f"{key} の場所が 環境設定.md にまだ書かれていない")
else:
    print("（環境設定.md が見つからないので、アプリの場所は確かめていない）")

print("結果:", "そろっています" if ok_all else "NG の項目を直してください")
