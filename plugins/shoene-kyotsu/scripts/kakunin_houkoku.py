# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""出す前の確かめの報告（お客様が目で見る1枚）。点検の道具を順に走らせ、結果を1つの MD にまとめる。

使い方:
  python -I kakunin_houkoku.py <案件フォルダ>
        .data/確かめの報告.md に書き、全部が OK なら終わりの番号 0。AI はこの MD を担当に見せてから「できた」と言う

まとめる点検：
  作り直し（saisaku_check）・2人目の確かめ（anken_daicho kakunin-check）・基準の記録（kijun）・
  原本が書きかわっていないか（uwagaki genshiryou）・書類どうしのそろい（soroi_check）・
  書いたあとの点検（kakiage_check。01〜04 の最新のファイル）
"""
import io
import os
import sys
from contextlib import redirect_stdout

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, "..", "skills", "dasu-mae-tenken", "scripts"))
import hinshitsu_lib as L  # noqa: E402


def run(fn, args):
    buf = io.StringIO()
    try:
        with redirect_stdout(buf):
            rc = fn(args)
    except SystemExit as e:
        rc = e.code if isinstance(e.code, int) else 1
    except Exception as e:
        buf.write(f"NG 点検が動かなかった（{e}）\n")
        rc = 1
    return rc or 0, buf.getvalue().strip().splitlines()


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv:
        print(__doc__)
        return 2
    case = os.path.abspath(argv[0])
    import saisaku_check, anken_daicho, uwagaki, soroi_check, kakiage_check
    outs = []
    files = [f for st in ("01_書類", "03_外皮計算書", "03_モデル建物法計算書", "03_標準入力法計算書", "04_イチエネ計算書")
             for f in L.stage_files(case, st) if os.path.splitext(f)[1].lower() in L.READ_EXT]
    checks = [("作り直し", saisaku_check.main, [case]), ("2人目の確かめ", anken_daicho.main, ["kakunin-check", case]),
              ("基準の記録", anken_daicho.main, ["kijun", case, "--check"]), ("原本", uwagaki.main, ["genshiryou", case]),
              ("書類のそろい", soroi_check.main, [case])]
    if files:
        checks.append(("書いたあとの点検", kakiage_check.main, files))
    for name, fn, args in checks:
        rc, lines = run(fn, args)
        outs.append((name, rc, [x for x in lines if x.startswith(("NG", "注意"))]))
    ok = all(rc == 0 for _, rc, _ in outs)
    md = ["# ✅ 出す前の確かめの報告", f"🕒 最終更新：{L.now().strftime('%Y-%m-%d %H:%M')}", "",
          f"**{'全部 OK です。' if ok else 'NG があります。直してからお出しします。'}**", "",
          "| 点検 | 結果 | NG・注意 |", "|---|---|---|"]
    md += [f"| {n} | {'✅' if rc == 0 else '❌'} | {len(ls)} |" for n, rc, ls in outs]
    for n, rc, ls in outs:
        if ls:
            md += ["", f"## {n}", ""] + [f"- {x}" for x in ls[:30]]
    out = os.path.join(case, ".data", "確かめの報告.md")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    open(out, "w", encoding="utf-8", newline="\n").write("\n".join(md) + "\n")
    for n, rc, ls in outs:
        print(f"{'OK' if rc == 0 else 'NG'} {n}（{len(ls)}）")
    print(f"→ {out}")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
