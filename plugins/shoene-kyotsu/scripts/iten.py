# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""前の形（担当/<名前>/案件/<案件>・担当/<名前>/.data）を、1.7.16 の形（案件は作業フォルダの直下・役割の記録は .system/役割/<名前>）へ移す。

使い方:
  python -I iten.py <作業フォルダ> --一覧     … 移すものの一覧（何も動かさない）
  python -I iten.py <作業フォルダ> --移す     … 一覧のとおり移す（消さない。同じ名前は _2・_3）
  python -I iten.py <作業フォルダ> --やめる   … 移さないと記録する（起動時に聞かない。あとで --移す はできる）
  python -I iten.py <作業フォルダ> --status   … 「まだ」「やめる」「無い」
移す前に、お客様に一覧を見せて「移す／やめる」をボタンで聞く（Dropbox の共有・ショートカットが切れることがあると、先に 1 行で伝える）。
"""
import datetime
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import basho  # noqa: E402

REC = os.path.join("省エネ設定", "前の形の移し.json")


def plan(work):
    """[(種類, 元, 先)]。種類は「案件」「記録」。"""
    out, taken = [], set()
    for name, case in basho.old_cases(work):
        base = os.path.basename(case)
        n, i = base, 1
        while os.path.exists(os.path.join(work, n)) or n in taken:
            i += 1
            n = f"{base}_{name}" if i == 2 else f"{base}_{name}_{i - 1}"
        taken.add(n)
        out.append(("案件", case, os.path.join(work, n)))
    old = os.path.join(work, basho.OLD)
    for name in (sorted(os.listdir(old)) if os.path.isdir(old) else []):
        d = os.path.join(old, name, ".data")
        if os.path.isdir(d):
            out.append(("記録", d, os.path.join(work, basho.ROLES, name)))
    import case_folder as cf
    for c in basho.cases(work):  # 案件の中の前の形の段フォルダ（【AI出力】/00_拾い図・【格納】… など）
        try:
            for a, b in cf.plan_moves(c)[0]:
                out.append(("段", a, b))
        except OSError:
            pass
    return out


def set_owner(case, name):
    """人間⇔AI申し送り.md の担当の欄が空なら、前の担当者のフォルダの名前を書く。"""
    p = os.path.join(case, basho.NOTE)
    if not os.path.exists(p):
        return
    s = open(p, encoding="utf-8", newline="").read()
    s2 = re.sub(r"(?m)^\|\s*担当\s*\|\s*\|", f"| 担当 | {name} |", s, count=1)
    if s2 != s:
        open(p, "w", encoding="utf-8", newline="").write(s2)


def merge(src, dst):
    """記録のフォルダを移す。先にあれば、無いファイルだけ移し、同じ名前のものは元に残す。残した数を返す。"""
    if not os.path.exists(dst):
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        os.replace(src, dst)
        return 0
    left = 0
    for f in os.listdir(src):
        a, b = os.path.join(src, f), os.path.join(dst, f)
        if os.path.exists(b):
            left += 1
        else:
            os.replace(a, b)
    if not left:
        os.rmdir(src)
    return left


def prune(d, stop):
    """空になったフォルダを上へ向かって片付ける（stop は残す）。中身があれば残す。"""
    d = os.path.abspath(d)
    while d != os.path.abspath(stop) and os.path.isdir(d) and not os.listdir(d):
        os.rmdir(d)
        d = os.path.dirname(d)


BUSY = "開いているファイル（Excel・PDF など）を閉じ、Dropbox・Google ドライブの同期が終わってから、もう一度「前の案件を移して」と頼んでください"


def do(work):
    """移す。1件ずつ行い、移せなかったもの（開いているファイル・同期の途中など）は名前つきで知らせて、ほかは続ける。
    1件でも残ったら「移した」と記録しない（次の起動でまた聞く）。"""
    msgs, failed = [], []
    for kind, a, b in plan(work):
        if kind == "段":
            continue  # 案件を移したあとにまとめて
        try:
            if kind == "案件":
                name = basho.owner(a)
                os.replace(a, b)
                set_owner(b, name)
                msgs.append(f"案件：{os.path.relpath(a, work)} → {os.path.basename(b)}（担当 {name}）")
                prune(os.path.dirname(a), os.path.join(work, basho.OLD))
            else:
                left = merge(a, b)
                msgs.append(f"記録：{os.path.relpath(a, work)} → {os.path.relpath(b, work)}"
                            + (f"（同じ名前の {left} 件は元の {os.path.relpath(a, work)} に残した。中を見てお客様が決める）" if left else ""))
                prune(os.path.dirname(a), work)
        except OSError:
            failed.append(os.path.relpath(a, work))
    import case_folder as cf
    import contextlib
    import io
    for c in basho.cases(work):
        if cf.plan_moves(c)[0]:
            try:
                with contextlib.redirect_stdout(io.StringIO()):
                    cf.cmd_move(c, True)
                msgs.append(f"段のフォルダ：{os.path.basename(c)} の前の形のフォルダを今の形に移した")
            except OSError:
                failed.append(os.path.relpath(c, work) + " の段のフォルダ")
    hide([os.path.join(work, basho.SYSTEM)])
    old = os.path.join(work, basho.OLD)
    if os.path.isdir(old) and not failed:  # 移せなかったものがあれば片付けない（次にもう一度移す）
        for d, _ds, _fs in os.walk(old, topdown=False):  # 空のフォルダだけ下から片付ける
            try:
                if not os.listdir(d):
                    os.rmdir(d)
            except OSError:
                pass
    if os.path.isdir(old):
        msgs.append(f"「{basho.OLD}」フォルダには、ツールが作ったもの以外が残っているので、消さずに残した（中を見てお客様が決める）")
    if failed:
        msgs.append("移せなかったもの（ほかは移した）：" + "・".join(failed) + "。" + BUSY + "。")
    else:
        record(work, "移した")
    return msgs


def hide(paths):
    if os.name != "nt":
        return
    import subprocess
    for p in paths:
        if os.path.isdir(p):
            subprocess.run(["attrib", "+h", p], capture_output=True, timeout=10, creationflags=0x08000000)


def record(work, state):
    p = os.path.join(work, REC)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    json.dump({"状態": state, "日": datetime.date.today().isoformat()}, open(p, "w", encoding="utf-8"), ensure_ascii=False)


def status(work):
    if not plan(work):
        return "無い"
    try:
        if json.load(open(os.path.join(work, REC), encoding="utf-8")).get("状態") == "やめる":
            return "やめる"
    except (OSError, ValueError):
        pass
    return "まだ"


def command_line(work, opt):
    return f'python -I "{os.path.abspath(__file__)}" "{work}" {opt}'


def main(argv):
    if len(argv) != 2 or argv[1] not in ("--一覧", "--移す", "--やめる", "--status"):
        sys.exit(__doc__)
    work = os.path.abspath(argv[0])
    if not os.path.isdir(os.path.join(work, "省エネ設定")):
        sys.exit("NG 作業フォルダ（初回設定をしたフォルダ）を渡す")
    if argv[1] == "--status":
        print(status(work))
        return 0
    if argv[1] == "--やめる":
        record(work, "やめる")
        print("移さないと記録した（起動時に聞かない。あとで「前の案件を直下に移して」と頼めば移せる）")
        return 0
    p = plan(work)
    if not p:
        print("移すものは無い（もう新しい形）")
        return 0
    if argv[1] == "--一覧":
        for kind, a, b in p:
            print(f"{kind}：{os.path.relpath(a, work)} → {os.path.relpath(b, work)}")
        return 0
    for m in do(work):
        print(m)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
