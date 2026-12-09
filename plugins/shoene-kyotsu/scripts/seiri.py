# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""更新のあとの片付け（起動のたびに、聞かずに行う。消すものは無い）。

案件フォルダごとに：
  1. 申し送り.md を今の版の形にする：無い欄（案件のことの表の行）・無い見出し（連絡の記録など）を足す。書いてある中身は変えない。
  2. 足りない段のフォルダ（【AI出力】01〜06。用途・評価方法から）を作る。
  3. 前の名前「共有_<案件名>」のショートカットを、行き先のフォルダの名前に付け替える
     （環境設定でショートカットの名前を決めていない・前の既定のままのときだけ。同じ名前で行き先が違うものがあれば _2）。

使い方:
  python -I seiri.py <作業フォルダ>
"""
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import basho  # noqa: E402
import case_folder as cf  # noqa: E402

KEY_CELL = re.compile(r"^\|\s*([^|]+?)\s*\|")


def template_rows():
    """ひな形の「案件のこと」の表の行（項目, 既定の中身）"""
    t = cf.NOTE_TEMPLATE
    i = t.index("## 案件のこと")
    rows = []
    for ln in t[i:].split("\n")[1:]:
        if ln.startswith("## "):
            break
        m = KEY_CELL.match(ln)
        if m and m.group(1) not in ("項目", "---"):
            rows.append(m.group(1))
    return rows


def template_sections():
    """ひな形の見出しと、その中身（見出しが無いときに足す）"""
    t = cf.NOTE_TEMPLATE
    out = []
    parts = re.split(r"(?m)^(## .+)$", t)
    for k in range(1, len(parts), 2):
        out.append((parts[k].strip(), parts[k + 1]))
    return out


DEFAULTS = {"元の資料（受信した図面など）の場所": lambda c: cf.source_of(c) or "（まだ）",
            "納品用フォルダ（できたものを出す場所）": lambda c: cf.deliver_of(c) or "（まだ）"}


def upgrade_note(case):
    """申し送り.md を今の版の形に。直したことのリスト"""
    p = os.path.join(case, cf.NOTE)
    if not os.path.exists(p):
        return []
    s = open(p, encoding="utf-8").read()
    orig, done = s, []
    # 見出し
    have = set(re.findall(r"(?m)^(## .+?)\s*$", s))
    for h, body in template_sections():
        if h in have or any(h.split()[-1] == x.split()[-1] for x in have):
            continue
        if h == "## 👀 今の状況":
            continue  # 今の状況は AI が書き直すときに作る（ここでは足さない）
        body = re.sub(r"\{[^}]+\}", "", body).replace("- 案件フォルダを作った", "").rstrip() + "\n"
        s = s.rstrip("\n") + "\n\n" + h + body
        done.append("見出し「" + h[3:] + "」を足した")
    # 案件のことの表の行
    i = s.find("## 案件のこと")
    if i >= 0:
        j = s.find("\n## ", i + 3)
        j = len(s) if j < 0 else j
        sec = s[i:j]
        keys = [m.group(1) for m in (KEY_CELL.match(ln) for ln in sec.split("\n")) if m]
        add = [k for k in template_rows() if k not in keys]
        if add:
            lines = sec.rstrip("\n").split("\n")
            last = max(n for n, ln in enumerate(lines) if ln.startswith("|"))
            new = [f"| {k} | {DEFAULTS[k](case) if k in DEFAULTS else ''} |" for k in add]
            lines[last + 1:last + 1] = new
            s = s[:i] + "\n".join(lines) + "\n\n" + s[j:].lstrip("\n")
            done.append("欄「" + "・".join(add) + "」を足した")
    if s != orig:
        open(p, "w", encoding="utf-8", newline="\n").write(s)
        try:
            cf.cmd_view(case)
        except Exception:
            pass
    return done


def kind_from_note(case):
    try:
        s = open(os.path.join(case, cf.NOTE), encoding="utf-8").read()
    except OSError:
        return None
    m = re.search(r"(?m)^\|\s*用途・評価方法\s*\|([^|]*)\|", s)
    v = (m.group(1) if m else "").strip()
    if not v:
        return None
    kind = "複合" if "複合" in v else "非住宅" if "非住宅" in v else "住宅" if "住宅" in v else None
    nonres = "両方" if ("モデル" in v and "標準" in v) else "標準" if "標準" in v else "モデル"
    return (kind, nonres) if kind else None


def fix_stages(case):
    k = kind_from_note(case)
    if not k:
        return []
    made = []
    for st in cf.stages_for(*k):
        d = os.path.join(case, cf.AI + st)
        if not os.path.isdir(d):
            os.makedirs(d)
            made.append(cf.AI + st)
    return ["段のフォルダ「" + "・".join(made) + "」を作った"] if made else []


def lnk_target(lnk):
    ps = ("[Console]::OutputEncoding=[Text.Encoding]::UTF8;$sh=New-Object -ComObject WScript.Shell;"
          "Write-Output $sh.CreateShortcut($env:CF_LNK).TargetPath")
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", ps],
                       env=dict(os.environ, CF_LNK=lnk), capture_output=True, text=True, encoding="utf-8", errors="replace",
                       timeout=60, creationflags=0x08000000 if os.name == "nt" else 0)
    return (r.stdout or "").strip()


def rename_old_link(case, work, target_of=lnk_target):
    """前の既定の名前「共有_<案件名>.lnk」を、行き先のフォルダの名前に付け替える。"""
    fmt = cf.read_setting(work, cf.SETTING_NAME) if work else None
    if fmt and fmt not in (cf.OLD_DEFAULT, cf.DEFAULT_NAME):
        return []  # お客様が名前の形を決めているときは触らない
    name = konkyo_name(case)
    old = os.path.join(case, cf.SAFE.sub("_", "共有_" + name) + ".lnk")
    if not os.path.exists(old):
        return []
    t = target_of(old)
    if not t:
        return []
    new = cf.link_label(cf.DEFAULT_NAME, case, t)
    if new == os.path.basename(old)[:-4]:
        return []
    dst, i = os.path.join(case, new + ".lnk"), 1
    while os.path.exists(dst):
        if os.path.normcase(target_of(dst).rstrip("\\/")) == os.path.normcase(t.rstrip("\\/")):
            os.remove(old)  # 同じ行き先のショートカットが新しい名前でもうある
            return [f"ショートカット「{os.path.basename(old)}」は「{os.path.basename(dst)}」と同じ行き先なので片付けた"]
        i += 1
        dst = os.path.join(case, f"{new}_{i}.lnk")
    os.replace(old, dst)
    return [f"ショートカット「{os.path.basename(old)}」を「{os.path.basename(dst)}」に付け替えた"]


def konkyo_name(case):
    return cf.konkyo.case_name(case)


def run(work, look=False, target_of=lnk_target):
    """[(案件, [直したこと])]"""
    out = []
    for c in ([] if look else basho.cases(work)):
        msgs = []
        for f in (lambda: upgrade_note(c), lambda: fix_stages(c), lambda: rename_old_link(c, work, target_of)):
            try:
                msgs += f()
            except Exception as e:  # 1つの案件の失敗で、ほかを止めない
                msgs.append(f"直せなかった（{type(e).__name__}）")
        if msgs:
            out.append((c, msgs))
    return out


def main(argv):
    if not argv:
        sys.exit(__doc__)
    work = os.path.abspath(argv[0])
    res = run(work, "--見るだけ" in argv)
    if not res:
        print("直すものは無い（もう今の形）")
    for c, msgs in res:
        print(os.path.basename(c) + "：" + "・".join(msgs))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
