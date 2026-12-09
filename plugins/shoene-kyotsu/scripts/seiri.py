# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
"""更新のあとの片付け（起動のたびに、聞かずに行う。消すものは無い）。

案件フォルダごとに：
  1. 人間⇔AI申し送り.md を今の版の形にする：無い欄（案件のことの表の行）・無い見出し（連絡の記録など）を足す。書いてある中身は変えない。
  2. 足りない段のフォルダ（【AI出力】01〜06。用途・評価方法から）を作る。
  3. 前の名前「共有_<案件名>」のショートカットを、行き先のフォルダの名前に付け替える
     （環境設定でショートカットの名前を決めていない・前の既定のままのときだけ。同じ名前で行き先が違うものがあれば _2）。

使い方:
  python -I seiri.py <作業フォルダ>
"""
import os
import datetime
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
    """人間⇔AI申し送り.md を今の版の形に。直したことのリスト"""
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


# 版ごとの決まりの変更（拾い図などの作り方が変わったもの）。新しい版で足していく。
# 対象が「拾い図」で、前の版で拾い図の点検 OK の印がある途中の案件には、申し送りに知らせ、印を外して点検をもう一度にする。
HENKOU = [
    {"版": "1.7.18", "対象": "拾い図",
     "文": "外壁の高さ（基礎断熱で土間床上端が GL より低いときは GL から・天井断熱ならいちばん上の外壁は天井まで）と、"
           "吹抜・セットバックの外壁（立面図との照合 .data/立面照合.yaml）の決まりが変わった"},
]
SEEN = "知らせた決まりの版.txt"


def _v(s):
    return tuple(int(x) for x in re.findall(r"[0-9]+", str(s))[:3])


def this_version():
    try:
        import json
        return json.load(open(os.path.join(HERE, "..", ".claude-plugin", "plugin.json"), encoding="utf-8"))["version"]
    except Exception:
        return ""


def _note_ai(case, line):
    p = os.path.join(case, "人間⇔AI申し送り.md")
    if not os.path.exists(p):
        return
    s = open(p, encoding="utf-8").read()
    if line in s:
        return
    k = s.find("AI から人へ")
    if k >= 0:
        e = s.find("\n", k)
        s = s[:e + 1] + line + "\n" + s[e + 1:]
    else:
        s = s.rstrip("\n") + "\n" + line + "\n"
    open(p, "w", encoding="utf-8", newline="\n").write(s)


def kimari_henkou(case, now=None, henkou=None):
    """前に知らせた版より新しい決まりの変更を、途中の案件に知らせる。拾い図の点検 OK の印があれば外して（名前を変えて残す）点検をもう一度にする。"""
    now = now or this_version()
    henkou = HENKOU if henkou is None else henkou
    data = os.path.join(case, ".data")
    if not now or not os.path.isdir(data):
        return []
    seen_p = os.path.join(data, SEEN)
    stamp = os.path.join(data, "拾い図点検OK.json")
    try:
        seen = open(seen_p, encoding="utf-8").read().strip()
    except OSError:
        seen = "" if os.path.exists(stamp) else now   # 印の無い新しい案件は、今の決まりで作るので知らせない
    msgs = []
    for h in henkou:
        if _v(seen) < _v(h["版"]) <= _v(now):
            line = f"- {datetime.date.today():%y%m%d} 更新（{h['版']}）で{h['対象']}の{h['文']}。"
            if h["対象"] == "拾い図" and os.path.exists(stamp):
                old = os.path.join(data, f"拾い図点検OK_{h['版']}より前.json")
                os.replace(stamp, old)
                line += "前の版で作った拾い図は、今の決まりで見直して点検（check_hiroi_all.py）をもう一度してから出す（点検 OK の印は外した）"
                msgs.append(f"{h['版']} の決まりの変更を申し送りに書き、拾い図の点検 OK の印を外した（点検をもう一度）")
            else:
                line += "これから作る分は今の決まりで"
                msgs.append(f"{h['版']} の決まりの変更を申し送りに書いた")
            _note_ai(case, line)
    if seen != now or not os.path.exists(seen_p):
        open(seen_p, "w", encoding="utf-8").write(now)
    return msgs


def jutaku_tool():
    """住宅プラグインの sheet_kousin.py（並びのフォルダ、または入っている版のいちばん新しいもの）。無ければ空。"""
    import glob
    root = os.path.dirname(HERE)
    name = os.path.basename(root)
    cands = []
    if name.endswith("-kyotsu"):
        cands.append(os.path.join(os.path.dirname(root), name[:-len("kyotsu")] + "jutaku"))
    else:   # ~/.claude/plugins/cache/<配布所>/<プラグイン>/<版>/
        pl = os.path.basename(os.path.dirname(root))
        if pl.endswith("-kyotsu"):
            vs = glob.glob(os.path.join(os.path.dirname(os.path.dirname(root)), pl[:-len("kyotsu")] + "jutaku", "*"))
            cands += sorted(vs, key=lambda p: _v(os.path.basename(p)), reverse=True)
    for c in cands:
        p = os.path.join(c, "skills", "gaihi-jutaku", "scripts", "sheet_kousin.py")
        if os.path.exists(p):
            return p
    return ""


def sheets(case, look=False):
    """住宅・複合の案件に申し送りシート（外皮計算・一次エネ入力）を置く・今の形に作り直す（中身は写す・元は残す）。"""
    k = kind_from_note(case)
    if not k or k[0] not in ("住宅", "複合"):
        return []
    p = jutaku_tool()
    if not p:
        return []
    import importlib.util
    spec = importlib.util.spec_from_file_location("sheet_kousin", p)
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m.run(case, look)


def gaihi_katachi(case):
    """【AI出力】03 の外皮計算書のうち、今の形の印が無い・古いものを、申し送りに「作り直しが要る」と1行（作り直しは集計表入力から道具で。勝手に作り直さない）。"""
    import glob
    p = jutaku_tool()
    if not p:
        return []
    gk = os.path.join(os.path.dirname(p), "gaihi_keisansho.py")
    import importlib.util
    spec = importlib.util.spec_from_file_location("gaihi_keisansho_seiri", gk)
    m = importlib.util.module_from_spec(spec)
    sys.path.insert(0, os.path.dirname(p))
    spec.loader.exec_module(m)
    old = []
    for f in glob.glob(os.path.join(case, "【AI出力】03*", "外皮計算書_*.xlsx")):
        v = m.gaihi_form_of(f)
        if not v or _v(v) < _v(m.GAIHI_FORM):
            old.append(os.path.basename(f))
    if not old:
        return []
    line = f"- 🟡 外皮計算書が前の形です（{'・'.join(old[:3])}）。「外皮計算書を今の形で作り直して」と頼んでください（中身は集計表入力から作り直します）"
    _note_ai(case, line)
    return ["前の形の外皮計算書を知らせた"]


def kiroku(work, res):
    """片付けが動いた記録（.system/片付けの記録.log。新しい 300 行だけ残す）。"""
    try:
        d = os.path.join(work, ".system")
        os.makedirs(d, exist_ok=True)
        p = os.path.join(d, "片付けの記録.log")
        old = open(p, encoding="utf-8").read().splitlines() if os.path.exists(p) else []
        now = f"{datetime.datetime.now():%Y-%m-%d %H:%M}"
        new = [f"{now} 版 {this_version()}：" + (f"{len(res)} 件の案件を直した" if res else "動いた（直すものは無い）")]
        new += [f"{now}   {os.path.basename(c)}：" + "・".join(m) for c, m in res]
        open(p, "w", encoding="utf-8").write("\n".join((old + new)[-300:]) + "\n")
    except OSError:
        pass


def rename_note(case):
    """前の名前の申し送りのメモ（申し送り.md）を今の名前（人間⇔AI申し送り.md）に付け替える。中身はそのまま。今の名前がもうあれば触らない。"""
    for old in cf.OLD_NOTES:
        p = os.path.join(case, old)
        new = os.path.join(case, cf.NOTE)
        if os.path.exists(p) and not os.path.exists(new):
            os.replace(p, new)
            return [f"申し送りのメモの名前を「{cf.NOTE}」に付け替えた（中身はそのまま）"]
    return []


def run(work, look=False, target_of=lnk_target):
    """[(案件, [直したこと])]"""
    out = []
    for c in ([] if look else basho.cases(work)):
        msgs = []
        for f in (lambda: rename_note(c), lambda: upgrade_note(c), lambda: fix_stages(c), lambda: rename_old_link(c, work, target_of), lambda: kimari_henkou(c), lambda: sheets(c), lambda: gaihi_katachi(c)):
            try:
                msgs += f()
            except Exception as e:  # 1つの案件の失敗で、ほかを止めない
                msgs.append(f"直せなかった（{type(e).__name__}）")
        if msgs:
            out.append((c, msgs))
    if not look:
        kiroku(work, out)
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
