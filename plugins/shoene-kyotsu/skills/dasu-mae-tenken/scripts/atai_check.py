# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""ありえない値・合計・前の案件との大きな違いの点検。

使い方:
  python -I atai_check.py yaml <集計表入力.yaml>
        拾い図から作った集計表入力（hiroi-zumen 05 の形）を見る：
        NG   0 以下の長さ・面積、窓が付く壁より窓の面積が大きい、床の内訳の合計が全体と合わない（1% より大きい違い）、
             居室の合計が住戸の面積より大きい
        注意 mm を m で書いた疑い（壁の長さ 200 より大きい・高さ 20 より大きい・窓の幅 10 より大きい）、
             U値・η値・温度差係数が普通の幅の外（U 0.05〜6.6・η 0〜0.9・C 0.05〜1.0）
  python -I atai_check.py kekka <案件フォルダ> UA=0.56 ηAC=2.1 BEI=0.85 [BEI_ENV=...]
        計算の結果を台帳に残し、ありえない幅（UA 0.1〜2.5・ηAC 0〜10・BEI 0.3〜1.5）と、
        同じ作業フォルダの似た案件（同じ建て方・延べ面積が ±40%・3件以上）の真ん中の値より 1.5 倍以上・2/3 以下を注意に出す
"""
import argparse
import os
import re
import statistics
import sys

sys.dont_write_bytecode = True
sys.path.insert(0, os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", "scripts")))
import hinshitsu_lib as L  # noqa: E402

RANGE = {"UA": (0.1, 2.5), "ηAC": (0.0, 10.0), "BEI": (0.3, 1.5), "BEI_ENV": (0.3, 1.5), "BPI": (0.3, 1.5)}


def num(v):
    """数か "=式"（数と + - * / ( ) だけ）を数にする。読めなければ None。"""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().lstrip("=")
    if not re.fullmatch(r"[0-9.+\-*/() ]+", s):
        return None
    try:
        return float(eval(s, {"__builtins__": {}}, {}))
    except Exception:
        return None


def openings_of(spec):
    """「AW01」「AW01,AW02」「AW01×2」→ [(記号, 個数)]。"""
    out = []
    for part in re.split(r"[,、・ ]+", str(spec or "")):
        if not part:
            continue
        m = re.match(r"(.+?)(?:[×x*](\d+))?$", part)
        out.append((m.group(1), int(m.group(2) or 1)))
    return out


def cmd_yaml(a):
    import konkyo
    y = konkyo.load_yaml(a.path)
    ng, warn = [], []
    ops = {}
    for o in y.get("開口部") or []:
        w, h = num(o.get("W")), num(o.get("H"))
        s = o.get("記号", "?")
        if w is not None and h is not None:
            if w <= 0 or h <= 0:
                ng.append(f"開口部 {s}：幅・高さが 0 以下")
            if w > 10 or h > 10:
                warn.append(f"開口部 {s}：W={w} H={h}（mm を m で書いていないか）")
            ops[s] = w * h
        u, e = num(o.get("U")), num(o.get("η"))
        if u is not None and not (0.05 <= u <= 6.6):
            warn.append(f"開口部 {s}：U={u}（普通の幅 0.05〜6.6 の外）")
        if e is not None and not (0 <= e <= 0.9):
            warn.append(f"開口部 {s}：η={e}（普通の幅 0〜0.9 の外）")
    for k, sp in (y.get("仕様") or {}).items():
        u = num((sp or {}).get("U"))
        if u is not None and not (0.05 <= u <= 6.6):
            warn.append(f"仕様 {k}：U={u}（普通の幅の外）")
    walls = {}
    for i, w in enumerate(y.get("壁") or [], 1):
        ln, ht, c = num(w.get("長さ")), num(w.get("高さ")), num(w.get("C"))
        tag = f"壁{i}（{w.get('住戸', '')} {w.get('方位', '')} {w.get('階', '')}）"
        if ln is not None and ln <= 0 or ht is not None and ht <= 0:
            ng.append(f"{tag}：長さ・高さが 0 以下")
        if ln and ln > 200 or ht and ht > 20:
            warn.append(f"{tag}：長さ {ln}・高さ {ht}（mm を m で書いていないか）")
        if c is not None and not (0.05 <= c <= 1.0):
            warn.append(f"{tag}：温度差係数 C={c}（0.05〜1.0 の外）")
        if ln and ht:
            key = (w.get("住戸"), w.get("方位"), w.get("階"))
            wa, oa = walls.get(key, (0, 0))
            o_area = sum(ops.get(s, 0) * n for s, n in openings_of(w.get("開口部")))
            for s, _ in openings_of(w.get("開口部")):
                if s not in ops:
                    warn.append(f"{tag}：開口部 {s} が開口部の表に無い")
            walls[key] = (wa + ln * ht, oa + o_area)
    for key, (wa, oa) in walls.items():
        if oa > wa + 1e-6:
            ng.append(f"壁（{' '.join(str(k) for k in key)}）：窓の面積 {oa:.2f}㎡ が壁の面積 {wa:.2f}㎡ より大きい")
    for i, f in enumerate(y.get("床") or [], 1):
        whole = num(f.get("全体"))
        parts = [num(f.get(k)) for k in ("外気床", "界床", "土間床", "床断熱") if f.get(k) not in (None, "")]
        if whole and parts and None not in parts and abs(sum(parts) - whole) > whole * 0.01:
            ng.append(f"床{i}（{f.get('住戸', '')} {f.get('階', '')}）：内訳の合計 {sum(parts):.2f}㎡ が全体 {whole:.2f}㎡ と合わない")
    for i, f in enumerate(y.get("屋根") or [], 1):
        whole = num(f.get("全体"))
        parts = [num(f.get(k)) for k in ("窓", "屋根", "界床") if f.get(k) not in (None, "")]
        if whole and parts and None not in parts and abs(sum(parts) - whole) > whole * 0.01:
            ng.append(f"屋根{i}：内訳の合計 {sum(parts):.2f}㎡ が全体 {whole:.2f}㎡ と合わない")
    rooms = {}
    for r in y.get("居室") or []:
        v = num(r.get("式"))
        if v is None:
            continue
        d = rooms.setdefault(r.get("住戸"), {})
        d[r.get("種別")] = d.get(r.get("種別"), 0) + v
    for u, d in rooms.items():
        tot = d.get("住戸面積")
        if tot and d.get("主たる居室", 0) + d.get("その他居室", 0) > tot + 1e-6:
            ng.append(f"住戸 {u}：居室の合計が住戸の面積 {tot:.2f}㎡ より大きい")
    for x in ng:
        print("NG " + x)
    for x in warn:
        print("注意 " + x)
    print(f"値の点検：NG {len(ng)}・注意 {len(warn)}")
    return 1 if ng else 0


def cmd_kekka(a):
    case = os.path.abspath(a.path)
    res = {}
    for kv in a.kv:
        k, _, v = kv.partition("=")
        k = k.strip()
        if num(v) is None:
            print(f"NG 数でない：{kv}")
            return 1
        res[k] = num(v)
    warn = []
    for k, v in res.items():
        lo, hi = RANGE.get(k, (None, None))
        if lo is not None and not (lo <= v <= hi):
            warn.append(f"{k}={v} はありえない幅（{lo}〜{hi}）。単位・入力の取り違えを確かめる")
    L.write_json(L.daicho(case, "結果.json"), {"結果": res, "日時": L.now().isoformat(timespec="minutes")})
    work = L.work_of(case)
    me = L.read_json(os.path.join(case, L.DAICHO, "基本情報.json"))
    area = num(me.get("延べ面積"))
    others = {}
    for c in L.cases_of(work) if work else []:
        if os.path.normcase(os.path.abspath(c)) == os.path.normcase(case):
            continue
        r = L.read_json(os.path.join(c, L.DAICHO, "結果.json")).get("結果", {})
        b = L.read_json(os.path.join(c, L.DAICHO, "基本情報.json"))
        a2 = num(b.get("延べ面積"))
        if b.get("建て方") != me.get("建て方") or not area or not a2 or abs(a2 - area) > area * 0.4:
            continue
        for k, v in r.items():
            others.setdefault(k, []).append(v)
    for k, v in res.items():
        vs = others.get(k, [])
        if len(vs) >= 3:
            med = statistics.median(vs)
            if med and (v >= med * 1.5 or v <= med / 1.5):
                warn.append(f"{k}={v} が、似た案件 {len(vs)} 件の真ん中の値 {med:.3g} と大きく違う。入力の抜け・二重を確かめる")
    for x in warn:
        print("注意 " + x)
    print(f"結果の点検：注意 {len(warn)}（台帳に残した）")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("cmd", choices=("yaml", "kekka"))
    ap.add_argument("path")
    ap.add_argument("kv", nargs="*")
    a = ap.parse_args(argv)
    return cmd_yaml(a) if a.cmd == "yaml" else cmd_kekka(a)


if __name__ == "__main__":
    sys.exit(main())
