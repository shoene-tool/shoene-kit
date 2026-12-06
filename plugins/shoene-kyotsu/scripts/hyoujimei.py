# -*- coding: utf-8 -*-
"""表示名（事務所名など）：最初に利用者が決め、そのあとはツールの中から変えられない。

- 表示名は「契約」に結びつく。契約はライセンスキーの「契約番号」（無いキーはキーそのものの指紋）で見分ける。
  同じ契約番号のキー（更新・人数の追加など）に貼りかえても、表示名はそのまま。
  表示名を変えるには、配布元が新しい契約番号のキーを出す（＝もう一度ご購入いただく）。新しい契約番号のキーを貼ると、表示名をもう一度決める。
- 記録は 2 か所：作業フォルダの 省エネ設定/.保護/表示名.json（事務所のみんなで同じ）と、
  各 PC の %USERPROFILE%/.claude/shoene-kit/表示名.json（控え）。片方を消しても、もう片方から戻す。
  2 か所の中身が食い違う・照合の値が合わないときは「書き換えられている」として作業を止める。
- 決めるのは導入確認の画面（dounyu_kakunin.py）から。Claude はこの記録を作ったり書き換えたりしない。
"""
import datetime
import hashlib
import json
import os

PEPPER = "shoene-kit/表示名/v1"
MAX_LEN = 30


def contract_id(lic, key_text=""):
    c = str(lic.get("契約番号", "")).strip()
    if c:
        return c
    key_text = key_text or lic.get("_キー", "")
    return "鍵-" + hashlib.sha256("".join(key_text.split()).encode("utf-8")).hexdigest()[:12]


def work_path(work):
    return os.path.join(work, "省エネ設定", ".保護", "表示名.json")


def pc_path():
    return os.path.join(os.path.expanduser("~"), ".claude", "shoene-kit", "表示名.json")


def seal(contract, name, date):
    return hashlib.sha256(f"{PEPPER}\n{contract}\n{name}\n{date}".encode("utf-8")).hexdigest()[:20]


def _load(p):
    try:
        return json.load(open(p, encoding="utf-8"))
    except Exception:
        return None


def _ok(r, contract):
    return (isinstance(r, dict) and r.get("契約") == contract and r.get("表示名")
            and r.get("照合") == seal(contract, r["表示名"], r.get("決めた日", "")))


def _save_pc(rec):
    p = pc_path()
    allr = _load(p) or {}
    allr[rec["契約"]] = rec
    os.makedirs(os.path.dirname(p), exist_ok=True)
    json.dump(allr, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)


def _save_work(work, rec):
    p = work_path(work)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    json.dump(rec, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.kernel32.SetFileAttributesW(os.path.dirname(p), 0x02)  # .保護 を隠す
        except Exception:
            pass


def get(work, lic, key_text=""):
    """(表示名 か None, 状態) を返す。状態は "決まっている"・"まだ"・"書き換え"。"""
    c = contract_id(lic, key_text)
    w = _load(work_path(work)) if os.path.exists(work_path(work)) else None
    pcs = _load(pc_path()) or {}
    p = pcs.get(c) if isinstance(pcs, dict) else None
    if p is not None and not _ok(p, c):
        return None, "書き換え"
    if w is not None and w.get("契約") == c:
        if not _ok(w, c):
            return None, "書き換え"
        if p is not None and (p["表示名"] != w["表示名"] or p.get("決めた日") != w.get("決めた日")):
            return None, "書き換え"
        if p is None:
            _save_pc(w)
        return w["表示名"], "決まっている"
    if p is not None:  # 作業フォルダの記録が消えた・別の契約の記録になっている → PC の控えから戻す
        _save_work(work, p)
        return p["表示名"], "決まっている"
    return None, "まだ"


def check_name(name):
    n = " ".join(str(name).split())
    if not n:
        return "", "表示名を入れてください。"
    if len(n) > MAX_LEN:
        return "", f"表示名は {MAX_LEN} 文字までにしてください。"
    return n, ""


def decide(work, lic, name, key_text=""):
    """表示名を決める（まだ決まっていないときだけ）。決めた名前を返す。"""
    cur, st = get(work, lic, key_text)
    if st != "まだ":
        raise ValueError("表示名はもう決まっているか、記録が書き換えられているため、決められません。")
    n, why = check_name(name)
    if why:
        raise ValueError(why)
    c = contract_id(lic, key_text)
    d = datetime.datetime.now().isoformat(timespec="seconds")
    rec = {"表示名": n, "契約": c, "決めた日": d, "照合": seal(c, n, d),
           "注意": "表示名はツールの中から変えられません。変えるには配布元から新しい契約のキーを受け取ってください。"}
    _save_work(work, rec)
    _save_pc(rec)
    return n


def status(work, lic, key_text=""):
    """"" なら決まっている。まだ・書き換えのときは理由を返す。"""
    _, st = get(work, lic, key_text)
    if st == "まだ":
        return "表示名（事務所名など）がまだ決まっていない"
    if st == "書き換え":
        return "表示名の記録が書き換えられている（表示名はツールの中から変えられない。配布元に連絡する）"
    return ""
