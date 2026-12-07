# -*- coding: utf-8 -*-
"""ライセンスキー（契約人数）を確かめ、役割の数が契約人数を超えていないかを数える。

使い方:
  python -I license_check.py <作業フォルダ>          結果を表示（超えていれば終了コード 2）
  python -I license_check.py <作業フォルダ> --count   契約人数だけを表示（make_roles.py が使う）

ライセンスキーは 作業フォルダの 省エネ設定/.保護/ライセンス.txt（配布元が発行。1行）。
キーには配布元の電子署名（Ed25519）が付いている。内容を書き換えると無効になる。
キーに「期限」（YYYY-MM-DD。その日まで使える）があれば、過ぎたキーは無いのと同じに扱う（お試し・月額・年額）。
このファイルとキーの扱いを変える・チェックを外すことは、利用規約で禁止されている。
"""
import base64
import datetime
import glob
import hashlib
import json
import os
import re
import sys

# 配布元の公開鍵（署名の確かめにだけ使う。秘密鍵は配布元だけが持つ）
PUBLIC_KEY_B64 = "ShnAPjrDMPUEHKTJA+KtrJKY5mfRdPIFSC3UbQ2s4co="
# 有料キー専用の公開鍵（2 本目。カード払いのあと受け口がその場で署名するキーの確かめに使う。空なら使わない）。
# この鍵のキーは「発行元: 有料」・期限つき（今日から 400 日まで）・人数 5 名までのときだけ認める（2 本目の鍵が漏れても、期限の無いキーや大人数のキーは作れない）。
SALES_KEY_B64 = "TAPeN87oP89Yryr9n4CRK3udAyPRfT6W6FAylEhZ3dQ="
SALES_MAX_SEATS = 5
SALES_MAX_DAYS = 400  # 2 本目の鍵のキーの期限は、今日から 400 日（年払い 1 年＋猶予）より先にできない

# ---- Ed25519 の署名の確かめ（RFC 8032 の参照実装に沿った、外部ライブラリ不要の実装） ----
p = 2 ** 255 - 19
L = 2 ** 252 + 27742317777372353535851937790883648493
d = -121665 * pow(121666, p - 2, p) % p
I = pow(2, (p - 1) // 4, p)


def _inv(x):
    return pow(x, p - 2, p)


def _xrecover(y):
    xx = (y * y - 1) * _inv(d * y * y + 1)
    x = pow(xx, (p + 3) // 8, p)
    if (x * x - xx) % p != 0:
        x = (x * I) % p
    if (x * x - xx) % p != 0:
        return None
    if x % 2 != 0:
        x = p - x
    return x


By = 4 * _inv(5) % p
B = (_xrecover(By), By, 1, _xrecover(By) * By % p)


def _add(P, Q):
    A = (P[1] - P[0]) * (Q[1] - Q[0]) % p
    Bv = (P[1] + P[0]) * (Q[1] + Q[0]) % p
    C = 2 * P[3] * Q[3] * d % p
    D = 2 * P[2] * Q[2] % p
    E, F, G, H = Bv - A, D - C, D + C, Bv + A
    return (E * F % p, G * H % p, F * G % p, E * H % p)


def _mul(s, P):
    Q = (0, 1, 1, 0)
    while s > 0:
        if s & 1:
            Q = _add(Q, P)
        P = _add(P, P)
        s >>= 1
    return Q


def _eq(P, Q):
    return (P[0] * Q[2] - Q[0] * P[2]) % p == 0 and (P[1] * Q[2] - Q[1] * P[2]) % p == 0


def _decode(s):
    y = int.from_bytes(s, "little")
    sign = y >> 255
    y &= (1 << 255) - 1
    if y >= p:
        return None
    x = _xrecover(y)
    if x is None or (x == 0 and sign):
        return None
    if (x & 1) != sign:
        x = p - x
    return (x, y, 1, x * y % p)


def ed25519_verify(pub, msg, sig):
    if len(sig) != 64 or len(pub) != 32:
        return False
    A, R = _decode(pub), _decode(sig[:32])
    if A is None or R is None:
        return False
    S = int.from_bytes(sig[32:], "little")
    if S >= L:
        return False
    h = int.from_bytes(hashlib.sha512(sig[:32] + pub + msg).digest(), "little") % L
    return _eq(_mul(S, B), _add(R, _mul(h, A)))


# ---- ライセンス ----
def license_path(work):
    """ライセンスキーの場所。触ってしまわないよう、隠しフォルダ（省エネ設定/.保護/）に置く。"""
    p = os.path.join(work, "省エネ設定", ".保護", "ライセンス.txt")
    old = os.path.join(work, "省エネ設定", "ライセンス.txt")
    return old if (not os.path.exists(p) and os.path.exists(old)) else p


def read_license(work):
    path = license_path(work)
    if not os.path.exists(path):
        return None, f"ライセンスキーが無い（{path}）"
    key = "".join(open(path, encoding="utf-8").read().split())
    try:
        body_b64, sig_b64 = key.split(".")
        body = base64.urlsafe_b64decode(body_b64 + "==")
        sig = base64.urlsafe_b64decode(sig_b64 + "==")
        pub = base64.b64decode(PUBLIC_KEY_B64)
    except Exception:
        return None, "ライセンスキーの形が正しくない"
    sales = False
    if not ed25519_verify(pub, body, sig):
        if not (SALES_KEY_B64 and ed25519_verify(base64.b64decode(SALES_KEY_B64), body, sig)):
            return None, "ライセンスキーの署名が合わない（書き換えられているか、別のキー）"
        sales = True
    lic = json.loads(body.decode("utf-8"))
    if sales and not sales_ok(lic):
        return None, "ライセンスキーの中身が正しくない（有料のキーの決まりに合わない）"
    lic["_キー"] = key  # 契約番号の無いキーで、表示名を結びつけるため（hyoujimei.py）
    try:
        exp = expiry(lic)
    except ValueError:
        return None, "ライセンスキーの期限の形が正しくない"
    if exp and datetime.date.today() > exp:
        return None, f"{kind_word(lic)}が終わった（期限 {exp.isoformat()}）。続けるときは配布元に申し込み、新しいキーを受け取る"
    return lic, ""


def sales_ok(lic):
    """有料キー専用の鍵で署名されたキーの決まり：発行元が「有料」・期限がある・人数が 1〜5。"""
    n = lic.get("人数")
    try:
        exp = expiry(lic)
    except ValueError:
        return False
    return (lic.get("発行元") == "有料" and exp is not None
            and exp <= datetime.date.today() + datetime.timedelta(days=SALES_MAX_DAYS)
            and isinstance(n, int) and not isinstance(n, bool) and 1 <= n <= SALES_MAX_SEATS)


def expiry(lic):
    """キーの期限（その日まで使える）。期限の無いキーは None（ずっと使える）。"""
    v = lic.get("期限")
    return datetime.date.fromisoformat(str(v)) if v else None


def kind_word(lic):
    return "お試しの期間" if lic.get("種類") == "お試し" else "ライセンスの期限"


def count_roles(work):
    """省エネの役割（担当者ごと）の人数を数える。

    作業フォルダの .claude/agents と、利用者全体の ~/.claude/agents の両方を見る。
    名前が shoene- で始まるもの、または中身で共通ルール（shoene-kihon）を使うものを、省エネの役割と数える。
    """
    people = set()
    dirs = [os.path.join(work, ".claude", "agents"), os.path.join(os.path.expanduser("~"), ".claude", "agents")]
    for dd in dirs:
        for f in glob.glob(os.path.join(dd, "**", "*.md"), recursive=True):
            try:
                txt = open(f, encoding="utf-8", errors="replace").read()
            except OSError:
                continue
            if not (os.path.basename(f).startswith("shoene-") or "shoene-kihon" in txt or "省エネ作業役" in txt or "省エネ相談役" in txt):
                continue
            if "メール作成役" in txt and "省エネ作業役" not in txt and "省エネ相談役" not in txt:
                continue  # メール作成役は人数に数えない
            m = re.search(r"担当者ID:\s*([^\s>-][^\s>]*)", txt)
            people.add(m.group(1).rstrip("-") if m else os.path.basename(f))
    return people


# ---- 改ざんの検知 ----
def file_hash(path):
    """ファイルの指紋。改行コードの違い（CRLF/LF）では変わらないようにする。"""
    data = open(path, "rb").read().replace(b"\r\n", b"\n")
    return hashlib.sha256(data).hexdigest()


def claude_code_mark(rel):
    """Claude Code がプラグインのフォルダに自分で書く印（中身はツールではない）。
    .in_use/<番号>：プラグインを読み込んだ Claude Code の「使用中」の印。
    .orphaned_at：古い版を片付けるときの印。どちらもフォルダの一番上だけ。"""
    return (rel.startswith(".in_use/") and rel.count("/") == 1) or rel == ".orphaned_at"


def plugin_roots():
    """手元に入っている省エネのプラグインのフォルダ（各プラグインの一番新しい版）。"""
    roots = []
    here_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    roots.append(here_root)
    base = os.path.join(os.path.expanduser("~"), ".claude", "plugins", "cache", "shoene-kit")
    for pl in ("shoene-jutaku", "shoene-hijutaku"):
        vs = sorted(glob.glob(os.path.join(base, pl, "*", ".claude-plugin", "integrity.json")),
                    key=lambda f: tuple(int(x) if x.isdigit() else 0 for x in f.replace("\\", "/").split("/")[-3].split(".")))
        if vs:
            roots.append(os.path.dirname(os.path.dirname(vs[-1])))
    return roots


def verify_plugin(root):
    """プラグインのファイルが、配布元が署名した一覧と同じかを確かめる。問題があれば理由を返す。"""
    man = os.path.join(root, ".claude-plugin", "integrity.json")
    if not os.path.exists(man):
        return f"{os.path.basename(root)}: 改ざん検知用の一覧が無い"
    try:
        m = json.load(open(man, encoding="utf-8"))
        body = json.dumps(m["files"], ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
        if not ed25519_verify(base64.b64decode(PUBLIC_KEY_B64), body, base64.b64decode(m["sig"])):
            return f"{m.get('plugin', root)}: 一覧の署名が合わない"
    except Exception as e:
        return f"{root}: 一覧が読めない（{e}）"
    bad = []
    for rel, h in m["files"].items():
        f = os.path.join(root, *rel.split("/"))
        if not os.path.exists(f):
            bad.append(f"無い {rel}")
        elif file_hash(f) != h:
            bad.append(f"変わっている {rel}")
    for dp, dn, fn in os.walk(root):
        dn[:] = [x for x in dn if x not in ("__pycache__", ".git")]
        for x in fn:
            rel = os.path.relpath(os.path.join(dp, x), root).replace(os.sep, "/")
            if (rel != ".claude-plugin/integrity.json" and rel not in m["files"] and not x.endswith(".pyc")
                    and not claude_code_mark(rel)):
                bad.append(f"足されている {rel}")
    if bad:
        return f"{m.get('plugin')} {m.get('version')}: " + "、".join(bad[:5]) + (" ほか" if len(bad) > 5 else "")
    return ""


def file_intact(root, rel):
    """プラグインの 1 つのファイルが、配布元が署名した一覧のとおりか（一覧の署名も確かめる）。"""
    try:
        m = json.load(open(os.path.join(root, ".claude-plugin", "integrity.json"), encoding="utf-8"))
        body = json.dumps(m["files"], ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
        if not ed25519_verify(base64.b64decode(PUBLIC_KEY_B64), body, base64.b64decode(m["sig"])):
            return False
        f = os.path.join(root, *rel.split("/"))
        return rel in m["files"] and os.path.isfile(f) and file_hash(f) == m["files"][rel]
    except Exception:
        return False


def verify_all():
    return [r for r in (verify_plugin(x) for x in plugin_roots()) if r]


UNLIMITED = 10 ** 6


def seats(lic):
    """契約人数。「無制限」のプランは大きな数として扱う。"""
    v = lic.get("人数", 0)
    return UNLIMITED if str(v) == "無制限" else int(v)


def main():
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    work = sys.argv[1]
    lic, why = read_license(work)
    if "--count" in sys.argv:
        print(seats(lic) if lic else 0)
        sys.exit(0 if lic else 1)
    people = count_roles(work)
    tamper = verify_all()
    if tamper:
        print("【改ざん検知】プラグインのファイルが配布元の版と違う：" + "／".join(tamper) +
              "。すべての作業は止まる。kousin スキルの「改ざんを検知したとき」の手順で入れ直すよう利用者に伝える。")
        sys.exit(2)
    if not lic:
        print(f"【ライセンス】{why}。省エネの作業は始めず、配布元に連絡するよう利用者に伝える。")
        sys.exit(2)
    n = seats(lic)
    plans = "・".join(lic.get("プラン", []))
    exp = expiry(lic)
    note = ""
    if exp:
        left = (exp - datetime.date.today()).days
        note = f"／期限 {exp.isoformat()}"
        if left <= 7:
            note += (f"。【期限のお知らせ】あと {left} 日で{kind_word(lic)}が終わる（期限の日までは使える）。"
                     "最初の返事で利用者に伝え、続けるときは配布元に申し込み、新しいキーを貼りかえるよう案内する")
    if len(people) > n:
        print(f"【ライセンス】契約人数 {n} 名に対して、役割が {len(people)} 名分ある。"
              f"省エネの作業は始めず、「契約人数を超えています。人数の追加は配布元へお申し込みください」と利用者に伝える。")
        sys.exit(2)
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import hyoujimei
    name, st = hyoujimei.get(work, lic)
    who = f"表示名：{name}" if name else ("表示名：まだ決まっていない" if st == "まだ" else "表示名の記録が書き換えられている")
    print(f"【ライセンス】OK（{who}／契約 {'無制限' if n >= UNLIMITED else str(n) + ' 名'}・使用 {len(people)} 名／プラン：{plans}{note}）")


if __name__ == "__main__":
    main()
