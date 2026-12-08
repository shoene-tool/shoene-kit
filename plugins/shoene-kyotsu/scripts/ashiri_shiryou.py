# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
r"""足りない資料の一覧と、設計者への確かめの文（1件に1通・やることの一覧の形）。

使い方:
  python -I ashiri_shiryou.py <案件フォルダ> [--種類 住宅|非住宅|複合] [--元資料 <フォルダ>] [--文] [--催促 <日数>]

- 届いた資料（元資料）のファイル名と、PDF の頁の題名から、計算に要る資料がそろっているかを見る。
- 読めない資料（壊れている・パスワード・画像だけ）も一緒に出す。
- --文：足りない資料・読めない資料・まだ答えをもらっていない「聞いたこと」（anken_kiroku.py）を、
  1通のメールの下書き（やることの一覧の形）にして .data/途中/設計者への確認_<YYMMDD>.md に書く。
  送るのは人（メール作成役で整えて、担当が送る）。送ったら anken_kiroku.py add 聞いたこと で1つずつ記録する
- --催促 7：聞いてから 7 日以上答えの無いものだけで、やさしい催促の下書きを作る
"""
import argparse
import datetime
import os
import re
import sys

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, "..", "skills", "dasu-mae-tenken", "scripts"))
import hinshitsu_lib as L  # noqa: E402

NEED = {
    "住宅": [("配置図", r"配置図", "建物の向き（方位）と外気に接する面を決めるため"),
           ("平面図", r"平面図", "壁の長さ・床の面積・部屋を拾うため"),
           ("立面図", r"立面図", "窓の位置と高さ・壁の高さを拾うため"),
           ("断面図・矩計図", r"断面図|矩計図|かなばかり", "階の高さ・断熱の位置を決めるため"),
           ("建具表", r"建具表|建具リスト|サッシ表", "窓・ドアの大きさと性能（U値・η値）を拾うため（無いときは縮尺で測らない）"),
           ("仕様書・仕上表（断熱材）", r"仕様書|仕上表|仕上げ表|特記仕様|断熱", "断熱材の種類と厚さを決めるため"),
           ("設備の図・機器表", r"設備|機器表|器具表|給湯|換気|空調|エアコン|照明", "暖冷房・換気・給湯・照明の機器の値を取るため")],
    "非住宅": [("配置図", r"配置図", "建物の向きを決めるため"), ("平面図", r"平面図", "室の用途と面積を拾うため"),
            ("立面図", r"立面図", "窓の位置と大きさを拾うため"), ("断面図・矩計図", r"断面図|矩計図", "階高・断熱の位置を決めるため"),
            ("建具表", r"建具表|建具リスト|サッシ表", "窓の大きさと性能を拾うため"), ("仕上表・特記仕様書", r"仕上表|特記仕様|仕様書", "断熱材・仕上げを決めるため"),
            ("空調の図・機器表", r"空調|空気調和|機器表", "空調の機器の値を取るため"), ("換気の図", r"換気", "換気の機器の値を取るため"),
            ("照明の図・器具表", r"照明|器具表|電灯", "照明の器具の値を取るため"), ("給湯の図", r"給湯|衛生", "給湯の機器の値を取るため"),
            ("昇降機の資料", r"昇降機|エレベーター|EV", "昇降機の値を取るため（無い建物なら要らない）")],
}


def scan(src):
    """[(ファイル名, 題名の文字)]。PDF は頁ごとに頭の文字も見る。"""
    out = []
    for dp, dn, fn in os.walk(src):
        dn[:] = [d for d in dn if not d.startswith(".")]
        for f in sorted(fn):
            if f.startswith("~$"):
                continue
            p = os.path.join(dp, f)
            txt = f
            if f.lower().endswith(".pdf"):
                try:
                    pages = L.read_text(p).split("\f")
                    txt += " " + " ".join(pg[:300] + pg[-300:] for pg in pages)
                except Exception:
                    pass
            out.append((p, txt))
    return out


def letter(rows, title):
    lines = [f"# {title}", "", "〇〇様", "", "いつもお世話になっております。",
             "省エネ計算を進めるにあたり、次のものをお願いできますでしょうか。", ""]
    lines += [f"- [ ] {r}" for r in rows]
    lines += ["", "お手数をおかけしますが、よろしくお願いいたします。", "", "---",
              "（下書き。送る前にメール作成役で整え、担当が送る。送ったら1つずつ anken_kiroku.py add 聞いたこと で記録する）"]
    return "\n".join(lines) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("case")
    ap.add_argument("--種類", dest="kind", default="住宅")
    ap.add_argument("--元資料", default="")
    ap.add_argument("--文", dest="letter", action="store_true")
    ap.add_argument("--催促", dest="saisoku", type=int, default=0)
    a = ap.parse_args(argv)
    case = os.path.abspath(a.case)
    import anken_kiroku as K
    if a.saisoku:
        today = L.today()
        late = []
        for r in K.rows(case, "聞いたこと"):
            try:
                d = datetime.date.fromisoformat(r.get("日", ""))
            except ValueError:
                continue
            if r.get("状態") != "済" and (today - d).days >= a.saisoku:
                late.append(f"{r['何を']}（{r['日']} にお願いした分）")
        if not late:
            print(f"{a.saisoku} 日以上答えの無いものはありません")
            return 0
        body = letter(late, "設計者への確認（お願いの続き）").replace(
            "省エネ計算を進めるにあたり、次のものをお願いできますでしょうか。",
            "先日お願いした件で、まだいただいていないものがございます。お忙しいところ恐れ入りますが、次のものをお願いできますでしょうか。")
        out = os.path.join(case, ".data", "途中", f"設計者への確認_催促_{today.strftime('%y%m%d')}.md")
        os.makedirs(os.path.dirname(out), exist_ok=True)
        open(out, "w", encoding="utf-8", newline="\n").write(body)
        print(f"催促の下書き：{len(late)} 件 → {out}")
        return 0
    src = a.元資料 or L.src_dir(case)
    if not src:
        print("NG 元資料の場所がわかりません（case_folder.py 元資料 か --元資料）")
        return 1
    files = scan(src)
    kinds = ("住宅", "非住宅") if a.kind == "複合" else (a.kind,)
    missing = []
    for k in kinds:
        for name, rx, why in NEED[k]:
            hit = [os.path.basename(p) for p, t in files if re.search(rx, t)]
            print(("ある  " if hit else "無い  ") + f"{name}" + (f"：{', '.join(hit[:3])}" if hit else ""))
            if not hit:
                missing.append(f"{name}をお送りください（{why}）")
    unread = []
    try:
        import yomeru_check as Y
        for p, _ in files:
            k, msg = Y.check(p)
            if k == "NG" or "画像だけ" in msg:
                unread.append(f"「{os.path.basename(p)}」が{msg}ため読めません。開ける形（文字のある PDF・CAD）でお送りいただけますか")
    except Exception:
        pass
    asks = [f"{r['何を']}" for r in K.rows(case, "聞いたこと") if r.get("状態") != "済"]
    print(f"足りない資料 {len(missing)}・読めない資料 {len(unread)}・答え待ちの聞いたこと {len(asks)}")
    if a.letter:
        rows = missing + unread + asks
        if not rows:
            print("お願いすることはありません")
            return 0
        out = os.path.join(case, ".data", "途中", f"設計者への確認_{L.today().strftime('%y%m%d')}.md")
        os.makedirs(os.path.dirname(out), exist_ok=True)
        open(out, "w", encoding="utf-8", newline="\n").write(letter(rows, "設計者への確認（1通にまとめたもの）"))
        print(f"確かめの文の下書き：{len(rows)} 件 → {out}")
    return 1 if missing else 0


if __name__ == "__main__":
    sys.exit(main())
