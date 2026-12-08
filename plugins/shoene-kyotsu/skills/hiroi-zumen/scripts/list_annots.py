# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
# 拾い図（PDF）の注釈の種類・色・太さ・文字を頁ごとに一覧にする（これまでの描き方を読み取る）。使い方: python -I list_annots.py <フォルダ>
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import pymupdf as fitz, sys, os, collections
root=sys.argv[1]
for dp,dn,fn in os.walk(root):
    if os.path.basename(dp).lower()=='old': continue
    for f in sorted(fn):
        if not f.lower().endswith('.pdf'): continue
        d=fitz.open(os.path.join(dp,f))
        for pg in d:
            an=list(pg.annots() or [])
            if not an: continue
            print('##',f,'p',pg.number+1, 'rot',pg.rotation)
            groups=collections.Counter(); texts=[]
            for a in an:
                c=a.colors; st=tuple(round(x,2) for x in (c.get('stroke') or [])); fi=tuple(round(x,2) for x in (c.get('fill') or []))
                w=a.border.get('width'); da=a.border.get('dashes')
                subj=a.info.get('subject','')
                ms='M' if 'Measure' in d.xref_object(a.xref) else ''
                groups[(a.type[1],st,fi,w,bool(da),round(a.opacity,2),subj,ms)]+=1
                t=(a.info.get('content') or '').strip().replace('\r',' ').replace('\n',' ')
                if t: texts.append(t)
            for k,v in groups.most_common(): print('  ',v,k)
            print('   TEXT:',' / '.join(texts)[:900])
