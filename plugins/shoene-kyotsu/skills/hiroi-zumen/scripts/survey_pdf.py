# -*- coding: utf-8 -*-
# SHOENE-ORIGINAL © 省エネ計算 自動ツール（Shoene Tool）配布元。オリジナル（正規の版）は、正規の配布所 https://github.com/shoene-tool/shoene-kit から入れたものだけです。写して配ること・ほかの AI に学ばせる・読ませること・中身をまねて似たものを作ることは、利用規約で禁止しています。
# 過去の拾い図（PDF）を読んで、頁ごとの注釈の数・色の数・文字を一覧にする。使い方: python -I survey_pdf.py <フォルダ> <出力.json>
import site as _site  # noqa: E402
import sys as _sys  # noqa: E402
if _site.getusersitepackages() not in _sys.path:
    _sys.path.append(_site.getusersitepackages())  # 部品（pymupdf など）がユーザーの場所に入っていても、python -I で読めるように
import pymupdf as fitz, sys, os, json, collections
root=sys.argv[1]; out=sys.argv[2]
res=[]
for dp,dn,fn in os.walk(root):
    for f in sorted(fn):
        if not f.lower().endswith('.pdf'): continue
        p=os.path.join(dp,f)
        try: d=fitz.open(p)
        except Exception as e: res.append({'file':p,'err':str(e)}); continue
        info={'file':os.path.relpath(p,root),'pages':d.page_count,'creator':d.metadata.get('creator'),'producer':d.metadata.get('producer'),'pg':[]}
        for i,pg in enumerate(d):
            annots=collections.Counter(a.type[1] for a in pg.annots()) if pg.annots() else {}
            txt=pg.get_text().replace('\n',' ')
            dr=pg.get_drawings()
            cols=collections.Counter()
            for x in dr:
                c=x.get('color') or x.get('fill')
                if c and not (abs(c[0]-c[1])<0.05 and abs(c[1]-c[2])<0.05):
                    cols[tuple(round(v,2) for v in c)]+=1
            info['pg'].append({'n':i+1,'size':[round(pg.rect.width),round(pg.rect.height)],'annots':dict(annots),'ndraw':len(dr),'colors':len(cols),'text':txt[:400]})
        res.append(info)
json.dump(res,open(out,'w',encoding='utf-8'),ensure_ascii=False,indent=1)
for r in res:
    print('##',r.get('file'),r.get('pages'),r.get('creator'),'|',r.get('producer'), r.get('err',''))
    for g in r.get('pg',[])[:12]:
        print('  p%d %s annots=%s draw=%d colors=%d | %s'%(g['n'],g['size'],g['annots'],g['ndraw'],g['colors'],g['text'][:150]))
