# -*- coding: utf-8 -*-
"""Худшее заполнение последней страницы каждого раздела в диапазоне ёмкостей."""
import verify_docx as V
P='../output/Реферат_Критики_о_Отцах_и_детях.docx'
HEADS=('ВВЕДЕНИЕ','1. РОМАН','2. ЧЕТЫРЕ','3. ПОЛЕМИКА','4. ПОЧЕМУ','ЗАКЛЮЧЕНИЕ','СПИСОК')
NAMES=['титул']+[h[:2] for h in HEADS]
def run(bh):
    pages,_=V.layout(P,verbose=False,bh_override=bh)
    out={}; cur='титул'
    for i,pg in enumerate(pages):
        items=pg['items']
        if items and items[0].upper().startswith(HEADS):
            cur=items[0][:2]
        nxt=pages[i+1]['items'] if i+1<len(pages) else None
        if nxt is not None and nxt and nxt[0].upper().startswith(HEADS):
            out[cur]=pg['h']/bh
    if pages: out['(хвост)']=pages[-1]['h']/bh
    return out
caps=list(range(676,733,2))
res={}
for c in caps:
    for k,v in run(c).items():
        res.setdefault(k,[]).append((c,v))
hdrs=sorted({h[:2] for h in HEADS})
print(f"{'раздел':10}{'худшее':>8}{'при C=':>7}   заполнение по ёмкостям 676→732")
for k in ['титул']+hdrs+['(хвост)']:
    if k not in res: continue
    rows=res[k]
    worst=min(rows,key=lambda r:r[1])
    bar=''.join('#' if v<0.35 else ('!' if v<0.5 else ('+' if v<0.7 else '.')) for _,v in rows)
    print(f"{k:10}{worst[1]:7.0%}{worst[0]:7}   {bar}")
