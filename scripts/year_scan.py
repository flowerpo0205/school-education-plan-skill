# -*- coding: utf-8 -*-
import sys, re, zipfile, json, fitz
from lxml import etree
P='{http://www.hancom.co.kr/hwpml/2011/paragraph}'
hwpx, pdf, out = sys.argv[1:4]
z=zipfile.ZipFile(hwpx)
pages=[re.sub(r'\s','',p.get_text()) for p in fitz.open(pdf)]
# 장 경계 (section, top index) -> 이름
BOUNDS=[(0,0,'표지·차례'),(0,80,'Ⅰ'),(2,8,'Ⅱ'),(2,244,'Ⅲ'),(3,16,'Ⅳ'),(3,129,'Ⅴ'),(3,3273,'부록')]
def chap(s,i):
    name='표지·차례'
    for bs,bi,n in BOUNDS:
        if (s,i)>=(bs,bi): name=n
    return name
rows=[]
for s in range(4):
    root=etree.fromstring(z.read(f'Contents/section{s}.xml'))
    tops=[p for p in root if p.tag==P+'p']
    for ti,top in enumerate(tops):
        for p in top.iter(P+'p'):
            if p.find('.//'+P+'p') is not None: continue
            t=''.join(x.text or '' for x in p.iter(P+'t'))
            for m in re.finditer(r'20(2[4-8])', t):
                ctx=t[max(0,m.start()-25):m.end()+30]
                key=re.sub(r'\s','',t[max(0,m.start()-6):m.end()+8])
                pg=next((i+1 for i,pt in enumerate(pages) if key and key in pt), None)
                rows.append(dict(sec=s, top=ti, chap=chap(s,ti), year=m.group(0), ctx=ctx.strip(), page=pg,
                                 tbl=any(a.tag==P+'tbl' for a in p.iterancestors())))
json.dump(rows, open(out,'w',encoding='utf-8'), ensure_ascii=False, indent=0)
print(len(rows))
