# -*- coding: utf-8 -*-
"""문서 속 모든 연도 표기(20xx)를 위치·앞뒤 문맥·쪽과 함께 뽑는다.
사용: python year_scan.py 문서.hwpx 문서.pdf years.json [docmap.json]
- docmap.json(선택): 장 경계. examples/docmap.json 참고.
- 번호(i)는 year_plan.py·year_apply.py가 같은 순서로 쓴다. 문서를 고친 뒤에는 다시 스캔할 것.
"""
import sys, re, zipfile, json, fitz
from lxml import etree
P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
YEAR = re.compile(r'20[2-4]\d')
hwpx, pdf, out = sys.argv[1:4]
chapters = json.load(open(sys.argv[4], encoding='utf-8'))['chapters'] if len(sys.argv) > 4 else [[0, 0, '전체', 1]]

z = zipfile.ZipFile(hwpx)
pages = [re.sub(r'\s', '', p.get_text()) for p in fitz.open(pdf)]
secs = sorted(int(m.group(1)) for n in z.namelist() for m in [re.match(r'Contents/section(\d+)\.xml', n)] if m)

def chap(s, i):
    cur = chapters[0]
    for c in chapters:
        if (s, i) >= (c[0], c[1]): cur = c
    return cur

rows = []
for s in secs:
    root = etree.fromstring(z.read(f'Contents/section{s}.xml'))
    for ti, top in enumerate(p for p in root if p.tag == P + 'p'):
        for p in top.iter(P + 'p'):
            if p.find('.//' + P + 'p') is not None: continue
            t = ''.join(x.text or '' for x in p.iter(P + 't'))
            for m in YEAR.finditer(t):
                c = chap(s, ti)
                key = re.sub(r'\s', '', t[max(0, m.start() - 8):m.end() + 12])
                pg = next((n + 1 for n in range(c[3] - 1, len(pages)) if key in pages[n]), None)
                rows.append(dict(i=len(rows), sec=s, top=ti, chap=c[2], year=m.group(0),
                                 ctx=t[max(0, m.start() - 25):m.end() + 30].strip(), page=pg,
                                 tbl=any(a.tag == P + 'tbl' for a in p.iterancestors())))
json.dump(rows, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=0)
print(len(rows), '곳')
