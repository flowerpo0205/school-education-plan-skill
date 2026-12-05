# -*- coding: utf-8 -*-
"""문단 통째 고치기: 문단 전체 글이 old와 같으면 첫 조각에 new를 넣고 나머지 조각은 비움. linesegarray 제거."""
import sys, zipfile, re
from lxml import etree
P='{http://www.hancom.co.kr/hwpml/2011/paragraph}'
src, dst = sys.argv[1:3]
FIX = [
 ('2018-150호', lambda t: t.replace('초중등학교 교육과정(교육부 고시 제2018-150호, 2018.4.19.), 서울특별시 초등학교 교육과정 편성 운영 지침(서울특별시교육청 고시 제2016-9호, 2016.12.15.), 2026 서울시교육청 주요 업무 계획, 2026 동부교육지원청',
                                   '초·중등학교 교육과정(교육부 고시 제2022-33호), 서울특별시 초등학교 교육과정 편성·운영 지침, 2027 서울시교육청 주요 업무 계획, 2027 동부교육지원청')),
 ('2025년부터 시작하여', lambda t: t.replace('총론 및 각론은 2025년부터 시작하여 2026년은 1~6학년 모두 적용한다.', '총론 및 각론을 1~6학년 모두 적용한다.')),
 ('2015 개정교육과정에 따라', lambda t: t.replace('2015 개정교육과정에 따라', '2022 개정 교육과정에 따라')),
]
z=zipfile.ZipFile(src); secs={}; log=[]
for s in range(4):
    root=etree.fromstring(z.read(f'Contents/section{s}.xml')); secs[s]=root
    for p in root.iter(P+'p'):
        if p.find('.//'+P+'p') is not None: continue
        ts=list(p.iter(P+'t')); full=''.join(t.text or '' for t in ts)
        for key, fn in FIX:
            if key in full:
                new=fn(full); assert new!=full, key
                ts[0].text=new
                for t in ts[1:]: t.text=''
                for la in p.findall(P+'linesegarray'): p.remove(la)
                log.append((s, key, new[:90]))
for l in log: print(l)
assert len(log)==3
def ser(el): return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as zo:
    for info in z.infolist():
        d=z.read(info.filename); m=re.match(r'Contents/section(\d)\.xml',info.filename)
        if m: d=ser(secs[int(m.group(1))])
        zo.writestr(info,d,compress_type=zipfile.ZIP_STORED if info.filename=='mimetype' else zipfile.ZIP_DEFLATED)
