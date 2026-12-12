# -*- coding: utf-8 -*-
"""표 칸 너비 다시 나누기. 사용: python col_widths.py 입력 출력 섹션 최상위문단 w0,w1,...  (병합 셀은 합으로)"""
import sys, re, zipfile
from lxml import etree
from hwpx_lines import clear_lines
P='{http://www.hancom.co.kr/hwpml/2011/paragraph}'
src,dst,sec,top,ws=sys.argv[1],sys.argv[2],int(sys.argv[3]),int(sys.argv[4]),[int(x) for x in sys.argv[5].split(',')]
z=zipfile.ZipFile(src); root=etree.fromstring(z.read(f'Contents/section{sec}.xml'))
head=etree.fromstring(z.read('Contents/header.xml'))
tb=[p for p in root if p.tag==P+'p'][top].find('.//'+P+'tbl')
assert int(tb.get('colCnt'))==len(ws)
for tc in tb.findall(P+'tr/'+P+'tc'):
    c=int(tc.find(P+'cellAddr').get('colAddr')); n=int(tc.find(P+'cellSpan').get('colSpan'))
    tc.find(P+'cellSz').set('width',str(sum(ws[c:c+n])))
    for p in tc.findall(P+'subList/'+P+'p'):
        clear_lines(p, head)
tb.find(P+'sz').set('width',str(sum(ws)))
clear_lines(next(tb.iterancestors(P+'p')), head)
def ser(el): return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(dst,'x',zipfile.ZIP_DEFLATED) as zo:
    for info in z.infolist():
        d=ser(root) if info.filename==f'Contents/section{sec}.xml' else z.read(info.filename)
        zo.writestr(info,d,compress_type=zipfile.ZIP_STORED if info.filename=='mimetype' else zipfile.ZIP_DEFLATED)
print('ok', sum(ws))
