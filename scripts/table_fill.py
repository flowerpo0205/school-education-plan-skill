# -*- coding: utf-8 -*-
"""표 셀을 주소(행,열)로 채우고, 필요하면 뒤쪽 행을 지운다.
사용: python table_fill.py 입력.hwpx 출력.hwpx spec.json
spec.json: [{"sec":2, "top":394, "check":"1학기", "cells":{"1,1":"22일", ...}, "keep_rows": null}, ...]
 - check: 표 글 안에 있어야 하는 문자열(엉뚱한 표를 고치지 않도록)
 - keep_rows: 숫자면 그 행 수만 남기고 뒤 행을 지움(rowCnt 고침). 병합 셀이 걸친 표에는 쓰지 말 것.
"""
import sys, re, json, zipfile
from lxml import etree
P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
src, dst, specf = sys.argv[1:4]
spec = json.load(open(specf, encoding='utf-8'))
z = zipfile.ZipFile(src); roots = {}

def set_cell(tc, text):
    ps = [p for p in tc.iter(P + 'p') if p.find('.//' + P + 'p') is None]
    ts = list(ps[0].iter(P + 't'))
    if not ts:  # 빈 셀: run에 t를 만든다
        run = ps[0].find(P + 'run'); t = etree.SubElement(run, P + 't'); ts = [t]
    ts[0].text = text
    for t in ts[1:]: t.text = ''
    for p in ps[1:]: p.getparent().remove(p)
    for la in ps[0].findall(P + 'linesegarray'): ps[0].remove(la)

for s in spec:
    if s['sec'] not in roots: roots[s['sec']] = etree.fromstring(z.read(f"Contents/section{s['sec']}.xml"))
    top = [p for p in roots[s['sec']] if p.tag == P + 'p'][s['top']]
    tbl = top.find('.//' + P + 'tbl')
    assert s['check'] in ''.join(t.text or '' for t in tbl.iter(P + 't')), ('표 확인 실패', s['top'])
    addr = {}
    for tc in tbl.iter(P + 'tc'):
        if tc.getparent().getparent() is not tbl: continue  # 표 안의 표 제외
        a = tc.find(P + 'cellAddr'); addr[f"{a.get('rowAddr')},{a.get('colAddr')}"] = tc
    for k, v in s['cells'].items(): set_cell(addr[k], v)
    if s.get('keep_rows'):
        trs = tbl.findall(P + 'tr')
        for tr in trs[s['keep_rows']:]: tbl.remove(tr)
        tbl.set('rowCnt', str(s['keep_rows']))
    print('표', s['top'], '셀', len(s['cells']), '행', tbl.get('rowCnt'))

def ser(el): return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
    for info in z.infolist():
        m = re.match(r'Contents/section(\d)\.xml', info.filename)
        d = ser(roots[int(m.group(1))]) if m and int(m.group(1)) in roots else z.read(info.filename)
        zo.writestr(info, d, compress_type=zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED)
