# -*- coding: utf-8 -*-
"""표 셀을 주소(행,열)로 채우고, 필요하면 뒤쪽 행을 지운다.
사용: python table_fill.py 입력.hwpx 출력.hwpx spec.json
spec.json: [{"sec":1, "top":2, "check":"1학기", "cells":{"1,1":"4일", ...}, "keep_rows": null}, ...]
 - check: 표 글 안에 있어야 하는 문자열(엉뚱한 표를 고치지 않도록)
 - keep_rows: 숫자면 그 행 수만 남기고 뒤 행을 지움(rowCnt 고침). 병합 셀이 걸친 표에는 쓰지 말 것.
"""
import sys, re, json, zipfile
from functools import partial
from lxml import etree
from hwpx_lines import set_cell as fill_cell
P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
src, dst, specf = sys.argv[1:4]
spec = json.load(open(specf, encoding='utf-8'))
z = zipfile.ZipFile(src); roots = {}

set_cell = partial(fill_cell, head=etree.fromstring(z.read('Contents/header.xml')))

for s in spec:
    if s['sec'] not in roots: roots[s['sec']] = etree.fromstring(z.read(f"Contents/section{s['sec']}.xml"))
    top = [p for p in roots[s['sec']] if p.tag == P + 'p'][s['top']]
    tbl = top.find('.//' + P + 'tbl')
    if tbl is None or not s['check'] or s['check'] not in ''.join(tbl.itertext()):
        raise ValueError(f"표 확인 실패 (문단 {s['top']})")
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
with zipfile.ZipFile(dst, 'x', zipfile.ZIP_DEFLATED) as zo:
    for info in z.infolist():
        m = re.match(r'Contents/section(\d+)\.xml', info.filename)
        d = ser(roots[int(m.group(1))]) if m and int(m.group(1)) in roots else z.read(info.filename)
        zo.writestr(info, d, compress_type=zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED)
