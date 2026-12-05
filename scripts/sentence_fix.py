# -*- coding: utf-8 -*-
"""문장 고치기: 문단 전체 글에서 old를 new로 바꾸고, 문단 글을 첫 조각에 모은 뒤 linesegarray를 지운다.
run이 여러 조각으로 쪼개진 문장도 고칠 수 있다(조각마다 글자 모양이 다르면 첫 조각 모양이 된다).
사용: python sentence_fix.py 입력.hwpx 출력.hwpx fixes.json
fixes.json: [{"old": "교육부 고시 제2015-74호", "new": "교육부 고시 제2022-33호"}, ...]  (examples/fixes.json)
- old가 한 번도 안 나오면 경고를 낸다. 확인 안 된 고시 번호는 지어내지 말고 빼 둔다.
"""
import sys, zipfile, re, json
from lxml import etree
P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
src, dst, fx = sys.argv[1:4]
fixes = json.load(open(fx, encoding='utf-8'))
z = zipfile.ZipFile(src); secs = {}; hits = {f['old']: 0 for f in fixes}
for n in sorted(x for x in z.namelist() if re.match(r'Contents/section\d+\.xml', x)):
    root = etree.fromstring(z.read(n)); secs[n] = root
    for p in root.iter(P + 'p'):
        if p.find('.//' + P + 'p') is not None: continue
        ts = list(p.iter(P + 't'))
        if not ts: continue
        full = ''.join(t.text or '' for t in ts); new = full
        for f in fixes:
            if f['old'] in new: new = new.replace(f['old'], f['new']); hits[f['old']] += 1
        if new != full:
            ts[0].text = new
            for t in ts[1:]: t.text = ''
            for la in p.findall(P + 'linesegarray'): p.remove(la)
            print('고침:', new[:80])
for k, v in hits.items():
    if not v: print('경고: 못 찾음 →', k)
def ser(el): return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
    for info in z.infolist():
        d = ser(secs[info.filename]) if info.filename in secs else z.read(info.filename)
        zo.writestr(info, d, compress_type=zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED)
