# -*- coding: utf-8 -*-
"""year_plan.json대로 연도 표기를 바꾼다. 순회 순서는 year_scan.py와 같다.
- '날짜 확인' 항목은 그 글자가 든 run을 빨간색으로 칠한다(charPr 복제, 목록 맨 끝 추가).
- extra: [섹션, 최상위문단, 옛값, 새값] — 스캔 범위 밖 값 추가 치환(예: 여러 해 계획 표의 마지막 열).
- 한 단어가 run 두 개로 쪼개진 곳은 '못 찾음'으로 출력된다. 손으로 처리할 것.
사용: python year_apply.py 입력.hwpx 출력.hwpx [year_plan.json]
"""
import sys, re, json, zipfile, copy
from lxml import etree
P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
NS = {'hh': 'http://www.hancom.co.kr/hwpml/2011/head'}
YEAR = re.compile(r'20[2-4]\d')
src, dst = sys.argv[1:3]
plan = json.load(open(sys.argv[3] if len(sys.argv) > 3 else 'year_plan.json', encoding='utf-8'))
items, extra = plan['items'], plan.get('extra', [])

z = zipfile.ZipFile(src)
head = etree.fromstring(z.read('Contents/header.xml'))
cpl = head.find('.//hh:charProperties', NS); red = {}
def red_of(cid):
    if cid not in red:
        c = copy.deepcopy(cpl[int(cid)]); nid = str(len(cpl)); c.set('id', nid); c.set('textColor', '#FF0000')
        cpl.append(c); red[cid] = nid
    return red[cid]

secs = {}; idx = 0; done = 0; colored = 0; miss = []
for n in sorted(x for x in z.namelist() if re.match(r'Contents/section\d+\.xml', x)):
    s = int(re.search(r'(\d+)', n).group(1))
    root = etree.fromstring(z.read(n)); secs[s] = root
    for ti, top in enumerate(p for p in root if p.tag == P + 'p'):
        for p in top.iter(P + 'p'):
            if p.find('.//' + P + 'p') is not None: continue
            ts = list(p.iter(P + 't')); spans = []; pos = 0
            for t in ts:
                k = len(t.text or ''); spans.append((pos, pos + k, t)); pos += k
            full = ''.join(t.text or '' for t in ts)
            for m in YEAR.finditer(full):
                o = items[idx]; idx += 1
                assert o['old'] == m.group(0), ('스캔 이후 문서가 바뀜. 다시 스캔할 것', o)
                if o['new'] == o['old'] and o['cat'] != '날짜 확인': continue
                hit = next(((a, t) for a, b, t in spans if a <= m.start() and m.end() <= b), None)
                if not hit: miss.append(o['i']); continue
                a, t = hit; k = m.start() - a
                t.text = t.text[:k] + o['new'] + t.text[k + 4:]; done += 1
                if o['cat'] == '날짜 확인' and t.getparent().tag == P + 'run':
                    run = t.getparent(); run.set('charPrIDRef', red_of(run.get('charPrIDRef'))); colored += 1
        for es, eti, old, new in extra:
            if es == s and eti == ti:
                for t in top.iter(P + 't'):
                    if t.text and old in t.text: t.text = t.text.replace(old, new); done += 1
assert idx == len(items), (idx, len(items))
cpl.set('itemCnt', str(len(cpl)))
print('바꿈', done, '빨간색 run', colored, '못 찾음(손으로 처리)', miss)

def ser(el): return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
    for info in z.infolist():
        d = z.read(info.filename)
        if info.filename == 'Contents/header.xml': d = ser(head)
        m = re.match(r'Contents/section(\d+)\.xml', info.filename)
        if m: d = ser(secs[int(m.group(1))])
        zo.writestr(info, d, compress_type=zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED)
print('saved', dst)
