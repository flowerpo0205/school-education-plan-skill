# -*- coding: utf-8 -*-
"""Ⅰ-8 본교 실태 분석을 올해 학교평가 자료 기준으로 바꾼다.
- 다른 hwpx의 표를 통째로 가져와 교육계획의 옛 표 자리에 넣는다(서식은 새 자료 그대로, 글꼴은 굴림·표 9pt로 맞춤).
  표가 쓰는 글자모양·문단모양·테두리를 교육계획 header 목록 맨 끝에 복제하고 번호를 바꿔 단다.
- 추진 성과 표는 교육계획 표를 그대로 두고 보고자료 【4】 내용으로 채운다.
사용: python import_tables.py 입력.hwpx 출력.hwpx 보고자료.hwpx 평가서.hwpx 보고자료.txt [종합의견.txt]
※ 섹션·문단 번호(s0[172] 등)와 표 번호(rep.table(1) 등)는 사례 문서 기준. 학교 문서 지도에 맞게 고친다.
"""
import sys, re, copy, zipfile
from lxml import etree
P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
H = '{http://www.hancom.co.kr/hwpml/2011/head}'
NS = {'hh': H[1:-1], 'hp': P[1:-1]}
src, dst, rep_path, eval_path, rep_txt = sys.argv[1:6]
summary_path = sys.argv[6] if len(sys.argv) > 6 else None

zp = zipfile.ZipFile(src)
head = etree.fromstring(zp.read('Contents/header.xml'))
secs = {s: etree.fromstring(zp.read(f'Contents/section{s}.xml')) for s in (0, 1)}
cpl = head.find('.//hh:charProperties', NS); ppl = head.find('.//hh:paraProperties', NS); bfl = head.find('.//hh:borderFills', NS)
gulim = {}
for ff in head.iterfind('.//hh:fontface', NS):
    for f in ff.iterfind('hh:font', NS):
        if f.get('face') == '굴림': gulim[ff.get('lang').lower()] = f.get('id'); break

class Source:
    def __init__(self, path):
        z = zipfile.ZipFile(path)
        self.head = etree.fromstring(z.read('Contents/header.xml'))
        self.cps = list(self.head.find('.//hh:charProperties', NS))
        self.pps = list(self.head.find('.//hh:paraProperties', NS))
        self.bfs = {b.get('id'): b for b in self.head.find('.//hh:borderFills', NS)}
        self.tables = []
        for n in sorted(x for x in z.namelist() if re.match(r'Contents/section\d+\.xml', x)):
            for tb in etree.fromstring(z.read(n)).iter(P + 'tbl'):
                if not any(a.tag == P + 'tbl' for a in tb.iterancestors()): self.tables.append(tb)
        self.cmap, self.pmap, self.bmap = {}, {}, {}

    def bf(self, bid):
        if bid not in self.bmap:
            c = copy.deepcopy(self.bfs[bid]); nid = str(len(bfl) + 1); c.set('id', nid); bfl.append(c); self.bmap[bid] = nid
        return self.bmap[bid]

    def cp(self, cid):
        if cid not in self.cmap:
            c = copy.deepcopy(self.cps[int(cid)]); nid = str(len(cpl)); c.set('id', nid)
            for l, v in gulim.items(): c.find('hh:fontRef', NS).set(l, v)
            h = int(c.get('height'))
            if 950 <= h <= 1300: c.set('height', '900')
            if c.get('borderFillIDRef'): c.set('borderFillIDRef', self.bf(c.get('borderFillIDRef')))
            cpl.append(c); self.cmap[cid] = nid
        return self.cmap[cid]

    def pp(self, pid):
        if pid not in self.pmap:
            c = copy.deepcopy(self.pps[int(pid)]); nid = str(len(ppl)); c.set('id', nid); c.set('tabPrIDRef', '0')
            hd = c.find('hh:heading', NS)
            if hd is not None: hd.set('type', 'NONE'); hd.set('idRef', '0'); hd.set('level', '0')
            for b in c.iter(H + 'border'): b.set('borderFillIDRef', self.bf(b.get('borderFillIDRef')))
            for ls in c.iter(H + 'lineSpacing'):
                if ls.get('type') == 'PERCENT' and int(ls.get('value')) > 130: ls.set('value', '130')
            ppl.append(c); self.pmap[pid] = nid
        return self.pmap[pid]

    def table(self, k, old_tbl):
        t = copy.deepcopy(self.tables[k])
        for el in t.iter():
            if el.get('borderFillIDRef') and el.tag != H + 'border': el.set('borderFillIDRef', self.bf(el.get('borderFillIDRef')))
            if el.tag == P + 'run' and el.get('charPrIDRef'): el.set('charPrIDRef', self.cp(el.get('charPrIDRef')))
            if el.tag == P + 'p':
                el.set('paraPrIDRef', self.pp(el.get('paraPrIDRef'))); el.set('styleIDRef', '0')
                for la in el.findall(P + 'linesegarray'): el.remove(la)
        # 자리 잡기는 새 표 그대로(쪽 넘김 허용 treatAsChar=0). 옛 표의 글자처럼 취급을 따르면 긴 표가 한 쪽에서 잘린다.
        # 원본 셀 좌우 여백이 0이라 글자가 칸 선에 붙음 → 좌우 510(약 1.8mm)
        t.find(P + 'inMargin').set('left', '510'); t.find(P + 'inMargin').set('right', '510')
        for cm in t.iter(P + 'cellMargin'): cm.set('left', '510'); cm.set('right', '510')
        t.set('id', old_tbl.get('id'))
        return t

rep, ev = Source(rep_path), Source(eval_path)
s0 = [p for p in secs[0] if p.tag == P + 'p']; s1 = [p for p in secs[1] if p.tag == P + 'p']
def tbl_of(p): return p.find('.//' + P + 'tbl')
def text_of(el): return ''.join(t.text or '' for t in el.iter(P + 't'))
def swap(p, newt):
    old = tbl_of(p); old.getparent().replace(old, newt)

# 위치 확인
assert '평가내용' in text_of(s0[172]) and '추진 성과' in text_of(s0[174]) and '학생 설문' in text_of(s0[176])
assert '학부모 설문' in text_of(s0[178]) and '교직원 설문' in text_of(s0[180]) and 'SWOT' in text_of(s1[0])

# 1) 가) 평가지표·평가문항 ← 평가서 서식3-2
swap(s0[173], ev.table(5, tbl_of(s0[173])))
# 나) 영역별 평가 결과 ← 평가서 서식3-1 결과표 (새 제목 문단 + 표 문단)
h = copy.deepcopy(s0[172]); t0 = list(h.iter(P + 't')); t0[0].text = '영역별 평가 결과(4단계 척도)'
for t in t0[1:]: t.text = ''
for la in h.findall(P + 'linesegarray'): h.remove(la)
tp = copy.deepcopy(s0[173]); swap(tp, ev.table(1, tbl_of(s0[173])))
tbl_of(tp).set('id', str(int(tbl_of(s0[173]).get('id')) + 7))
s0[173].addnext(h); h.addnext(tp)
# 학생·학부모·교직원 ← 보고자료 표 1·2·3, SWOT ← 표 4
swap(s0[177], rep.table(1, tbl_of(s0[177])))
swap(s0[179], rep.table(2, tbl_of(s0[179])))
swap(s0[181], rep.table(3, tbl_of(s0[181])))
swap(s1[3], rep.table(4, tbl_of(s1[3])))
secs[1].remove(s1[2])  # 옛 SWOT 도형(글상자·그림)

# 다) 추진 성과 표 채우기 ← 보고자료 【4】 + 서식3-1 종합의견
lines = open(rep_txt, encoding='utf-8').read().split('\n')
a, b = lines.index('【4】 영역별 추진 성과 및 향후 추진계획'), lines.index('【5】 SWOT 분석 및 전략')
areas = []; cur = None; part = None
for ln in lines[a + 1:b]:
    if re.match(r'^Ⅰ|^Ⅱ|^Ⅲ', ln): cur = {'good': [], 'bad': []}; areas.append(cur); continue
    if ln.startswith('【우수'): part = 'good'; continue
    if ln.startswith('【개선'): part = 'bad'; continue
    if ln.startswith('○'): cur[part].append([ln[1:].strip(), []])
    elif ln.startswith('-'): cur[part][-1][1].append(ln[1:].strip())
def items(lst): return [f"{t}: {' '.join(s if s.endswith('.') else s + '.' for s in body)}" for t, body in lst]

def fill_cell(tc, paras):
    ps = [p for p in tc.iter(P + 'p') if p.find('.//' + P + 'p') is None]
    tmpl = ps[-1] if len(ps) > 1 and tc.find(P + 'cellAddr').get('rowAddr') == '4' else ps[0]
    tmpl = copy.deepcopy(ps[0]); parent = ps[0].getparent()
    for p in ps: parent.remove(p)
    for txt in paras:
        p = copy.deepcopy(tmpl); ts = list(p.iter(P + 't'))
        ts[0].text = txt
        for t in ts[1:]: t.text = ''
        for la in p.findall(P + 'linesegarray'): p.remove(la)
        parent.append(p)

tb = tbl_of(s0[175]); cells = {}
for tc in tb.iter(P + 'tc'):
    a_ = tc.find(P + 'cellAddr'); cells[(int(a_.get('rowAddr')), int(a_.get('colAddr')))] = tc
for i, ar in enumerate(areas, start=1):
    fill_cell(cells[(i, 1)], items(ar['good'])); fill_cell(cells[(i, 2)], items(ar['bad']))
if summary_path:  # 종합의견 행: 학교평가서 종합의견을 한 줄에 한 문단으로 적은 텍스트 파일
    fill_cell(cells[(4, 1)], [l.strip() for l in open(summary_path, encoding='utf-8') if l.strip()])
print('영역', len(areas), [len(x['good']) for x in areas], [len(x['bad']) for x in areas])

for l in (cpl, ppl, bfl): l.set('itemCnt', str(len(l)))
print('추가 charPr', len(rep.cmap) + len(ev.cmap), 'paraPr', len(rep.pmap) + len(ev.pmap), 'borderFill', len(rep.bmap) + len(ev.bmap))

def ser(el): return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
    for info in zp.infolist():
        d = zp.read(info.filename)
        if info.filename == 'Contents/header.xml': d = ser(head)
        m = re.match(r'Contents/section(\d)\.xml', info.filename)
        if m and int(m.group(1)) in secs: d = ser(secs[int(m.group(1))])
        zo.writestr(info, d, compress_type=zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED)
