# -*- coding: utf-8 -*-
"""다른 hwpx(학교평가서, 설문 보고자료 등)의 표를 통째로 가져와 교육계획의 옛 표 자리에 넣는다.
- 표가 쓰는 글자모양·문단모양·테두리를 교육계획 header 목록 맨 끝에 복제하고 번호를 다시 단다.
- 글꼴은 교육계획 기준 글꼴로, 9.5~13pt 글자는 표 기준 크기로, 줄간격은 상한으로 맞춘다.
- 위치 설정은 새 표 그대로 둔다(treatAsChar=0이라 긴 표도 쪽을 넘어감). 셀 좌우 여백을 넣는다.
사용: python import_tables.py 입력.hwpx 출력.hwpx imports.json   (examples/imports.json)
imports.json
  sources: {"이름": "경로.hwpx"}  · 표 번호는 그 문서의 바깥 표 순서(0부터)
  swap:    [{"sec":0,"top":4,"src":"평가서","table":0}]            옛 표를 새 표로 바꿈
  insert:  [{"after":[0,4],"heading_from":[0,3],"heading":"새 소제목","container_from":[0,4],"src":"평가서","table":1}]
  delete:  [[0,7]]                                                   최상위 문단 삭제(옛 도형 등)
번호는 모두 고치기 전 문서 기준. 가져온 뒤 col_widths.py로 칸 너비를, PDF로 모양을 확인한다.
"""
import sys, re, copy, json, zipfile
from lxml import etree
from hwpx_lines import clear_lines, replace_plain_paragraph
P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
H = '{http://www.hancom.co.kr/hwpml/2011/head}'
NS = {'hh': H[1:-1]}
src, dst, cfgf = sys.argv[1:4]
cfg = json.load(open(cfgf, encoding='utf-8'))
FONT, PT, LS, MARGIN = cfg.get('font', '굴림'), int(cfg.get('table_pt', 9) * 100), cfg.get('max_line', 130), str(cfg.get('cell_lr_margin', 510))

zp = zipfile.ZipFile(src)
head = etree.fromstring(zp.read('Contents/header.xml'))
secs = {int(re.search(r'(\d+)', n).group(1)): etree.fromstring(zp.read(n))
        for n in zp.namelist() if re.match(r'Contents/section\d+\.xml', n)}
tops = {s: [p for p in r if p.tag == P + 'p'] for s, r in secs.items()}
cpl, ppl, bfl = (head.find(f'.//hh:{k}', NS) for k in ('charProperties', 'paraProperties', 'borderFills'))
font_ids = {}
for ff in head.iterfind('.//hh:fontface', NS):
    for f in ff.iterfind('hh:font', NS):
        if f.get('face') == FONT: font_ids[ff.get('lang').lower()] = f.get('id'); break

class Source:
    def __init__(self, path):
        z = zipfile.ZipFile(path); h = etree.fromstring(z.read('Contents/header.xml'))
        self.cps = list(h.find('.//hh:charProperties', NS)); self.pps = list(h.find('.//hh:paraProperties', NS))
        self.bfs = {b.get('id'): b for b in h.find('.//hh:borderFills', NS)}
        self.tables = [tb for n in sorted(x for x in z.namelist() if re.match(r'Contents/section\d+\.xml', x))
                       for tb in etree.fromstring(z.read(n)).iter(P + 'tbl')
                       if not any(a.tag == P + 'tbl' for a in tb.iterancestors())]
        self.cmap, self.pmap, self.bmap = {}, {}, {}
    def bf(self, bid):
        if bid not in self.bmap:
            c = copy.deepcopy(self.bfs[bid]); nid = str(len(bfl) + 1); c.set('id', nid); bfl.append(c); self.bmap[bid] = nid
        return self.bmap[bid]
    def cp(self, cid):
        if cid not in self.cmap:
            c = copy.deepcopy(self.cps[int(cid)]); nid = str(len(cpl)); c.set('id', nid)
            for l, v in font_ids.items(): c.find('hh:fontRef', NS).set(l, v)
            if 950 <= int(c.get('height')) <= 1300: c.set('height', str(PT))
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
                if ls.get('type') == 'PERCENT' and int(ls.get('value')) > LS: ls.set('value', str(LS))
            ppl.append(c); self.pmap[pid] = nid
        return self.pmap[pid]
    def table(self, k, table_id):
        t = copy.deepcopy(self.tables[k])
        for el in t.iter():
            if el.get('borderFillIDRef'): el.set('borderFillIDRef', self.bf(el.get('borderFillIDRef')))
            if el.tag == P + 'run' and el.get('charPrIDRef'): el.set('charPrIDRef', self.cp(el.get('charPrIDRef')))
            if el.tag == P + 'p':
                el.set('paraPrIDRef', self.pp(el.get('paraPrIDRef'))); el.set('styleIDRef', '0')
        t.find(P + 'inMargin').set('left', MARGIN); t.find(P + 'inMargin').set('right', MARGIN)
        for cm in t.iter(P + 'cellMargin'): cm.set('left', MARGIN); cm.set('right', MARGIN)
        for p in t.iter(P + 'p'):
            clear_lines(p, head)
        t.set('id', str(table_id))
        return t

srcs = {k: Source(v) for k, v in cfg['sources'].items()}
next_id = [1900000000]
def new_id(): next_id[0] += 1; return next_id[0]
def tbl_of(p): return p.find('.//' + P + 'tbl')
def swap(p, newt):
    old = tbl_of(p)
    owner = next(old.iterancestors(P+'p'))
    old.getparent().replace(old, newt)
    clear_lines(owner, head)
def at(pair): return tops[pair[0]][pair[1]]

# 번호는 고치기 전 기준이므로 요소를 먼저 집어 둔다
jobs_swap = [(at([j['sec'], j['top']]), j) for j in cfg.get('swap', [])]
jobs_ins = [(at(j['after']), at(j['heading_from']), at(j['container_from']), j) for j in cfg.get('insert', [])]
jobs_del = [at(d) for d in cfg.get('delete', [])]
for p, j in jobs_swap:
    swap(p, srcs[j['src']].table(j['table'], new_id())); print('바꿈', j)
for after, hfrom, cfrom, j in jobs_ins:
    h = copy.deepcopy(hfrom)
    replace_plain_paragraph(h, j['heading'], head)
    c = copy.deepcopy(cfrom); swap(c, srcs[j['src']].table(j['table'], new_id()))
    after.addnext(h); h.addnext(c); print('넣음', j['heading'])
for p in jobs_del: p.getparent().remove(p); print('삭제 문단 1')
for l in (cpl, ppl, bfl): l.set('itemCnt', str(len(l)))

def ser(el): return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(dst, 'x', zipfile.ZIP_DEFLATED) as zo:
    for info in zp.infolist():
        d = zp.read(info.filename)
        if info.filename == 'Contents/header.xml': d = ser(head)
        m = re.match(r'Contents/section(\d+)\.xml', info.filename)
        if m: d = ser(secs[int(m.group(1))])
        zo.writestr(info, d, compress_type=zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED)
print('saved', dst)
