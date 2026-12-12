# -*- coding: utf-8 -*-
"""교육계획 hwpx 서식 통일 (시범).
사용: python normalize.py 원본.hwpx 결과.hwpx 섹션번호 시작문단[:끝문단] [섹션 ...]
규칙
 - 14pt 이상(제목)은 건드리지 않음
 - 글꼴: 모두 굴림
 - 본문(표 밖): 10~12pt -> 11pt, 줄간격 PERCENT -> 160
 - 표 안: 9.5~13pt -> 9pt, 줄간격 PERCENT 130 초과 -> 130 (작은 글자는 유지)
 - charPr/paraPr 는 복제해서 목록 맨 끝에 추가 (한글은 위치로 참조)
 - 바뀐 문단의 linesegarray 제거 (그림 문단 제외)
 - 글상자(drawText) 안 문단은 제외: 고정 크기라 글씨가 커지면 잘림
"""
import sys, zipfile, copy, collections
from lxml import etree

NS = {'hh': 'http://www.hancom.co.kr/hwpml/2011/head',
      'hp': 'http://www.hancom.co.kr/hwpml/2011/paragraph'}
HH = '{%s}' % NS['hh']; HP = '{%s}' % NS['hp']
LANGS = ['HANGUL', 'LATIN', 'HANJA', 'JAPANESE', 'OTHER', 'SYMBOL', 'USER']
TARGET_FONT = '굴림'
BODY_SIZE, TABLE_SIZE = 1100, 900
BODY_LS, TABLE_LS_MAX = 160, 130

src, dst = sys.argv[1], sys.argv[2]
scopes = []  # (section, start, end)
args = sys.argv[3:]
for i in range(0, len(args), 2):
    a, b = args[i + 1].split(':') if ':' in args[i + 1] else (args[i + 1], None)
    scopes.append((int(args[i]), int(a), int(b) if b else None))

zin = zipfile.ZipFile(src)
head = etree.fromstring(zin.read('Contents/header.xml'))

# 언어별 굴림 id
target_ids = {}
for ff in head.iterfind('.//hh:fontface', NS):
    for f in ff.iterfind('hh:font', NS):
        if f.get('face') == TARGET_FONT:
            target_ids[ff.get('lang').lower()] = f.get('id'); break
print('굴림 ids', target_ids)

cpl = head.find('.//hh:charProperties', NS); ppl = head.find('.//hh:paraProperties', NS)
cps = list(cpl); pps = list(ppl)
cp_new, pp_new = {}, {}

def clone_cp(cid, height):
    key = (cid, height)
    if key in cp_new: return cp_new[key]
    orig = cps[int(cid)]
    fr = orig.find('hh:fontRef', NS)
    same = int(orig.get('height')) == height and all(fr.get(l) == v for l, v in target_ids.items())
    if same:
        cp_new[key] = cid; return cid
    c = copy.deepcopy(orig); nid = str(len(cpl)); c.set('id', nid); c.set('height', str(height))
    for l, v in target_ids.items(): c.find('hh:fontRef', NS).set(l, v)
    cpl.append(c); cp_new[key] = nid; return nid

def clone_pp(pid, rule):
    key = (pid, rule)
    if key in pp_new: return pp_new[key]
    orig = pps[int(pid)]
    lss = orig.findall('.//hh:lineSpacing', NS)
    def target(v):
        v = int(v)
        return BODY_LS if rule == 'body' else min(v, TABLE_LS_MAX)
    if not lss or any(ls.get('type') != 'PERCENT' for ls in lss) or all(target(ls.get('value')) == int(ls.get('value')) for ls in lss):
        pp_new[key] = pid; return pid
    c = copy.deepcopy(orig); nid = str(len(ppl)); c.set('id', nid)
    for ls in c.findall('.//hh:lineSpacing', NS): ls.set('value', str(target(ls.get('value'))))
    ppl.append(c); pp_new[key] = nid; return nid

stats = collections.Counter()
sections = {}
for sec, start, end in scopes:
    name = f'Contents/section{sec}.xml'
    root = sections.get(name)
    if root is None:
        root = sections[name] = etree.fromstring(zin.read(name))
    tops = [p for p in root if p.tag == HP + 'p'][start:end]
    for top in tops:
        for p in top.iter(HP + 'p'):
            anc = [a.tag for a in p.iterancestors()]
            if HP + 'header' in anc or HP + 'footer' in anc:
                stats['skip_header_footer'] += 1; continue
            if HP + 'drawText' in anc:  # 글상자(크기 고정)는 넘치면 잘리므로 건드리지 않음
                stats['skip_textbox'] += 1; continue
            in_tbl = HP + 'tbl' in anc
            changed = False; sizes = []
            for r in p.iterfind('hp:run', NS):
                cid = r.get('charPrIDRef')
                if cid is None: continue
                h = int(cps[int(cid)].get('height'))
                sizes.append(h)
                if h >= 1400: continue
                if in_tbl: nh = TABLE_SIZE if 950 <= h <= 1300 else h
                else: nh = BODY_SIZE if 1000 <= h <= 1200 else h
                nid = clone_cp(cid, nh)
                if nid != cid:
                    r.set('charPrIDRef', nid); changed = True; stats['run'] += 1
            if sizes and max(sizes) < 1400:
                pid = p.get('paraPrIDRef'); npid = clone_pp(pid, 'table' if in_tbl else 'body')
                if npid != pid:
                    p.set('paraPrIDRef', npid); changed = True; stats['para_ls'] += 1
            has_pic = p.find('.//hp:pic', NS) is not None or p.find('.//hp:tbl', NS) is not None
            if changed and not has_pic:
                for la in p.findall('hp:linesegarray', NS): p.remove(la); stats['lineseg_removed'] += 1
cpl.set('itemCnt', str(len(cpl))); ppl.set('itemCnt', str(len(ppl)))
print(dict(stats), '새 charPr', len(cpl) - len(cps), '새 paraPr', len(ppl) - len(pps))

def ser(el):
    return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)

with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
    for info in zin.infolist():
        data = zin.read(info.filename)
        if info.filename == 'Contents/header.xml': data = ser(head)
        elif info.filename in sections: data = ser(sections[info.filename])
        if info.filename == 'mimetype':
            zout.writestr(info, data, compress_type=zipfile.ZIP_STORED)
        else:
            zout.writestr(info.filename, data, compress_type=zipfile.ZIP_DEFLATED)
print('saved', dst)
