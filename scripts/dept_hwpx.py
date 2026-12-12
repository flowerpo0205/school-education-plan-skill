# -*- coding: utf-8 -*-
"""부서 배포·수합에 공통으로 쓰는 범위, 압축 파일, 처리 기록."""
import copy
import csv
import hashlib
import json
import re
import zipfile
from lxml import etree as ET

P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
H = '{http://www.hancom.co.kr/hwpml/2011/head}'
HEAD = 'Contents/header.xml'
HPF = 'Contents/content.hpf'
SECTION = re.compile(r'Contents/section(\d+)\.xml')


def sha(path):
    with path.open('rb') as f:
        return hashlib.file_digest(f, 'sha256').hexdigest()


def load(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def dump(path, value):
    with path.open('x', encoding='utf-8') as f:
        json.dump(value, f, ensure_ascii=False, indent=2)


def report(path, header, rows):
    with path.open('x', encoding='utf-8-sig', newline='') as f:
        writer = csv.writer(f)
        writer.writerow(header)
        for row in rows:
            writer.writerow(("'" + str(v) if str(v).lstrip().startswith(('=', '+', '-', '@'))
                              else v) for v in row)


def xml(z, name):
    return ET.fromstring(z.read(name), parser=ET.XMLParser(resolve_entities=False, no_network=True))


def ser(node):
    return ET.tostring(node, xml_declaration=True, encoding='UTF-8', standalone=True)


def read_sections(z, wanted=None):
    return {int(m[1]): xml(z, n) for n in z.namelist() if (m := SECTION.fullmatch(n))
            and (wanted is None or int(m[1]) in wanted)}


def validate(cfg, sections):
    names, ends = set(), {}
    if not cfg.get('departments'):
        raise ValueError('부서 범위를 먼저 지정하세요.')
    for d in sorted(cfg['departments'], key=lambda x: (x['sec'], x['start'])):
        name, sec, lo, hi = (d[k] for k in ('name', 'sec', 'start', 'end'))
        if (not re.fullmatch(r'[가-힣A-Za-z0-9·() _-]{1,48}', name) or name != name.strip()
                or name.casefold() in names or re.fullmatch(r'(?i)con|prn|aux|nul|(?:com|lpt)\d', name)):
            raise ValueError('부서명이 중복되거나 파일 이름으로 쓸 수 없습니다.')
        names.add(name.casefold())
        if (not all(type(v) is int for v in (sec, lo, hi)) or sec not in sections
                or not ends.get(sec, 0) <= lo < hi <= len(sections[sec].findall(P+'p'))):
            raise ValueError(f'{name} 범위가 겹치거나 구역을 벗어납니다.')
        ends[sec] = hi


def scope(sections, d):
    return sections[d['sec']].findall(P+'p')[d['start']:d['end']]


def text(p):
    return ''.join(''.join(t.itertext()) for t in p.iter(P+'t')).strip()


def in_memo(node):
    return any(field.get('type') == 'MEMO' for field in node.iterancestors(P+'fieldBegin'))


def clear_lines(p):
    if p.find('.//'+P+'pic') is None and p.find('.//'+P+'tbl') is None:
        for line in p.findall(P+'linesegarray'):
            p.remove(line)


def pack(path, entries):
    with zipfile.ZipFile(path, 'x', zipfile.ZIP_DEFLATED) as z:
        z.writestr('mimetype', entries['mimetype'], compress_type=zipfile.ZIP_STORED)
        for n, data in entries.items():
            if n != 'mimetype':
                z.writestr(n, data)


def save_book(src, dst, sections, head=None):
    # 수합본에는 부서에서 보낸 첨부물, 매크로, 메타데이터를 복사하지 않는다.
    with zipfile.ZipFile(src) as z:
        data = {n: z.read(n) for n in z.namelist()}
    if head is not None:
        data[HEAD] = ser(head)
    for i, root in sections.items():
        data[f'Contents/section{i}.xml'] = ser(root)
    pack(dst, data)


class ColorStyles:
    """기존 글자 모양은 두고 색만 다른 사본을 목록 끝에 한 번씩 붙인다."""

    def __init__(self, head, color='#FF0000'):
        if not re.fullmatch(r'#[0-9A-Fa-f]{6}', color):
            raise ValueError('표시색은 #FF0000처럼 적으세요.')
        self.color = color.upper()
        self.props = head.find('.//' + H + 'charProperties')
        self.ids = {}

    def marked(self, cid):
        if cid not in self.ids:
            if (self.props is None or not cid.isdigit() or int(cid) >= len(self.props)
                    or self.props[int(cid)].get('id') != cid):
                raise ValueError('글자 모양 번호와 목록 순서를 확인하세요.')
            item = copy.deepcopy(self.props[int(cid)])
            self.ids[cid] = str(len(self.props))
            item.set('id', self.ids[cid])
            item.set('textColor', self.color)
            self.props.append(item)
            self.props.set('itemCnt', str(len(self.props)))
        return self.ids[cid]


def single_section(sections, d):
    src = sections[d['sec']]
    root = ET.Element(src.tag, attrib=src.attrib, nsmap=src.nsmap)
    root.extend(copy.deepcopy(p) for p in scope(sections, d))
    # 원문 0번 문단에는 다른 장의 글·그림이 있을 수 있다. 용지·단 설정만 이식한다.
    if d['start']:
        sp = src.find('.//'+P+'secPr')
        if sp is None or root.find('.//'+P+'secPr') is not None:
            raise ValueError('구역 설정 위치를 확인하세요.')
        run = ET.Element(P+'run', charPrIDRef=sp.getparent().get('charPrIDRef', '0'))
        run.append(copy.deepcopy(sp))
        col = src.find('.//'+P+'colPr')
        if col is not None and root[0].find('.//'+P+'colPr') is None:
            ET.SubElement(run, P+'ctrl').append(copy.deepcopy(col))
        root[0].insert(0, run)
    root[0].set('pageBreak', '0')
    if not text(root[-1]) and root[-1].find('.//'+P+'pic') is None:
        root[-1].set('pageBreak', '0')
    return root


def clean_resources(head, section):
    # 쓰지 않는 배경 그림은 머리말의 서식 번호를 유지한 채 참조만 끊는다.
    fills = {n.get('borderFillIDRef') for n in section.iter()}
    bullets = set()
    for tag, attr in [('charPr', 'charPrIDRef'), ('paraPr', 'paraPrIDRef')]:
        ids = {n.get(attr) for n in section.iter()}
        for item in head.iter(H+tag):
            if item.get('id') in ids:
                fills.update(n.get('borderFillIDRef') for n in item.iter())
                bullets.update(n.get('idRef') for n in item.iter(H+'heading') if n.get('type') == 'BULLET')
    for f in head.iter(H+'borderFill'):
        if f.get('id') not in fills:
            for brush in f.findall('{*}fillBrush'):
                if brush.find('.//{*}img') is not None:
                    f.remove(brush)
    for bullet in head.iter(H+'bullet'):
        if bullet.get('id') not in bullets and bullet.get('binaryItemIDRef'):
            bullet.set('binaryItemIDRef', '')
            bullet.set('useImage', '0')
    return {n.get('binaryItemIDRef') for tree in (head, section) for n in tree.iter()
            if n.get('binaryItemIDRef')}


def save_part(z, dst, root):
    head = xml(z, HEAD)
    head.set('secCnt', '1')
    if head.find('.//'+H+'trackChangeAuthor') is not None:
        raise ValueError('변경 기록과 작성자를 정리한 작업본을 사용하세요.')
    used = clean_resources(head, root)
    data = {n: z.read(n) for n in ('mimetype', 'version.xml', 'META-INF/manifest.xml') if n in z.namelist()}
    data[HEAD] = ser(head)
    data['Contents/section0.xml'] = ser(root)
    hpf = xml(z, HPF)
    for e in hpf.findall('.//{*}metadata/*'):
        if ET.QName(e).localname != 'language':
            e.text = ''
    removed = set()
    for item in hpf.findall('.//{*}manifest/{*}item'):
        href = item.get('href', '')
        if href in (HEAD, 'Contents/section0.xml', 'settings.xml'):
            continue
        if item.get('id') in used and href.startswith('BinData/') and '..' not in href:
            data[href] = z.read(href)
            used.remove(item.get('id'))
        else:
            removed.add(item.get('id'))
            item.getparent().remove(item)
    if used or not hpf.findall('.//{*}item[@href="Contents/section0.xml"]'):
        raise ValueError('그림 또는 구역 연결을 확인하세요.')
    for item in hpf.findall('.//{*}spine/{*}itemref'):
        if item.get('idref') in removed:
            item.getparent().remove(item)
    data[HPF] = ser(hpf)
    if 'settings.xml' in z.namelist():
        settings = xml(z, 'settings.xml')
        for pos in settings.iter('{*}CaretPosition'):
            pos.attrib.update(dict(listIDRef='0', paraIDRef='0', pos='0'))
        data['settings.xml'] = ser(settings)
    for name in ('META-INF/container.rdf', 'META-INF/container.xml'):
        if name in z.namelist():
            tree = xml(z, name)
            for e in list(tree.iter()):
                if any(v.startswith(('Preview/', 'BinData/', 'Contents/section')) and v not in data
                       for v in e.attrib.values()):
                    target = e.getparent() if ET.QName(e).localname == 'hasPart' else e
                    target.getparent().remove(target)
            data[name] = ser(tree)
    pack(dst, data)
