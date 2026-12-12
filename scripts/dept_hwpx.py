# -*- coding: utf-8 -*-
"""부서 배포·수합에 공통으로 쓰는 범위, 압축 파일, 처리 기록."""
import copy
import csv
import hashlib
import json
import re
import zipfile
from lxml import etree as ET
from dept_ranges import scope, validate
from hwpx_lines import clear_lines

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


def text(p):
    return ''.join(''.join(t.itertext()) for t in p.iter(P+'t')).strip()


def in_memo(node):
    return any(field.get('type') == 'MEMO' for field in node.iterancestors(P+'fieldBegin'))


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
        self.head = head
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


def single_section(sections, d, head=None):
    src = sections[d['sec']]
    root = ET.Element(src.tag, attrib=src.attrib, nsmap=src.nsmap)
    root.extend(copy.deepcopy(p) for p in scope(sections, d))
    # 원문 0번 문단에는 다른 장의 글·그림이 있을 수 있다. 용지·단 설정만 이식한다.
    if d['start']:
        source_first = src.find(P+'p')
        sp = source_first.find(P+'run/'+P+'secPr')
        if sp is None or root.find(P+'p/'+P+'run/'+P+'secPr') is not None:
            raise ValueError('구역 설정 위치를 확인하세요.')
        run = ET.Element(P+'run', charPrIDRef=sp.getparent().get('charPrIDRef', '0'))
        run.append(copy.deepcopy(sp))
        # 표 안의 문단과 글상자도 자체 단을 가진다. 양쪽 첫 문단의 직속 제어만 비교한다.
        col_path = P+'run/'+P+'ctrl/'+P+'colPr'
        col = source_first.find(col_path)
        if col is not None and root[0].find(col_path) is None:
            ET.SubElement(run, P+'ctrl').append(copy.deepcopy(col))
        root[0].insert(0, run)
        # 새 구역·단 제어가 첫 문단 글자 앞에 들어가면 둘째 줄 이후의 위치도 달라진다.
        if any(''.join(t.itertext()) for t in root[0].findall(P+'run/'+P+'t')):
            clear_lines(root[0], head)
    root[0].set('pageBreak', '0')
    if not text(root[-1]) and root[-1].find('.//'+P+'pic') is None:
        root[-1].set('pageBreak', '0')
    return root


def clean_resources(head, sections):
    # 쓰지 않는 배경 그림은 머리말의 서식 번호를 유지한 채 참조만 끊는다.
    fills = {n.get('borderFillIDRef') for section in sections for n in section.iter()}
    bullets = set()
    for tag, attr in [('charPr', 'charPrIDRef'), ('paraPr', 'paraPrIDRef')]:
        ids = {n.get(attr) for section in sections for n in section.iter()}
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
    return {n.get('binaryItemIDRef') for tree in (head, *sections) for n in tree.iter()
            if n.get('binaryItemIDRef')}


def extend_sections(hpf, template, extra):
    """원본 구역 수를 넘는 불연속 구간은 마지막 구역과 같은 형식으로 등록한다."""
    items = hpf.findall('.//{*}manifest/{*}item')
    ids = {item.get('id') for item in items}
    item = next(x for x in items if x.get('href') == template)
    ref = next(x for x in hpf.findall('.//{*}spine/{*}itemref') if x.get('idref') == item.get('id'))
    for name in extra:
        key = name.removeprefix('Contents/').removesuffix('.xml')
        while key in ids:
            key += '_'
        ids.add(key)
        new_item, new_ref = copy.deepcopy(item), copy.deepcopy(ref)
        new_item.set('href', name)
        new_item.set('id', key)
        new_ref.set('idref', key)
        item.addnext(new_item)
        ref.addnext(new_ref)
        item, ref = new_item, new_ref


def update_links(tree, data, template, extra):
    """부가 목록에 원문 구역 경로가 있는 경우에만 같은 형식의 연결을 늘린다."""
    # 하위의 제외된 그림 참조를 먼저 지워 새 구역 설명에 복사되지 않게 한다.
    for node in reversed(list(tree.iterdescendants())):
        parent = node.getparent()
        if parent is None:
            continue
        for attr, value in node.attrib.items():
            path = value.removeprefix('./').lstrip('/')
            if extra and path == template:
                for name in reversed(extra):
                    link = copy.deepcopy(node)
                    link.set(attr, value[:-len(path)] + name)
                    node.addnext(link)
            if (path.lower().startswith(('preview/', 'bindata/', 'contents/section', 'contents/masterpage'))
                    and path not in data):
                parent.remove(node)
                if ET.QName(node).localname == 'hasPart' and len(parent) == 0 and parent.getparent() is not None:
                    parent.getparent().remove(parent)
                break


def save_part(z, dst, root):
    sections = root if isinstance(root, (list, tuple)) else [root]
    if not sections:
        raise ValueError('배포할 구역이 없습니다.')
    head = xml(z, HEAD)
    head.set('secCnt', str(len(sections)))
    if head.find('.//'+H+'trackChangeAuthor') is not None:
        raise ValueError('변경 기록과 작성자를 정리한 작업본을 사용하세요.')
    # 전체 문서의 바탕쪽(학교 정보·배경 그림 포함)을 배포하지 않으므로 연결도 함께 뺀다.
    for section in sections:
        for sp in section.iter(P+'secPr'):
            for node in sp.findall(P+'masterPage'):
                sp.remove(node)
            if 'masterPageCnt' in sp.attrib:
                sp.set('masterPageCnt', '0')
    used = clean_resources(head, sections)
    data = {n: z.read(n) for n in ('mimetype', 'version.xml') if n in z.namelist()}
    data[HEAD] = ser(head)
    names = [f'Contents/section{i}.xml' for i in range(len(sections))]
    data.update((name, ser(s)) for name, s in zip(names, sections, strict=True))
    hpf = xml(z, HPF)
    for e in hpf.findall('.//{*}metadata/*'):
        if ET.QName(e).localname != 'language':
            e.text = ''
    removed = set()
    by_id = {}
    for item in hpf.findall('.//{*}manifest/{*}item'):
        href = item.get('href', '')
        if href in names:
            by_id[item.get('id')] = href
            continue
        if href in (HEAD, 'settings.xml'):
            continue
        if item.get('id') in used and href.startswith('BinData/') and '..' not in href:
            data[href] = z.read(href)
            used.remove(item.get('id'))
        else:
            removed.add(item.get('id'))
            item.getparent().remove(item)
    order = []
    for item in hpf.findall('.//{*}spine/{*}itemref'):
        if item.get('idref') in removed:
            item.getparent().remove(item)
        elif item.get('idref') in by_id:
            order.append(by_id[item.get('idref')])
    # 원본에 실제로 있는 구역의 누락·역순은 복구로 가리지 않는다.
    original_count = sum(1 for n in z.namelist() if SECTION.fullmatch(n))
    if used or not order or order != names[:original_count]:
        raise ValueError('그림 연결 또는 구역 목록과 읽는 순서를 확인하세요.')
    extra = names[original_count:]
    if extra:
        extend_sections(hpf, order[-1], extra)
    data[HPF] = ser(hpf)
    if 'settings.xml' in z.namelist():
        settings = xml(z, 'settings.xml')
        for pos in settings.iter('{*}CaretPosition'):
            pos.attrib.update(dict(listIDRef='0', paraIDRef='0', pos='0'))
        data['settings.xml'] = ser(settings)
    for name in ('META-INF/container.rdf', 'META-INF/container.xml', 'META-INF/manifest.xml'):
        if name in z.namelist():
            tree = xml(z, name)
            update_links(tree, data, order[-1], extra)
            data[name] = ser(tree)
    pack(dst, data)
