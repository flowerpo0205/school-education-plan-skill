"""가상 HWPX에서 안쪽 단 설정과 한 구역의 불연속 배포를 확인한다."""
import zipfile

from lxml import etree as ET
import pytest

from test_dept_flow import MAIN, P, make_book, paragraph, read_xml, texts
from dept_hwpx import HEAD, HPF, pack, read_sections, save_part, ser, single_section
from dept_ranges import scope, spans, validate


COL = P+'run/'+P+'ctrl/'+P+'colPr'
RANGES = [dict(sec=1, start=i, end=i+1) for i in (1, 5, 7)]


def nested_column(run):
    box = ET.SubElement(ET.SubElement(run, P+'drawText'), P+'subList')
    inner = paragraph(box, '가상 글상자')
    ET.SubElement(ET.SubElement(inner, P+'ctrl'), P+'colPr', colCount='4')


@pytest.mark.parametrize('target, existing', [(1, False), (4, False), (1, True)])
def test_column_of_box_or_cell_cannot_replace_outer_column(tmp_path, target, existing):
    path = tmp_path/'단.hwpx'
    make_book(path)
    body = read_xml(path, MAIN)
    body[0].find(COL).set('colCount', '2')
    run = body[target].find(P+'run')
    if target == 1:
        nested_column(run)
    else:
        cell = run.find('.//'+P+'tc/'+P+'subList/'+P+'p/'+P+'run')
        ET.SubElement(ET.SubElement(cell, P+'ctrl'), P+'colPr', colCount='4')
    if existing:
        ET.SubElement(ET.SubElement(run, P+'ctrl'), P+'colPr', colCount='3')
    part = single_section({1: body}, dict(sec=1, start=target, end=target+1))
    assert [c.get('colCount') for c in part[0].findall(COL)] == ['3' if existing else '2']
    assert part[0].find('.//'+P+'subList/'+P+'p/'+COL).get('colCount') == '4'


def test_missing_outer_column_never_borrowed_from_box_or_later_paragraph(tmp_path):
    path = tmp_path/'단없음.hwpx'
    make_book(path)
    body = read_xml(path, MAIN)
    ctrl = body[0].find(COL).getparent()
    body[2].find(P+'run').append(ctrl)
    nested_column(body[0].find(P+'run'))
    assert single_section({1: body}, RANGES[1])[0].find(COL) is None


def test_discontinuous_and_adjacent_spans_within_section(tmp_path):
    path = tmp_path/'반복.hwpx'
    make_book(path)
    body = read_xml(path, MAIN)
    sections = {1: body}
    dep = dict(name='구름부', ranges=RANGES + [dict(sec=1, start=8, end=9)])
    validate(dict(departments=[dep, dict(name='이슬부', sec=1, start=2, end=5)]), sections)
    assert scope(sections, dep) == [body[i] for i in (1, 5, 7, 8)]
    with pytest.raises(ValueError, match='겹'):
        validate(dict(departments=[dep, dict(name='이슬부', sec=1, start=2, end=6)]), sections)


@pytest.mark.parametrize('last', [dict(sec=1, start=3, end=6), dict(sec=1, start=0, end=1),
                                  dict(sec=0, start=6, end=7), dict(sec=True, start=5, end=6)])
def test_overlapping_reversed_or_invalid_span_rejected(last):
    with pytest.raises(ValueError, match='범위'):
        spans(dict(ranges=[dict(sec=1, start=2, end=4), last]))


def test_more_parts_than_source_sections(tmp_path):
    src, dst = tmp_path/'가상.hwpx', tmp_path/'묶음.hwpx'
    make_book(src)
    with zipfile.ZipFile(src) as z:
        entries = {n: z.read(n) for n in z.namelist()}
    package = ET.fromstring(entries[HPF])
    for item in package.findall('manifest/item'):
        item.set('media-type', 'application/xml')
    for ref in package.findall('spine/itemref'):
        ref.set('linear', 'yes')
    for node in package.iterdescendants():
        node.tag = '{http://www.idpf.org/2007/opf}'+node.tag
    entries[HPF] = ser(package)
    entries['META-INF/manifest.xml'] = (
        b'<manifest><file-entry full-path="Contents/section0.xml"/>'
        b'<file-entry full-path="Contents/section1.xml"/></manifest>')
    entries['META-INF/container.rdf'] = (
        b'<RDF><Description><hasPart resource="./Contents/section0.xml"/>'
        b'<hasPart resource="./Contents/section1.xml"/></Description>'
        b'<Description about="Contents/section1.xml"><type resource="Section"/>'
        b'<hasPart resource="BinData/unused.png"/></Description></RDF>')
    source = tmp_path/'목록포함.hwpx'
    pack(source, entries)
    with zipfile.ZipFile(source) as z:
        sections = read_sections(z)
        save_part(z, dst, [single_section(sections, r) for r in RANGES])
    assert read_xml(dst, HEAD).get('secCnt') == '3'
    package = read_xml(dst, HPF)
    refs = package.findall('.//{*}spine/{*}itemref')
    items = {n.get('id'): n for n in package.findall('.//{*}manifest/{*}item')}
    assert len(refs) == len(items) == 4
    for i, ref in enumerate(refs[1:]):
        item = items[ref.get('idref')]
        assert item.get('href') == f'Contents/section{i}.xml'
        assert item.get('media-type') == 'application/xml' and ref.get('linear') == 'yes'
        assert texts(read_xml(dst, item.get('href'))) == texts(sections[1][RANGES[i]['start']])
    extra = 'Contents/section2.xml'
    assert read_xml(dst, 'META-INF/manifest.xml').find(f'file-entry[@full-path="{extra}"]') is not None
    rdf = read_xml(dst, 'META-INF/container.rdf')
    assert rdf.find(f'Description/hasPart[@resource="./{extra}"]') is not None
    assert rdf.find(f'Description[@about="{extra}"]/type').get('resource') == 'Section'
    assert b'unused.png' not in ser(rdf)
