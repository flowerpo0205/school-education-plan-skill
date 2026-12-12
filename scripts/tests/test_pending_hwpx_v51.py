"""대기 자료 반영 전후의 주소·문단과 나머지 HWPX 내용 보존을 확인한다."""
import zipfile

from lxml import etree as ET
import pytest

from test_dept_flow import MAIN, PART, P, make_book, paragraph, read_xml
from dept_hwpx import save_book
from pending_hwpx import check_hwpx, check_section, patch_hwpx


TABLE = dict(section=1, paragraph=4, table_path='0')
SPRING = dict(row=0, col=1, before='봄', after='가을')


@pytest.fixture
def book(tmp_path):
    src, dst = tmp_path/'기준.hwpx', tmp_path/'새버전.hwpx'
    make_book(src)
    return src, dst


def test_only_selected_nested_table_and_merged_cell_are_filled(book, tmp_path):
    src, dst = book
    root = read_xml(src, MAIN)
    run = root[4].find('.//'+P+'tc/'+P+'subList/'+P+'p/'+P+'run')
    for _ in range(2):
        tbl = ET.SubElement(run, P+'tbl', rowCnt='1', colCnt='3')
        row = ET.SubElement(tbl, P+'tr')
        for col, old, span in [(0, '', 2), (2, '봄', 1)]:
            cell = ET.SubElement(row, P+'tc')
            paragraph(ET.SubElement(cell, P+'subList'), old)
            ET.SubElement(cell, P+'cellAddr', rowAddr='0', colAddr=str(col))
            ET.SubElement(cell, P+'cellSpan', rowSpan='1', colSpan=str(span))
            ET.SubElement(cell, P+'cellSz', width='10000')
    nested = tmp_path/'대기.hwpx'
    save_book(src, nested, {1: root})
    source_bytes = nested.read_bytes()
    target = dict(TABLE, table_path='0/1')
    edits = [dict(row=0, col=0, before='', after='190일'), dict(SPRING, col=2)]
    assert check_hwpx(nested, target, edits) == 'before'
    with pytest.raises(ValueError, match='병합'):
        patch_hwpx(nested, dst, target, [dict(edits[0], col=1)])
    assert not dst.exists()
    patch_hwpx(nested, dst, target, edits)
    assert check_hwpx(dst, target, edits) == 'after'
    assert check_hwpx(dst, dict(TABLE, table_path='0/0'), edits) == 'before'
    assert check_hwpx(dst, TABLE, [SPRING]) == 'before'
    assert nested.read_bytes() == source_bytes
    actual = read_xml(dst, MAIN)
    table = list(actual[4].iter(P+'tbl'))[2]
    assert len(list(table.iter(P+'lineseg'))) == 2
    # 바꾼 두 문단을 되돌리면 해당 구역 전체가 이전과 같다.
    old_table = list(root[4].iter(P+'tbl'))[2]
    for new, old in zip(list(table.iter(P+'p')), list(old_table.iter(P+'p')), strict=True):
        new.getparent().replace(new, old)
    assert ET.tostring(actual) == ET.tostring(read_xml(nested, MAIN))
    with zipfile.ZipFile(nested) as a, zipfile.ZipFile(dst) as b:
        assert a.namelist() == b.namelist()
        assert all(a.read(n) == b.read(n) for n in a.namelist() if n != MAIN)
        assert b.testzip() is None
        assert b.getinfo('mimetype').compress_type == zipfile.ZIP_STORED


def test_body_only_with_multiple_runs_and_section_settings(book, tmp_path):
    src, dst = book
    root = read_xml(src, PART)
    run = ET.Element(P+'run', charPrIDRef='1')
    root[0].insert(1, run)
    ET.SubElement(run, P+'t').text = ' 확인'
    split = tmp_path/'문단.hwpx'
    save_book(src, split, {0: root})
    target = dict(section=0, paragraph=0)
    edits = [dict(before='전체 차례 확인', after='학교평가 개선 과제')]
    patch_hwpx(split, dst, target, edits)
    result = read_xml(dst, PART)
    assert check_section(result, target, edits) == 'after'
    assert [r.get('charPrIDRef') for r in result[0].findall(P+'run')] == ['0', '1']
    assert result[0].find(P+'run/'+P+'secPr') is not None
    assert result[0].find(P+'run/'+P+'ctrl/'+P+'colPr') is not None
    assert ET.tostring(read_xml(split, MAIN)) == ET.tostring(read_xml(dst, MAIN))
    with pytest.raises(FileExistsError):
        patch_hwpx(split, dst, target, edits)
    with pytest.raises(ValueError, match='이미'):
        patch_hwpx(dst, tmp_path/'중복.hwpx', target, edits)


def test_multiple_paragraphs_require_precise_position(book, tmp_path):
    src, dst = book
    root = read_xml(src, MAIN)
    cell = root[4].findall('.//'+P+'tc')[1]
    paragraph(cell.find(P+'subList'), '봄')
    repeated = tmp_path/'반복.hwpx'
    save_book(src, repeated, {1: root})
    with pytest.raises(ValueError, match='cell_paragraph'):
        patch_hwpx(repeated, dst, TABLE, [SPRING])
    edits = [dict(SPRING, cell_paragraph=1)]
    patch_hwpx(repeated, dst, TABLE, edits)
    assert check_hwpx(dst, TABLE, [dict(SPRING, cell_paragraph=0)]) == 'before'
    assert check_hwpx(dst, TABLE, edits) == 'after'


@pytest.mark.parametrize('target, edits', [
    (dict(TABLE, section=7), [SPRING]),
    (dict(TABLE, paragraph=-1), [SPRING]),
    (dict(TABLE, paragraph=100), [SPRING]),
    (dict(TABLE, table='1'), [SPRING]),
    (dict(TABLE, table_path='0/1'), [SPRING]),
    (dict(TABLE, table_path=''), [SPRING]),
    (TABLE, []),
    (TABLE, [SPRING, SPRING]),
    (TABLE, [dict(SPRING, before=' 봄')]),
    (TABLE, [dict(SPRING, row=False)]),
    (TABLE, [dict(SPRING, col=-1)]),
    (TABLE, [dict(SPRING, after='봄')]),
    (TABLE, [dict(SPRING, after='봄\n가을')]),
    (TABLE, [dict(SPRING, cell_paragraph=1)]),
    (TABLE, [dict(SPRING, cell_paragaph=1)]),
    (TABLE, [dict(row=0, col=1, after='가을')]),
    (TABLE, [SPRING, dict(row=0, col=0, before='학기', after='시기')]),
    (TABLE, [SPRING, dict(row=0, col=0, before='학기', after='일자')]),
    (dict(section=1, paragraph=3), [dict(before='함께', after='같이')]),
    (dict(section=1, paragraph=4), [dict(before='', after='본문')]),
])
def test_invalid_or_partially_applied_change_writes_nothing(book, target, edits):
    src, dst = book
    original = src.read_bytes()
    with pytest.raises(ValueError):
        patch_hwpx(src, dst, target, edits)
    assert not dst.exists()
    assert src.read_bytes() == original


def test_ambiguous_or_non_text_cells_are_held_for_review(book):
    src, _ = book
    root = read_xml(src, MAIN)
    cell = root[4].findall('.//'+P+'tc')[1]
    addr = cell.find(P+'cellAddr')
    addr.set('colAddr', '0')
    with pytest.raises(ValueError, match='주소'):
        check_section(root, TABLE, [SPRING])
    addr.set('colAddr', '1')
    run = cell.find('.//'+P+'run')
    for parent, tag in [(run, 'ctrl'), (run, 'tbl'), (run.find(P+'t'), 'tab')]:
        node = ET.SubElement(parent, P+tag)
        with pytest.raises(ValueError, match='개체'):
            check_section(root, TABLE, [SPRING])
        parent.remove(node)
