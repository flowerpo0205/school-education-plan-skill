"""가상 HWPX의 제어 문자 뒤 연도와 같은 문구가 반복되는 표 셀."""
from copy import deepcopy
from hashlib import sha256
import json
from pathlib import Path
import subprocess
import sys

import fitz
from lxml import etree as ET
from openpyxl import Workbook

from test_dept_flow import MAIN, PART, P, make_book, read_xml
from test_apply_flow import rewrite
from apply_changes import apply_changes, read_changes
from dept_requests import prepare
from year_scan import scan

SCRIPTS = Path(__file__).resolve().parents[1]


def sample(tmp_path, change):
    original = tmp_path/'처음.hwpx'
    src = tmp_path/'가상.hwpx'
    make_book(original)
    rewrite(original, src, MAIN, change)
    return src


def run(tmp_path, name, *args, check=True):
    return subprocess.run([sys.executable, SCRIPTS/(name+'.py'), *args], cwd=tmp_path,
                          capture_output=True, check=check)


def mixed(root):
    # 제어 양쪽의 숫자는 합치지 않는다. 글자 모양만 갈라진 연도는 하나로 읽는다.
    text = root[2].find('.//'+P+'t')
    text.text = '20'
    ET.SubElement(text, P+'tab').tail = '30 앞'
    ET.SubElement(text, P+'lineBreak').tail = '2032 초 2033 끝'
    other = ET.SubElement(root[2].find(P+'run'), P+'t')
    other.text = ' 20'
    extra_run = ET.Element(P+'run', charPrIDRef='1')
    ET.SubElement(extra_run, P+'t').text = '34년'
    root[2].insert(1, extra_run)
    root[4][0].insert(0, ET.Element(P+'t'))
    root[4][0][0].text = '2035'
    for text in root[4].iter(P+'tc'):
        node = text.find('.//'+P+'t')
        ET.SubElement(node, P+'lineBreak').tail = '2036'


def test_scan_plan_apply_tail_and_controls(tmp_path):
    src = sample(tmp_path, mixed)
    pdf = tmp_path/'가상.pdf'
    with fitz.open() as doc:
        doc.new_page()
        doc.save(pdf)
    run(tmp_path, 'year_scan', src, pdf, 'years.json')
    rows = json.loads((tmp_path/'years.json').read_text(encoding='utf-8'))
    assert [r['year'] for r in rows] == ['2032', '2033', '2034', '2035', '2036', '2036', '2030']
    assert [(r['table_path'], r['row'], r['col']) for r in rows[4:6]] == [('0', 0, 0), ('0', 0, 1)]
    assert rows[0]['source_sha256'] == sha256(src.read_bytes()).hexdigest()
    (tmp_path/'rules.json').write_text(json.dumps({'dated': [1], 'keep': {'4': '유지'}}), encoding='utf-8')
    run(tmp_path, 'year_plan', 'years.json', 'rules.json', '검토.xlsx', '--out', '계획.json')
    run(tmp_path, 'year_apply', src, '결과.hwpx', '계획.json')
    result = read_xml(tmp_path/'결과.hwpx', MAIN)
    assert ''.join(result[2].itertext()) == '2030 앞2033 초 2034 끝 2035년'
    assert len(list(result[2].iter(P+'tab'))) == len(list(result[2].iter(P+'lineBreak'))) == 1
    assert ''.join(''.join(r.itertext()) for r in result[2].findall(P+'run')
                   if r.get('charPrIDRef') == '2') == '2034'
    assert result[4][0][0].text == '2036'
    assert [t.tail for t in result[4].iter(P+'lineBreak')] == ['2036', '2037']
    assert run(tmp_path, 'year_apply', tmp_path/'결과.hwpx', '재적용.hwpx', '계획.json',
               check=False).returncode != 0
    assert not (tmp_path/'재적용.hwpx').exists()


def test_without_pdf_no_guessed_page(tmp_path):
    src = sample(tmp_path, mixed)
    run(tmp_path, 'year_scan', src, '-', 'years.json')
    rows = json.loads((tmp_path/'years.json').read_text(encoding='utf-8'))
    assert rows and all(r['page'] is None for r in rows)


def test_scan_preserves_inline_table_order_and_occurrence(tmp_path):
    def change(root):
        outer = root[4][0]
        outer.insert(0, ET.Element(P+'t'))
        outer[0].text = '2031'
        for cell in outer.iter(P+'tc'):
            cell.find('.//'+P+'t').text = '2032'
        ET.SubElement(outer, P+'t').text = '2031'
    rows = scan(sample(tmp_path, change), '-')
    assert [(r['year'], r['occurrence']) for r in rows if r['top'] == 4] == [
        ('2031', 0), ('2032', 0), ('2032', 0), ('2031', 1)]


def test_legacy_tail_in_single_slot(tmp_path):
    def change(root):
        t = root[2].find('.//'+P+'t')
        t.text = '앞쪽'
        ET.SubElement(t, P+'lineBreak').tail = '2030학년도 계획'
    src = sample(tmp_path, change)
    body = read_xml(src, MAIN)
    cfg = dict(confirmed=True, departments=[dict(name='가상부', sec=1, start=1, end=5)])
    book = proposals(tmp_path, [['2030학년도 계획', '2031학년도 계획']])
    _, log = prepare(book, cfg, {1: body}, 'approved')
    assert log[0]['status'] == '자동 반영'
    assert body[2].find('.//'+P+'lineBreak').tail == '2031학년도 계획'


def repeated(root):
    tbl = root[4][0][0]
    for tc in tbl.iter(P+'tc'):
        tc.find('.//'+P+'t').text = '같은 값'
    second = deepcopy(tbl)
    # XML 순서와 실제 열 좌표가 다르다.
    tr = second.find(P+'tr')
    tr.insert(0, tr[-1])
    root[4][0].append(second)
    nest = tr[1].find('.//'+P+'run')
    nest.append(deepcopy(tbl))


def proposals(tmp_path, data):
    book = Workbook()
    sheet = book.active
    sheet.title = '반영목록'
    sheet.append(['번호', '위치', '근거', '중요도', '교육과정부장 확인', '현재 문장',
                  '제안 문장', '구역', '최상위 문단', '표 경로', '행', '열'])
    for i, values in enumerate(data, 1):
        sheet.append([i, '가상부', '가상 기준', '필수', '승인', *values])
    path = tmp_path/'반영목록.xlsx'
    book.save(path)
    return path


def test_cell_address_and_nested_table_path(tmp_path):
    src = sample(tmp_path, repeated)
    book = proposals(tmp_path, [
        ['같은 값', '오른쪽', 1, 4, 1, 0, 1],
        ['같은 값', '안쪽', 1, 4, '1/0', 0, 0],
        ['같은 값', '중복임', 1, 4, None, 0, 1],
        ['같은 값', '열 빠짐', 1, 4, 0, 0],
        ['같은 값', '잘못된 주소', 1, 4, 1, 2, 3],
        ['함께 읽는다.', '좌표 무시 금지', 1, 3, None, 0, 0],
        ['같은 값', '수식 보류', 1, 4, '=0', 0, 0],
    ])
    dst, report = tmp_path/'결과.hwpx', tmp_path/'기록.xlsx'
    rows = apply_changes(src, book, dst, report)
    assert [r['status'] for r in rows] == ['반영', '반영', '중복', '보류', '못 찾음', '못 찾음', '보류']
    assert [r['table_path'] for r in rows[:2]] == ['1', '1/0']
    assert rows == read_changes(report, dst)
    body = read_xml(dst, MAIN)
    tables = list(body[4].iter(P+'tbl'))
    assert [''.join(t.itertext()) for t in tables] == [
        '같은 값같은 값', '오른쪽같은 값안쪽같은 값', '안쪽같은 값']
    assert ''.join(body[3].itertext()) == '함께 읽는다.'


def test_tail_edit_by_cell_without_path(tmp_path):
    src = sample(tmp_path, mixed)
    book = proposals(tmp_path, [['2036', '교체', 1, 4, None, 0, 1]])
    dst = tmp_path/'결과.hwpx'
    rows = apply_changes(src, book, dst, tmp_path/'기록.xlsx')
    assert rows[0]['status'] == '반영'
    body = read_xml(dst, MAIN)
    assert [''.join(c.itertext()) for c in body[4].iter(P+'tc')] == ['시기2036', '봄교체']
    assert len(list(body[4].iter(P+'lineBreak'))) == 2


def test_extra_coordinate_and_ambiguous_legacy(tmp_path):
    src = sample(tmp_path, repeated)
    items = [dict(i=i, old='2030', new='2030', cat='그대로') for i in range(2)]
    for coords, expected in [([], False), ([0, 1, '0'], True)]:
        plan = dict(items=items, extra=[[1, 4, '같은 값', '첫 표 오른쪽', *coords]])
        (tmp_path/'계획.json').write_text(json.dumps(plan), encoding='utf-8')
        result = run(tmp_path, 'year_apply', src, '결과.hwpx', '계획.json', check=False)
        assert (result.returncode == 0) is expected
        assert (tmp_path/'결과.hwpx').exists() is expected
    assert ''.join(read_xml(tmp_path/'결과.hwpx', MAIN)[4].itertext()) == '같은 값첫 표 오른쪽'+'같은 값'*4


def test_legacy_request_never_ignores_cell_or_second_section(tmp_path):
    src = sample(tmp_path, repeated)
    body = read_xml(src, MAIN)
    cfg = dict(confirmed=True, departments=[dict(name='가상부', sec=1, start=1, end=5)])
    book = proposals(tmp_path, [['2030학년도 계획', '2031학년도 계획', 1, 2, 0, 0, 0]])
    _, log = prepare(book, cfg, {1: body}, 'approved')
    assert log[0]['status'] == '요청'
    assert ''.join(body[2].itertext()) == '2030학년도 계획'
    cfg['departments'] = [dict(name='가상부', ranges=[dict(sec=0, start=0, end=1),
                                                       dict(sec=1, start=5, end=9)])]
    book = proposals(tmp_path, [['2030학년도 관찰 계획', '2031학년도 관찰 계획']])
    _, log = prepare(book, cfg, {0: read_xml(src, PART), 1: body}, 'approved')
    assert log[0]['status'] == '자동 반영'
    assert ''.join(body[8].itertext()) == '2031학년도 관찰 계획'
