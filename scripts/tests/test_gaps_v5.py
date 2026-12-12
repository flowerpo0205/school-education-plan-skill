"""가상 문서로 간지와 활동 경계, 변형 연도, 공식 사업명·개인정보를 재현한다."""
import json
from zipfile import ZipFile

from lxml import etree as ET
from openpyxl import load_workbook
import pytest

from test_dept_flow import MAIN, P, paragraph, read_xml
from test_year_v3 import proposals, run, sample
from apply_changes import read_changes
from dept_requests import prepare
from dept_outline import write_outline
from dept_separate import separate, signature
from year_scan import scan


def shared(root):
    p = root[4]
    p.set('id', '782')
    p.set('pageBreak', '1')
    for i in range(3):
        r = ET.Element(P+'run', charPrIDRef=str(i % 2))
        ET.SubElement(ET.SubElement(r, P+'ctrl'), P+'pageHiding', hidePageNum=str(int(i != 2)))
        p.insert(i, r)
    shape = ET.SubElement(p[1], P+'container')
    ET.SubElement(shape, P+'pic')
    paragraph(ET.SubElement(ET.SubElement(shape, P+'drawText'), P+'subList'), '공통 간지')
    ET.SubElement(p[3], P+'t').text = '첫 활동'
    for pos, v in [(0, 0), (32, 0), (40, 800)]:
        ET.SubElement(p[-1], P+'lineseg', textpos=str(pos), vertpos=str(v))


def test_shared_page_moves_control_and_rebases_direct_lines_only(tmp_path):
    src = sample(tmp_path, shared)
    original, dst = src.read_bytes(), tmp_path/'분리.hwpx'
    write_outline(src, tmp_path/'확인.xlsx')
    assert '간지 분리 후보 줄(0부터) 1' in (tmp_path/'확인_판단재료.md').read_text(encoding='utf-8')
    run(tmp_path, 'dept_separate', src, dst, '--at', '1/4', '--line', '1')
    before, after = read_xml(src, MAIN), read_xml(dst, MAIN)
    assert src.read_bytes() == original
    assert signature(before) == signature(after)
    assert len(after) == len(before) + 1
    assert after[4].get('id') != after[5].get('id')
    assert [p.get('pageBreak') for p in after[4:6]] == ['1', '0']
    assert ''.join(after[4].itertext()) == '공통 간지'
    assert ''.join(after[5].itertext()) == '시기봄첫 활동'
    assert after[5][0][0][0].get('hidePageNum') == '0'
    assert len(after[4].findall(P+'run')) == 2 and after[4][1][-1].tag == P+'t'
    assert [[n.get('textpos') for n in p[-1]] for p in after[4:6]] == [['0'], ['0', '16']]
    assert ET.tostring(after[6]) == ET.tostring(before[5])
    with ZipFile(src) as z, ZipFile(dst) as out:
        assert out.testzip() is None
        assert all(z.read(n) == out.read(n) for n in z.namelist() if n != MAIN)
    with pytest.raises(FileExistsError):
        separate(src, dst, '1/4', 1)


@pytest.mark.parametrize('case', ['inside', 'nested', 'field', 'continuous', 'same_height', 'order', 'first', 'outside'])
def test_shared_page_rejects_ambiguous_or_unsafe_cut(tmp_path, case):
    def change(root):
        shared(root)
        p = root[4]
        if case == 'inside':
            p[-1][1].set('textpos', '30')
        if case == 'nested':
            del p[-1]
        if case == 'field':
            p[0][0][0].tag = P+'fieldBegin'
        if case == 'continuous':
            p[-1][1].set('vertpos', '100')
        if case == 'same_height':
            p[-1][0].set('vertpos', '400')
            p[-1][1].set('vertpos', '400')
            p[2][0].tag = P+'pic'
        if case == 'order':
            p[-1][2].set('textpos', '32')

    src = sample(tmp_path, change)
    dst = tmp_path/'멈춤.hwpx'
    with pytest.raises(ValueError):
        separate(src, dst, '1/4', {'first': 0, 'outside': 3}.get(case, 1))
    assert not dst.exists()


def test_year_variants_round_trip_with_style_changes_and_extra_review(tmp_path):
    def change(root):
        root[2][0][0].text = "2 0 "
        r = ET.Element(P+'run', charPrIDRef='1')
        root[2].insert(1, r)
        ET.SubElement(r, P+'t').text = "2 6학년도 '26, ’26. 3월, 26년 3월~ 27년 2월, 20　26, ´26"
        root[3][0][0].text = '26명, 26년간, 26년차, ‘41조, 과제 120267, 2050'

    src = sample(tmp_path, change)
    rows = scan(src, '-')
    assert [r['year'] for r in rows] == ['2 0 2 6', "'26", '’26', '26', '27', '20　26', '´26', '2030']
    rules = {'keep': {'1': '인용'}, 'dated': [2], 'fix': {'6': ['´26', '´28', '잘못된 값']},
             'extra': [[1, 3, '2050', '2051']]}
    for data, filename in [(rows, 'scan.json'), (rules, 'rules.json')]:
        (tmp_path/filename).write_text(json.dumps(data), encoding='utf-8')
    run(tmp_path, 'year_plan', 'scan.json', 'rules.json', '검토.xlsx')
    book = load_workbook(tmp_path/'검토.xlsx')
    data = list(book.active.values)
    book.close()
    assert [r[-1] for r in data[1:4]] == ['공백형', '축약', '축약']
    assert data[-1][4:7] == ('2050', '2051', '추가 치환')
    assert data[-1][8:10] == (1, 3)
    dst = tmp_path/'수정.hwpx'
    run(tmp_path, 'year_apply', src, dst)
    assert [r['year'] for r in scan(dst, '-')] == ['2 0 2 7', "'26", '’27', '27', '28', '20　27', '´28', '2031']
    root = read_xml(dst, MAIN)
    assert ''.join(root[3].itertext()).endswith('2051')
    assert ''.join(root[2][0].itertext()) == '2 0 '


def test_official_program_is_only_an_exception_for_that_phrase(tmp_path):
    src = sample(tmp_path, lambda root: None)
    program = '살핌이선생님 배치'
    data = proposals(tmp_path, [
        ['함께 읽는다.', program],
        ['매주 기록한다.', '살핌이 선생님 배치'],
        ['봄', program+' 연락처'],
        ['시기', program+' 가상인 교사'],
        ['학년도', '가짜'+program],
        ['학년도', '='+program],
    ])
    dst, report = tmp_path/'반영.hwpx', tmp_path/'변경.xlsx'
    result = run(tmp_path, 'apply_changes', src, data, dst, report, check=False)
    assert result.returncode == 1
    rows = read_changes(report, dst)
    assert [row['status'] for row in rows] == ['반영']*2 + ['보류']*4
    assert 'G열' in rows[2]['reason'] and '연락처' in rows[2]['reason']
    assert '직함' in rows[3]['reason'] and '수식' in rows[-1]['reason']
    assert all(not row['old'] and not row['new'] for row in rows[2:])
    assert '가상인' not in json.dumps(rows, ensure_ascii=False)
    assert ''.join(read_xml(dst, MAIN)[3].itertext()) == program
    cfg = dict(departments=[dict(name='가상부', sec=1, start=1, end=9)])
    buckets, log = prepare(data, cfg, {}, 'approved')
    assert len(buckets['가상부']) == 2
    assert [r['status'] for r in log] == ['요청']*2 + ['부장 검토']*4


def test_official_program_with_memo_and_another_sensitive_column(tmp_path):
    src = sample(tmp_path, lambda root: None)
    xlsx = proposals(tmp_path, [['함께 읽는다.', '확인'], ['봄', '살핌이선생님']])
    book = load_workbook(xlsx)
    book.active['M1'], book.active['M2'] = '메모', '살핌이선생님 배치 검토'
    book.active['C3'] = '성명'
    book.save(xlsx)
    book.close()
    dst, report = tmp_path/'결과.hwpx', tmp_path/'목록.xlsx'
    assert run(tmp_path, 'apply_changes', src, xlsx, dst, report, check=False).returncode == 1
    first, second = read_changes(report, dst)
    assert first['status'] == '메모' and '살핌이선생님' in first['reason']
    assert second['status'] == '보류' and 'C열' in second['reason'] and not second['basis']
