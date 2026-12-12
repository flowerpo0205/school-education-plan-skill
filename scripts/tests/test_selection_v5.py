"""모델의 판단 내용은 평가하지 않고 선택표의 입력과 확정 범위만 검사한다."""
import json
import zipfile

from openpyxl import Workbook, load_workbook
import pytest

from test_outline_v4 import sample
from dept_hwpx import read_sections
from dept_outline import (SHEET, V4_COLUMNS, configuration, fingerprint, main, read_marks,
                          write_outline)
from dept_split import split


@pytest.fixture
def selection(tmp_path):
    src, path = tmp_path/'가상.hwpx', tmp_path/'부서범위_고르기.xlsx'
    sample(src)
    write_outline(src, path)
    return src, path


def enter(path, decisions):
    wb = load_workbook(path)
    ws = wb[SHEET]
    indexes = {row[1].value: row[0].row for row in ws.iter_rows(min_row=2)}
    for title, values in decisions.items():
        for col, value in enumerate(values, 5):
            ws.cell(indexes[title], col).value = value
    wb.save(path)
    wb.close()


def test_only_confirmations_set_boundaries(selection):
    src, path = selection
    wb = load_workbook(path)
    ws = wb[SHEET]
    assert ws.auto_filter.ref == ws.dimensions
    levels, = ws.data_validations.dataValidation
    assert levels.type == 'list' and levels.formula1 == '"높음,중간,낮음"'
    assert str(levels.sqref) == f'H2:H{ws.max_row}'
    wb.close()
    enter(path, {
        '01 물결팀': ('물결부', '물결부', '6쪽 물결팀 · 물결 놀이', '높음'),
        '2. 달빛부': ('달빛부', '유지', '7쪽 달빛부 · 그림자 놀이', '낮음'),
        '3. 작은 바다 여행': ('물결부', '새담당', '8쪽 작은 바다 여행 · 파도 소리', '중간'),
        'Ⅴ. 부록': ('끝', '끝', '9쪽 부록 · 기호와 숫자', '높음'),
    })
    with zipfile.ZipFile(src) as z:
        cfg = configuration(src, path, read_sections(z))
    assert set(cfg['expected_names']) == {'물결부', '달빛부'}
    assert cfg['departments'] == [dict(name='물결부', aliases=[], sec=0, start=9, end=13),
                                  dict(name='새담당', aliases=[], sec=0, start=13, end=15)]


@pytest.mark.parametrize('level', ['높음', '중간', '낮음'])
def test_unconfirmed_suggestion_cannot_extend_or_split_a_range(selection, tmp_path, level):
    src, path = selection
    enter(path, {'01 물결팀': (None, '물결부'),
                 '2. 달빛부': ('달빛부', None, '7쪽 달빛부 · 그림자 놀이', level)})
    with pytest.raises(ValueError, match='미확정'):
        split(src, tmp_path/'목록.xlsx', path, tmp_path/'시험', trial=True)
    assert not (tmp_path/'시험').exists()
    with pytest.raises(SystemExit):
        main([str(src), str(path), '--preview', '--json', str(tmp_path/'범위.json')])
    assert not (tmp_path/'범위.json').exists()


@pytest.mark.parametrize('col,value,problem', [
    (0, None, '후보'), (2, '  ', '근거'), (3, None, '확신'), (3, '매우 높음', '확신'),
    (0, '=F2', '수식'), (2, '=B2', '수식'), (3, '=H2', '수식'), (1, 123, '글자'),
])
def test_incomplete_or_unsafe_inputs(selection, col, value, problem):
    _, path = selection
    row = ['물결부', '물결부', '6쪽 물결팀 · 물결 놀이', '높음']
    row[col] = value
    enter(path, {'01 물결팀': row})
    with pytest.raises(ValueError, match=problem):
        read_marks(path)


def test_protect_both_outputs(tmp_path):
    src, path = tmp_path/'작업.hwpx', tmp_path/'재검토.xlsx'
    sample(src)
    material = tmp_path/'재검토_판단재료.md'
    material.write_text('기존 근거', encoding='utf-8')
    with pytest.raises(FileExistsError):
        write_outline(src, path)
    assert material.read_text(encoding='utf-8') == '기존 근거'
    assert not path.exists()
    existing = tmp_path/'보관.xlsx'
    existing.write_bytes(b'original')
    with pytest.raises(FileExistsError):
        write_outline(src, existing)
    assert existing.read_bytes() == b'original'
    assert not (tmp_path/'보관_판단재료.md').exists()


def test_v4_selection_still_protects_original_candidate(tmp_path):
    path = tmp_path/'구선택표.xlsx'
    wb = Workbook()
    wb.active.title = SHEET
    wb.active.append(V4_COLUMNS)
    fixed = [1, '물결팀', 2, '0/2', '물결부']
    wb.active.append([*fixed, '달빛부', '본문'])
    meta = dict(roster=[])
    internal = wb.create_sheet('기준')
    internal.append(['v4', fingerprint([fixed], meta)])
    internal.append([json.dumps(meta)])
    wb.save(path)
    assert read_marks(path)[1] == [((0, 2), '달빛부')]
    wb.active['E2'] = '다른 이름'
    wb.save(path)
    wb.close()
    with pytest.raises(ValueError, match='순서'):
        read_marks(path)
