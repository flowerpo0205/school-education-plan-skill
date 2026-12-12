"""모델의 판단 내용은 평가하지 않고 선택표의 입력과 확정 범위만 검사한다."""
import json
import zipfile

from openpyxl import Workbook, load_workbook
import pytest

from test_outline_v4 import sample
from dept_hwpx import read_sections, sha
from dept_outline import (SHEET, V4_COLUMNS, configuration, fingerprint, main, read_marks,
                          write_outline)
from dept_split import split
from dept_selection import V5_COLUMNS, review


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
        if len(values) == 4:
            values = (*values, None, values[3], values[3])
        for col, value in enumerate(values, 5):
            if col != 9:  # I열은 도구가 쓴 메모를 보존한다.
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
    assert set(str(levels.sqref).split()) == {f'{c}2:{c}{ws.max_row}' for c in 'HJK'}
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


def test_separate_confidences_and_only_explicit_batch_approval(selection, tmp_path, capsys):
    src, path = selection
    enter(path, {
        '01 물결팀': ('물결부', None, '소속 명확, 간지 불명', '중간', None, '높음', '중간'),
        '2. 달빛부': ('달빛부', None, '공동 담당, 새 장', '낮음', None, '낮음', '높음'),
        '3. 작은 바다 여행': ('물결부', None, '새 제목과 담당 일치', '높음'),
        'Ⅴ. 부록': ('끝', '유지', '공통 양식', '높음'),
    })
    before = sha(path)
    main([str(src), str(path), '--review'])
    assert '높음 1건 · 중간 1건 · 낮음 1건' in capsys.readouterr().out
    out = tmp_path/'승인.xlsx'
    main([str(src), str(path), '--approve-high', str(out)])
    assert sha(path) == before
    wb = load_workbook(out)
    assert [r[5] for r in wb.active.values if r[6]][1:] == [None, None, '물결부', '유지']
    wb.close()
    with pytest.raises(ValueError, match='미확정'):
        read_marks(out)
    with pytest.raises(FileExistsError):
        review(src, path, approve_high=out)


@pytest.mark.parametrize('owner,start,level', [
    ('높음', '중간', '높음'), ('낮음', '높음', '높음'), ('중간', '중간', '낮음'),
    ('높음', None, '높음'), (None, '높음', '높음'), (None, None, '높음'), ('높음', '=H2', '높음'),
])
def test_inconsistent_or_missing_confidences_block_approval(selection, tmp_path, owner, start, level):
    src, path = selection
    enter(path, {'01 물결팀': ('물결부', None, '담당 표기', level, None, owner, start)})
    with pytest.raises(ValueError, match='확신|수식'):
        review(src, path, approve_high=tmp_path/'오류.xlsx')
    assert not (tmp_path/'오류.xlsx').exists()


def test_clean_98_activities_across_sections_keep_32_starts_and_4_stops(tmp_path, capsys):
    from lxml import etree as ET
    from test_dept_flow import H, S, paragraph
    from dept_hwpx import HEAD, pack, ser
    first, second = ET.Element(S+'sec'), ET.Element(S+'sec')
    starts = ['교무부', '교무기획부', '1학년부', '6학년부', '새싹·탐구부', '꿈팀', '가상실']
    roster = [dict(name=t, aliases=['새싹팀'] if t == '새싹·탐구부' else []) for t in starts]
    expected, inputs = [], {}
    for i in range(32):
        owner = starts[i % 8 % 7]
        expected.append(owner)
        for j in range(3 + (i < 2)):
            label = f'활동 {i+1}-{j+1}'
            root = first if len(inputs) < 2 else second
            paragraph(root, label)
            if j == 1:
                paragraph(root, '작은 표제')
            spelling = (['새싹 탐구부', '새싹ㆍ탐구부', '새싹팀'][j] if owner == '새싹·탐구부' else owner)
            inputs[label] = (spelling, None, '활동 업무', '높음')
        if i % 8 == 7:
            paragraph(second, f'공통 {i}')
            inputs[f'공통 {i}'] = ('끝', None, '공통 기록지', '높음')
            expected.append('끝')
    src, path, out, final = (tmp_path/n for n in ('가상.hwpx', '제안.xlsx', '정리.xlsx', '승인.xlsx'))
    pack(src, {'mimetype': b'application/hwp+zip', HEAD: ser(ET.Element(H+'head', secCnt='2')),
               'Contents/section0.xml': ser(first), 'Contents/section1.xml': ser(second)})
    write_outline(src, path, roster)
    enter(path, inputs)
    before = sha(path)
    with pytest.raises(ValueError, match='연속 중복'):
        review(src, path, approve_high=final)
    assert not final.exists()
    main([str(src), str(path), '--dedupe', str(out)])
    assert '연속 중복 시작 66건' in capsys.readouterr().out
    assert sha(path) == before
    wb = load_workbook(out)
    rows = list(wb.active.values)[1:]
    assert [r[4] for r in rows if r[4]] == expected
    assert all(not r[5] for r in rows)
    assert all(r[8] and not any(r[k] for k in (6, 7, 9, 10)) for r in rows if not r[4])
    wb.close()
    review(src, out, approve_high=final)
    assert [v for _, v in read_marks(final)[1]] == expected
    with zipfile.ZipFile(src) as z:
        assert [d['name'] for d in configuration(src, final, read_sections(z))['departments']] == starts


def test_dedupe_never_changes_teacher_input_or_uses_rejected_boundary(selection, tmp_path, capsys):
    src, path = selection
    enter(path, {
        '01 물결팀': ('달빛부', '물결부', '담당 재검토', '중간'),
        '2. 달빛부': ('달빛부', '유지', '협조', '낮음'),
        '3. 작은 바다 여행': ('물·결 부', None, '동일 담당', '높음'),
        'Ⅴ. 부록': (None, '끝'),
    })
    out = tmp_path/'정리.xlsx'
    review(src, path, dedupe=out)
    assert read_marks(out)[1] == [((0, 9), '물결부'), ((0, 15), '끝')]
    assert '연속 활동을 다시 확인' in capsys.readouterr().out
    wb = load_workbook(out)
    assert [r[5] for r in list(wb.active.values)[1:] if r[5]] == ['물결부', '유지', '끝']
    wb.close()


def test_two_departments_sharing_one_position_cannot_be_batch_approved(selection, tmp_path):
    from test_apply_flow import rewrite
    from test_dept_v3 import table
    from dept_hwpx import P
    src, path = tmp_path/'공유.hwpx', tmp_path/'공유.xlsx'
    rewrite(selection[0], src, 'Contents/section0.xml', lambda root: table(root[9].find(P+'run'), '새싹팀'))
    write_outline(src, path)
    enter(path, {'01 물결팀': ('물결부', None, '직속 표제', '높음'),
                 '새싹팀': ('새싹팀', None, '같은 문단의 다른 표제', '높음')})
    with pytest.raises(ValueError, match='겹'):
        review(src, path, approve_high=tmp_path/'오류.xlsx')
    assert not (tmp_path/'오류.xlsx').exists()


def test_legacy_v5_can_split_but_cannot_infer_start_confidence(tmp_path):
    src, path = tmp_path/'판.hwpx', tmp_path/'구선택표.xlsx'
    sample(src)
    wb = Workbook()
    wb.active.title = SHEET
    wb.active.append(V5_COLUMNS)
    fixed = [1, '물결팀', 6, '0/9']
    wb.active.append([*fixed, '물결부', '물결부', '표지', '높음', None])
    meta = dict(roster=[], source_sha256=sha(src))
    internal = wb.create_sheet('기준')
    internal.append(['v5', fingerprint([fixed], meta)])
    internal.append([json.dumps(meta)])
    wb.save(path)
    wb.close()
    assert read_marks(path)[1] == [((0, 9), '물결부')]
    with pytest.raises(ValueError, match='시작 확신'):
        review(src, path, approve_high=tmp_path/'일괄.xlsx')


def test_school_spelling_applies_to_range_and_assignment_but_not_ambiguous_names(tmp_path):
    from dept_requests import _aliases, _owners
    src, path = tmp_path/'판.hwpx', tmp_path/'표.xlsx'
    sample(src)
    names = [dict(name='새싹·탐구부', aliases=['물결팀'])]
    write_outline(src, path, names)
    enter(path, {'01 물결팀': (None, '물 결 팀'), '2. 달빛부': (None, '새싹탐구부')})
    with zipfile.ZipFile(src) as z:
        depts = configuration(src, path, read_sections(z))['departments']
    assert [d['name'] for d in depts] == ['새싹·탐구부']
    for owner in ('새싹 탐구부', '새싹ㆍ탐구부', '물 결 팀'):
        assert _owners({'owner': owner}, _aliases(depts)) == {'새싹·탐구부'}
    with pytest.raises(ValueError, match='겹'):
        write_outline(src, tmp_path/'겹침.xlsx', names+[dict(name='새싹탐구부')])
    with pytest.raises(ValueError, match='공개 사전'):
        write_outline(src, tmp_path/'사전.xlsx', [dict(name='분류', variant_counts={})])


def test_preview_warns_if_last_blank_paragraph_moves_to_next_page(capsys):
    from lxml import etree as ET
    from test_dept_flow import S, paragraph
    from dept_outline import preview
    root = ET.Element(S+'sec')
    paragraph(root, '1. 물결부')
    paragraph(root, '물길을 조사한다.')
    paragraph(root, '', True)
    paragraph(root, '부록')
    cfg = dict(departments=[dict(name='물결부', sec=0, start=0, end=3)])
    assert preview(cfg, {0: root}) == {'물결부.hwpx': [[1, 2, 0]]}
    assert '0/2은 다음 쪽의 빈 문단' in capsys.readouterr().out
