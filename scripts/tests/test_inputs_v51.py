"""자료의 본문·원본·한글 없이 가상 학교 프로젝트에서 점검한다."""
from pathlib import Path
import sys
from types import SimpleNamespace
from zipfile import ZipFile

from openpyxl import Workbook

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import check_inputs


@pytest.fixture
def project(tmp_path):
    for folder in ('01 원본', '02 작업본', '03 상위문서(자료)', '04 학교평가·설문', '05 부서 제출', '06 최종'):
        (tmp_path / folder).mkdir()
    return tmp_path


def put(project, *paths):
    for relative in paths:
        path = project / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b'fixture')


def test_checklist_requires_source_and_excludes_generated_files(project, capsys):
    put(project, '01 원본/작년 교육계획.pdf', '01 원본/~$작년.hwpx',
        '02 작업본/v05_시수.hwpx', '02 작업본/학교평가_위치.json',
        '01 원본/교육청 주요업무계획.hwp', '03 상위문서(자료)/주요업무계획.hwp', '05 부서 제출/부서범위_고르기.xlsx',
        '05 부서 제출/시험/배포기록.json', '05 부서 제출/1차/배포/부서명/참고표.hwpx',
        '06 최종/교육청 주요업무계획.pdf', '07 자료/학교평가서.hwpx')
    files = set(project.rglob('*'))
    assert check_inputs.main([str(project)]) == 1
    report = capsys.readouterr().out
    assert report.count('\n|') == 8  # 여섯 줄과 표 머리
    assert '필수' in report and '선택' in report and '지금 넣을까요, 나중에?' in report
    assert '있음' not in report
    assert set(project.rglob('*')) == files
    assert '배포기록' not in check_inputs.scan_inputs(project)


def test_versioned_original_is_not_confused_with_outputs_and_late_edits(project):
    put(project, '01 원본/작년_학교교육계획.hwpx', '01 원본/v12_작년_교육계획.hwpx',
        '2027 주요업무계획_v02.pdf', '05 부서 제출/1차/회신/다른_수합본.hwpx',
        '02 작업본/2027 교육계획_v04_학사일정.hwpx', '02 작업본/시수_수정.json',
        '학교평가_수정안.json', '02 작업본/학사일정_교체안.json',
        '02 작업본/학교평가_수정.json', '05 부서 제출/1차/추가안내/학사일정.md',
        '05 부서 제출/1차/추가 안내/평가서.hwp')
    found = check_inputs.scan_inputs(project)
    assert len(found['plan']) == 2 and len(found['작업본']) == 1
    assert len(found['policy']) == 1 and not found.get('수합본 또는 최종본')
    assert not found['calendar'] and not found['hours'] and not found['evaluation']


@pytest.mark.parametrize('ext', ['hwp', 'HWPX'])
def test_complete_project_and_no_names_in_output(project, ext):
    put(project, f'01 원본/비공개_{ext}.{ext}', '2027 학사일정.json',
        '2027 학사 일정 계산기.XLSX', '03 상위문서(자료)/2027/교육과정 편제표.xlsm',
        '04 학교평가·설문/2026 평가서.hwpx', '04 학교평가·설문/설문 요약.xlsx',
        '04 학교평가·설문/교내 보고자료.pptx', '03 상위문서(자료)/교육청 주요 업무 계획.PDF',
        '05 부서 제출/업무 분장표.hwp', '03 상위문서(자료)/다른 교사 반영자료.docx')
    found = check_inputs.scan_inputs(project)
    assert all(found[kind] for kind in check_inputs.KINDS)
    assert len(found['calendar']) == 2 and len(found['evaluation']) == 3
    report, result = check_inputs.checklist(project, 0)
    assert result == 0 and '없음' not in report
    assert '비공개' not in report and '루트' in report


def test_partial_calendar_and_late_hours(project):
    put(project, '02 작업본/v01_서식.hwpx', '2027 학사일정 계산기.xlsx',
        '04 학교평가·설문/2026 학교평가 결과.hwp')
    report, result = check_inputs.checklist(project, 2)
    assert result == 0 and '학사일정 있음' in report and '시수 편제 없음' in report
    assert '지금 넣을까요, 나중에?' in report and '주요업무계획' not in report
    put(project, '03 상위문서(자료)/수업일수·시수표.xlsx')
    report, result = check_inputs.checklist(project, 2)
    assert result == 0 and '시수 편제 있음' in report and '지금 넣을까요' not in report


def test_calendar_workbook_can_also_supply_hours_without_disclosing_names(project):
    path = project / '비공개 학사일정 계산기_v3.1.xlsx'
    book = Workbook()
    book.active.title = '학사일정'
    book.active['A1'] = '시수표는 별도'
    book.save(path)
    assert not check_inputs.scan_inputs(project)['hours']
    book.create_sheet('비공개 전학년 수업시수(주별)')
    book.create_sheet('비공개 전학년 수업시수(일별)')
    book.save(path)
    original = path.read_bytes()
    found = check_inputs.scan_inputs(project)
    assert found['hours'] == found['calendar'] == [Path(path.name)]
    report, _ = check_inputs.checklist(project, 2)
    assert '시수 편제 있음' in report and '비공개' not in report
    assert path.read_bytes() == original


@pytest.mark.parametrize('data', [None, b'<missing-end-tag>', b' ' * 2_100_000],
                         ids=['missing', 'malformed', 'oversized'])
def test_invalid_workbook_keeps_hours_missing(project, data):
    path = project / '학사일정.xlsm'
    with ZipFile(path, 'w') as book:
        if data is not None:
            book.writestr('xl/workbook.xml', data)
    report, _ = check_inputs.checklist(project, 2)
    assert '학사일정 있음' in report and '시수 편제 없음' in report


@pytest.mark.parametrize('stage, label', [(1, '작년 교육계획'), (3, '주요업무계획 PDF'),
                                          (4, '반영목록'), (5, '부서 목록'), (6, '부서 회신')])
def test_stage_prompt_disappears_when_provided(project, stage, label):
    report, _ = check_inputs.checklist(project, stage)
    assert label in report and '지금 넣을까요, 나중에?' in report
    put(project, '01 원본/작년 교육계획.hwpx', '02 작업본/v08_교육청반영.hwpx',
        '02 작업본/반영목록.xlsx', '02 작업본/변경목록.xlsx', '03 상위문서(자료)/주요업무계획.pdf',
        '03 상위문서(자료)/참고표.xlsx', '05 부서 제출/부서명.json',
        '05 부서 제출/1차/배포기록.json', '05 부서 제출/1차/회신/별빛부_회신.hwpx')
    report, result = check_inputs.checklist(project, stage)
    assert result == 0 and '지금 넣을까요' not in report


def test_final_checks_open_items_even_when_all_files_present(project, monkeypatch, capsys):
    put(project, '대기목록.json', '2027학사일정.xlsx', '시수표.xlsx', '04 학교평가·설문/보고자료.hwp',
        '05 부서 제출/1차수합/수합본.hwpx')
    items = [{'kind': 'evaluation'}]
    monkeypatch.setitem(sys.modules, 'resume_pending', SimpleNamespace(
        open_items=lambda root: items,
        pending_summary=lambda root: '학교평가 8쪽' if items else '대기 0건'))
    report, _ = check_inputs.checklist(project, 2)
    assert '지금 반영할까요?' in report
    args = [str(project), '--stage', '7']
    assert check_inputs.main(args) == 1
    report = capsys.readouterr().out
    assert '학교평가 8쪽' in report and '마감 전에' in report and '없음' not in report
    items.clear()
    assert check_inputs.main(args) == 0
    assert '대기 0건' in capsys.readouterr().out
    assert (project / '대기목록.json').read_bytes() == b'fixture'
