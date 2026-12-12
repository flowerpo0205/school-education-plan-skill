"""대기 등록, 늦게 온 두 자료의 순차 반영, 재시도와 마감 확인."""
import shutil

import pytest

from test_dept_flow import make_book, read_xml, texts, MAIN
from check_inputs import checklist
from dept_hwpx import dump, load, sha
from resume_pending import LEDGER, main, open_items, pending_summary


TABLE = ('--chapter', 'Ⅳ-1', '--name', '시수 편제표', '--page', '4',
         '--section', '1', '--paragraph', '4', '--table-path', '0')
BODY = ('--chapter', 'Ⅳ-2', '--name', '평가 환류', '--page', '5',
        '--section', '1', '--paragraph', '6')


@pytest.fixture
def project(tmp_path):
    work = tmp_path/'02 작업본'
    work.mkdir()
    make_book(work/'v08_기준.hwpx')
    dump(work/'시수_수정.json', [dict(row=0, col=1, before='봄', after='30시간')])
    dump(work/'평가_수정.json', [dict(before='매주 기록한다.', after='매주 의견을 모은다.')])
    return tmp_path


def run(project, *args, code=0):
    assert main([str(project), *map(str, args)]) == code


def test_defer_until_map_then_two_versions_and_final(project):
    work = project/'02 작업본'
    src = work/'v08_기준.hwpx'
    original = sha(src)
    run(project, 'add', 'H1', 'hours')
    run(project, 'add', 'E1', 'evaluation', *BODY)
    assert '위치 미확인' in pending_summary(project)
    apply = ('apply', 'H1', '--phase', 'work', '--src', src, '--edits', '02 작업본/시수_수정.json')
    run(project, *apply, code=1)
    run(project, 'locate', 'H1', *TABLE)
    report, code = checklist(project, 7)
    assert code == 1 and 'Ⅳ-1' in report and '4쪽' in report and '표 0' in report
    assert '대기 2건' in report and '평가 환류' in report
    assert '시수 편제, 학교평가 결과 자료를 보내 주세요' in report
    (project/'학년별 시수표.xlsx').touch()
    assert '지금 반영할까요?' in checklist(project, 2)[0]
    assert len(open_items(project)) == 2
    run(project, *apply)
    row = open_items(project)[0]
    assert row['status'] == '검사 대기'
    interim = project/row['result']
    assert interim.name.startswith('v09_')
    assert texts(read_xml(interim, MAIN)[4]) == ['시기', '30시간']
    assert '지금 반영할까요?' not in checklist(project, 2)[0]
    run(project, 'confirm', 'H1')
    edit = ('apply', 'E1', '--phase', 'work', '--edits', work/'평가_수정.json', '--src')
    run(project, *edit, src, code=1)  # 어제 작업본에는 시수 반영이 빠져 있다.
    assert not list(work.glob('v10*'))
    run(project, *edit, interim)
    last = project/open_items(project)[0]['result']
    root = read_xml(last, MAIN)
    assert last.name.startswith('v10_') and texts(root[4]) == ['시기', '30시간']
    assert texts(root[6]) == ['매주 의견을 모은다.']
    run(project, 'confirm', 'E1')
    assert not open_items(project) and '대기 0건' in checklist(project, 7)[0]
    assert sha(src) == original and sha(interim) == row['sha256']


def test_new_material_after_merge_uses_final_folder_only(project):
    src = project/'02 작업본/v08_기준.hwpx'
    run(project, 'add', 'E', 'evaluation', *BODY)
    action = ('apply', 'E', '--phase', 'final', '--edits', '02 작업본/평가_수정.json', '--src')
    for name in ('01 원본/계획.hwpx', '05 부서 제출/1차/자동반영본.hwpx',
                 '05 부서 제출/1차/회신/수합본.hwpx', '05 부서 제출/1차수합/v12_수합본.hwpx'):
        p = project/name
        p.parent.mkdir(parents=True)
        shutil.copyfile(src, p)
        run(project, *action, p, code=0 if '1차수합' in name else 1)
        assert sha(src) == sha(p)
    dst = project/open_items(project)[0]['result']
    assert dst.parent == project/'06 최종' and dst.name.startswith('v13_')
    assert texts(read_xml(dst, MAIN)[6]) == ['매주 의견을 모은다.']


def test_check_failure_keeps_both_versions_and_requires_new_check(project):
    run(project, 'add', 'H', 'hours', *TABLE)
    args = ('apply', 'H', '--phase', 'work', '--src', '02 작업본/v08_기준.hwpx',
            '--edits', '02 작업본/시수_수정.json')
    run(project, *args)
    first = project/open_items(project)[0]['result']
    first.write_bytes(b'changed')
    run(project, 'confirm', 'H', code=1)
    assert checklist(project, 7)[1] == 1
    run(project, 'retry', 'H')
    run(project, *args)
    assert first.read_bytes() == b'changed' and open_items(project)[0]['result'] != str(first.relative_to(project))
    run(project, 'confirm', 'H')
    run(project, *args, code=1)


def test_manual_resolution_and_registry_validation(project):
    run(project, 'add', 'P1', 'policy')
    before = sha(project/LEDGER)
    for args in [('add', 'P1', 'calendar'), ('add', '../x', 'hours'),
                 ('locate', 'P1', '--page', '0'), ('confirm', 'P1'),
                 ('resolve', 'P1', '--reason', ' ')]:
        run(project, *args, code=1)
        assert sha(project/LEDGER) == before
    run(project, 'resolve', 'P1', '--reason', '근거가 없어 교사 확인 후 유지')
    assert not open_items(project) and '교사 확인' in load(project/LEDGER)[0]['reason']
    (project/LEDGER).write_text('{}', encoding='utf-8')
    run(project, 'list', code=1)
    with pytest.raises(ValueError):
        checklist(project, 7)
