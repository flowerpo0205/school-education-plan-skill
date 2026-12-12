"""가상 HWPX·변경목록과 한글 쪽별 출력 모형으로 이월과 본문 손실을 구별한다."""
from contextlib import nullcontext
import json
import shutil

from openpyxl import Workbook, load_workbook
import pytest

from test_dept_flow import MAIN, P, make_book
from test_apply_flow import rewrite
from test_validation_v3 import Reader
from apply_changes import apply_changes
import dept_check


def reader(*documents, fallback=''):
    h = Reader([], fallback=fallback)
    docs = iter(documents)

    def open_file(*args):
        h.pages = next(docs)
        h.PageCount = len(h.pages)
        return True

    h.SetTextFile = open_file
    h.SetMessageBoxMode = lambda mode: None
    return h


@pytest.fixture
def pair(tmp_path):
    src, dst, log = (tmp_path / n for n in ('직전.hwpx', '반영.hwpx', '변경.xlsx'))
    make_book(src)
    proposals = tmp_path / '안건.xlsx'
    wb = Workbook()
    s = wb.active
    s.title = '반영목록'
    s.append(['번호', '위치', '현재 문장', '제안 문장', '근거', '중요도', '확인'])
    s.append([1, '활동', '함께 읽는다.', '함께 토론한다.', '가상', '권장', '승인'])
    s.append([2, '시기', '봄', '가을', '가상', '권장', '메모'])
    s.append([3, '끝', '마무리', '정리', '가상', '권장', '승인'])
    wb.save(proposals)
    assert [r['status'] for r in apply_changes(src, proposals, dst, log)] == ['반영', '메모', '반영']
    return src, dst, log


BEFORE = ['전체 차례', '함께 읽는다. 시기 봄', '2. 기록부', 'Ⅴ. 마무리']
AFTER = ['전체 차례', '함께 토론한다. 시기 봄', '2. 기록부', 'Ⅴ. 정리']


def test_approved_edits_and_memo_only_do_not_trigger_reflow(pair):
    src, dst, log = pair
    h = reader(BEFORE, AFTER)
    base, result = dept_check.check_batch(h, [dst], src, changes=log)
    assert base['ok'] and result['ok']
    assert result['approved_pages'] == [2, 4]
    assert result['page_diff'] == [] and result['body_equal']
    assert result['last_found']


@pytest.mark.parametrize('next_page, same_body', [('봄 2. 기록부', True), ('2. 기록부', False)])
def test_same_count_page_carry_and_missing_content(pair, next_page, same_body):
    src, dst, log = pair
    h = reader(BEFORE, [AFTER[0], '함께 토론한다. 시기', next_page, AFTER[3]])
    base, result = dept_check.check_batch(h, [dst], src, changes=log)
    assert base['ok'] and not result['ok']
    assert result['pages'] == result['expected_pages'] == 4
    assert result['page_diff'] == ([2, 3] if same_body else [2])
    assert result['body_equal'] is same_body
    assert ('밀림' if same_body else '본문') in str(result['errors'])
    assert '토론한다' not in json.dumps(result, ensure_ascii=False)


def test_plain_baseline_detects_reflow_without_content_change(pair, tmp_path):
    src, _, _ = pair
    dst = tmp_path / '서식.hwpx'
    shutil.copyfile(src, dst)
    h = reader(BEFORE, [BEFORE[0], '함께 읽는다. 시기', '봄 2. 기록부', BEFORE[3]])
    _, result = dept_check.check_batch(h, [dst], src)
    assert not result['ok'] and result['page_diff'] == [2, 3]


def test_same_text_cells_use_coordinates_and_base_offsets(tmp_path):
    first, src, dst = (tmp_path / f'{n}.hwpx' for n in ('원본', '직전', '반영'))
    make_book(first)

    def repeat(root):
        for cell in root[4].iter(P+'tc'):
            cell.find('.//'+P+'t').text = '봄'

    rewrite(first, src, MAIN, repeat)
    proposals, log = tmp_path / '안건.xlsx', tmp_path / '변경.xlsx'
    wb = Workbook()
    s = wb.active
    s.title = '반영목록'
    s.append(['번호', '위치', '현재 문장', '제안 문장', '근거', '중요도', '확인',
              '구역', '최상위 문단', '표 경로', '행', '열'])
    for col in (1, 0):
        s.append([col+1, '시기', '봄', ('봄과 가을', '겨울')[col], '가상', '권장', '승인',
                  1, 4, '0', 0, col])
    wb.save(proposals)
    assert [r['status'] for r in apply_changes(src, proposals, dst, log)] == ['반영'] * 2
    before = ['함께 읽는다. 봄', '봄 2. 기록부 Ⅴ. 마무리']
    after = ['함께 읽는다. 봄과 가을', '겨울 2. 기록부 Ⅴ. 마무리']
    _, row = dept_check.check_batch(reader(before, after), [dst], src, changes=log)
    assert row['ok'] and row['approved_pages'] == [1, 2]


def test_no_page_api_or_unresolved_location_cannot_pass(pair):
    src, dst, log = pair
    for pages in (['', ''], ['다른 문장', 'Ⅴ. 마무리'],
                  ['함께', '읽는다. 시기 봄', 'Ⅴ. 마무리']):
        _, row = dept_check.check_batch(reader(pages, AFTER, fallback='Ⅴ. 마무리'),
                                        [dst], src, changes=log)
        assert not row['ok'] and '토론한다' not in json.dumps(row, ensure_ascii=False)
    _, row = dept_check.check_batch(reader(BEFORE, [''] * len(AFTER), fallback='Ⅴ. 정리'),
                                    [dst], src, changes=log)
    assert not row['ok'] and row['text_source'] == 'TEXT'


def test_reflow_cli_exits_nonzero_with_page_numbers_only(pair, tmp_path, monkeypatch):
    src, dst, log = pair
    out = tmp_path / '결과.json'
    shifted = [AFTER[0], '함께 토론한다.', '시기 봄 2. 기록부', AFTER[3]]
    monkeypatch.setattr(dept_check, 'run_timed', lambda fn, args, timeout: fn(*args))
    monkeypatch.setattr(dept_check, 'hwp_session', lambda: nullcontext(reader(BEFORE, shifted)))
    with pytest.raises(SystemExit) as stop:
        dept_check.main([str(dst), '--baseline', str(src), '--changes', str(log), '--out', str(out)])
    assert stop.value.code == 1
    text = out.read_text(encoding='utf-8')
    assert '토론한다' not in text and json.loads(text)[-1]['page_diff'] == [2, 3]


def test_cli_rejects_wrong_source_and_honors_old_report(pair, tmp_path, monkeypatch):
    src, dst, log = pair
    other = tmp_path / '다른.hwpx'
    rewrite(src, other, MAIN, lambda root: root.set('test', '1'))
    monkeypatch.setattr(dept_check, 'run_timed', lambda fn, args, timeout: fn(*args))
    monkeypatch.setattr(dept_check, 'hwp_session', lambda: nullcontext(reader(BEFORE, AFTER)))
    args = [str(dst), '--changes', str(log), '--baseline']
    with pytest.raises(SystemExit) as stop:
        dept_check.main([*args, str(other)])
    assert stop.value.code == 1
    wb = load_workbook(log)
    wb['기준'].delete_rows(3)
    wb.save(log)
    out = tmp_path / '결과.json'
    dept_check.main([*args, str(src), '--out', str(out)])
    assert json.loads(out.read_text(encoding='utf-8'))[-1]['ok']


def test_multiple_parts_compare_all_selected_pages_in_order(pair, tmp_path):
    src, _, _ = pair
    part = tmp_path / '부분.hwpx'
    shutil.copyfile(src, part)
    cfg = tmp_path / '쪽.json'
    cfg.write_text(json.dumps({part.name: [[1, 1, 0], [3, 4, 1]]}), encoding='utf-8')
    parts = dept_check.part_map(cfg, [part])
    ok = [BEFORE[0], *BEFORE[2:]]
    _, row = dept_check.check_batch(reader(BEFORE, ok), [part], src, parts)
    assert row['ok'] and row['expected_tables'] == 1 and row['expected_pages'] == 3
    _, wrong = dept_check.check_batch(reader(BEFORE, [*BEFORE[:2], BEFORE[-1]]), [part], src, parts)
    assert not wrong['ok'] and wrong['page_diff'] == [2]


@pytest.mark.parametrize('ranges', [
    [], [[1, 2, 0], [2, 3, 1]], [[3, 4, 0], [1, 2, 1]], [[1, 1, False]], [[], 2],
])
def test_invalid_parts_are_rejected(tmp_path, ranges):
    src = tmp_path / '부분.hwpx'
    cfg = tmp_path / '쪽.json'
    cfg.write_text(json.dumps({src.name: ranges}), encoding='utf-8')
    with pytest.raises(ValueError):
        dept_check.part_map(cfg, [src])


def test_two_files_cannot_claim_the_same_page(tmp_path):
    a, b = tmp_path / '가.hwpx', tmp_path / '나.hwpx'
    cfg = tmp_path / '쪽.json'
    cfg.write_text(json.dumps({a.name: [[1, 1, 0], [4, 8, 1]], b.name: [2, 4, 2]}),
                   encoding='utf-8')
    with pytest.raises(ValueError, match='4쪽'):
        dept_check.part_map(cfg, [a, b])
