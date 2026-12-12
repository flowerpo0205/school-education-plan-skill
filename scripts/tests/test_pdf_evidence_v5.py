"""가상 PDF는 PyMuPDF 내장 한글 글꼴을 쓴다. 한글 COM, 실제 학교, 외부 글꼴이 필요 없다."""
import fitz
import pytest
from openpyxl import load_workbook

from dept_detect import compact
from dept_evidence import evidence_path
from dept_hwpx import sha
from dept_outline import main, write_outline
from dept_selection import SHEET, inspect_book, read_marks, review


@pytest.fixture
def example(tmp_path):
    src = tmp_path / '가상.PDF'
    with fitz.open() as doc:
        def put(x, y, text, size=11):
            page.insert_text((x, y), text, fontsize=size, fontname='korea')

        page = doc.new_page()
        put(80, 70, '차례', 20)
        put(80, 120, '1. 물결팀 ........ 1')
        put(80, 145, '2. 별빛실 ........ 2')
        page = doc.new_page()
        put(80, 105, '1. 물결팀', 20)
        put(80, 136, '개울의 방향을 관찰한다.')
        put(80, 158, '담당: 물결팀')
        put(80, 180, '교사: 박가상')
        put(80, 208, '010-0000-0000')
        page.insert_text((80, 260), 'Bold heading', fontsize=15, fontname='hebo')
        put(80, 300, '물의 높이를 기록한다.')
        put(280, 805, '1')
        page = doc.new_page()
        put(80, 100, '2. 별빛실', 18)
        put(80, 130, '별자리 찾기')
        put(80, 200, '업무분장', 16)
        for y, cells in [(230, ['부서', '성명', '담당 업무']),
                         (255, ['물결팀', '김가상', '물길 관찰']),
                         (280, ['별빛실', '라가상', '별자리 찾기'])]:
            for x, value in zip([75, 180, 285], cells):
                put(x, y, value)
        put(280, 805, '2')
        for _ in range(7):
            page = doc.new_page()
        put(80, 110, '부록', 20)
        put(280, 805, '9')
        doc.set_toc([[1, '제1장 물결팀', 2], [2, '김가상의 기록', 3]])
        doc.save(src)
    return src, tmp_path / '부서범위_고르기.xlsx'


def test_pdf_positions_toc_table_and_privacy(example):
    src, path = example
    before = sha(src)
    main([str(src), str(path), '--no-dictionary'])
    md = evidence_path(path).read_text(encoding='utf-8')
    assert 'PDF 물리 쪽' in md and '인쇄 쪽 추정 · 9' in md
    assert '차례 인식 · 2건' in md and '차례 추정 쪽 · 1' in md
    assert '책갈피 1단계 · 2쪽 · 제1장 물결팀' in md
    assert '업무분장 표 추정' in md and '표 머리' in md
    assert '업무분장 표 행 추정' in md and '물길관찰' in compact(md)
    assert '담당 표기 · 소속 단서만' in md
    assert '20.0pt' in md and '15.0pt · 굵게' in md
    assert '공개 사전 미사용' in md and '\n- 사전 · ' not in md
    book = load_workbook(path, read_only=True)
    try:
        _, meta, choices = inspect_book(book)
        assert meta['pdf_only'] and meta['page_count'] == 10 and not choices
        header, *rows = list(book[SHEET].values)
        assert header[3] == 'PDF 쪽/줄(0부터)'
        assert all(r[4:8] == (None,)*4 and r[9:] == (None, None) for r in rows)
        assert {r[2] for r in rows} == set(range(1, 11))
        assert any(r[1] == '[그림/빈 쪽]' for r in rows)
        for n, title, page, pos, *_ in rows:
            assert pos.split('/')[0] == str(page-1)
            assert f'### {n}. {title} ({pos})' in md
        material = compact(md + str(rows) + str(meta))
        for personal in ('박가상', '김가상', '라가상', '010-0000-0000'):
            assert personal not in material
        assert '[가림]' in md
    finally:
        book.close()
    section = md.partition('## 2쪽')[2].split('### ')[1]
    assert '본문앞부분·개울의방향' in compact(section)
    review(src, path)
    assert sha(src) == before
    with pytest.raises(FileExistsError):
        write_outline(src, path)


def test_pdf_read_only_and_proposal_review(example):
    src, path = example
    write_outline(src, path, [dict(name='물결팀')])
    assert '학교 목록 · 물결팀 (100점)' in evidence_path(path).read_text(encoding='utf8')
    book = load_workbook(path)
    ws = book[SHEET]
    row = next(r[0].row for r in ws.iter_rows(min_row=2) if r[2].value == 2)
    for column, val in zip('EGHJK', ['물결팀', '2쪽 물길 관찰', '중간', '높음', '중간']):
        ws[f'{column}{row}'] = val
    book.save(path)
    book.close()
    main([str(src), str(path), '--review'])
    with pytest.raises(ValueError, match='검토 전용'):
        read_marks(path)
    with pytest.raises(ValueError, match='검토 전용'):
        review(src, path, approve_high=path.with_name('확정.xlsx'))
    for flag in [['--preview'], ['--hwp'], ['--pdf', str(src)], ['--approve-high', '확정.xlsx']]:
        with pytest.raises(SystemExit):
            main([str(src), str(path), *flag])


def test_no_bookmarks_dictionary_switch_and_tampering(tmp_path, monkeypatch):
    import dept_pdf
    src = tmp_path / '차례없음.pdf'
    with fitz.open() as doc:
        page = doc.new_page()
        page.insert_text((80, 100), '물결팀', fontsize=20, fontname='korea')
        page.insert_text((80, 150), '관찰을 시작한다.', fontsize=11, fontname='korea')
        doc.save(src)
    path = tmp_path / '빈표.xlsx'
    monkeypatch.setattr(dept_pdf, 'dictionary_keys', lambda: pytest.fail('사전 접근'))
    write_outline(src, path, use_dictionary=False)
    assert '차례 대안' in evidence_path(path).read_text(encoding='utf8')
    monkeypatch.setattr(dept_pdf, 'dictionary_keys', lambda: [('물결팀', dict(name='하천'))])
    other = tmp_path / '두번째.xlsx'
    write_outline(src, other)
    assert '사전 · 하천 (100점)' in evidence_path(other).read_text(encoding='utf8')
    book = load_workbook(path)
    book[SHEET]['D2'] = '1/22'
    book.save(path)
    book.close()
    with pytest.raises(ValueError, match='위치'):
        review(src, path)


def test_distinguish_after_school_work_from_person_column(tmp_path):
    src = tmp_path / '활동.pdf'
    with fitz.open() as doc:
        page = doc.new_page()
        for y, text in enumerate(['9. 방과후·돌봄', '방과후/돌봄부 운영 계획', '담당: 방가상'], 1):
            page.insert_text((70, 80+y*32), text, fontsize=17, fontname='korea')
        page.insert_text((70, 320), '라가상 작곡', fontsize=17, fontname='korea')
        page.insert_text((70, 355), '노가상', fontsize=17, fontname='korea')
        page.insert_text((200, 355), '작사', fontsize=17, fontname='korea')
        for y, labels in [(230, ('부서', '성명', '담당 업무')), (260, ('달빛팀', '방과후', '생활 교육'))]:
            for x, value in zip((70, 170, 270), labels):
                page.insert_text((x, y), value, fontsize=11, fontname='korea')
        doc.save(src)
    path = tmp_path / '선택표.xlsx'
    write_outline(src, path, use_dictionary=False)
    text = compact(evidence_path(path).read_text(encoding='utf8'))
    assert '방과후·돌봄' in text and '방과후/돌봄부' in text
    assert '라가상' not in text and '노가상' not in text
    assert '방가상' not in text and '달빛팀|[가림]|생활교육' in text
