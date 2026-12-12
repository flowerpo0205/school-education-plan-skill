"""사람이 시작점을 표시한 가상 HWPX만 나눈다."""
from contextlib import nullcontext
import json
import zipfile

from lxml import etree as ET
from openpyxl import load_workbook
import pytest

from test_dept_flow import H, P, S, make_workbook, paragraph, read_xml, texts
from test_dept_v3 import table
from dept_detect import detect
from dept_hwpx import HEAD, HPF, load, pack, ser
from dept_split import split


NAMES = [dict(name='물결부', aliases=['물결팀', 'Ⅳ-1']), dict(name='달빛부'), dict(name='새싹팀')]


def sample(path):
    root = ET.Element(S+'sec')
    paragraph(root, '차례')
    line = paragraph(root, 'Ⅰ. 설문 분석')
    ET.SubElement(line.find(P+'t'), P+'tab').tail = '12'
    paragraph(root, 'Ⅰ. 설문 분석', True)
    table(paragraph(root, ''), '1) 물결팀')
    paragraph(root, 'Ⅱ. 학교 평가 결과', True)
    paragraph(root, '2) 달빛부')
    paragraph(root, 'Ⅲ. 통계 표', True)
    table(paragraph(root, ''), '3', '새싹팀')
    paragraph(root, 'Ⅳ. 부서별 운영 계획', True)
    table(paragraph(root, '', True), '01', '물결팀')
    paragraph(root, '물결 놀이를 한다.')
    box = ET.SubElement(paragraph(root, '', True), P+'drawText')
    paragraph(ET.SubElement(box, P+'subList'), '2. 달빛부')
    paragraph(root, '그림자 놀이를 한다.')
    box = ET.SubElement(paragraph(root, '', True), P+'drawText')
    paragraph(ET.SubElement(box, P+'subList'), '3. 작은 바다 여행')
    paragraph(root, '파도 소리를 듣는다.')
    paragraph(root, 'Ⅴ. 부록', True)
    paragraph(root, '제1절 =기호와 숫자 3')
    hpf = ET.Element('package')
    manifest = ET.SubElement(hpf, 'manifest')
    spine = ET.SubElement(hpf, 'spine')
    for key in ('header', 'section0'):
        ET.SubElement(manifest, 'item', id=key, href=f'Contents/{key}.xml')
        ET.SubElement(spine, 'itemref', idref=key)
    pack(path, {'mimetype': b'application/hwp+zip', HEAD: ser(ET.Element(H+'head', secCnt='1')),
                HPF: ser(hpf), 'Contents/section0.xml': ser(root)})


@pytest.fixture
def src(tmp_path):
    path = tmp_path/'작업.hwpx'
    sample(path)
    return path


def choose(src, marks=None, pages=None):
    import dept_outline as outline
    dest = src.with_name('부서범위_고르기.xlsx')
    outline.write_outline(src, dest, NAMES, pages=pages)
    wb = load_workbook(dest)
    rows = list(wb.active.values)
    assert rows[0] == ('번호', '제목', '쪽', '구역/문단 위치', 'AI 후보 부서', '교사 확정', '판단 근거', '확신', '메모',
                       '소속 확신', '시작 확신')
    assert all(row[4:8] == (None,) * 4 for row in rows[1:])
    data = {row[1]: row for row in rows[1:]}
    for title, name in (marks or {}).items():
        wb.active.cell(data[title][0]+1, 6, name)
    wb.save(dest)
    wb.close()
    return dest, data


MARKS = {'01 물결팀': '물결부', '2. 달빛부': '달빛부', '3. 작은 바다 여행': '물결부', 'Ⅴ. 부록': '끝'}


def test_detect_is_candidate_only_and_ignores_chapter_names(src):
    suggestion = detect(src, NAMES)
    assert suggestion['departments'] == []
    assert [c['top'] for c in suggestion['candidates'] if c.get('candidate')] == [9, 11]
    assert not {3, 5, 7}.intersection(c['top'] for c in suggestion['candidates'])


def test_outline_rows_and_no_implicit_selection(src, tmp_path):
    path, data = choose(src)
    assert data['Ⅰ. 설문 분석 12'][2] == 1
    assert '차례' in data['Ⅰ. 설문 분석 12'][8]
    for title in ('1) 물결팀', '2) 달빛부', '3 새싹팀'):
        assert data[title][4] is None and '제외' not in data[title][8]
    assert data['01 물결팀'][2:5] == (6, '0/9', None)
    assert data['2. 달빛부'][2:5] == (7, '0/11', None)
    assert '글상자' in data['3. 작은 바다 여행'][8]
    assert '제1절 =기호와 숫자 3' in data
    with pytest.raises(ValueError, match='시작'):
        split(src, tmp_path/'목록.xlsx', path, tmp_path/'시험', trial=True)
    assert not (tmp_path/'시험').exists()


def test_same_section_combined_preview_json_and_distribution(src, tmp_path, capsys):
    import dept_outline as outline
    path, _ = choose(src, MARKS)
    cfg, parts = tmp_path/'범위.json', tmp_path/'쪽범위.json'
    outline.main([str(src), str(path), '--preview', '--json', str(cfg), '--parts', str(parts)])
    out = capsys.readouterr().out
    assert '빈틈' in out and '미지정' in out and '새싹팀' in out
    assert '물결부' in out and '쪽' in out and '0/9' in out
    assert load(parts) == {'물결부.hwpx': [[6, 6, 1], [8, 8, 0]], '달빛부.hwpx': [[7, 7, 0]]}
    assert not load(cfg)['confirmed']
    book = tmp_path/'목록.xlsx'
    make_workbook(book)
    for file in [path, cfg]:
        folder = tmp_path/file.suffix[1:]
        manifest = split(src, book, file, folder, mode='requests', trial=True)
        assert len(manifest['departments']) == 2
        dep = manifest['departments'][0]
        assert dep['ranges'] == [dict(sec=0, start=9, end=11), dict(sec=0, start=13, end=15)]
        assert len(dep['items']) == 3
        part = folder/'배포'/'물결부'/'물결부.hwpx'
        assert read_xml(part, HEAD).get('secCnt') == '2'
        assert texts(read_xml(part, 'Contents/section1.xml')) == ['3. 작은 바다 여행', '파도 소리를 듣는다.']
        with zipfile.ZipFile(part) as z:
            assert '달빛부'.encode() not in b''.join(z.read(n) for n in z.namelist())
    with pytest.raises(ValueError, match='확인'):
        split(src, book, path, tmp_path/'배포', mode='requests')
    split(src, book, path, tmp_path/'정식', mode='requests', confirm=True, deadline='2033-01-01')


def test_pages_from_same_edition_and_stale_book(src, tmp_path):
    pages = ['차례Ⅰ.설문분석12', 'Ⅰ.설문분석1)물결팀', 'Ⅱ.학교평가결과2.달빛부', 'Ⅲ.통계표3새싹팀',
             '', 'Ⅳ.부서별운영계획', '', '01물결팀물결놀이를한다.', '2.달빛부그림자놀이를한다.',
             '3.작은바다여행파도소리를듣는다.', 'Ⅴ.부록제1절=기호와숫자3']
    path, data = choose(src, MARKS, pages)
    assert data['01 물결팀'][2] == 8
    assert data['2. 달빛부'][2] == 9
    with zipfile.ZipFile(src, 'a') as z:
        z.writestr('another', 'different')
    with pytest.raises(ValueError, match='작업본'):
        split(src, tmp_path/'목록.xlsx', path, tmp_path/'시험', trial=True)


@pytest.mark.parametrize('field,value', [('D', '0/2'), ('F', '=E2'), ('B', '교체한 제목')])
def test_moved_coordinates_and_formulas_are_blocked(src, tmp_path, field, value):
    path, data = choose(src, MARKS)
    wb = load_workbook(path)
    wb.active[field + str(data['01 물결팀'][0] + 1)] = value
    wb.save(path)
    wb.close()
    with pytest.raises(ValueError, match='위치|수식|제목'):
        split(src, tmp_path/'목록.xlsx', path, tmp_path/'시험', trial=True)
    assert not (tmp_path/'시험').exists()


def test_explicit_stop_gap_then_restart(src, tmp_path, capsys):
    import dept_outline as outline
    path, _ = choose(src, dict(MARKS, **{'2. 달빛부': '끝'}))
    cfg = tmp_path/'범위.json'
    outline.main([str(src), str(path), '--preview', '--json', str(cfg)])
    assert len(load(cfg)['departments']) == 1
    assert load(cfg)['departments'][0]['ranges'][0]['end'] == 11
    assert '0/11' in capsys.readouterr().out
    contents = load(cfg)
    contents['departments'].append(dict(name='가상부', sec=0, start=10, end=12))
    cfg.write_text(json.dumps(contents), encoding='utf-8')
    with pytest.raises(ValueError, match='겹'):
        split(src, tmp_path/'목록.xlsx', cfg, tmp_path/'시험', trial=True)


def test_chapter_filter_survives_group_and_section_changes(src, tmp_path):
    from test_apply_flow import rewrite

    def edit(root):
        paragraph(root, 'Ⅵ. 설문 분석')
        paragraph(root, '부서별 운영')
        paragraph(root, '1. 물결부')
    path = tmp_path/'설문.hwpx'
    rewrite(src, path, 'Contents/section0.xml', edit)
    second = ET.Element(S+'sec')
    paragraph(second, '2. 달빛부')
    paragraph(second, '제7장 활동 계획')
    paragraph(second, '3. 새싹팀')
    with zipfile.ZipFile(path, 'a') as z:
        z.writestr('Contents/section1.xml', ser(second))
    assert [(c['sec'], c['top']) for c in detect(path)['candidates'] if c['candidate']] == [
        (0, 9), (0, 11), (1, 2)]


def test_inferred_pages_do_not_override_later_title_matches(src):
    _, data = choose(src, pages=[''] * 6 + ['1)물결팀', 'Ⅳ.부서별운영계획'] + [''] * 4)
    assert data['Ⅳ. 부서별 운영 계획'][2] == 8
    assert data['Ⅲ. 통계 표'][2] <= 8


def test_toc_table_and_outline_style(tmp_path):
    head = ET.Element(H+'head')
    ET.SubElement(head, H+'style', id='1', name='개요 2')
    root = ET.Element(S+'sec')
    paragraph(root, '목차')
    run = paragraph(root, '')
    table(run, '항목', '쪽')
    for entry, page in [('달빛부', '12'), ('물결부', '14')]:
        tr = ET.SubElement(run.find(P+'tbl'), P+'tr')
        for value in (entry, page):
            paragraph(ET.SubElement(ET.SubElement(tr, P+'tc'), P+'subList'), value)
    paragraph(root, '제1장 학년별 활동')
    paragraph(root, '함께 그리기').getparent().set('styleIDRef', '1')
    path = tmp_path/'목차표.hwpx'
    pack(path, {'mimetype': b'application/hwp+zip', HEAD: ser(head), 'Contents/section0.xml': ser(root)})
    _, data = choose(path)
    for entry in ('달빛부 12', '물결부 14'):
        assert data[entry][4] is None and '차례' in data[entry][8]
    assert '함께 그리기' in data


def test_one_paragraph_two_titles_cannot_split_inside(src, tmp_path):
    from test_apply_flow import rewrite
    path = tmp_path/'두표제.hwpx'
    rewrite(src, path, 'Contents/section0.xml', lambda root: table(root[9].find(P+'run'), '3. 새싹팀'))
    config, rows = choose(path, {**MARKS, '3. 새싹팀': '새싹팀'})
    assert '같은 문단' in rows['3. 새싹팀'][8]
    with pytest.raises(ValueError, match='겹'):
        split(path, tmp_path/'목록.xlsx', config, tmp_path/'시험', trial=True)


def test_approved_activity_bundles_preserve_order_and_ownership(tmp_path):
    """설문에 이름이 먼저 나온 뒤 한 구역의 글상자 98개가 35개 담당 구간에 흩어져 있다."""
    from test_dept_flow import MAIN, make_book
    from test_apply_flow import rewrite
    from apply_changes import apply_changes
    from dept_outline import write_outline

    names = [f'가상{ch}팀' for ch in '가나다라마바사']
    roster = [dict(name=name) for name in names]
    owners = [names[(i * 35 // 98) % 7] for i in range(98)]
    def activities(root):
        del root[:]
        paragraph(root, '제1장 설문 분석')
        for i, name in enumerate(names):
            table(paragraph(root, ''), f'{i+1}) {name}')
        paragraph(root, '제2장 체험 활동')
        for i in range(98):
            run = paragraph(root, '', True)
            box = ET.SubElement(ET.SubElement(run, P+'container'), P+'drawText')
            paragraph(ET.SubElement(box, P+'subList'), f'별자리 여행 {i:02}')
            paragraph(root, f'운영 {i:02}회')
        paragraph(root, '부록', True)

    template, src, dst = [tmp_path/(t+'.hwpx') for t in ('틀', '직전', '반영')]
    make_book(template)
    rewrite(template, src, MAIN, activities)
    book, log, selection = [tmp_path/(t+'.xlsx') for t in ('안건', '변경', '선택')]
    make_workbook(book)
    wb = load_workbook(book)
    wb.active.delete_rows(2, 5)
    for i in (0, 3, 97):
        wb.active.append([i+1, '가상 활동', f'운영 {i:02}회', f'탐색 {i:02}회', '가상', '필수', '승인'])
    wb.save(book)
    wb.close()
    assert all(r['status'] == '반영' for r in apply_changes(src, book, dst, log))
    write_outline(dst, selection, roster)
    wb = load_workbook(selection)
    marked = 0
    titles = []
    for row in wb.active.iter_rows(min_row=2):
        assert row[4].value is None
        if row[1].value.startswith('별자리 여행'):
            i = int(row[1].value[-2:])
            titles.append(i)
            if i == 0 or owners[i] != owners[i-1]:
                row[5].value = owners[i]
                marked += 1
        if row[1].value == '부록':
            row[5].value = '끝'
    assert titles == list(range(98)) and marked == 35
    wb.save(selection)
    wb.close()
    folder = tmp_path/'묶음'
    depts = split(dst, log, selection, folder, trial=True)['departments']
    assert [d['name'] for d in depts] == names
    assert sum(len(d['items']) for d in depts) == 3
    for d in depts:
        name = d['name']
        assert len(d['ranges']) == 5
        path = folder/'배포'/name/(name+'.hwpx')
        values = [''.join(texts(p)) for i in range(5) for p in read_xml(path, f'Contents/section{i}.xml')]
        expected = [i for i, owner in enumerate(owners) if owner == name]
        assert values[::2] == [f'별자리 여행 {i:02}' for i in expected]
        assert values[1::2] == [('탐색' if i in (0, 3, 97) else '운영') + f' {i:02}회' for i in expected]
        assert all(owners[int(r['id'])-1] == name for r in d['items'])


def test_hwp_and_pdf_page_sources(src, tmp_path, monkeypatch):
    import fitz
    import hwp_com
    import dept_outline
    from test_validation_v3 import Reader
    from test_apply_flow import rewrite

    reader = Reader(['차례', '', '01 물결팀', '제1절 =기호와 숫자 3'], tables=3)
    reader.SetMessageBoxMode = lambda mode: None
    monkeypatch.setattr(hwp_com, 'hwp_session', lambda: nullcontext(reader))
    monkeypatch.setattr(hwp_com, 'run_timed', lambda fn, args, timeout: fn(*args))
    path = tmp_path/'한글.xlsx'
    dept_outline.main([str(src), str(path), '--hwp'])
    wb = load_workbook(path)
    row = next(r for r in wb.active.values if r[1] == '01 물결팀')
    assert row[2] == 3 and '한글 대조' in row[8]
    wb.close()
    assert '한글 대조' in (tmp_path/'한글_판단재료.md').read_text(encoding='utf-8')

    pdf, other, dest = tmp_path/'판.pdf', tmp_path/'다른판.hwpx', tmp_path/'대조.xlsx'
    with fitz.open() as doc:
        doc.new_page()
        doc.new_page().insert_text((72, 72), '1. Test Activity')
        doc.save(pdf)
    rewrite(src, other, 'Contents/section0.xml', lambda root: paragraph(root, '1. Test Activity'))
    dept_outline.main([str(other), str(dest), '--pdf', str(pdf)])
    wb = load_workbook(dest)
    row = next(r for r in wb.active.values if r[1] == '1. Test Activity')
    assert row[2] == 2 and 'PDF 대조' in row[8]
    wb.close()
    assert 'PDF 대조' in (tmp_path/'대조_판단재료.md').read_text(encoding='utf-8')


def test_toc_entry_without_leaders_and_short_first_cell(tmp_path):
    from dept_outline import write_outline
    root = ET.Element(S+'sec')
    paragraph(root, '차례')
    paragraph(root, '1. 물결부')
    paragraph(root, 'Ⅰ. 동아리 활동', True)
    table(paragraph(root, ''), '물과 빛', '다음 칸')
    path, out = tmp_path/'표제.hwpx', tmp_path/'선택.xlsx'
    pack(path, {'mimetype': b'application/hwp+zip', HEAD: ser(ET.Element(H+'head')),
                'Contents/section0.xml': ser(root)})
    write_outline(path, out)
    wb = load_workbook(out)
    data = {r[1]: r for r in wb.active.values}
    assert data['1. 물결부'][4] is None
    assert '물과 빛' in data
    wb.close()


def test_separate_chapter_number_and_unlisted_titles_remain_visible(tmp_path):
    root = ET.Element(S+'sec')
    for label in ('Ⅰ. 통계', '1. 물결팀', 'Ⅱ', '운영 계획', '물결팀', '은하수부'):
        paragraph(root, label)
    path = tmp_path/'장번호.hwpx'
    pack(path, {'mimetype': b'application/hwp+zip', HEAD: ser(ET.Element(H+'head')),
                'Contents/section0.xml': ser(root)})
    _, data = choose(path)
    assert data['1. 물결팀'][4] is None
    assert data['물결팀'][4] is None
    assert (tmp_path/'부서범위_판단재료.md').read_text(encoding='utf-8').count('학교 목록 · 물결부 (100점)') == 2
    assert 'Ⅱ' in data and data['은하수부'][4] is None
