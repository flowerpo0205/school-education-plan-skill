"""가상 학교 세 곳의 HWPX에서 판단 재료와 빈 선택표까지 확인한다."""
from lxml import etree as ET
from openpyxl import load_workbook

from test_dept_flow import H, P, S, paragraph
from dept_hwpx import HEAD, pack, ser
from dept_outline import write_outline


def extract(folder, kind, *sections):
    src = folder / f'가상_{kind}.hwpx'
    pack(src, {'mimetype': b'application/hwp+zip',
               HEAD: ser(ET.Element(H+'head', secCnt=str(len(sections)))),
               **{f'Contents/section{i}.xml': ser(root) for i, root in enumerate(sections)}})
    dest = folder / '부서범위_고르기.xlsx'
    write_outline(src, dest)
    evidence = (folder / '부서범위_판단재료.md').read_text(encoding='utf-8')
    wb = load_workbook(dest, read_only=True)
    try:
        header, *rows = wb['부서범위'].values
    finally:
        wb.close()
    assert header == ('번호', '제목', '쪽', '구역/문단 위치', 'AI 후보 부서', '교사 확정',
                      '판단 근거', '확신', '메모')
    assert all(row[4:8] == (None, None, None, None) for row in rows)

    # 번호·쪽·위치까지 맞춰 같은 제목이 다시 나와도 해당 본문만 대조한다.
    blocks = {}
    for n, title, page, pos, *_ in rows:
        group = evidence.partition(f'\n## {page}쪽')[2].partition('\n## ')[0]
        heading = f'\n### {n}. {title} ({pos})'
        assert heading in group, f'{page}쪽에서 {heading.strip()} 누락'
        blocks[title, page, pos] = group.partition(heading)[2].partition('\n### ')[0]
    return blocks, evidence


def table(root, *rows):
    tbl = ET.SubElement(paragraph(root, ''), P+'tbl', rowCnt=str(len(rows)), colCnt=str(len(rows[0])))
    for i, values in enumerate(rows):
        tr = ET.SubElement(tbl, P+'tr')
        for j, value in enumerate(values):
            cell = ET.SubElement(tr, P+'tc')
            paragraph(ET.SubElement(cell, P+'subList'), value)
            ET.SubElement(cell, P+'cellAddr', rowAddr=str(i), colAddr=str(j))


def prefix(block):
    return next(line.removeprefix('- 본문 앞부분 · ') for line in block.splitlines()
                if line.startswith('- 본문 앞부분 · '))


def test_chapter_toc_and_body_prefix(tmp_path):
    root = ET.Element(S+'sec')
    paragraph(root, '차례')
    entry = paragraph(root, '제1장 물결부')
    ET.SubElement(entry.find(P+'t'), P+'tab').tail = '2'
    paragraph(root, '제1장 물결부', True)
    paragraph(root, '제1절 물결팀의 물길 찾기')
    run = paragraph(root, '연못의 흐름을 관찰한다.')
    for tag in ('header', 'footer', 'fieldBegin'):
        hidden = ET.SubElement(run, P+tag, type='MEMO')
        paragraph(ET.SubElement(hidden, P+'subList'), '숨은 문구')
    paragraph(root, '물방울' * 200 + '생략될 뒷부분')
    paragraph(root, '제2장 학년별 계획', True)
    paragraph(root, '학년별 발표회를 준비한다.')

    blocks, evidence = extract(tmp_path, '장별부서', root)
    assert '차례' in blocks['제1장 물결부 2', 1, '0/1']
    assert '물결부 (100점)' in blocks['제1장 물결부', 2, '0/2']
    section = blocks['제1절 물결팀의 물길 찾기', 2, '0/3']
    assert '물결부 (50점)' in section
    assert prefix(section) == ('연못의 흐름을 관찰한다. ' + '물방울' * 200)[:500]
    assert '숨은 문구' not in evidence
    assert '학년별 발표회' in blocks['제2장 학년별 계획', 3, '0/6']


def test_table_title_and_later_rows_remain_visible_in_survey(tmp_path):
    root = ET.Element(S+'sec')
    paragraph(root, 'Ⅰ. 설문 및 평가 결과')
    table(root, ('부서명', '응답 비율'), ('물결팀', '만족 82%'))
    paragraph(root, 'Ⅱ. 운영 계획', True)
    table(root, ('01', '물결팀'), ('시기', '탐구 내용'), ('여름', '빗물의 흐름 조사'))
    table(root, ('소리를 모아', '담당자'), ('녹음 자료 수집', '가상 담당 가'))

    blocks, _ = extract(tmp_path, '표첫행', root)
    survey = blocks['부서명', 1, '0/1']
    assert '표 머리' in survey and '응답 비율' in survey and '만족 82%' in survey
    team = blocks['01 물결팀', 2, '0/3']
    assert '표 첫 행' in team and '빗물의 흐름 조사' in prefix(team)
    assert any('표 머리' in line and '시기 | 탐구 내용' in line for line in team.splitlines())
    assert '01 물결팀' not in prefix(team)
    assert '사전' in team and '물결부 (100점)' in team
    unknown = blocks['소리를 모아', 2, '0/4']
    assert '녹음 자료 수집' in prefix(unknown) and '가상 담당 가' in unknown
    assert not any('표 머리' in line and '가상 담당 가' in line for line in unknown.splitlines())
    assert '빗물의 흐름 조사' not in prefix(unknown)


def test_scattered_boxes_and_duty_table_location(tmp_path):
    first, last = ET.Element(S+'sec'), ET.Element(S+'sec')
    for root, action in [(first, '봄철 별자리 관찰'), (last, '겨울철 별자리 기록')]:
        run = paragraph(root, '')
        box = ET.SubElement(ET.SubElement(run, P+'container'), P+'drawText')
        inner = ET.SubElement(box, P+'subList')
        paragraph(inner, '하늘 공방')
        paragraph(inner, '담당자 가상 담당 나')
        paragraph(root, action)
    paragraph(first, '제2장 공통 활동', True)
    paragraph(first, '공동 전시회 준비')
    paragraph(last, '부록 업무 분장', True)
    table(last, ('부서', '담당자', '담당 업무'), ('빛채움', '가상 담당 나', '별자리 관찰'))

    blocks, evidence = extract(tmp_path, '흩어진부서', first, last)
    spring, winter = blocks['하늘 공방', 1, '0/0'], blocks['하늘 공방', 3, '1/0']
    assert '글상자' in spring and '담당자·부서 표기' in spring
    assert '담당자 가상 담당 나' in prefix(spring)
    assert '봄철 별자리 관찰' in prefix(spring) and '겨울철 별자리 기록' in prefix(winter)
    assert '공동 전시회 준비' not in prefix(spring)
    assert '봄철 별자리 관찰' not in prefix(winter)
    assert '빛채움' in blocks['부서', 4, '1/3']
    assert any('업무분장 표' in line and '1/3' in line for line in evidence.splitlines())


def test_unlisted_heading_and_late_owner_without_dictionary(tmp_path, monkeypatch):
    import dept_evidence
    monkeypatch.setattr(dept_evidence, 'DICTIONARY', tmp_path/'없는사전.json')
    root = ET.Element(S+'sec')
    paragraph(root, '제1장 함께 하는 일')
    paragraph(root, '숲을 잇는 사람들')
    paragraph(root, '나무를 살핀다. ' * 90 + '담당 부서 새싹 모임.')
    blocks, evidence = extract(tmp_path, '장별부서', root)
    block = blocks['숲을 잇는 사람들', 1, '0/1']
    assert '나무를 살핀다.' in prefix(block) and '새싹 모임' not in prefix(block)
    assert any('담당자·부서 표기' in line and '0/2' in line and '새싹 모임' in line
               for line in evidence.splitlines())


def test_title_and_text_in_same_cell_and_next_page(tmp_path):
    root = ET.Element(S+'sec')
    table(root, ('하늘 공방',))
    ET.SubElement(root.find('.//'+P+'t'), P+'lineBreak').tail = '담당 가상 모임'
    paragraph(root.find('.//'+P+'subList'), '구름을 관찰한다.')
    paragraph(root, '별빛공방', True)
    paragraph(root, '빛과 거리를 기록한다.')
    blocks, _ = extract(tmp_path, '표첫행', root)
    assert prefix(blocks['하늘 공방', 1, '0/0']) == '담당 가상 모임 구름을 관찰한다.'
    assert prefix(blocks['별빛공방', 2, '0/1']) == '빛과 거리를 기록한다.'
