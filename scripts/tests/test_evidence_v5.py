"""가상 학교 세 곳의 HWPX에서 판단 재료와 빈 선택표까지 확인한다."""
import json

from lxml import etree as ET
from openpyxl import load_workbook
import pytest

from test_dept_flow import H, P, S, paragraph
from dept_hwpx import HEAD, pack, ser
from dept_outline import COLUMNS, write_outline


@pytest.fixture
def example_dictionary(tmp_path, monkeypatch):
    import dept_evidence
    path = tmp_path/'가상사전.json'
    groups = [dict(name='물결부', aliases=['물결부', '물결팀'])]
    path.write_text(json.dumps(dict(departments=groups)), encoding='utf-8')
    monkeypatch.setattr(dept_evidence, 'DICTIONARY', path)


def extract(folder, kind, *sections, names=None, head=None):
    src = folder / f'가상_{kind}.hwpx'
    if head is None:
        head = ET.Element(H+'head', secCnt=str(len(sections)))
    pack(src, {'mimetype': b'application/hwp+zip',
               HEAD: ser(head),
               **{f'Contents/section{i}.xml': ser(root) for i, root in enumerate(sections)}})
    dest = folder / '부서범위_고르기.xlsx'
    write_outline(src, dest, names)
    evidence = (folder / '부서범위_판단재료.md').read_text(encoding='utf-8')
    wb = load_workbook(dest, read_only=True)
    try:
        header, *rows = wb['부서범위'].values
    finally:
        wb.close()
    assert header == COLUMNS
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


def test_chapter_toc_and_body_prefix(tmp_path, example_dictionary):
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


def test_table_title_and_later_rows_remain_visible_in_survey(tmp_path, example_dictionary):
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
    assert '녹음 자료 수집' in prefix(unknown) and '[가림]' in unknown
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
    assert '담당자 [가림]' in prefix(spring) and '가상 담당 나' not in evidence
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


def test_number_title_page_table_without_heading_does_not_spread_to_body(tmp_path):
    root = ET.Element(S+'sec')
    table(root, ('1', '물결부', '12'), ('2', '달빛팀', '24'), ('3', '별빛실', '28'))
    paragraph(root, '1. 목적')
    paragraph(root, '세부 사업 ... 38')
    paragraph(root, '1. 추진 방침')
    table(root, ('사업', '금액'), ('체험', '500'), ('연수', '600'))
    paragraph(root, '2. 달빛팀')
    blocks, evidence = extract(tmp_path, '무표제차례', root)
    assert '차례 인식 · 3건' in evidence
    for entry in ('1 물결부 12', '2 달빛팀 24', '3 별빛실 28'):
        block = blocks[entry, 1, '0/0']
        assert '출처 · 차례 추정' in block and '간지 여부 · 차례 간지 추정' in block
    assert '출처 · 차례' not in blocks['세부 사업 ... 38', 1, '0/2']
    assert '출처 · 차례' not in blocks['2. 달빛팀', 1, '0/5']


def test_split_contents_marker_and_toc_style_on_body(tmp_path):
    head, root = ET.Element(H+'head'), ET.Element(S+'sec')
    ET.SubElement(head, H+'style', id='1', name='차례 1')
    paragraph(root, '목')
    paragraph(root, '차')
    paragraph(root, '같이 가꾸기 21')
    paragraph(root, '함께 걷기 23')
    paragraph(root, '함께 걷기').getparent().set('styleIDRef', '1')
    paragraph(root, '재료 ... 200')
    blocks, evidence = extract(tmp_path, '목차분리', root, head=head)
    assert '차례 인식 · 2건' in evidence
    assert '출처 · 차례' not in blocks['함께 걷기', 1, '0/4']
    assert '출처 · 차례' not in blocks['재료 ... 200', 1, '0/5']


def test_no_contents_has_chapter_large_type_and_picture_fallback(tmp_path):
    head, root = ET.Element(H+'head'), ET.Element(S+'sec')
    ET.SubElement(head, H+'charPr', id='1', height='1800')
    paragraph(root, 'Ⅰ. 운영 계획')
    ET.SubElement(paragraph(root, '', True), P+'pic')
    for title in ('탐구 활동', '우리의 생활', '별빛실'):
        paragraph(root, title).set('charPrIDRef', '1')
    blocks, evidence = extract(tmp_path, '무차례', root, head=head)
    assert '차례 인식 · 0건' in evidence
    assert '장 제목 1곳' in evidence and '큰 글씨·제목 서식 3곳' in evidence
    assert '간지 여부 · 그림 표지 추정' in blocks['[그림]', 2, '0/1']
    assert '다음 후보 위치 · 0/2 · 2쪽 · 탐구 활동' in blocks['[그림]', 2, '0/1']
    assert '다음 후보 위치 · 0/3' in blocks['탐구 활동', 2, '0/2']
    assert '다음 후보 위치 · 0/4' in blocks['우리의 생활', 2, '0/3']


def test_owner_is_not_a_new_heading_and_roster_names_survive_sections(tmp_path):
    first, last = ET.Element(S+'sec'), ET.Element(S+'sec')
    paragraph(first, '1. 바다 팀')
    paragraph(first, '담당: 바다ㆍ놀이부')
    paragraph(last, '2. 햇살실')
    paragraph(last, '3. 바다 팀')
    roster = [dict(name='바다·놀이부', aliases=['바다팀'])]
    blocks, _ = extract(tmp_path, '활동', first, last, names=roster)
    initial = blocks['1. 바다 팀', 1, '0/0']
    assert '학교 목록 · 바다·놀이부 (100점)' in initial
    assert '다음 후보 위치 · 1/0' in initial
    assert '담당 표기 · 소속 단서만' in blocks['담당: 바다ㆍ놀이부', 1, '0/1']
    assert '직전 부서 단서 · 바다·놀이부' in blocks['2. 햇살실', 2, '1/0']
    assert '직전 부서 단서 · 햇살실' in blocks['3. 바다 팀', 2, '1/1']


def test_names_masked_in_table_heading_box_prior_paragraph_and_workbook(tmp_path):
    root = ET.Element(S+'sec')
    first, second, third, fourth = [family + '가상' for family in '김박최이']
    paragraph(root, f'{first}의 회의 기록')
    paragraph(root, second)
    box = ET.SubElement(paragraph(root, ''), P+'drawText')
    paragraph(ET.SubElement(box, P+'subList'), '담당 교사: ' + ' '.join(third))
    paragraph(root, f'교무부 ({fourth})')
    paragraph(root, '업무분장')
    table(root, ('부서명', '성 명', '담당 업무'),
          ('교무부', first, '교육과정 운영'), ('햇살실', 'Example Person', '안전교육'))
    table(root, ('담당자', 'Example Other', '연락처', '010-0000-0000'))
    blocks, material = extract(tmp_path, '가림', root)
    titles = '\n'.join(title for title, _, _ in blocks)
    for secret in (first, second, third, fourth, 'Example', '010-0000-0000'):
        assert secret not in ''.join((material + titles).split())
    assert all(s in material for s in ('[가림]', '업무분장 표 추정', '교무부', '교육과정 운영', '햇살실', '안전교육'))


def test_shared_dictionary_aliases_are_hints_grade_numbers_are_distinct(tmp_path, monkeypatch):
    import dept_evidence
    dictionary = tmp_path/'사전.json'
    entries = [dict(name=group, aliases=['물결팀']) for group in ('호수', '바다')]
    dictionary.write_text(json.dumps(dict(departments=entries)), encoding='utf-8')
    monkeypatch.setattr(dept_evidence, 'DICTIONARY', dictionary)
    root = ET.Element(S+'sec')
    for value in ('물결팀', '바다', '1학년부', '2학년부'):
        paragraph(root, value)
    roster = [dict(name=f'{i}학년부') for i in (1, 2)]
    blocks, _ = extract(tmp_path, '겹친사전', root, names=roster)
    assert '호수 (100점), 바다 (100점)' in blocks['물결팀', 1, '0/0']
    assert '사전 ·' not in blocks['바다', 1, '0/1']
    assert '학교 목록 · 1학년부 (100점)' in blocks['1학년부', 1, '0/2']
    assert '학교 목록 · 2학년부 (100점)' in blocks['2학년부', 1, '0/3']


def test_toc_in_one_cell_and_divider_bullets_but_not_grade_data(tmp_path):
    root = ET.Element(S+'sec')
    table(root, ('1. 물결부 101',))
    cell = root.find('.//'+P+'subList')
    paragraph(cell, '2. 바다실 107')
    paragraph(cell, '3. 하늘팀 109')
    table(root, ('번호', '활동', '학년'), ('1', '탐방', '3'), ('2', '연구', '4'))
    paragraph(root, '· 새싹 기르기 / 110', True)
    paragraph(root, '· 여름 나기 / 112')
    paragraph(root, '여름 나기 물결부(가상명)')
    paragraph(root, '겨울 나기')
    blocks, evidence = extract(tmp_path, '간지', root)
    assert '차례 인식 · 5건' in evidence
    assert all(('출처 · 차례 추정' in blocks[s, 1, '0/0'])
               for s in ('1. 물결부 101', '2. 바다실 107', '3. 하늘팀 109'))
    assert '가상명' not in evidence
    assert '직전 부서 단서 · 물결부' in blocks['겨울 나기', 2, '0/5']


def test_role_names_are_masked_and_short_work_titles_are_preserved(tmp_path):
    root = ET.Element(S+'sec')
    activities = '위원회 여름방학 한글날 인성 정보통신 한자 진로 전통 인권'.split()
    activities.extend(['교무부 주관', '연구부 협조'])
    for subject in activities:
        paragraph(root, subject)
    names = ['가상인', '가상명', '라가상', '임'+'가상', '홍'+'가상', '전'+'가상']
    for label in (f'담당자 : {names[0]}', f'{names[0]} 교사', f'교사명 : {names[1]}',
                  f'이름: {names[2]}', f'물결부 | {names[3]}', f'{names[4]}(생활부)',
                  f'교무부장{names[5]}'):
        paragraph(root, label)
    table(root, ('담당자명', '업무'), ('가 상 명', '여름방학'))
    blocks, evidence = extract(tmp_path, '직함', root)
    assert not any(s in ''.join(evidence.split()) for s in names)
    assert set(activities).issubset({title for title, _, _ in blocks})
    assert '물결부' in evidence and '생활부' in evidence and '교무부장' in evidence
