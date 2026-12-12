"""대기 항목 한 건의 본문 문단 또는 한 표 안의 지정 칸만 대조·수정한다."""
import re
import zipfile

from lxml import etree as ET

from dept_hwpx import HEAD, P, clear_lines, save_book, xml
from hwpx_edits import EXCLUDED, _table_paths


def _index(data, key):
    value = data.get(key) if isinstance(data, dict) else None
    if type(value) is not int or value < 0:
        raise ValueError(f'{key} 위치는 0부터 세는 정수로 지정하세요.')
    return value


def _cells(outer, path):
    # hwpx2txt의 위치 목록과 동일한 경로를 쓴다. 안쪽 표의 칸은 섞지 않는다.
    table = next((t for t, address in _table_paths(outer).items() if address == path), None)
    if table is None or any(a.tag in EXCLUDED for a in table.iterancestors()):
        raise ValueError('지정한 본문 표 경로를 확인하세요.')
    cells = {}
    for cell in table.findall(P+'tr/'+P+'tc'):
        addr = cell.find(P+'cellAddr')
        if addr is None or not all(addr.get(k, '').isdecimal() for k in ('rowAddr', 'colAddr')):
            raise ValueError('주소가 없는 칸이 있습니다. 표를 확인하세요.')
        key = int(addr.get('rowAddr')), int(addr.get('colAddr'))
        if key in cells:
            raise ValueError('같은 주소의 칸이 여럿입니다. 표를 확인하세요.')
        cells[key] = cell
    return cells


def _paragraph(outer, cells, change):
    if cells is None:
        if any(key in change for key in ('row', 'col', 'cell_paragraph')):
            raise ValueError('셀을 고치려면 표 경로를 지정하세요.')
        return outer
    addr = _index(change, 'row'), _index(change, 'col')
    if addr not in cells:
        raise ValueError(f'셀 {addr}을 찾을 수 없습니다. 병합 칸은 왼쪽 위 주소를 쓰세요.')
    paragraphs = cells[addr].findall(P+'subList/'+P+'p')
    if len(paragraphs) != 1 and 'cell_paragraph' not in change:
        raise ValueError(f'셀 {addr}의 문단 수를 확인하고 cell_paragraph를 지정하세요.')
    i = _index(change, 'cell_paragraph') if 'cell_paragraph' in change else 0
    if i >= len(paragraphs):
        raise ValueError(f'셀 {addr}의 지정한 문단을 찾을 수 없습니다.')
    return paragraphs[i]


def _text(para):
    """구역·단 설정은 보존한다. 개체 앞뒤 글자나 서로 다른 칸을 이어 붙이지 않는다."""
    parts = []
    for node in para.findall(P+'run/*'):
        if node.tag == P+'secPr' or (node.tag == P+'ctrl' and len(node) == 1
                                     and node[0].tag == P+'colPr'):
            continue
        if node.tag != P+'t' or len(node):
            raise ValueError('개체·메모·탭·줄바꿈이 있는 문단은 직접 확인하세요.')
        parts.append(node.text or '')
    return ''.join(parts)


def _inspect(root, target, edits):
    top = _index(target, 'paragraph')
    if target.keys() - {'section', 'paragraph', 'table_path'}:
        raise ValueError('위치에는 section, paragraph, table_path만 적으세요.')
    paragraphs = root.findall(P+'p')
    if top >= len(paragraphs):
        raise ValueError('지정한 최상위 문단을 찾을 수 없습니다.')
    outer = paragraphs[top]
    path = target.get('table_path', '')
    cells = None if path == '' else _cells(outer, path)
    if not isinstance(edits, list) or not edits:
        raise ValueError('반영할 문단 또는 칸을 지정하세요.')
    changes = {}
    states = set()
    for change in edits:
        if not isinstance(change, dict) or not all(isinstance(change.get(k), str)
                                                   for k in ('before', 'after')):
            raise ValueError('before와 after에 각각 문단 전체를 문자열로 적으세요.')
        if change.keys() - {'row', 'col', 'cell_paragraph', 'before', 'after'}:
            raise ValueError('수정에는 row, col, cell_paragraph, before, after만 적으세요.')
        before, after = change['before'], change['after']
        if before == after or not after.strip() or re.search(r'[\x00-\x1f]', before + after):
            raise ValueError('같은 값, 빈 결과, 제어 문자 또는 여러 줄을 확인하세요.')
        para = _paragraph(outer, cells, change)
        if para in changes:
            raise ValueError('같은 문단의 수정은 한 건으로 합치세요.')
        current = _text(para)
        if current not in (before, after):
            raise ValueError('문단 또는 셀 내용이 원문·승인값과 다릅니다. 위치와 회신을 대조하세요.')
        states.add('before' if current == before else 'after')
        changes[para] = after
    if len(states) != 1:
        raise ValueError('일부만 반영됐습니다. 원문과 회신을 대조하세요.')
    return states.pop(), changes


def check_section(root, target, edits):
    """지정 구역의 변경 전·후를 판별한다. 혼재하거나 충돌하면 보류한다."""
    return _inspect(root, target, edits)[0]


def _section(z, target):
    name = f"Contents/section{_index(target, 'section')}.xml"
    names = z.namelist()
    if not {'mimetype', HEAD, name}.issubset(names) or len(names) != len(set(names)):
        raise ValueError('HWPX 필수 파일 또는 지정 구역이 없거나 파일명이 중복됩니다.')
    return xml(z, name)


def check_hwpx(src, target, edits):
    with zipfile.ZipFile(src) as z:
        return check_section(_section(z, target), target, edits)


def _write(para, value, head):
    # 기존 글자 조각의 길이와 글자 모양을 지키고 남은 글은 마지막 조각에 넣는다.
    nodes = [t for t in para.findall(P+'run/'+P+'t') if t.text]
    if not nodes:
        node = para.find(P+'run/'+P+'t')
        if node is None:
            run = para.find(P+'run')
            if run is None:
                run = ET.SubElement(para, P+'run', charPrIDRef='0')
            node = ET.SubElement(run, P+'t')
        nodes = [node]
    for node in nodes[:-1]:
        size = len(node.text)
        node.text, value = value[:size], value[size:]
    nodes[-1].text = value
    clear_lines(para, head)


def patch_hwpx(src, dst, target, edits):
    """모든 위치와 기존값이 맞을 때만 새 파일에 쓴다. 다른 구역은 재직렬화하지 않는다."""
    with zipfile.ZipFile(src) as z:
        root = _section(z, target)
        state, changes = _inspect(root, target, edits)
        if state != 'before':
            raise ValueError('이미 반영된 값입니다. 수합본을 확인하세요.')
        head = xml(z, HEAD)
    for para, value in changes.items():
        _write(para, value, head)
    if check_section(root, target, edits) != 'after':
        raise ValueError('지정 위치의 반영 결과를 확인하세요.')
    save_book(src, dst, {target['section']: root})
