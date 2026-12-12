"""수정한 문단의 직접 글자와 제어 위치로 줄 정보를 다시 만든다. 길이 단위는 HWPUNIT."""
from unicodedata import combining, east_asian_width

from lxml import etree as ET

P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
H = '{http://www.hancom.co.kr/hwpml/2011/head}'


def number(node, key, default=0):
    return int(node.get(key) or default) if node is not None else default


def inner_width(size, margin):
    return number(size, 'width') - number(margin, 'left') - number(margin, 'right')


def line_width(p, old):
    # 병합한 칸의 cellSz는 이미 병합 후 폭이다. 가장 가까운 칸만 적용한다.
    cell = next(p.iterancestors(P+'tc'), None)
    if cell is not None:
        margin = cell.find(P+'cellMargin')
        table = next(cell.iterancestors(P+'tbl'), None)
        if table is not None and (margin is None or cell.get('hasMargin') == '0'):
            common = table.find(P+'inMargin')
            if common is not None:
                margin = common
        width = inner_width(cell.find(P+'cellSz'), margin)
        if width > 0:
            return width
    # 본문의 단 너비와 문단 여백은 그 문단의 첫 줄을 우선한다.
    if number(old, 'horzsize') > 0:
        return number(old, 'horzsize')
    page = p.getroottree().getroot().find('.//'+P+'pagePr')
    if page is not None:
        width = inner_width(page, page.find(P+'margin'))
        if width > 0:
            return width
    # 폭 정보가 없는 조각 문서는 한글이 열 때 직접 조판하도록 낡은 배열만 제거한다.
    return None


def char_height(run, head, fallback):
    if head is not None:
        props = head.find('.//'+H+'charProperties')
        index = number(run, 'charPrIDRef')
        if props is not None and 0 <= index < len(props):
            return number(props[index], 'height', fallback)
    return fallback


def letters(value, height):
    for ch in value or '':
        # 한글의 textpos는 UTF-16 코드 단위다. 영문과 숫자는 반각으로 근사한다.
        units = 2 if ord(ch) > 0xffff else 1
        width = height if east_asian_width(ch) in 'WFA' else height // 2
        yield units, 0 if combining(ch) else width, height, ch == '\n'


def tokens(p, head, fallback):
    for run in p.findall(P+'run'):
        height = char_height(run, head, fallback)
        for node in run:
            if node.tag == P+'t':
                yield from letters(node.text, height)
                for mark in node:
                    if mark.tag == P+'tab':
                        yield 8, number(mark, 'width', 4*height), height, False
                    else:
                        yield 1, 0, height, mark.tag == P+'lineBreak'
                    yield from letters(mark.tail, height)
            else:
                # 표·그림·메모 등은 제어 하나로 센다. 안쪽 셀의 글은 이 문단에 합치지 않는다.
                pos, size = node.find(P+'pos'), node.find(P+'sz')
                inline = pos is not None and pos.get('treatAsChar') == '1'
                yield 8, number(size, 'width') if inline else 0, (
                    max(height, number(size, 'height')) if inline else height), False


def clear_lines(p, head=None):
    """직속 배열만 버린다. 모양과 시작 높이는 참고하되 과거의 줄 시작 위치는 복사하지 않는다."""
    old = p.find(P+'linesegarray/'+P+'lineseg')
    for array in p.findall(P+'linesegarray'):
        p.remove(array)
    width = line_width(p, old)
    if not width:
        return
    fallback = number(old, 'textheight') or 1000
    spacing = number(old, 'spacing', fallback // 2)
    vertical = number(old, 'vertpos')
    horizontal = number(old, 'horzpos')
    array = ET.SubElement(p, P+'linesegarray')

    def line(start, size):
        nonlocal vertical
        height = size or fallback
        ET.SubElement(array, P+'lineseg', textpos=str(start), vertpos=str(vertical),
                      vertsize=str(height), textheight=str(height), baseline=str(height*85//100),
                      spacing=str(spacing), horzpos=str(horizontal), horzsize=str(width),
                      flags='393216')
        vertical += max(1, height + spacing)

    start = offset = used = size = 0
    for units, advance, height, hard_break in tokens(p, head, fallback):
        if used and advance and used + advance > width:
            line(start, size)
            start, used, size = offset, 0, 0
        offset += units
        used += advance
        size = max(size, height)
        if hard_break:
            line(start, size)
            start, used, size = offset, 0, 0
    line(start, size)


def replace_plain_paragraph(para, value, head):
    """셀 채우기·표제 삽입 전용. 중첩 개체와 메모가 든 원문은 통째로 지우지 않는다."""
    runs = para.findall(P+'run')
    if any(node.tag != P+'t' for run in runs for node in run):
        raise ValueError('개체·메모가 있는 문단은 전체 교체할 수 없습니다. 한글에서 확인하세요.')
    if not runs:
        runs = [ET.SubElement(para, P+'run', charPrIDRef='0')]
    for run in runs:
        for node in list(run):
            run.remove(node)
    t = ET.SubElement(runs[0], P+'t')
    first, *rest = str(value).replace('\r\n', '\n').replace('\r', '\n').split('\n')
    t.text = first
    for part in rest:
        ET.SubElement(t, P+'lineBreak').tail = part
    clear_lines(para, head)


def set_cell(tc, value, head):
    paragraphs = tc.findall(P+'subList/'+P+'p')
    if not paragraphs or any(node.tag != P+'t' for para in paragraphs for node in para.findall(P+'run/*')):
        raise ValueError('표 칸에 중첩 개체·메모가 있거나 문단이 없습니다. 해당 칸을 직접 확인하세요.')
    replace_plain_paragraph(paragraphs[0], value, head)
    for para in paragraphs[1:]:
        para.getparent().remove(para)
