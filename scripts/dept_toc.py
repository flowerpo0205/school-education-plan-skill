"""인쇄 쪽이 있는 줄과 표의 행만 차례로 본다. 뒤의 본문에는 판정을 물려주지 않는다."""
from collections import defaultdict
import re

from dept_detect import CHAPTER, NUMBER, SECTION_TITLE, TOC, TOC_LINE, compact
from dept_hwpx import P


PAGE = re.compile(r'0*[1-9]\d{0,2}\s*쪽?')
LEADER = re.compile(r'[.…·․_]{2,}\s*\d{1,4}\s*쪽?$')
DIVIDER_ITEM = re.compile(r'^[·•▪○◦\-]\s*.+\s*/\s*\d{1,4}\s*쪽?$')
BODY = re.compile(r'^(?:목적|방침|목표|내용|세부계획)(?:[:：]|$)|예산|금액|단가|총계|소계|산출|수량|원가')
NUMERIC_DATA = re.compile(r'\d:\d|\d,\d{3}|\d+\s+\d+\s+\d+')
DATA_COLUMN = re.compile(r'학년|학급|시수|교시|인원|단가|금액|합계|수량|예산')


def units(groups):
    """한 줄씩 읽되 표의 번호·제목·인쇄 쪽은 같은 행에서 묶는다."""
    for pos, parts in groups.items():
        rows = {}
        for i, (key, text, _) in enumerate(parts):
            if text:
                row = key.getparent() if key.tag == P+'tc' else i
                rows.setdefault(row, []).append((i, text, key))
        for key, cells in rows.items():
            table_row = None if isinstance(key, int) else key
            if table_row is not None and len({c[2] for c in cells}) == 1:
                # 표 하나의 한 칸 안에 문단·줄바꿈으로 여러 항목을 늘어놓기도 한다.
                for i, text, _ in cells:
                    yield pos, None, i+1, text
            else:
                yield pos, table_row, cells[-1][0]+1, ' '.join(c[1] for c in cells)


def entries(groups, breaks, styles):
    """간지·차례 표의 연속된 항목, 또는 명시적인 차례 바로 뒤의 항목을 찾는다."""
    items, markers, rows = defaultdict(set), defaultdict(set), defaultdict(set)
    data_tables = set()
    listed, previous, half, last = False, None, None, None
    for pos, row, end, raw in units(groups):
        if pos != last and pos in breaks:
            listed, previous, half = False, None, None
        last = pos
        table = row.getparent() if row is not None else None
        title = compact(raw)
        if (table is not None and row is table.find(P+'tr') and DATA_COLUMN.search(title)
                and not re.search('쪽|페이지', title) and not TOC_LINE.search(raw)):
            data_tables.add(table)
        if table in data_tables:
            listed, previous, half = False, None, None
            continue
        split_heading = half and TOC.fullmatch(half[2] + title)
        if split_heading or TOC.fullmatch(title):
            if split_heading:
                markers[half[0]].add(half[1])
            markers[pos].add(end)
            listed, previous, half = True, None, None
            continue
        half = (pos, end, title) if title in ('목', '차') else None
        if table is not None and re.search(r'(쪽수?|페이지|쪽번호)$', title) and not title[-2:-1].isdigit():
            listed = bool(re.search('항목|제목|차례|순서|부서|사업|활동|과제|내용', title))
            previous = None
            continue
        page = TOC_LINE.search(raw)
        label = raw[:page.start()].strip() if page else ''
        short = compact(NUMBER.sub('', CHAPTER.sub('', label)))
        if not (page and PAGE.fullmatch(page[0].lstrip(' .…·․_')) and len(short) <= 65
                and not NUMERIC_DATA.search(raw)
                and re.search('[가-힣A-Za-z]', short) and not BODY.search(short)
                and not short.endswith(('다.', '다。', '%'))):
            listed, previous = False, None
            continue

        # 표제나 전용 스타일이 없으면 점선 또는 번호·제목·쪽의 반복을 확인한다.
        strong = (LEADER.search(raw) or DIVIDER_ITEM.fullmatch(raw) or CHAPTER.match(label)
                  or re.match(r'^\d{1,2}[.．)]', label) or SECTION_TITLE.match(short)
                  or table is not None and NUMBER.match(label))
        if not listed and pos not in styles:
            if not strong:
                previous = None
                continue
            number = int(re.search(r'\d+', page[0])[0])
            if previous is None or previous[3] is not table or previous[4] >= number:
                previous = (pos, end, row, table, number)
                continue
            old, stop, prior_row, _, _ = previous
            items[old].add(stop)
            if prior_row is not None:
                rows[old].add(prior_row)
        listed, previous = True, None
        items[pos].add(end)
        if row is not None:
            rows[pos].add(row)
    return items, markers, rows
