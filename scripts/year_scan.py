# -*- coding: utf-8 -*-
"""연도(2020~2049)를 위치·앞뒤 문맥·쪽과 함께 뽑는다.
사용: python year_scan.py 문서.hwpx 문서.pdf years.json [docmap.json]
PDF 자리에 - 를 쓰면 쪽 번호를 미확인 상태로 둔다.
문서를 고친 뒤에는 다시 스캔하고 번호와 셀 주소를 검토한다.
"""
import argparse
from collections import Counter
from pathlib import Path
import re
import zipfile

from dept_hwpx import dump, load, read_sections, sha
from hwpx_edits import passages

# 한글의 공백·전각 공백·줄바꿈 없는 공백은 보존한다. 탭과 줄바꿈은 경계다.
SPACE = r'[^\S\r\n\t]*'
FULL = rf'2{SPACE}0{SPACE}[2-4]{SPACE}[0-9]'
SHORT = rf"[’‘'＇´\x60](?!{SPACE}{FULL}){SPACE}[2-4][0-9](?=(?:학{SPACE})?년|[^\w]|$)"
BARE = rf'[2-4][0-9](?={SPACE}(?:학{SPACE})?년(?!간|차|째))'
YEAR = re.compile(rf'(?<!\d)(?:{FULL}|{SHORT}|{BARE})(?!\d)')
LOCATION = ('sec', 'top', 'table_path', 'row', 'col', 'occurrence')


def shifted_year(raw, shift):
    """숫자만 바꿔 공백 위치와 축약 부호를 원문처럼 유지한다."""
    digits = re.sub(r'\D', '', raw)
    value = int(digits) + (2000 if len(digits) == 2 else 0) + shift
    if not 2000 <= value <= 2099:
        raise ValueError('2000~2099년 밖으로 이동하는 연도는 fix로 직접 지정하세요.')
    updated = iter(str(value)[-len(digits):])
    return re.sub(r'\d', lambda _: next(updated), raw)


def year_hits(parts):
    """번호·셀 주소와 원문 위치를 스캔과 적용에서 같은 순서로 찾는다."""
    counts = Counter()
    for part in parts:
        for match in YEAR.finditer(part.text):
            key = (part.sec, part.top, part.table_path, part.row, part.col)
            occurrence = (*key, match.group())
            yield part, match, dict(zip(LOCATION, (*key, counts[occurrence]), strict=True))
            counts[occurrence] += 1


def scan(hwpx, pdf, docmap=None):
    chapters = load(docmap)['chapters'] if docmap else [[0, 0, '전체', 1]]
    pages = []
    if pdf != '-':
        import fitz
        with fitz.open(pdf) as doc:
            pages = [re.sub(r'\s', '', p.get_text()) for p in doc]
    digest = sha(hwpx)
    with zipfile.ZipFile(hwpx) as z:
        sections = read_sections(z)
    rows = []
    parts = passages(sections, include_auxiliary=True)
    for part, m, location in year_hits(parts):
        chapter = 0
        for i, (sec, top, _, _) in enumerate(chapters):
            if (sec, top) <= (part.sec, part.top):
                chapter = i
        _, _, name, first = chapters[chapter]
        end = chapters[chapter+1][3]-1 if chapter+1 < len(chapters) else len(pages)
        t = part.text
        key = re.sub(r'\s', '', t[max(0, m.start()-8):m.end()+12])
        hits = [n+1 for n in range(max(0, first-1), min(end, len(pages))) if key in pages[n]]
        raw = m.group()
        form = ('축약' if len(re.sub(r'\D', '', raw)) == 2
                else '공백형' if len(raw) > 4 else '네 자리')
        rows.append(dict(i=len(rows), **location, chap=name, year=raw, form=form,
                         ctx=t[max(0, m.start()-25):m.end()+30].strip(),
                         page=hits[0] if len(hits) == 1 else None, page_candidates=hits,
                         tbl=bool(part.table_path), source_sha256=digest))
    return rows


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('hwpx', type=Path)
    parser.add_argument('pdf', help='같은 판의 PDF 또는 - (쪽 미확인)')
    parser.add_argument('out', type=Path)
    parser.add_argument('docmap', nargs='?', type=Path)
    args = parser.parse_args()
    rows = scan(args.hwpx, args.pdf, args.docmap)
    dump(args.out, rows)
    print(len(rows), '곳, 쪽 미확인', sum(row['page'] is None for row in rows), '곳')
