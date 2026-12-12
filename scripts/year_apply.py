# -*- coding: utf-8 -*-
"""year_plan.json에서 확정한 위치와 원문을 대조한 뒤 연도를 바꾼다.
사용: python year_apply.py 입력.hwpx 출력.hwpx [year_plan.json]
extra: [구역, 최상위 문단, 옛값, 새값] 뒤에 행, 열, 표 경로(선택)를 덧붙일 수 있다.
"""
import argparse
from collections import defaultdict
from pathlib import Path
import re
import zipfile

from dept_hwpx import HEAD, ColorStyles, load, read_sections, save_book, sha, xml
from hwpx_edits import edit, passages
from year_scan import year_hits


def find_extra(parts, entry, number):
    """셀 주소가 있어도 지정한 범위에서 원문이 한 번만 나와야 한다."""
    if len(entry) not in (4, 6, 7):
        raise ValueError(f'extra {number}번에 구역·문단·옛값·새값과 필요시 행·열·표 경로를 적으세요.')
    sec, top, old, new, *address = entry
    if not all(type(v) is int and v >= 0 for v in (sec, top, *address[:2])):
        raise ValueError(f'extra {number}번의 좌표를 0 이상의 정수로 적으세요.')
    if not all(isinstance(v, str) and v and not re.search(r'[\r\n\t]', v) for v in (old, new)):
        raise ValueError(f'extra {number}번의 옛값·새값을 한 줄의 문자열로 적으세요.')
    hit = None
    for part in parts:
        if (part.sec, part.top) != (sec, top):
            continue
        if address and [part.row, part.col] != address[:2]:
            continue
        if len(address) == 3 and part.table_path != str(address[2]):
            continue
        start = part.text.find(old)
        if start < 0:
            continue
        if hit or part.text.find(old, start+1) >= 0:
            raise ValueError(f'extra {number}번 중복. 원문이나 표 경로와 행·열을 확인하세요.')
        hit = part, start, start+len(old)
    if not hit:
        raise ValueError(f'extra {number}번의 원문을 찾지 못했습니다. 스캔 전 원문과 좌표를 확인하세요.')
    return hit


def apply_years(src, dst, plan):
    if plan.get('source_sha256') and sha(src) != plan['source_sha256']:
        raise ValueError('스캔한 문서와 입력 파일이 다릅니다. 다시 스캔하세요.')
    with zipfile.ZipFile(src) as z:
        head = xml(z, HEAD)
        sections = read_sections(z)
    styles = ColorStyles(head)
    parts = list(passages(sections, include_auxiliary=True))
    items = plan['items']
    pending = defaultdict(list)
    count = marked = 0
    for part, m, location in year_hits(parts):
        if count >= len(items):
            raise ValueError('계획보다 연도 표기가 많습니다. 다시 스캔하세요.')
        item = items[count]
        if (item['i'] != count or item['old'] != m.group()
                or any(k in item and item[k] != v for k, v in location.items())):
            raise ValueError(f'{count}번 연도의 번호·원문·셀 주소가 다릅니다. 다시 스캔하세요.')
        count += 1
        dated = item['cat'] == '날짜 확인'
        if item['new'] == item['old'] and not dated:
            continue
        if not isinstance(item['new'], str) or not item['new'] or re.search(r'[\r\n\t]', item['new']):
            raise ValueError(f"{item['i']}번의 바꿀 값을 한 줄의 문자열로 적으세요.")
        pending[part].append((*m.span(), dict(status='날짜 확인' if dated else '치환', new=item['new'])))
        marked += int(dated)
    if count != len(items):
        raise ValueError('계획보다 연도 표기가 적습니다. 다시 스캔하세요.')
    for i, entry in enumerate(plan.get('extra', [])):
        part, start, stop = find_extra(parts, entry, i)
        pending[part].append((start, stop, dict(status='치환', new=entry[3])))
    for part, changes in pending.items():
        changes.sort(key=lambda x: x[0])
        if any(left[1] > right[0] for left, right in zip(changes, changes[1:])):
            raise ValueError(f'구역 {part.sec} 문단 {part.top}에서 적용 범위가 겹칩니다. extra를 확인하세요.')
        edit(part, changes, styles, None)
    save_book(src, dst, sections, head)
    print('스캔', count, '곳, 적용(extra 포함)', sum(map(len, pending.values())), '곳, 날짜 표시', marked, '곳')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('src', type=Path)
    parser.add_argument('dst', type=Path)
    parser.add_argument('plan', type=Path, nargs='?', default=Path('year_plan.json'))
    args = parser.parse_args()
    apply_years(args.src, args.dst, load(args.plan))
