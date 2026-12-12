# -*- coding: utf-8 -*-
"""부서 표지를 찾아 검토용 범위표를 만든다.
사용: python dept_detect.py 작업본.hwpx 범위.json [--names 부서목록.json]
구역·최상위 문단은 0부터 센다. start는 포함하고 end는 포함하지 않는다.
"""
import argparse
import hashlib
import json
from pathlib import Path
import re
import zipfile

from lxml import etree

P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
H = '{http://www.hancom.co.kr/hwpml/2011/head}'
CHAPTER = re.compile(r'^(?:([Ⅰ-Ⅻ]|[IVX]+)[.．장]|제?(\d+)장)')
GROUP = re.compile(r'각?(?:부서별|부별|부서)(?:.{0,22}(?:계획|운영|활동|업무|사업))?')
LABEL = re.compile(r'(?:([0-9]{1,2})[.．)])?(.+?)(?:운영계획)?$')
DEPT = re.compile(r'[가-힣A-Za-z·]{2,14}(?:부|팀)|[가-힣]{2,6}[/·][가-힣]{2,6}')


def compact(text):
    return re.sub(r'\s+', '', text)


def headings(root, sizes):
    # 표·글상자 안쪽도 읽되, 한 셀을 최상위 문단으로 잘못 세지 않는다.
    for index, p in enumerate(root.iterchildren(P + 'p')):
        title = compact(''.join(''.join(t.itertext()) for t in p.iter(P + 't')))
        if not title or len(title) > 48 or title[-1].isdigit():  # 쪽 번호가 붙은 차례 제외
            continue
        size = max((sizes.get(r.get('charPrIDRef'), 0) for r in p.iter(P + 'run')), default=0)
        score = 4 * (size >= 1400) + 2 * (p.find('.//' + P + 'drawText') is not None)
        score += p.get('pageBreak') == '1'
        yield index, title, score


def scan_section(root, sec, sizes, lookup):
    # 장 경계를 넘지 않는다. 표지의 번호는 없는 경우가 많아 본문 순서도 기록한다.
    chapter = None
    group = False
    marks = []
    limits = []
    for index, title, score in headings(root, sizes):
        ch = CHAPTER.match(title)
        group_title = GROUP.fullmatch(title[ch.end():] if ch else title)
        if ch or group_title or title == '부록':
            limits.append(index)
            chapter = (ch[1] or ch[2]) if ch else None
            group = bool(group_title)
            continue
        number, label = LABEL.fullmatch(title).groups()
        given = lookup.get(label)
        if not given and not DEPT.fullmatch(label):
            continue
        if not given and not (score or group or number or label.endswith(('부', '팀'))):
            continue
        name = given['name'] if given else label.replace('/', '·')
        aliases = list(given.get('aliases', [])) if given else []
        if label != name and label not in aliases:
            aliases.append(label)
        dept = dict(name=name, aliases=aliases, sec=sec, start=index)
        marks.append((16 * group + score + bool(number), dept, chapter if group else None, number))
    limits.append(len(root.findall(P + 'p')))
    return marks, limits


def detect(src, names=None):
    lookup = {}
    for d in names or []:
        for label in [d['name'], *d.get('aliases', [])]:
            if lookup.setdefault(compact(label), d) is not d:
                raise ValueError('부서명과 별칭은 서로 겹치지 않게 적으세요.')

    best, limits, warnings = {}, {}, []
    with zipfile.ZipFile(src) as z:
        head = etree.fromstring(z.read('Contents/header.xml'))
        sizes = {r.get('id'): int(r.get('height')) for r in head.iter(H + 'charPr')}
        secs = sorted(int(m[1]) for n in z.namelist()
                      if (m := re.fullmatch(r'Contents/section(\d+)\.xml', n)))
        for sec in secs:
            root = etree.fromstring(z.read(f'Contents/section{sec}.xml'))
            marks, limits[sec] = scan_section(root, sec, sizes, lookup)
            del root
            for mark in marks:
                key = mark[1]['name']
                if key in best and mark[0] == best[key][0]:
                    warnings.append(f'{key} 표지 중복. 구역 {sec} 문단 {mark[1]["start"]} 확인')
                if key not in best or mark[0] > best[key][0]:
                    best[key] = mark

    # 부서별 계획 장이 있으면 다른 장의 단독 부서명은 배제한다.
    marks = sorted(best.values(), key=lambda m: (m[1]['sec'], m[1]['start']))
    if any(m[0] >= 16 for m in marks):
        marks = [m for m in marks if m[0] >= 16 or m[1]['name'] in lookup]
    selected = {d['name'] for d in names or []}
    ordinals, departments = {}, []
    for i, (_, d, chapter, number) in enumerate(marks):
        sec, start = d['sec'], d['start']
        end = next(j for j in limits[sec] if j > start)
        if i + 1 < len(marks) and marks[i + 1][1]['sec'] == sec:
            end = min(end, marks[i + 1][1]['start'])
        d['end'] = end
        if chapter:
            ordinals[chapter] = int(number) if number else ordinals.get(chapter, 0) + 1
            alias = f'{chapter}-{ordinals[chapter]}'
            if alias not in d['aliases']:
                d['aliases'].append(alias)
        if not selected or d['name'] in selected:
            departments.append(d)
    for name in sorted(selected - {d['name'] for d in departments}):
        warnings.append(f'{name} 표지를 찾지 못함. 범위 직접 지정 필요')
    if not departments:
        warnings.append('부서 표지를 찾지 못함. --names로 다시 찾거나 범위 직접 지정 필요')
    digest = hashlib.sha256()
    with open(src, 'rb') as f:
        for block in iter(lambda: f.read(1024 * 1024), b''):
            digest.update(block)
    return dict(source_sha256=digest.hexdigest(), confirmed=False, deadline='', departments=departments,
                replacements=[], warnings=warnings)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('src', type=Path)
    ap.add_argument('out', type=Path)
    ap.add_argument('--names', type=Path, help='departments에 name과 aliases를 적은 JSON')
    args = ap.parse_args()
    names = json.loads(args.names.read_text(encoding='utf-8-sig'))['departments'] if args.names else None
    cfg = detect(args.src, names)
    with args.out.open('x', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
        f.write('\n')
    for d in cfg['departments']:
        print(d['name'], '구역', d['sec'], f"{d['start']}:{d['end']}", *d['aliases'])
    for warning in cfg['warnings']:
        print('주의', warning)
    print('부서', len(cfg['departments']), '개. 범위와 별칭을 확인하고 회신 기한을 적으세요.')


if __name__ == '__main__':
    main()
