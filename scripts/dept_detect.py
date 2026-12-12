# -*- coding: utf-8 -*-
"""부서 표지를 찾아 검토용 범위표를 만든다.
사용: python dept_detect.py 작업본.hwpx 범위.json [--names 부서목록.json]
구역·최상위 문단은 0부터 센다. start는 포함하고 end는 포함하지 않는다.
"""
import argparse
import json
from pathlib import Path
import re
import zipfile

from dept_hwpx import H, HEAD, P, SECTION, in_memo, sha, xml

CHAPTER = re.compile(r'^(?:([Ⅰ-Ⅻ]|[IVX]+)(?:[.．장]|(?=각?부서|부록))|제?(\d+)장)')
GROUP = re.compile(r'각?(?:부서별|부별|부서)(?:.{0,22}(?:계획|운영|활동|업무|사업))?')
NUMBER = re.compile(r'^\s*([0-9]{1,2})(?:\s*[.．)]\s*|\s+|(?=[가-힣]))(?=\S)')
DEPT = re.compile(r'[가-힣A-Za-z·]{2,14}(?:부|팀)|[가-힣]{2,6}[/·][가-힣]{2,6}')
EXCLUDED = {'header', 'footer', 'masterPage', 'footNote', 'endNote', 'memo'}
GROUP_SCORE = 32
NUMBER_SCORE = 12


def compact(text):
    return re.sub(r'\s+', '', text)


def label_parts(title):
    number = NUMBER.match(title)
    original = (title[number.end():] if number else title).strip()
    label = compact(original).removesuffix('운영계획')
    return number[1] if number else None, re.sub(r'[/ㆍ•]', '·', label), original


def visible(node):
    return not in_memo(node) and not any(a.tag.rpartition('}')[2] in EXCLUDED
                                         for a in node.iterancestors())


def fragments(p, sizes):
    """본문·표 첫 행의 각 칸·글상자를 구별해 뒤에 붙는 긴 업무표를 분리한다."""
    groups = {}
    for t in p.iter(P+'t'):
        if not visible(t):
            continue
        parent = next((a for a in t.iterancestors() if a.tag in (P+'tc', P+'drawText')), p)
        if parent.tag == P+'tc':
            row = parent.getparent()
            if row.tag == P+'tr' and row.getparent().find(P+'tr') is not row:
                continue
        run = next(t.iterancestors(P+'run'), None)
        height = sizes.get(run.get('charPrIDRef'), 0) if run is not None else 0
        strings, size = groups.setdefault(parent, ([], 0))
        strings.append((t.text or '') + ''.join(' ' + (token.tail or '') for token in t))
        groups[parent] = strings, max(size, height)
    prefix = {}
    for parent, (strings, size) in groups.items():
        title = ''.join(strings).strip()
        if parent.tag == P+'tc':
            row = parent.getparent()
            if re.fullmatch(r'\d{1,2}[.．)]?', title):
                prefix[row] = title
                continue
            if row in prefix and title:
                title = prefix.pop(row) + ' ' + title
            source = '표'
        else:
            source = '글상자' if parent.tag == P+'drawText' else '본문'
        if title and len(compact(title)) <= 48 and not title[-1].isdigit():
            yield title, source, size


def headings(root, sizes, details=False):
    picture = False
    for index, p in enumerate(root.iterchildren(P + 'p')):
        for title, source, size in fragments(p, sizes):
            score = 4 * (size >= 1400) + 2 * (source != '본문') + 4 * picture
            score += p.get('pageBreak') == '1'
            if details:
                yield index, title, score, source, index - int(picture)
            else:
                yield index, compact(title), score
        # 그림만 있는 바로 앞 문단은 표지 시작 후보이다. 본문과 표는 넘겨받지 않는다.
        picture = (any(visible(n) for n in p.iter(P+'pic'))
                   and not any(visible(t) and ''.join(t.itertext()).strip() for t in p.iter(P+'t'))
                   and not any(visible(n) for n in p.iter(P+'tbl')))


def scan_section(root, sec, sizes, lookup, state=None, candidates=None):
    # 구역이 달라져도 다음 장 또는 다음 표지 전까지 같은 부서일 수 있다.
    standalone = state is None
    if standalone:
        state = {}
    marks = []
    limits = []
    for index, raw, score, source, start in headings(root, sizes, details=True):
        title = compact(raw)
        ch = CHAPTER.match(title)
        group_title = GROUP.fullmatch(title[ch.end():] if ch else title)
        if ch or group_title or title == '부록':
            limits.append(start)
            state['chapter'] = (ch[1] or ch[2]) if ch else None
            state['group'] = bool(group_title)
            continue
        number, label, original = label_parts(raw)
        given = lookup.get(label)
        if candidates is not None:
            entry = dict(sec=sec, top=index, start=start, title=raw, source=source)
            if given or number or DEPT.fullmatch(label) or score >= 3:
                candidates.append(entry)
            elif not candidates and len(label) <= 16:
                state.setdefault('short_titles', []).append(entry)
        if lookup and not given and number and DEPT.fullmatch(label):
            state.setdefault('unselected', []).append((sec, index))
        if not given and (lookup or not DEPT.fullmatch(label)):
            continue
        group = state.get('group', False)
        if not given and not (score or group or number or label.endswith(('부', '팀'))):
            continue
        name = given['name'] if given else label
        aliases = list(given.get('aliases', [])) if given else []
        for alias in (label, original):
            if alias != name and alias not in aliases:
                aliases.append(alias)
        dept = dict(name=name, aliases=aliases, sec=sec, start=start)
        marks.append((GROUP_SCORE * group + score + NUMBER_SCORE * bool(number), dept,
                      state.get('chapter') if group else None, number))
    if standalone:
        limits.append(len(root.findall(P+'p')))
    return marks, limits


def detect(src, names=None):
    lookup = {}
    if names is not None and (not isinstance(names, list) or not names):
        raise ValueError('--names 파일의 departments에 부서 목록을 적으세요.')
    for d in names or []:
        if (not isinstance(d, dict) or not isinstance(d.get('name'), str)
                or not isinstance(d.get('aliases', []), list)):
            raise ValueError('부서마다 name에 이름, aliases에 별칭 배열을 적으세요.')
        for label in [d['name'], *d.get('aliases', [])]:
            key = label_parts(label)[1] if isinstance(label, str) else ''
            if not key or lookup.setdefault(key, d) is not d:
                raise ValueError('부서명과 별칭은 서로 겹치지 않게 적으세요.')

    best, limits, warnings, candidates = {}, [], [], []
    state, sizes_by_sec = {}, {}
    with zipfile.ZipFile(src) as z:
        head = xml(z, HEAD)
        sizes = {r.get('id'): int(r.get('height', '0')) for r in head.iter(H + 'charPr')}
        secs = sorted(int(m[1]) for n in z.namelist() if (m := SECTION.fullmatch(n)))
        for sec in secs:
            root = xml(z, f'Contents/section{sec}.xml')
            marks, ends = scan_section(root, sec, sizes, lookup, state, candidates)
            limits.extend((sec, end) for end in ends)
            sizes_by_sec[sec] = len(root.findall(P+'p'))
            del root
            for mark in marks:
                key = mark[1]['name']
                if key in best and mark[0] == best[key][0]:
                    warnings.append(f'{key} 표지 중복. 구역 {sec} 문단 {mark[1]["start"]} 확인')
                if key not in best or mark[0] > best[key][0]:
                    best[key] = mark

    # --names에 없는 후보는 scan_section에서 이미 제외했다.
    marks = sorted(best.values(), key=lambda m: (m[1]['sec'], m[1]['start']))
    if not lookup:
        if any(m[0] >= GROUP_SCORE for m in marks):
            marks = [m for m in marks if m[0] >= GROUP_SCORE]
        if any(m[3] for m in marks):
            # 번호 붙은 표지가 있는 문서에서 평문과 작은 표 셀의 기록부 등은 후보로만 남긴다.
            marks = [m for m in marks if m[3] or m[0] % GROUP_SCORE >= 3]
    # 한 문단의 여러 표에서 후보가 나오면 번호·제목 서식이 뚜렷한 쪽을 우선한다.
    by_position = {}
    for mark in marks:
        pos = (mark[1]['sec'], mark[1]['start'])
        if pos in by_position:
            warnings.append(f'구역 {pos[0]} 문단 {pos[1]} 표지 후보 중복. 부서명과 범위 직접 확인 필요')
            if mark[0] <= by_position[pos][0]:
                continue
        by_position[pos] = mark
    marks = list(by_position.values())
    selected = {d['name'] for d in names or []}
    ordinals, departments = {}, []
    if secs:
        limits.append((secs[-1], sizes_by_sec[secs[-1]]))
    for i, (_, d, chapter, number) in enumerate(marks):
        sec, start = d['sec'], d['start']
        end = next(pos for pos in limits if pos > (sec, start))
        if i + 1 < len(marks):
            following = marks[i + 1][1]
            end = min(end, (following['sec'], following['start']))
        ranges = []
        for s in secs:
            if sec <= s <= end[0]:
                lo = start if s == sec else 0
                hi = end[1] if s == end[0] else sizes_by_sec[s]
                if lo < hi:
                    ranges.append(dict(sec=s, start=lo, end=hi))
        if len(ranges) == 1:
            d.update(ranges[0])
        else:
            del d['sec'], d['start']
            d['ranges'] = ranges
            warnings.append(f"{d['name']} 여러 구역의 표지·본문 대조 필요. 회신은 자동 수합 보류")
        if chapter:
            ordinals[chapter] = int(number) if number else ordinals.get(chapter, 0) + 1
            alias = f'{chapter}-{ordinals[chapter]}'
            if alias not in d['aliases'] and (number or not names):
                d['aliases'].append(alias)
        departments.append(d)
    for name in sorted(selected - {d['name'] for d in departments}):
        warnings.append(f'{name} 표지를 찾지 못함. 범위 직접 지정 필요')
    if state.get('unselected'):
        sec, top = state['unselected'][0]
        warnings.append(f'구역 {sec} 문단 {top} 등 --names에 없는 번호 표지는 경계에서 제외했습니다. '
                        '다른 부서 본문이 포함되지 않게 앞 부서의 end를 확인하세요.')
    if not departments:
        warnings.append('부서 표지를 찾지 못함. --names로 다시 찾거나 범위 직접 지정 필요')
    if not candidates:
        candidates = state.get('short_titles', [])
        if not candidates:
            warnings.append('짧은 제목 후보도 없습니다. 한글과 문서 지도를 대조해 직접 지정하세요.')
    return dict(source_sha256=sha(Path(src)), confirmed=False, deadline='', departments=departments,
                reference_tables=[], warnings=warnings, candidates=candidates)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('src', type=Path)
    ap.add_argument('out', type=Path)
    ap.add_argument('--names', type=Path, help='departments에 name과 aliases를 적은 JSON')
    args = ap.parse_args()
    try:
        names = json.loads(args.names.read_text(encoding='utf-8-sig'))['departments'] if args.names else None
        if args.names and names is None:
            raise ValueError('--names 파일의 departments에 부서 목록을 적으세요.')
        cfg = detect(args.src, names)
        with args.out.open('x', encoding='utf-8') as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
            f.write('\n')
    except FileExistsError:
        ap.error('이름이 겹칩니다. 검토한 설정을 보존하고 새 범위 JSON 경로를 지정하세요.')
    except (OSError, KeyError, TypeError, ValueError, zipfile.BadZipFile) as exc:
        ap.error(f'작업본 HWPX와 부서 목록 JSON의 departments를 확인하세요. {exc}')
    for d in cfg['departments']:
        coords = [f"구역 {r['sec']} 문단 {r['start']}:{r['end']}" for r in d.get('ranges', [d])]
        print(d['name'], ' + '.join(coords), *d['aliases'])
    for warning in cfg['warnings']:
        print('주의', warning)
    if cfg['warnings']:
        for c in cfg['candidates'][:20]:
            print('후보', c['sec'], c['top'], c['source'], c['title'])
    print('부서', len(cfg['departments']), '개. 전체 후보는 JSON의 candidates를 보세요.')
    print('누락은 --names로 다시 찾거나 departments에서 직접 보완하세요. '
          '범위·별칭을 대조한 뒤 deadline에 기한을 적고 confirmed를 true로 바꾸세요.')


if __name__ == '__main__':
    main()
