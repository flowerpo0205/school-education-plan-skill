"""차례·큰 제목과 부서명 후보만 찾는다. 분할 범위는 dept_outline.py에서 사람이 지정한다."""
import argparse
from pathlib import Path
import re
import zipfile

from dept_hwpx import H, HEAD, P, dump, in_memo, load, read_sections, sha, xml

CHAPTER = re.compile(r'^\s*(?:([Ⅰ-Ⅻ]|[IVX]+)(?:[.．장、\s]|(?=[가-힣])|$)|제?\s*(\d+)\s*장)')
SECTION_TITLE = re.compile(r'^(?:제?\d+절|\d+(?:[-.]\d+)+|[가-하][.．)]|[①-⑳])')
TOC = re.compile(r'(?:전체)?(?:차례|목차|차례보기)$')
TOC_LINE = re.compile(r'(?:[.…·․_]{2,}|\s)\s*\d{1,4}\s*쪽?$')
EXCLUDE = re.compile(r'설문|평가(?:의)?(?:결과|분석|환류)|평가.{0,8}결과|통계|연혁')
GROUP = re.compile(r'각?(?:부서별|부별|부서)(?:.{0,22}(?:계획|운영|활동|업무|사업))?')
NUMBER = re.compile(r'^\s*([0-9]{1,2})(?:\s*[.．)]\s*|\s+|(?=[가-힣]))(?=\S)')
DEPT = re.compile(r'[가-힣A-Za-z·]{2,14}(?:부|팀)|[가-힣]{2,6}[/·][가-힣]{2,6}')
EXCLUDED = {'header', 'footer', 'masterPage', 'footNote', 'endNote', 'memo', 'hiddenComment'}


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


def fragments(p, sizes, toc=False):
    """같은 문단의 독립된 글상자, 표 첫 행의 셀과 본문을 각각 읽는다."""
    groups = {}
    for t in p.iter(P+'t'):
        if not visible(t):
            continue
        parent = next((a for a in t.iterancestors() if a.tag in (P+'tc', P+'drawText')), p)
        run = next(t.iterancestors(P+'run'), None)
        height = sizes.get(run.get('charPrIDRef'), 0) if run is not None else 0
        # 글상자 안에서 제목과 담당 표시가 서로 다른 문단인 경우를 구분한다.
        key = next(t.iterancestors(P+'p')) if parent.tag == P+'drawText' else parent
        strings, size = groups.setdefault(key, ([], 0))
        strings.append((t.text or '') + ''.join(' ' + (token.tail or '') for token in t))
        groups[key] = strings, max(size, height)

    # 차례가 표로 만들어졌으면 제목과 인쇄 쪽이 다른 칸에 놓이기도 한다.
    contents = {}
    if toc:
        for key, (strings, _) in groups.items():
            if key.tag == P+'tc':
                contents.setdefault(key.getparent(), []).append(''.join(strings).strip())
    prefix = {}
    for key, (strings, size) in groups.items():
        title = ''.join(strings).strip()
        if key.tag == P+'tc':
            row = key.getparent()
            if row in contents and re.fullmatch(r'\d{1,4}\s*쪽?', contents[row][-1]):
                if key is row.find(P+'tc'):
                    yield ' '.join(contents[row]), '차례', size
                continue
            if row.tag == P+'tr' and row.getparent().find(P+'tr') is not row:
                # 차례 표에는 둘째 행 이후에도 쪽 번호가 딸린 표제가 있다.
                if not TOC_LINE.search(title):
                    continue
            if re.fullmatch(r'\d{1,2}[.．)]?', title):
                prefix[row] = title
                continue
            if row in prefix and title:
                title = prefix.pop(row) + ' ' + title
            source = '표 첫 행 첫 칸' if key is row.find(P+'tc') else '표 첫 행'
        else:
            source = '본문' if key is p else '글상자'
        if title and len(compact(title)) <= 80 and not title.isdecimal():
            yield title, source, size


def name_lookup(names):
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
    return lookup


def scan_section(root, sec, sizes, lookup, state=None, styles=None):
    """장 범위는 추천을 거를 때만 쓴다. 구역이 바뀌어도 장의 상태는 이어진다."""
    if state is None:
        state = {}
    rows = []
    for top, p in enumerate(root.iterchildren(P+'p')):
        before = len(rows)
        new_page = p.get('pageBreak') == '1'
        style = (styles or {}).get(p.get('styleIDRef'), '')
        toc_style = style.startswith(('차례', '목차', 'TOC'))
        picture = (any(visible(n) for n in p.iter(P+'pic'))
                   and not any(visible(t) and ''.join(t.itertext()).strip() for t in p.iter(P+'t'))
                   and not any(visible(n) for n in p.iter(P+'tbl')))
        if picture:
            rows.append(dict(sec=sec, top=top, title='[그림]', source='표지 확인', candidate=''))
        for raw, source, size in fragments(p, sizes, toc_style or state.get('toc')):
            title = compact(raw)
            ch = CHAPTER.match(raw)
            number, label, original = label_parts(raw)
            group = GROUP.fullmatch(compact(raw[ch.end():] if ch else original))
            known = lookup.get(label)
            looks_like_dept = DEPT.fullmatch(label)
            dept = known['name'] if known else (label if not lookup and looks_like_dept else '')
            toc = bool(source == '차례' or toc_style or TOC.fullmatch(title)
                       or (state.get('toc') and not ch and not group and top and not new_page)
                       or TOC_LINE.search(raw) and
                       (state.get('toc') or ch or re.search(r'[.·…․_]{2,}', raw)))
            if toc:
                state['toc'] = True
                source = '차례'
            else:
                if ch or group or new_page or top == 0:
                    state['toc'] = False
                # 설문 장 안의 '부서별 운영' 같은 소제목은 장 필터를 해제하지 못한다.
                if ch or title == '부록':
                    state['chapter_excluded'] = bool(EXCLUDE.search(title))
                    state['excluded'] = False
                elif EXCLUDE.search(title) and (source != '본문' or number or size >= 1400
                                                or new_page or len(title) <= 20):
                    state['excluded'] = True
                elif group:
                    state['excluded'] = False

            large = new_page or size >= 1400 or style.startswith(('개요', '제목', 'Heading'))
            heading = (ch or group or number or dept or looks_like_dept or toc or SECTION_TITLE.match(title)
                       or title == '부록' or EXCLUDE.search(title) or source == '글상자' or large
                       or source == '표 첫 행 첫 칸' or source == '표 첫 행' and len(title) >= 5
                       or top == 0 and len(title) <= 24)
            if not heading:
                continue
            excluded = toc or state.get('chapter_excluded', False) or state.get('excluded', False)
            if excluded:
                dept = ''
            rows.append(dict(sec=sec, top=top, title=raw, source=source, candidate=dept,
                             excluded=excluded))
        if len(rows) == before and (new_page or top == 0):
            rows.append(dict(sec=sec, top=top, title='[쪽 시작]' if new_page else '[구역 시작]',
                             source='본문 확인', candidate=''))
    return rows


def outline_rows(sections, head, names=None):
    lookup = name_lookup(names)
    sizes = {r.get('id'): int(r.get('height', '0')) for r in head.iter(H+'charPr')}
    styles = {r.get('id'): r.get('name', '') for r in head.iter(H+'style')}
    state = {}
    return [row for sec, root in sorted(sections.items())
            for row in scan_section(root, sec, sizes, lookup, state, styles)]


def detect(src, names=None):
    with zipfile.ZipFile(src) as z:
        rows = outline_rows(read_sections(z), xml(z, HEAD), names)
    candidates = [r for r in rows if not r.get('excluded')]
    found = {r['candidate'] for r in candidates if r['candidate']}
    warnings = [f"{d['name']} 표지 후보 없음" for d in names or [] if d['name'] not in found]
    if not found:
        warnings.append('부서명 후보가 없습니다. 제목과 담당을 대조하세요.')
    return dict(source_sha256=sha(Path(src)), confirmed=False, departments=[],
                warnings=warnings, candidates=candidates)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('src', type=Path)
    ap.add_argument('out', type=Path)
    ap.add_argument('--names', type=Path, help='departments에 name과 aliases를 적은 JSON')
    args = ap.parse_args()
    try:
        cfg = detect(args.src, load(args.names)['departments'] if args.names else None)
        dump(args.out, cfg)
    except (OSError, KeyError, TypeError, ValueError, zipfile.BadZipFile) as exc:
        ap.error(f'HWPX와 부서 목록, 새 출력 경로를 확인하세요. {exc}')
    for warning in cfg['warnings']:
        print('주의', warning)
    print('제목 후보', len(cfg['candidates']), '개. 분할하려면 dept_outline.py로 선택표를 만드세요.')


if __name__ == '__main__':
    main()
