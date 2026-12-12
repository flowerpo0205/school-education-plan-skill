"""v4 호환용 후보 JSON. v5에서는 글자와 제목 추출만 공유하고 후보를 추정하지 않는다."""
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
NUMBER = re.compile(r'^\s*([0-9]{1,2})(?!\d|\s*학년)(?:\s*[.．)]\s*|\s+|(?=[가-힣]))(?=\S)')
DEPT = re.compile(r'[가-힣A-Za-z·]{2,14}(?:부|팀)|[가-힣]{2,6}[/·][가-힣]{2,6}')
EXCLUDED = {'header', 'footer', 'masterPage', 'footNote', 'endNote', 'memo', 'hiddenComment'}


def compact(text):
    return re.sub(r'\s+', '', text)


def name_key(label):
    """대조할 때만 띄어쓰기와 가운뎃점 차이를 없앤다. 출력에는 학교 표기를 쓴다."""
    return re.sub(r'[\s·ㆍ•∙⋅・․]', '', label)


def label_parts(title):
    number = NUMBER.match(title)
    original = (title[number.end():] if number else title).strip()
    label = compact(original).removesuffix('운영계획')
    return number[1] if number else None, re.sub(r'[/ㆍ•]', '·', label), original


def visible(node):
    return not in_memo(node) and not any(a.tag.rpartition('}')[2] in EXCLUDED
                                         for a in node.iterancestors())


def paragraph_parts(p, sizes):
    """문단 안 글상자와 표까지 원문 순서대로 읽는다. 같은 셀의 본문도 제목과 구분한다."""
    groups = []
    previous = None
    for t in p.iter(P+'t'):
        if not visible(t):
            continue
        para = next(t.iterancestors(P+'p'))
        run = next(t.iterancestors(P+'run'), None)
        height = sizes.get(run.get('charPrIDRef'), 0) if run is not None else 0
        if para is not previous:
            key = next((a for a in t.iterancestors() if a.tag in (P+'tc', P+'drawText')), p)
            groups.append((para if key.tag == P+'drawText' else key, [], 0))
            previous = para
        key, strings, size = groups[-1]
        strings.append(t.text or '')
        for token in t:
            # 한 칸 안에서도 강제 줄바꿈 뒤에 담당·본문이 이어질 수 있다.
            if token.tag == P+'lineBreak':
                groups[-1] = key, strings, max(size, height)
                strings, size = [], 0
                groups.append((key, strings, size))
            else:
                strings.append(' ')
            strings.append(token.tail or '')
        groups[-1] = key, strings, max(size, height)
    return [(key, ' '.join(''.join(strings).split()), size) for key, strings, size in groups]


def fragments(p, parts, toc=False, *, toc_lines=()):
    """제목과 함께 그 뒤의 본문을 읽기 시작할 조각 번호를 돌려준다."""

    # 차례가 표로 만들어졌으면 제목과 인쇄 쪽이 다른 칸에 놓이기도 한다.
    contents = {}
    if toc:
        for i, (key, text, _) in enumerate(parts):
            # v5에서는 인쇄 쪽 열을 확인한 행만 합친다. 같은 문단의 일반 표는 남긴다.
            if key.tag == P+'tc' and (toc is True or key.getparent() in toc):
                contents.setdefault(key.getparent(), []).append((i, text))
    prefix = {}
    seen = set()
    first_rows = {}
    for i, (key, title, size) in enumerate(parts):
        if key.tag == P+'tc':
            row = key.getparent()
            if row in contents and re.fullmatch(r'\d{1,4}\s*쪽?', contents[row][-1][1]):
                if i == contents[row][0][0]:
                    yield ' '.join(s for _, s in contents[row]), '차례', size, contents[row][-1][0]+1
                continue
            if i+1 in toc_lines:
                yield title, '차례', size, i+1
                continue
            if not title or key in seen:
                continue
            seen.add(key)
            if row.tag == P+'tr' and first_rows.setdefault(row.getparent(), row) is not row:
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
        if title and not title.isdecimal():
            yield title, source, size, i+1


def name_lookup(names):
    lookup = {}
    if names is not None and (not isinstance(names, list) or not names):
        raise ValueError('--names 파일의 departments에 부서 목록을 적으세요.')
    for d in names or []:
        if (not isinstance(d, dict) or not isinstance(d.get('name'), str)
                or not isinstance(d.get('aliases', []), list)):
            raise ValueError('부서마다 name에 이름, aliases에 별칭 배열을 적으세요.')
        for label in [d['name'], *d.get('aliases', [])]:
            key = name_key(label_parts(label)[1]) if isinstance(label, str) else ''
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
        for raw, source, size, _ in fragments(p, paragraph_parts(p, sizes), toc_style or state.get('toc')):
            if len(compact(raw)) > 80:
                continue
            title = compact(raw)
            ch = CHAPTER.match(raw)
            number, label, original = label_parts(raw)
            group = GROUP.fullmatch(compact(raw[ch.end():] if ch else original))
            known = lookup.get(name_key(label))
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
