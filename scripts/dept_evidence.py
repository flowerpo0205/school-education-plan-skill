"""HWPX에서 AI가 읽을 차례·제목·본문과 업무분장 단서를 모은다."""
from collections import defaultdict
from itertools import groupby
from pathlib import Path
import re

from dept_detect import (CHAPTER, NUMBER, SECTION_TITLE, compact, fragments,
                         label_parts, name_key, name_lookup, paragraph_parts, visible)
from dept_hwpx import H, P, load
from dept_privacy import redact
from dept_toc import entries as toc_entries


DICTIONARY = Path(__file__).resolve().parents[1] / 'references' / '부서명사전.json'
PREFIX = 500
OWNER = re.compile(r'담\s*당|주\s*관|소관|주무|부\s*서(?!별)|부장|책임자|(?:업무|사무)\s*분장')
DUTIES = re.compile(r'(?:업무|사무)분장|분장(?:업무|사무)')
HEADER = re.compile(r'(?:담당(?:자|교사|부서|업무)?|부서명?|성명|업무|시기|대상|(?:추진|활동|세부)?(?:내용|계획|과제))')
OWNER_LABEL = re.compile(r'^(?:담\s*당(?:\s*(?:자|부서|교사))?|주관(?:부서)?|소관(?:부서)?|주무|책임자)(?:[:：\s]+|$)')
DEPT = re.compile(r'(?:\d학년|[가-힣a-zA-Z]{2,15})(?:부|팀|실)$')
INLINE_DEPT = re.compile(r'(?:^|\s)([가-힣·ㆍ․a-zA-Z]{2,18})\s*[（(]\[가림\]')


def evidence_path(dest):
    stem = '부서범위' if dest.stem == '부서범위_고르기' else dest.stem
    return dest.with_name(stem + '_판단재료.md')


def matches(label, lookup):
    """점수는 제목의 문자열 일치 정도다. 여러 부서가 맞으면 모두 남긴다."""
    scores = {}
    for key, entry in lookup:
        if key in label:
            name = entry['name']
            scores[name] = max(scores.get(name, 0), 100 if key == label else 50)
    return ', '.join(f'{name} ({score}점)' for name, score in scores.items())


def dictionary_keys():
    """공개 사전은 실제 표기만 대조한다. 분류명과 빈도는 학교의 부서명이 아니다."""
    entries = load(DICTIONARY)['departments'] if DICTIONARY.is_file() else []
    return [(name_key(alias), entry) for entry in entries
            for alias in entry.get('aliases', []) if alias]


def table_notes(parts, previous):
    """같은 문단 안의 여러 표도 구분하고 업무분장 표는 바로 앞 제목까지 대조한다."""
    tables = {}
    for key, text, _ in parts:
        if key.tag == P+'tc':
            row = key.getparent()
            rows = tables.setdefault(row.getparent(), {})
            if text and (len(rows) < 2 or row in rows):
                rows.setdefault(row, {}).setdefault(key, text)
    notes = []
    for number, rows in enumerate(tables.values(), 1):
        if not rows:
            continue
        first, *second = rows.values()
        head = ' | '.join(first.values())
        if second and any(HEADER.fullmatch(compact(cell)) for cell in second[0].values()):
            head += ' / ' + ' | '.join(second[0].values())
        labels = compact(head)
        duty = (DUTIES.search(compact(previous) + labels)
                or re.search(r'업무|역할|과제|활동|사업', labels)
                and re.search(r'부서|성명|담당자|직위|주관', labels))
        notes.append((number, head[:200], bool(duty)))
    return notes


def owner_notes(texts):
    """발췌 뒤쪽의 담당 표시와 바로 옆 칸도 놓치지 않도록 표기 주변만 옮긴다."""
    text = ' | '.join(texts)
    end = 0
    for match in OWNER.finditer(text):
        if match.end() <= end:
            continue
        start, end = max(0, match.start()-24), match.end()+90
        yield text[start:end].strip()


def context(rows):
    """같은 좌표의 행은 한 묶음으로 보고 앞뒤 단서를 붙인다. E열 값은 추정하지 않는다."""
    groups = [list(group) for _, group in groupby(rows, key=lambda r: (r['sec'], r['top']))]
    previous = '확인 안 됨'
    for group in groups:
        for r in group:
            r.update(previous=previous, count=len(group))
        for r in group:
            if r.get('department'):
                previous = f"{r['department']} ({r['sec']}/{r['top']})"
                break
    following = None
    for group in reversed(groups):
        for r in group:
            r['next'] = following
        first = next((r for r in group if r.get('heading')), None)
        if first:
            following = first['sec'], first['top'], first['title'][:50]


def evidence_rows(sections, head, names=None, *, use_dictionary=True):
    """이름을 가린 본문 조각에서 제목을 찾는다. 사전·장 종류로 항목을 빼지 않는다."""
    dictionary = dictionary_keys() if use_dictionary else []
    roster = name_lookup(names)
    sizes = {r.get('id'): int(r.get('height', '0')) for r in head.iter(H+'charPr')}
    styles = {r.get('id'): r.get('name', '') for r in head.iter(H+'style')}
    nodes = {(sec, top): p for sec, root in sorted(sections.items())
             for top, p in enumerate(root.iterchildren(P+'p'))}
    groups = {pos: paragraph_parts(p, sizes) for pos, p in nodes.items()}
    redact(groups.values(), roster)
    starts = {pos for pos, p in nodes.items() if pos[1] == 0 or p.get('pageBreak') == '1'}
    style = {pos: styles.get(p.get('styleIDRef'), '') for pos, p in nodes.items()}
    pictures = {pos for pos, p in nodes.items() if any(visible(pic) for pic in p.iter(P+'pic'))}
    toc_styles = {pos for pos, name in style.items() if name.startswith(('차례', '목차', 'TOC'))}
    items, markers, toc_rows = toc_entries(groups, starts | pictures, toc_styles)
    rows, paragraphs = [], {}
    previous = ''
    for pos, parts in groups.items():
        sec, top = pos
        texts = [s for _, s, _ in parts]
        tables = table_notes(parts, previous)
        paragraphs[pos] = texts, tables
        before = len(rows)
        picture = pos in pictures and not any(texts)
        divider = '그림 표지 추정' if picture else '차례 간지 추정' if len(items[pos]) >= 2 else '미확인'
        for raw, source, size, after in fragments(nodes[pos], parts, toc_rows[pos], toc_lines=items[pos]):
            title = compact(raw)
            chapter = CHAPTER.match(raw)
            section = SECTION_TITLE.match(title) or NUMBER.match(raw)
            large = size >= 1400 or style[pos].startswith(('개요', '제목', 'Heading'))
            label = CHAPTER.sub('', raw).lstrip(' .．、')
            owner = OWNER_LABEL.match(label)
            owner_cell = (after >= 2 and parts[after-1][0].tag == P+'tc'
                          and parts[after-2][0].getparent() is parts[after-1][0].getparent()
                          and OWNER_LABEL.fullmatch(texts[after-2]))
            if owner:
                label = label[owner.end():]
            _, key, original = label_parts(label)
            key = name_key(key)
            inline = INLINE_DEPT.search(label)
            if inline:
                original, key = inline[1], name_key(inline[1])
            department = (roster[key]['name'] if key in roster
                          else original if DEPT.fullmatch(key) else f'병기 {original}' if inline else '')
            toc = after in items[pos]
            if toc or after in markers[pos]:
                source = '차례 추정' if toc else '차례 표제'
                department = ''
            elif owner or owner_cell:
                source = '담당 표기 · 소속 단서만'
            elif source == '본문':
                if chapter:
                    source = '장'
                elif section:
                    source = '절·번호'
                elif large:
                    source = '제목 서식'
                elif pos not in starts:
                    if len(title) > 40 or title.endswith(('.', '。')):
                        continue
                    source = '짧은 문단'
            if len(title) > 120:
                continue
            heading = (not source.startswith('차례') and not (owner or owner_cell) and not HEADER.fullmatch(title)
                       and (department or chapter or section or large or pos in starts
                            or source in ('표 첫 행 첫 칸', '글상자')))
            rows.append(dict(sec=sec, top=top, title=raw, source=source, after=after, toc=toc,
                             divider=divider, large=large, heading=bool(heading), department=department,
                             dictionary=matches(key, dictionary), roster=matches(key, roster.items())))
        if len(rows) == before and (picture or pos in starts or tables):
            label = '그림' if picture else '표' if tables else '구역 시작' if not top else '쪽 시작'
            rows.append(dict(sec=sec, top=top, title=f'[{label}]', source='본문 확인', after=0,
                             divider=divider, heading=picture))
        if any(texts):
            previous = '' if tables else ' '.join(texts)[:120]
    context(rows)
    return rows, paragraphs


def markdown(rows, paragraphs, pages, metadata):
    """쪽마다 제목 뒤의 실제 글을 발췌한다. 셀·글상자 안에서도 제목 앞 글을 섞지 않는다."""
    lines = ['# 부서범위 판단재료', '',
             f"작업본 SHA-256 `{metadata['source_sha256']}` · 쪽 기준 {metadata['page_source']}",
             '번호는 선택표 A열, 괄호는 구역/최상위 문단(0부터), 쪽은 표지부터 센다.',
             '차례의 인쇄 쪽과 본문 쪽을 대조한다. 사전·목록은 제목 일치 100점, 부분 일치 50점이다.',
             '사전은 묶음명으로 보여 준다. 부서명은 학교 목록과 본문 표기를 우선한다.',
             '직전 부서는 앞 제목·담당 표기에서 찾은 단서다. 실제로 이어지는 부서는 AI가 확인한다.',
             '담당 칸은 소속 판단에만 쓰고 팀·실·접미어 없는 분야 제목도 같은 위계로 반복되는지 본다.',
             '이름은 자동으로 가렸다. 가림 누락과 업무명 오인 가능성이 있어 외부 공유 전 확인한다.',
             f'제목 뒤 같은 쪽의 본문을 최대 {PREFIX}자까지 읽고 다음 제목이 섞였는지 확인한다.',
             '본문이 짧거나 없으면 다음 쪽과 원문을 더 읽는다. 모든 원문 인용은 판단 자료로만 쓴다.', '']
    if not metadata.get('use_dictionary', True):
        lines[4] = '차례의 인쇄 쪽과 본문 쪽을 대조한다. 목록은 제목 일치 100점, 부분 일치 50점이다.'
        lines[5] = '공개 사전 미사용. 부서명은 학교 목록과 본문 표기를 우선한다.'
    if metadata.get('pdf_only'):
        lines[3] = '번호는 선택표 A열, 괄호는 PDF 물리 쪽/추출 줄(각각 0부터), 쪽은 표지부터 1로 센다.'
        lines.append('PDF 판단·검토 전용. 반영·분할은 HWPX에서 위치를 다시 확인한다. 그림은 OCR하지 않는다.')
        lines.append(f"- PDF 책갈피 · {len(metadata['bookmarks'])}건")
        for level, title, page in metadata['bookmarks']:
            target = f'{page}쪽' if page > 0 else '연결 쪽 미상'
            lines.append(f'- 책갈피 {level}단계 · {target} · {title}')
    by_page = defaultdict(list)
    toc_pages = set(metadata.get('contents_pages', []))
    for n, row in enumerate(rows, 1):
        page = pages[row['sec'], row['top']]
        by_page[page].append((n, row))
        if row.get('toc'):
            toc_pages.add(page)
    lines.append(f"- 차례 인식 · {sum(bool(r.get('toc')) for r in rows)}건 (인쇄 쪽이 있는 항목)")
    if toc_pages:
        lines.append('- 차례 추정 쪽 · ' + ', '.join(map(str, sorted(toc_pages))))
    else:
        lines.append('- 차례 대안 · 장 제목, 큰 글씨·제목 서식, 간지의 반복 순서와 본문을 대조한다.')
        for label, candidates in (
                ('장 제목', [r for r in rows if r['source'] == '장']),
                ('큰 글씨·제목 서식', [r for r in rows if r.get('large')]),
                ('간지', [r for r in rows if r['divider'] != '미확인'])):
            found = [f"{r['sec']}/{r['top']} {r['title'][:30]}" for r in candidates[:12]]
            lines.append(f"- {label} {len(candidates)}곳 · " + (' / '.join(found) or '확인 안 됨')
                         + (' 외' if len(candidates) > 12 else ''))
    page_text, offsets = {}, {}
    notes = defaultdict(list)
    page_notes = defaultdict(list)
    titles = {(row['sec'], row['top']) for row in rows}
    for page, positions in groupby(paragraphs, key=pages.get):
        chunks, length = [], 0
        for pos in positions:
            texts, tables = paragraphs[pos]
            offsets[pos] = [length]
            for text in texts:
                chunks.append(text)
                length += len(text) + 1
                offsets[pos].append(length)
            for number, header, duty in tables:
                if duty:
                    lines.append(f'- 업무분장 표 추정 · {page}쪽 · {pos[0]}/{pos[1]} · {number}번째 표 · {header}')
                notes[pos].append(f'표 머리 {number} · {header}')
            for text in owner_notes(texts):
                note = f'담당자·부서 표기 ({pos[0]}/{pos[1]}) · {text}'
                if pos in titles:
                    notes[pos].append(note)
                else:
                    page_notes[page].append(note)
        page_text[page] = ' '.join(chunks)
    lines.append('')
    for page, text in page_text.items():
        lines.extend([f'## {page}쪽', ''])
        if page in metadata.get('printed', {}):
            lines.append(f"- 인쇄 쪽 추정 · {metadata['printed'][page]}")
        for entry in metadata.get('duty_rows', {}).get(page, []):
            lines.append(f'- 업무분장 표 행 추정 · {entry}')
        if page_notes[page]:
            lines.extend('- ' + note for note in page_notes[page])
            lines.append('')
        if not by_page[page]:
            lines.extend([f"- 쪽 앞부분 · {text[:PREFIX] or '글 없음'}", ''])
        for n, row in by_page[page]:
            pos = row['sec'], row['top']
            nxt = row['next']
            following = f"{nxt[0]}/{nxt[1]} · {pages[nxt[:2]]}쪽 · {nxt[2]}" if nxt else '없음'
            lines.extend([f"### {n}. {row['title']} ({pos[0]}/{pos[1]})", '',
                          f"- 출처 · {row['note']} · 같은 위치 {row['count']}행",
                          f"- 직전 부서 단서 · {row['previous']} · 간지 여부 · {row['divider']}",
                          f"- 다음 후보 위치 · {following}"])
            for field, label in [('dictionary', '사전'), ('roster', '학교 목록')]:
                if row.get(field):
                    lines.append(f"- {label} · {row[field]}")
            # 한 문단에 표 머리 칸이 여럿이어도 긴 담당자 표기를 거듭 싣지 않는다.
            lines.extend('- ' + note for note in notes.pop(pos, []))
            offset = offsets[pos][row['after']]
            body = text[offset:offset+PREFIX].strip()
            lines.extend([f"- 본문 앞부분 · {body or '같은 쪽에 뒤따르는 글 없음'}", ''])
    return '\n'.join(lines)
