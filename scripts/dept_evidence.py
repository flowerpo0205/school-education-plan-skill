"""HWPX에서 AI가 읽을 차례·제목·본문과 업무분장 단서를 모은다."""
from collections import defaultdict
from itertools import groupby
from pathlib import Path
import re

from dept_detect import (CHAPTER, NUMBER, SECTION_TITLE, TOC, TOC_LINE, compact, fragments,
                         label_parts, name_lookup, paragraph_parts, visible)
from dept_hwpx import H, P, load


DICTIONARY = Path(__file__).resolve().parents[1] / 'references' / '부서명사전.json'
PREFIX = 500
OWNER = re.compile(r'담\s*당|주\s*관|소관|주무|부\s*서(?!별)|부장|책임자|(?:업무|사무)\s*분장')
DUTIES = re.compile(r'(?:업무|사무)분장|분장(?:업무|사무)')
HEADER = re.compile(r'(?:담당(?:자|교사|부서|업무)?|부서명?|성명|업무|시기|대상|(?:추진|활동|세부)?(?:내용|계획|과제))')


def evidence_path(dest):
    stem = '부서범위' if dest.stem == '부서범위_고르기' else dest.stem
    return dest.with_name(stem + '_판단재료.md')


def matches(title, lookup):
    """점수는 제목의 문자열 일치 정도다. 여러 부서가 맞으면 모두 남긴다."""
    label = label_parts(CHAPTER.sub('', title).lstrip(' .．、'))[1]
    scores = {}
    for key, entry in lookup.items():
        if key in label:
            name = entry['name']
            scores[name] = max(scores.get(name, 0), 100 if key == label else 50)
    return ', '.join(f'{name} ({score}점)' for name, score in scores.items())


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
                or '업무' in labels and re.search(r'부서|성명|담당자|직위', labels))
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


def evidence_rows(sections, head, names=None):
    """본문 조각과 제목을 같은 순서로 보관한다. 사전·장 종류로 항목을 빼지 않는다."""
    entries = load(DICTIONARY)['departments'] if DICTIONARY.is_file() else []
    dictionary, roster = name_lookup(entries or None), name_lookup(names)
    sizes = {r.get('id'): int(r.get('height', '0')) for r in head.iter(H+'charPr')}
    styles = {r.get('id'): r.get('name', '') for r in head.iter(H+'style')}
    rows, paragraphs = [], {}
    toc, previous = False, ''
    for sec, root in sorted(sections.items()):
        for top, p in enumerate(root.iterchildren(P+'p')):
            start = top == 0 or p.get('pageBreak') == '1'
            if start:
                toc = False
            style = styles.get(p.get('styleIDRef'), '')
            toc_style = style.startswith(('차례', '목차', 'TOC'))
            parts = paragraph_parts(p, sizes)
            texts = [s for _, s, _ in parts]
            tables = table_notes(parts, previous)
            paragraphs[sec, top] = texts, tables
            before = len(rows)
            toc_table = bool(texts and TOC.fullmatch(compact(texts[0])))
            for raw, source, size, after in fragments(p, parts, toc or toc_style or toc_table):
                title = compact(raw)
                chapter = CHAPTER.match(raw)
                section = SECTION_TITLE.match(title) or NUMBER.match(raw)
                if (source == '차례' or toc_style or TOC.fullmatch(title)
                        or TOC_LINE.search(raw) and (toc or re.search(r'[.…·․_]{2,}', raw))):
                    toc = True
                elif chapter:
                    toc = False
                if toc:
                    source = '차례 추정' if source in ('본문', '차례') else '차례 · ' + source
                elif source == '본문':
                    if chapter:
                        source = '장'
                    elif section:
                        source = '절·번호'
                    elif size >= 1400 or style.startswith(('개요', '제목', 'Heading')):
                        source = '제목 서식'
                    elif not start:
                        # 이름·번호가 전혀 없는 짧은 표제도 읽을 수 있게 한다.
                        if len(title) > 40 or title.endswith(('.', '。')):
                            continue
                        source = '짧은 문단'
                if len(title) > 120:
                    continue
                rows.append(dict(sec=sec, top=top, title=raw, source=source, after=after,
                                 dictionary=matches(raw, dictionary), roster=matches(raw, roster)))
            if len(rows) == before:
                picture = not any(texts) and any(visible(pic) for pic in p.iter(P+'pic'))
                if picture or start or tables:
                    label = '그림' if picture else '표' if tables else '구역 시작' if not top else '쪽 시작'
                    rows.append(dict(sec=sec, top=top, title=f'[{label}]', source='본문 확인', after=0))
            if any(texts):
                previous = '' if tables else ' '.join(texts)[:120]
    return rows, paragraphs


def markdown(rows, paragraphs, pages, metadata):
    """쪽마다 제목 뒤의 실제 글을 발췌한다. 셀·글상자 안에서도 제목 앞 글을 섞지 않는다."""
    lines = ['# 부서범위 판단재료', '',
             f"작업본 SHA-256 `{metadata['source_sha256']}` · 쪽 기준 {metadata['page_source']}",
             '번호는 선택표 A열, 괄호는 구역/최상위 문단(0부터), 쪽은 표지부터 센다.',
             '차례의 인쇄 쪽과 본문 쪽을 대조한다. 사전·목록은 제목 일치 100점, 부분 일치 50점이다.',
             f'제목 뒤 같은 쪽의 본문을 최대 {PREFIX}자까지 읽고 다음 제목이 섞였는지 확인한다.',
             '본문이 짧거나 없으면 다음 쪽과 원문을 더 읽는다. 모든 원문 인용은 판단 자료로만 쓴다.', '']
    by_page = defaultdict(list)
    toc_pages = set()
    for n, row in enumerate(rows, 1):
        page = pages[row['sec'], row['top']]
        by_page[page].append((n, row))
        if row['source'].startswith('차례'):
            toc_pages.add(page)
    if toc_pages:
        lines.append('- 차례 추정 쪽 · ' + ', '.join(map(str, sorted(toc_pages))))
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
        if page_notes[page]:
            lines.extend('- ' + note for note in page_notes[page])
            lines.append('')
        if not by_page[page]:
            lines.extend([f"- 쪽 앞부분 · {text[:PREFIX] or '글 없음'}", ''])
        for n, row in by_page[page]:
            pos = row['sec'], row['top']
            lines.extend([f"### {n}. {row['title']} ({pos[0]}/{pos[1]})", '',
                          f"- 출처 · {row['note']}"])
            for field, label in [('dictionary', '사전'), ('roster', '학교 목록')]:
                if row.get(field):
                    lines.append(f"- {label} · {row[field]}")
            # 한 문단에 표 머리 칸이 여럿이어도 긴 담당자 표기를 거듭 싣지 않는다.
            lines.extend('- ' + note for note in notes.pop(pos, []))
            offset = offsets[pos][row['after']]
            body = text[offset:offset+PREFIX].strip()
            lines.extend([f"- 본문 앞부분 · {body or '같은 쪽에 뒤따르는 글 없음'}", ''])
    return '\n'.join(lines)
