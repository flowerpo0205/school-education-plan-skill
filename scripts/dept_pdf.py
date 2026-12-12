"""PDF의 물리 쪽과 시각적 줄을 검토용 좌표로만 사용한다. 문단이나 분할 위치로 변환하지 않는다."""
from collections import Counter
from dataclasses import dataclass
import re

from dept_detect import CHAPTER, NUMBER, TOC, compact, label_parts, name_key, name_lookup
from dept_evidence import (DEPT, DUTIES, HEADER, OWNER_LABEL, context, dictionary_keys, matches)
from dept_privacy import PERSON_COLUMN, redact


LEADER = re.compile(r'[.…·ㆍ․⋯_‥∙⦁•・]{2,}\s*(\d{1,4})\s*쪽?$')
PRINTED = re.compile(r'(?:\s|/)(\d{1,4})\s*쪽?$')
FOLIO = re.compile(r'^[^\d가-힣A-Za-z]*([0-9]{1,4})[^\d가-힣A-Za-z]*$')
FIELD = re.compile(r'(?:직위|직책|업무명?|행사명|부서명?|이름|성명|학년|구분|비고|번호|순|기간|일정|'
                   r'(?:추진|세부|분장|담당|주요|교육|활동)(?:업무|부서|내용|사업|과제|계획|자|명))')
UNSAFE = re.compile(r'[\x00-\x08\x0b-\x1f\x7f-\x9f\ud800-\udfff\ufffe\uffff]')
BOLD = re.compile(r'bold|heavy|black|굵', re.I)


@dataclass
class Line:
    y: float
    size: float
    bold: bool
    cells: list
    centers: list
    header: bool = False
    duty: bool = False

    @property
    def text(self):
        return ' '.join(t for _, t, _ in self.cells).strip()


def _clean(text):
    return ' '.join(UNSAFE.sub(' ', text).split())


def _lines(page, flags):
    """같은 기준선의 번호·표제·쪽을 묶되 간격이 넓은 칸은 따로 보존한다."""
    spans = []
    for block in page.get_text('dict', flags=flags)['blocks']:
        for line in block.get('lines', []):
            for span in line['spans']:
                text = _clean(span['text'])
                if text:
                    x, _, end, _ = span['bbox']
                    bold = bool(span['flags'] & 16 or BOLD.search(span['font']))
                    spans.append((span['origin'][1], x, end, span['size'], bold, text))
    bands = []
    for span in sorted(spans):
        if not bands or span[0] - bands[-1][0][0] > 2.8:
            bands.append([])
        bands[-1].append(span)
    for band in bands:
        cells, centers = [], []
        for _, x, right, size, bold, text in sorted(band, key=lambda s: s[1]):
            if not cells or x - end > max(8, .85*size):
                start = x
                cells.append((None, text, size))
                centers.append(0)
            else:
                _, prev, old = cells[-1]
                space = ' ' if x - end > size*.12 else ''
                if x < end - size and prev == text:
                    continue  # 같은 위치에 겹쳐 인쇄한 글자
                cells[-1] = (None, prev + space + text, max(size, old))
            end = right
            centers[-1] = (start + end)/2
        yield Line(band[0][0], max(s[3] for s in band), any(s[4] for s in band), cells, centers)


def _columns(lines, fields, page):
    """선 없는 표도 머리글과 칸의 가로 중심으로 이름 열을 추적한다."""
    columns = []
    duty = False
    last = 0
    for i, line in enumerate(lines):
        labels = [compact(t) for _, t, _ in line.cells]
        text = ''.join(labels)
        line.header = (sum(bool(HEADER.fullmatch(t) or FIELD.fullmatch(t)
                                or PERSON_COLUMN.fullmatch(t)) for t in labels) >= 2
                       or bool(re.fullmatch(r'(?:부서명?|직위|순)?(?:성명|담당자)(?:담당|분장)?업무.*', text)))
        if line.y-last > 58 or line.size >= 15:
            columns = []
            duty = False
        if DUTIES.search(text) and len(text) <= 24:
            duty = True
        if line.header:
            duty = duty or (bool(re.search('부서|담당자|성명|직위|직책', text))
                            and bool(re.search('업무|역할|분장', text)))
            columns = [(x, bool(re.search('성명|이름|담당자|교사명', t)))
                       for x, t in zip(line.centers, labels)
                       if re.fullmatch('성명|이름|담당자명?|교사명|담당교사|담당', t)]
            line.duty = duty
        elif duty and DUTIES.search(text) and len(text) <= 24:
            line.duty = True
        for j, (x, (_, value, size)) in enumerate(zip(line.centers, line.cells)):
            key = page, i, j
            line.cells[j] = (key, value, size)
            if not line.header:
                for center, strong in columns:
                    if abs(x-center) < max(12, size*1.6) and len(value) < 42:
                        fields[key] = strong
                if j and PERSON_COLUMN.fullmatch(labels[j-1]) and len(labels[j]) <= 8:
                    fields[key] = bool(re.search('성명|이름|담당자', labels[j-1]))
                if j+1 < len(labels) and labels[j+1] in ('작사', '작곡') and len(labels[j]) <= 4:
                    fields[key] = True
        last = line.y


def _contents(lines, page, total):
    marked = any(TOC.fullmatch(compact(l.text)) or compact(l.text).lower() == 'contents' for l in lines)
    candidates, strong = set(), set()
    for i, line in enumerate(lines):
        text = line.text
        match = LEADER.search(text) or PRINTED.search(text)
        if (not match or not 0 < int(match[1]) <= total + 10 or len(text) > 240
                or not re.search('[가-힣A-Za-z]', text) or re.search(r'\d\s+\d\s+\d|금액|원가|합계', text)):
            continue
        candidates.add(i)
        if LEADER.search(text) or CHAPTER.match(text) or re.match(r'^\d{1,2}[.．)]', text):
            strong.add(i)
    targets = [int((LEADER.search(lines[i].text) or PRINTED.search(lines[i].text))[1])
               for i in sorted(candidates)]
    series = len(set(targets)) >= 3 and targets == sorted(targets)
    if marked or (page <= 15 and (series or len(strong) >= 2)):
        return candidates, True
    if (len(strong) >= 3 and series) or any(LEADER.search(lines[i].text) for i in strong):
        return strong, True
    return set(), False


def _read(src, roster):
    import fitz
    groups, fields, pages, margins = [], {}, [], Counter()
    with fitz.open(src) as doc:
        if doc.needs_pass:
            raise ValueError('암호가 걸린 PDF입니다. 열 수 있는 사본을 지정하세요.')
        bookmarks = []
        for level, title, page in doc.get_toc():
            parts = [(None, _clean(title), 0)]
            groups.append(parts)
            bookmarks.append((level, parts, page))
        for number, page in enumerate(doc):
            height = page.cropbox.height
            lines = list(_lines(page, fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES))
            _columns(lines, fields, number)
            groups.extend(line.cells for line in lines)
            margins.update({compact(l.text) for l in lines if l.y < height*.095 or l.y > height*.91})
            pages.append((lines, height))
    # 책갈피와 앞쪽 제목에도 뒤쪽 성명 열에서 확인한 이름을 가린다.
    redact(groups, roster, fields=fields)
    return pages, margins, [(level, parts[0][1], page) for level, parts, page in bookmarks]


def pdf_evidence(src, names=None, *, use_dictionary=True):
    """HWPX와 같은 행·본문·쪽 매핑. 한 페이지에 여러 시작이 있어도 줄 번호는 구분한다."""
    roster = name_lookup(names)
    dictionary = dictionary_keys() if use_dictionary else []
    pages, margins, bookmarks = _read(src, roster)
    rows, paragraphs, locations = [], {}, {}
    info = dict(pdf_only=True, page_source='PDF 물리 쪽', page_count=len(pages),
                bookmarks=bookmarks, printed={}, contents_pages=[], page_starts=[], duty_rows={})
    for sec, (raw, height) in enumerate(pages):
        page = sec + 1
        info['page_starts'].append([sec, 0, page])
        lines = []
        for line in raw:
            margin = line.y < height*.095 or line.y > height*.91
            if margin:
                folio = FOLIO.fullmatch(line.text)
                if folio and line.size < 15:
                    info['printed'][page] = folio[1]
                    continue
                if line.size <= 12 and margins[compact(line.text)] >= 3:
                    continue
            lines.append(line)
        items, toc_page = _contents(lines, page, len(pages))
        if toc_page:
            info['contents_pages'].append(page)
        density = sum(len(l.text) for l in lines)
        if not lines:
            lines.append(Line(0, 0, False, [], []))
        body_size = Counter(round(l.size) for l in lines if l.size).most_common(1)
        threshold = min(14, max(12, (body_size[0][0] if body_size else 10) + 2))
        divider = ('글 없음 · 그림/빈 쪽 확인' if not density else
                   '차례 간지 추정' if toc_page else '간지 추정' if density < 180 else '미확인')
        table_no = 0
        for top, line in enumerate(lines):
            text, pos = line.text, (sec, top)
            title = re.sub(r'[.…·ㆍ․⋯_‥∙⦁•・]{4,}', ' … ', text).strip()
            label = compact(title)
            tables = []
            if line.header or line.duty:
                table_no += 1
                tables.append((table_no, ' | '.join(t for _, t, _ in line.cells)[:200], line.duty))
                if line.duty:
                    # 잇는 행은 이름 가림 후 같은 표의 짧은 단서로만 제공한다.
                    notes = []
                    for more in lines[top+1:]:
                        if more.size >= 15 or more.header:
                            break
                        notes.append(' | '.join(t for _, t, _ in more.cells)[:100])
                    if notes:
                        info['duty_rows'].setdefault(page, []).extend(notes)
            paragraphs[pos] = ([text] if text else [], tables)
            locations[pos] = page
            chapter = CHAPTER.match(title)
            owner = OWNER_LABEL.match(title)
            plain = CHAPTER.sub('', title).lstrip(' .．、')
            if owner:
                plain = title[owner.end():]
            key = name_key(label_parts(plain)[1])
            dept = roster[key]['name'] if key in roster else key if DEPT.fullmatch(key) else ''
            large = line.size >= threshold or (line.bold and line.size >= 11.5)
            toc = top in items
            if toc or TOC.fullmatch(label):
                source = '차례 추정' if toc else '차례 표제'
                dept = ''
            elif not text:
                source = '본문 확인'
            elif owner:
                source = '담당 표기 · 소속 단서만'
            elif line.header:
                source = '표 머리'
            elif chapter:
                source = '장'
            elif large:
                source = '제목 서식'
            elif dept or (3 <= len(label) <= 22 and re.search(r'(?:부|팀|실)(?:운영계획|업무계획)?$', label)):
                source = '짧은 표제'
            elif top == 0:
                source = '쪽 시작'
            elif not (toc_page or (NUMBER.match(title) and line.size >= 11 and len(label) <= 24
                                  and not re.match(r'^\d+\)', title))):
                continue
            else:
                source = '차례 쪽 단서' if toc_page else '절·번호'
            if len(title) > 100 and top and not toc:
                continue
            style = f" · {line.size:.1f}pt" + (' · 굵게' if line.bold else '') if text else ''
            rows.append(dict(sec=sec, top=top, title=title[:180] or '[그림/빈 쪽]', source=source,
                             style_note=style, after=int(bool(text)), toc=toc, divider=divider, large=large,
                             heading=not (toc or owner or line.header), department=dept,
                             dictionary=matches(key, dictionary), roster=matches(key, roster.items())))
    context(rows)
    return rows, paragraphs, locations, info
