"""한글에서 끝까지 읽은 쪽·본문·표를 HWPX와 대조한다. 본문은 기록 파일에 넣지 않는다."""
import base64
from bisect import bisect_right
from collections import defaultdict
from itertools import accumulate, zip_longest
import re
import zipfile

from lxml import etree as ET

from dept_hwpx import P, read_sections
from hwpx_edits import passages


def compact(value):
    return ''.join(value.split())


SKIP = {P + name for name in ('header', 'footer', 'masterPage', 'fieldBegin', 'hiddenComment',
                               'memo', 'footNote', 'endNote', 'drawText')}


def body_texts(root):
    """표와 글이 섞이면 개체 앞·뒤, 셀 문단을 실제 XML 순서대로 읽는다."""
    for node in root:
        if node.tag in SKIP:
            continue
        if node.tag != P+'p':
            yield from body_texts(node)
            continue
        parts = []
        for child in node.findall(P+'run/*'):
            if child.tag == P+'t':
                parts.extend(child.itertext())
            elif child.tag == P+'tbl':
                if parts:
                    yield compact(''.join(parts))
                    parts.clear()
                yield from body_texts(child)
        if parts:
            yield compact(''.join(parts))


def inspect_hwpx(path):
    with zipfile.ZipFile(path) as z:
        if len(z.namelist()) != len(set(z.namelist())) or z.testzip():
            raise ValueError('압축 파일이 손상되었거나 항목이 중복됩니다.')
        sections = read_sections(z)
    if not sections or sorted(sections) != list(range(len(sections))):
        raise ValueError('본문 구역 번호가 빠졌습니다.')
    tables = sum(1 for root in sections.values() for _ in root.iter(P+'tbl'))
    paragraphs = [s for _, root in sorted(sections.items()) for s in body_texts(root) if s]
    if not paragraphs:
        raise ValueError('대조할 마지막 본문이 없습니다. 한글에서 직접 확인하세요.')
    last = paragraphs[-1]
    return tables, last, sum(s.count(last) for s in paragraphs)


def rendered_tables(h):
    # ZIP의 표 수와 독립적으로 한글이 읽어 들인 본문(HWPML)을 센다.
    data = h.GetTextFile('HWPML2X', '')
    if not data:
        raise ValueError('한글에서 표 수를 읽지 못했습니다.')
    if isinstance(data, str):
        data = re.sub(r'^\ufeff?\s*<\?xml[^>]*\?>', '', data).encode('utf-8')
    root = ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True))
    body = root.find('{*}BODY')
    if body is None:
        raise ValueError('한글에서 본문 표 수를 확인할 수 없습니다.')
    return sum(1 for _ in body.iter('{*}TABLE'))


def _rendered_position(xml_text, rendered, start, length):
    """표 셀처럼 같은 글이 반복되면 XML과 한글 출력 양쪽에서 고유한 주변 문맥을 찾는다."""
    if xml_text == rendered:
        return start
    end = start + length
    hits = set()
    for size in (0, 1, 2, 4, 8, 16, 32, 64, 128):
        left = max(0, start - size)
        right = min(len(xml_text), end + size)
        for a, b in {(left, end), (start, right), (left, right)}:
            needle = xml_text[a:b]
            if xml_text.find(needle) != a or xml_text.find(needle, a+1) >= 0:
                continue
            pos = rendered.find(needle)
            if pos >= 0 and rendered.find(needle, pos+1) < 0:
                hits.add(pos + start - a)
        if size == 0 and hits:
            break
    if len(hits) == 1:
        return hits.pop()


def expected_after_changes(baseline, pages, rows):
    """직전본의 실제 쪽별 본문에서 ‘반영’ 위치만 고친다. 메모·미승인 문구는 그대로 둔다."""
    if not any(pages):
        raise ValueError('직전본의 쪽별 본문을 읽지 못해 승인 변경을 대조할 수 없습니다.')
    approved = [(n, row) for n, row in enumerate(rows, 2) if row['status'] == '반영']
    if not approved:
        return pages, []
    with zipfile.ZipFile(baseline) as z:
        sections = read_sections(z)
    # 앞선 수정으로 뒤 안건의 위치가 달라지지 않도록 모두 원문 좌표로 찾는다.
    index = {(row['sec'], row['top']): [] for _, row in approved}
    chunks, offset = [], 0
    for part in passages(sections):
        if (part.sec, part.top) in index:
            index[part.sec, part.top].append((part, offset))
        chunks.append(compact(part.text))
        offset += len(chunks[-1])
    xml_text = ''.join(chunks)
    rendered = ''.join(pages)
    ends = list(accumulate(map(len, pages)))
    edits = defaultdict(list)
    for n, row in approved:
        hits = []
        for part, offset in index[row['sec'], row['top']]:
            if any(k in row and row[k] != getattr(part, k) for k in ('table_path', 'row', 'col')):
                continue
            i = part.text.find(row['old'])
            if i >= 0:
                hits.append(offset + len(compact(part.text[:i])))
                if part.text.find(row['old'], i+1) >= 0:
                    hits.clear()
                    break
        size = len(compact(row['old']))
        pos = _rendered_position(xml_text, rendered, hits[0], size) if len(hits) == 1 and size else None
        if pos is None:
            raise ValueError(f'변경목록 {n}행의 원문 위치를 하나로 정할 수 없습니다. 직전본의 문구와 셀을 확인하세요.')
        page = bisect_right(ends, pos)
        if pos + size > ends[page]:
            raise ValueError(f'변경목록 {n}행이 {page+1}쪽 경계를 넘습니다. 두 쪽을 직접 대조하세요.')
        start = pos - (ends[page-1] if page else 0)
        edits[page].append((start, start + size, compact(row['new'])))
    expected = list(pages)
    for page, replacements in edits.items():
        limit = len(expected[page])
        for start, stop, new in sorted(replacements, reverse=True):
            if stop > limit:
                raise ValueError(f'{page+1}쪽에 승인 변경 위치가 겹칩니다. 직전본을 확인하세요.')
            expected[page] = expected[page][:start] + new + expected[page][stop:]
            limit = start
    return expected, sorted(p+1 for p in edits)


def different_pages(before, after):
    return [i for i, (a, b) in enumerate(zip_longest(before, after), 1) if a != b]


def check_document(h, path, *, expected_pages=None, expected_tables=None, expected_text=None,
                   expected_last=None, capture=None, original_hwp=False, baseline_pages=None):
    """검사 결과와 오류를 함께 반환한다. capture는 기준본의 쪽별 대조에만 쓰는 메모리다."""
    errors = []
    row = dict(file=path.name, opened=False, ok=False, errors=errors,
               expected_pages=expected_pages, expected_tables=expected_tables)
    try:
        if not original_hwp:
            row['tables'], last, occurrences = inspect_hwpx(path)
            if expected_tables is not None and row['tables'] != expected_tables:
                errors.append('기준과 작업본의 표 수가 다릅니다.')
        data = base64.b64encode(path.read_bytes()).decode('ascii')
        if not h.SetTextFile(data, 'HWP', ''):
            raise ValueError('한글에서 열지 못했습니다.')
        row['opened'] = True
        h.Run('MoveDocEnd')
        count = row['pages'] = int(h.PageCount)
        if count <= 0 or (expected_pages is not None and count != expected_pages):
            errors.append('쪽 수가 0이거나 기준과 다릅니다.')
        try:
            pages = [compact(h.GetPageText(i, 7) or '') for i in range(count)]
        except Exception:
            # 쪽별 API가 없는 버전에서만 전체 TEXT로 대체한다.
            pages = []
        content = ''.join(pages)
        row['text_source'] = 'GetPageText' if content else 'TEXT'
        if not content:
            content = compact(h.GetTextFile('TEXT', '') or '')
        if not content:
            errors.append('한글 본문을 읽지 못했습니다.')
        if not original_hwp:
            row['last_found'] = content.count(last) >= occurrences
            if not row['last_found']:
                errors.append('한글 출력에서 마지막 본문을 찾지 못했습니다.')
            if expected_last:
                marker, minimum = expected_last
                row['baseline_last_found'] = content.count(marker) >= minimum
                if not row['baseline_last_found']:
                    errors.append('기준본의 마지막 본문이 사라졌습니다. 끝 문단 수정 여부를 확인하세요.')
        if baseline_pages and any(baseline_pages) and any(pages):
            row['changed_pages'] = different_pages(baseline_pages, pages)
            # 변경목록 없이도 본문이 완전히 같으면 순수한 쪽 경계 이동을 판정할 수 있다.
            if expected_text is None and ''.join(baseline_pages) == content:
                expected_text = baseline_pages
        if expected_text is not None:
            expected = [compact(s) for s in expected_text]
            if not any(pages) or not any(expected):
                errors.append('쪽별 본문을 읽지 못해 기준 범위를 대조할 수 없습니다.')
            else:
                row['page_diff'] = different_pages(expected, pages)
                row['body_equal'] = ''.join(expected) == content
                if row['page_diff']:
                    errors.append('쪽 밀림이 있습니다. 해당 쪽의 끝과 다음 쪽 첫 줄을 확인하세요.'
                                  if row['body_equal'] else '예상 본문과 다릅니다. 누락·추가·문구 차이를 확인하세요.')
        if capture is not None:
            capture['pages'] = pages
            if not original_hwp:
                capture['last'] = (last, occurrences)
        row['rendered_tables'] = rendered_tables(h)
        if original_hwp:
            row['tables'] = row['rendered_tables']
        elif row['tables'] != row['rendered_tables']:
            errors.append('작업본 표 수와 한글이 읽은 표 수가 다릅니다.')
    except ValueError as exc:
        errors.append(str(exc))
    except Exception as exc:
        errors.append(f'문서 검사 실패 ({type(exc).__name__})')
    finally:
        h.Clear(1)
    row['ok'] = not errors
    return row
