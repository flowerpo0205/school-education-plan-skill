"""한글에서 끝까지 읽은 쪽·본문·표를 HWPX와 대조한다. 본문은 기록 파일에 넣지 않는다."""
import base64
import re
import zipfile

from lxml import etree as ET

from dept_hwpx import P, read_sections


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


def check_document(h, path, *, expected_pages=None, expected_tables=None, expected_text=None,
                   expected_last=None, capture=None, original_hwp=False):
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
        if expected_text is not None:
            if not any(pages) or pages != [compact(s) for s in expected_text]:
                errors.append('기준 범위와 쪽별 본문이 다르거나 쪽별 출력을 읽지 못했습니다.')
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
