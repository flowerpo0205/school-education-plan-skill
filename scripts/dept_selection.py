"""선택표의 고정 행을 검증하고 AI 제안과 교사의 결정은 따로 읽는다."""
from collections import Counter
from dataclasses import dataclass
import hashlib
from io import BytesIO
import json

from openpyxl import load_workbook

from dept_detect import name_key
from dept_hwpx import sha


V4_COLUMNS = ('번호', '제목', '쪽', '구역/문단 위치', '후보 부서(자동 추정)', '부서(사람이 적는 칸)', '메모')
V5_COLUMNS = (*V4_COLUMNS[:4], 'AI 후보 부서', '교사 확정', '판단 근거', '확신', '메모')
COLUMNS = (*V5_COLUMNS, '소속 확신', '시작 확신')
VERSION = 'v5.1'
SHEET = '부서범위'
STOP = '끝'
KEEP = '유지'
CONFIDENCE = ('높음', '중간', '낮음')


def fingerprint(rows, metadata):
    # 엑셀에서 행을 정렬하거나 지우면 한 부서의 범위가 다음 부서로 늘어날 수 있다.
    if metadata.get('pdf_only'):
        # JSON을 거치면 정수 쪽 번호가 문자열이 된다. 2쪽과 10쪽의 정렬 순서를 유지한다.
        metadata = dict(metadata)
        for key in ('printed', 'duty_rows'):
            metadata[key] = {int(page): note for page, note in metadata.get(key, {}).items()}
    data = json.dumps([rows, metadata], ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(data.encode()).hexdigest()


def roster_names(roster):
    """이 문서의 명단만 사용한다. 공개 사전의 묶음은 배정용 별칭이 아니다."""
    names = {}
    for d in roster:
        name = d['name']
        for label in [name, *d.get('aliases', [])]:
            key = name_key(label)
            if not key or key in (STOP, KEEP) or names.setdefault(key, name) != name:
                raise ValueError('부서명과 별칭은 서로 겹치지 않게 적고 끝·유지는 제외하세요.')
    return names


def canonical(label, names):
    if label in ('', STOP, KEEP):
        return label
    key = name_key(label)
    if not key or key in (STOP, KEEP):
        raise ValueError('부서명 또는 끝·유지 표기를 확인하세요.')
    # 목록 밖의 이름은 이 선택표에서 처음 쓴 표기를 유지한다.
    return names.setdefault(key, label)


@dataclass(frozen=True)
class Choice:
    row: int
    position: str
    candidate: str
    confirmed: str
    level: str = ''
    start: str = ''

    @property
    def pending(self):
        return bool(self.candidate and not self.confirmed and self.level)


def decision(cells, n, version):
    if any(c.data_type in ('f', 'e') for c in cells):
        raise ValueError(f'{n}행에 수식·오류가 있습니다. 부서명을 글자로 적으세요.')
    if version == 'v4':
        return Choice(n, cells[3].value, cells[4].value or '', str(cells[5].value or '').strip())
    values = [c.value for c in (*cells[4:8], *cells[9:])]
    if any(v is not None and not isinstance(v, str) for v in values):
        raise ValueError(f'{n}행 E~H열과 확신은 글자로 적으세요.')
    candidate, confirmed, reason, level, *extra = [(v or '').strip() for v in values]
    if candidate or reason or level or any(extra):
        if candidate in ('', KEEP) or not reason or level not in CONFIDENCE:
            raise ValueError(f'{n}행 AI 후보 부서·판단 근거·확신(높음/중간/낮음)을 모두 적으세요.')
        if version == VERSION:
            if any(v not in CONFIDENCE for v in extra):
                raise ValueError(f'{n}행 J열 소속 확신과 K열 시작 확신을 함께 적으세요.')
            lower = max(extra, key=CONFIDENCE.index)
            if level != lower:
                raise ValueError(f'{n}행 H열 확신이 다릅니다. 소속·시작 중 낮은 등급은 ‘{lower}’입니다.')
    return Choice(n, cells[3].value, candidate, confirmed, level, extra[1] if extra else '')


def inspect_book(wb):
    internal = wb['기준']
    metadata = json.loads(''.join(r[0] for r in internal.iter_rows(min_row=2, values_only=True)))
    rows = iter(wb[SHEET].rows)
    version = internal['A1'].value
    columns = {'v4': V4_COLUMNS, 'v5': V5_COLUMNS, VERSION: COLUMNS}.get(version)
    if metadata.get('pdf_only') and version == VERSION:
        columns = (*COLUMNS[:3], 'PDF 쪽/줄(0부터)', *COLUMNS[4:])
    if tuple(c.value for c in next(rows, ())) != columns or metadata.get('format', version) != version:
        raise ValueError('부서범위_고르기.xlsx의 열 제목을 확인하세요.')
    fixed, choices = [], []
    for n, cells in enumerate(rows, 2):
        fixed.append([c.value for c in cells[:5 if version == 'v4' else 4]])
        choice = decision(cells, n, version)
        if choice.candidate or choice.confirmed:
            choices.append(choice)
    if fingerprint(fixed, metadata) != internal['B1'].value:
        raise ValueError('번호·제목·쪽·위치나 행 순서가 바뀌었습니다. 새 선택표에서 다시 확인하세요.')
    return version, metadata, choices


def consecutive(choices, roster):
    """빈 행·구역 경계·유지는 건너뛴다. 확정한 행에서는 F가 E보다 우선한다."""
    names = roster_names(roster)
    active, position, duplicates, changed = '', None, [], []
    for item in choices:
        value = item.confirmed or (item.candidate if item.pending else '')
        if (item.level and item.confirmed
                and canonical(item.candidate, names) != canonical(item.confirmed, names)):
            changed.append(item.row)
        if not value or value == KEEP:
            continue
        current = canonical(value, names)
        if position == item.position and (current != active or not item.pending):
            raise ValueError(f'{position}의 표시가 겹칩니다. 같은 문단에는 한 번만 표시하세요.')
        if current == active:
            duplicates.append(item.row)
        active = '' if current == STOP else current
        position = item.position
    if changed:
        print('주의 · 교사가 바꾼 경계 뒤에 새 시작이 필요한지 연속 활동을 다시 확인하세요. 엑셀 행',
              ', '.join(map(str, changed)))
    if duplicates:
        sample = ', '.join(map(str, duplicates[:12]))
        print(f'주의 · 연속 중복 시작 {len(duplicates)}건 · 엑셀 행 {sample}'
              + (' 등' if len(duplicates) > 12 else '') + ' · 미확정 제안은 --dedupe로 정리할 수 있습니다.')
    return set(duplicates)


def read_marks(path):
    wb = load_workbook(BytesIO(path.read_bytes()), read_only=True, data_only=False)
    try:
        _, metadata, choices = inspect_book(wb)
    finally:
        wb.close()
    if metadata.get('pdf_only'):
        raise ValueError('PDF 선택표는 검토 전용입니다. HWPX에서 선택표를 다시 만드세요.')
    consecutive(choices, metadata['roster'])
    confirmed = roster_names(metadata['roster'])
    marks = []
    for item in choices:
        if item.pending:
            raise ValueError(f'{item.row}행 {item.level} 후보가 미확정입니다. F열에 부서명, 끝 또는 유지를 적으세요.')
        if item.confirmed and item.confirmed != KEEP:
            marks.append((tuple(map(int, item.position.split('/'))), canonical(item.confirmed, confirmed)))
    if not any(name != STOP for _, name in marks):
        raise ValueError('F열의 시작 행에 부서명을 적으세요. 후보만으로는 나누지 않습니다.')
    if not metadata['roster']:
        metadata['expected_names'] = sorted({canonical(c.candidate, confirmed) for c in choices
                                             if c.candidate and c.candidate != STOP})
    return metadata, marks


def review(src, path, *, dedupe=None, approve_high=None):
    """확정 전 검사. 정리와 교사의 일괄 승인은 서로 다른 명령이며 사본만 만든다."""
    if dedupe and approve_high:
        raise ValueError('중복 정리와 일괄 승인은 따로 실행하세요.')
    output = dedupe or approve_high
    if path.suffix.lower() != '.xlsx' or (output and output.suffix.lower() != '.xlsx'):
        raise ValueError('선택표와 사본 이름은 .xlsx로 지정하세요.')
    wb = load_workbook(BytesIO(path.read_bytes()), read_only=not output, data_only=False)
    try:
        version, metadata, choices = inspect_book(wb)
        if metadata.get('pdf_only') and approve_high:
            raise ValueError('PDF 선택표는 검토 전용입니다. 일괄 승인에는 HWPX가 필요합니다.')
        if metadata.get('source_sha256') != sha(src):
            raise ValueError('선택표와 작업본이 다릅니다. 해당 판에서 선택표를 다시 만드세요.')
        if version == 'v4' or (approve_high and version != VERSION):
            raise ValueError('소속·시작 확신이 있는 새 선택표를 만드세요.')
        duplicates = consecutive(choices, metadata['roster'])
        names = roster_names(metadata['roster'])
        pending, changed = Counter(), 0
        for c in choices:
            if c.confirmed and c.confirmed != KEEP:
                canonical(c.confirmed, names)
            if not c.pending:
                continue
            name = canonical(c.candidate, names)
            if c.row in duplicates:
                if approve_high:
                    raise ValueError('일괄 승인 전 연속 중복을 확인하고 --dedupe로 정리하세요.')
                if dedupe:
                    for col in (5, 7, 8, 10, 11) if version == VERSION else (5, 7, 8):
                        wb[SHEET].cell(c.row, col).value = None
                    changed += 1
                    continue
            if dedupe:
                cell = wb[SHEET].cell(c.row, 5)
                cell.value, cell.data_type = name, 's'
            if approve_high and c.start == c.level == '높음':
                cell = wb[SHEET].cell(c.row, 6)
                cell.value, cell.data_type = name, 's'
                changed += 1
            else:
                pending[c.level] += 1
        if output:
            with output.open('xb') as stream:
                wb.save(stream)
            print(output.name, '·', '중복 제안 정리' if dedupe else '높음 승인', changed, '건')
        print('미확정 · ' + ' · '.join(f'{k} {pending[k]}건' for k in CONFIDENCE))
    finally:
        wb.close()
