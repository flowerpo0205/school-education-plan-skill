"""승인한 문장은 먼저 고치고, 판단을 요청한 문장은 원문에 메모만 단다.
사용: python apply_changes.py 작업본.hwpx 반영목록.xlsx v08_교육청반영.hwpx 변경목록.xlsx [--color "#FF0000"]
"""
import argparse
from collections import Counter, defaultdict
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import re
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from dept_hwpx import HEAD, ColorStyles, read_sections, save_book, sha, xml
from dept_requests import APPROVED, MEMO, blocked_reason, needs_memo, read_proposals
from hwpx_edits import Memos, edit, passages

COLUMNS = {
    'id': '번호', 'status': '처리', 'location': '위치', 'sec': '구역', 'top': '최상위 문단',
    'old': '변경 전', 'new': '변경 후(메모는 제안)', 'basis': '근거', 'priority': '중요도',
    'owner': '담당 부서', 'marked': '색 표시 여부', 'color': '표시색', 'reason': '메모·사유',
    'table_path': '표 경로', 'row': '행', 'col': '열',
}


def classify(proposal, row):
    """중요도만 보고 승인하지 않는다. 메모 지시가 있으면 본문 교체보다 앞선다."""
    if reason := blocked_reason(proposal):
        row.update(status='보류', reason=reason)
        for k in ('location', 'old', 'new', 'basis', 'owner', 'priority'):
            row[k] = ''
        return
    decision = proposal['decision'].replace(' ', '')
    action = proposal.get('action', '').replace(' ', '')
    if decision not in APPROVED | {'메모', '판단필요'}:
        row.update(status='승인 대기', reason='확인 칸 미승인')
        return
    if not row['old'] or not row['location'] or not row['basis']:
        row.update(status='보류', reason='현재 문장·위치·근거 필요')
        return
    if action not in MEMO | {'', '반영', '교체', '본문'}:
        row.update(status='보류', reason='처리 방식 확인 필요')
        return
    note = proposal.get('memo', '')
    if decision in MEMO or needs_memo(proposal):
        row.update(status='메모', reason=note or row['new'] or '채택 여부를 확인해 주세요.')
    elif not row['new'] or row['new'] == row['old'] or re.search(r'[\r\n\t]', row['new']):
        row.update(status='보류', reason='제안 문장 누락·동일 또는 문단 구분 확인 필요')
    else:
        row.update(status='반영', reason='')


def locate(proposal, row, parts):
    sec, top = (proposal.get(k, '') for k in ('sec', 'top'))
    if (sec or top) and not (sec.isdecimal() and top.isdecimal()):
        row.update(status='보류', reason='구역과 최상위 문단을 함께 숫자로 지정하세요.')
        return
    path, r, c = (proposal.get(k, '') for k in ('table_path', 'row', 'col'))
    if (path or r or c) and not (sec and r.isdecimal() and c.isdecimal()
                                  and (not path or re.fullmatch(r'[0-9]+(?:/[0-9]+)*', path))):
        row.update(status='보류', reason='셀은 구역·최상위 문단·행·열을 함께 쓰세요. 표 경로 예시 0 또는 0/1')
        return
    hit = None
    for part in parts:
        if sec and (part.sec, part.top) != (int(sec), int(top)):
            continue
        if r and (part.row, part.col) != (int(r), int(c)):
            continue
        if path and part.table_path != path:
            continue
        i = part.text.find(row['old'])
        if i < 0:
            continue
        if hit or part.text.find(row['old'], i+1) >= 0:
            row.update(status='중복', reason='현재 문장을 늘리거나 구역·최상위 문단과 표 경로·행·열을 지정하세요.')
            return
        hit = (part, i)
    if not hit:
        row.update(status='못 찾음', reason='위치·띄어쓰기·표 경로·셀 주소·제어 문자를 확인하세요.')
        return
    part, start = hit
    row.update(sec=part.sec, top=part.top, table_path=part.table_path, row=part.row, col=part.col)
    return part, start


def process(proposals, sections, styles):
    """모든 행을 수정 전 원문에서 먼저 찾는다. 앞 행의 변경 결과를 다시 바꾸지 않는다."""
    parts = list(passages(sections))
    pending, rows = defaultdict(list), []
    for proposal in proposals:
        row = {k: proposal.get(k, '') for k in COLUMNS}
        row.update(sec=None, top=None, table_path='', row=None, col=None)
        rows.append(row)
        classify(proposal, row)
        if row['status'] in ('반영', '메모'):
            match = locate(proposal, row, parts)
            if match:
                part, start = match
                pending[part].append((start, start+len(row['old']), row))

    memos = Memos(sections)
    for part, matches in pending.items():
        matches.sort(key=lambda m: m[0])
        # 두 행의 대상이 겹치면 어느 쪽도 임의로 고르지 않는다.
        widest = None
        for match in matches:
            if widest and match[0] < widest[1]:
                for row in (widest[2], match[2]):
                    row.update(status='보류', reason='다른 안건과 같은 글자 범위')
            if not widest or widest[1] < match[1]:
                widest = match
        safe = [m for m in matches if m[2]['status'] in ('반영', '메모')]
        if safe:
            edit(part, safe, styles, memos)
    for row in rows:
        row['marked'] = '예' if row['color'] else '아니요'
    return rows


def digest(rows):
    data = json.dumps(rows, sort_keys=True, ensure_ascii=False)
    return sha256(data.encode('utf-8')).hexdigest()


def write_changes(path, rows, dst, baseline=None):
    book = Workbook()
    sheet = book.active
    sheet.title = '변경목록'
    sheet.append(list(COLUMNS.values()))
    for r in rows:
        sheet.append([r[k] for k in COLUMNS])
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = 's'
            cell.alignment = Alignment(wrap_text=True, vertical='top')
    for i, width in enumerate((8, 12, 22, 8, 12, 36, 36, 28, 10, 15, 12, 12, 36, 14, 8, 8), 1):
        sheet.column_dimensions[get_column_letter(i)].width = width
        sheet.cell(1, i).font = Font(bold=True)
    sheet.freeze_panes = 'C2'
    sheet.auto_filter.ref = sheet.dimensions
    meta = book.create_sheet('기준')
    meta.append(['작업본 SHA-256', sha(dst)])
    meta.append(['변경 행 SHA-256', digest(rows)])
    if baseline is not None:
        meta.append(['직전본 SHA-256', sha(baseline)])
    meta.column_dimensions['A'].width = 22
    meta.column_dimensions['B'].width = 70
    with path.open('xb') as f:
        book.save(f)


def read_changes(xlsx, src, baseline=None):
    """작업본·변경 행을 검증하고, 쪽별 대조 시 기록이 있으면 직전본도 확인한다."""
    # 일부 openpyxl 버전은 읽기 전용 시트의 단일 셀을 읽고도 Windows 파일 잠금을 남긴다.
    book = load_workbook(BytesIO(xlsx.read_bytes()), read_only=True)
    try:
        if not {'변경목록', '기준'} <= set(book.sheetnames):
            raise ValueError('apply_changes.py로 만든 변경목록.xlsx를 넣으세요.')
        if book['기준']['B1'].value != sha(src):
            raise ValueError('변경목록과 교육청 반영 작업본이 다릅니다.')
        if baseline is not None and book['기준']['B3'].value not in (None, sha(baseline)):
            raise ValueError('변경목록에 기록한 직전본과 기준본이 다릅니다.')
        data = book['변경목록'].iter_rows(values_only=True)
        # 좌표 열을 추가하기 전 발급한 목록도 원래 열과 해시를 모두 검사한다.
        header = next(data, None)
        columns = tuple(COLUMNS)
        if header == tuple(COLUMNS.values())[:-3]:
            columns = columns[:-3]
        elif header != tuple(COLUMNS.values()):
            raise ValueError('변경목록의 열이 바뀌었습니다.')
        rows = [{k: ('' if v is None and k not in ('sec', 'top', 'row', 'col') else v)
                 for k, v in zip(columns, values, strict=True)} for values in data]
        if digest(rows) != book['기준']['B2'].value:
            raise ValueError('변경목록이 바뀌었습니다. 반영목록에서 다시 작업하세요.')
        return rows
    finally:
        book.close()


def apply_changes(src, xlsx, dst, report, color='#FF0000'):
    if src.suffix.lower() != '.hwpx' or dst.suffix.lower() != '.hwpx' or report.suffix.lower() != '.xlsx':
        raise ValueError('입력·출력은 HWPX, 변경목록은 XLSX로 지정하세요.')
    for path in (dst, report):
        if path.exists():
            raise FileExistsError('이전 파일을 보존하려면 새 이름을 쓰세요.', path)
        if not path.parent.is_dir():
            raise FileNotFoundError(path.parent)
    proposals = read_proposals(xlsx)
    with zipfile.ZipFile(src) as z:
        head = xml(z, HEAD)
        sections = read_sections(z)
    styles = ColorStyles(head, color)
    rows = process(proposals, sections, styles)
    save_book(src, dst, sections, head)
    write_changes(report, rows, dst, src)
    print(dict(Counter(row['status'] for row in rows)))
    approved = sum(p['decision'].replace(' ', '') in APPROVED | {'메모', '판단필요'} for p in proposals)
    done = sum(row['status'] in ('반영', '메모') for row in rows)
    if approved != done:
        print(f'경고: 승인·메모 지시 {approved}건 중 {done}건 처리. 변경목록에서 누락 사유를 확인하세요.')
    for row in rows:
        if row['status'] not in ('반영', '메모', '승인 대기'):
            print(row['id'], row['status'], row['reason'])
    return rows


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ('src', 'xlsx', 'dst', 'report'):
        parser.add_argument(arg, type=Path)
    parser.add_argument('--color', default='#FF0000', help='변경 글자색 (#RRGGBB)')
    results = apply_changes(**vars(parser.parse_args()))
    if any(r['status'] not in ('반영', '메모', '승인 대기') for r in results):
        raise SystemExit(1)
