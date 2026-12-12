"""학교 프로젝트의 대기목록.json을 관리하고 승인된 표 한 개 또는 본문 한 문단만 재개한다."""
import argparse
import json
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory
import zipfile

from check_inputs import KINDS


LEDGER = '대기목록.json'
WAIT, SENT, CHECK, DONE = '자료 대기', '수합 대기', '검사 대기', '완료'


def _load(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def _save(path, data):
    # 중단돼도 이전 대기 목록은 온전히 남긴다.
    with TemporaryDirectory(dir=path.parent) as tmp:
        staged = Path(tmp)/path.name
        staged.write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
        staged.replace(path)


def _items(project):
    path = project/LEDGER
    if not path.exists():
        return []
    rows = _load(path)
    if not isinstance(rows, list):
        raise ValueError('대기목록.json에는 항목 배열이 필요합니다.')
    seen = set()
    for row in rows:
        if (not isinstance(row, dict) or not isinstance(row.get('id'), str)
                or not re.fullmatch(r'[가-힣a-zA-Z0-9_-]{1,48}', row['id'])
                or row['id'] in seen or not isinstance(row.get('kind'), str) or row['kind'] not in KINDS
                or row.get('status') not in (WAIT, SENT, CHECK, DONE)):
            raise ValueError('대기 항목의 번호·자료·상태 또는 중복을 확인하세요.')
        seen.add(row['id'])
    return rows


def open_items(project):
    return [r for r in _items(project) if r['status'] != DONE]


def location(row):
    if not row.get('target'):
        return '위치 미확인 · 문서 지도에서 보완'
    t = row['target']
    if (not isinstance(t, dict) or not {'paragraph', 'section'} <= t.keys()
            or not {'page', 'chapter', 'name'} <= row.keys()):
        raise ValueError('대기 항목의 위치를 확인하세요.')
    part = '표 ' + t['table_path'] if 'table_path' in t else '본문'
    return (f"{row['chapter']} · {row['name']} · {row['page']}쪽 · "
            f"구역 {t['section']} 문단 {t['paragraph']} {part}")


def pending_summary(project):
    rows = open_items(project)
    lines = [f'대기 {len(rows)}건']
    for r in rows:
        owner = ' · ' + r['department'] if r.get('department') else ''
        lines.append(f"- {r['id']} {KINDS[r['kind']]} · {location(r)} · {r['status']}{owner}")
    return '\n'.join(lines)


def _locate(row, args):
    if row['status'] != WAIT:
        raise ValueError('안내·반영 전인 항목만 위치를 설정할 수 있습니다.')
    if not any(v is not None for v in (args.chapter, args.name, args.page, args.section,
                                       args.paragraph, args.table_path)) and args.action == 'add':
        return
    if (not (args.chapter or '').strip() or not (args.name or '').strip()
            or args.page is None or args.page < 1
            or any(n is None or n < 0 for n in (args.section, args.paragraph))):
        raise ValueError('장·절, 표나 문단 이름, 실제 쪽(1부터), 구역과 문단(0부터)을 모두 적으세요.')
    target = dict(section=args.section, paragraph=args.paragraph)
    if args.table_path is not None:
        if not re.fullmatch(r'[0-9]+(/[0-9]+)*', args.table_path):
            raise ValueError('표 경로는 0 또는 0/1처럼 지정하세요.')
        target['table_path'] = args.table_path
    row.update(chapter=args.chapter, name=args.name, page=args.page, target=target)


def _local(project, name):
    path = (project/name).resolve()
    if not path.is_relative_to(project) or path == project:
        raise ValueError('학교 프로젝트 안의 경로를 지정하세요.')
    return path


def _version(project, src, phase):
    prefix, label = ('02', '작업본') if phase == 'work' else ('06', '최종')
    folders = [p for p in project.iterdir() if p.is_dir() and re.match(prefix+r'(?!\d)', p.name)]
    if len(folders) > 1:
        raise ValueError(f'{prefix} 폴더가 여러 개입니다. 저장 위치를 확인하세요.')
    folder = _local(project, folders[0] if folders else f'{prefix} {label}')
    folder.mkdir(exist_ok=True)
    numbers = [int(m[1]) for f in [src, *folder.glob('*.hwpx')]
               for m in re.finditer(r'(?i)v(\d+)', f.stem)]
    return folder/f'v{max(numbers, default=0)+1:02d}_{label}_추가반영.hwpx'


def _announce(project, batch, src, row, edits, department):
    from dept_hwpx import read_sections, sha, validate
    from dept_ranges import spans
    from pending_hwpx import check_section

    manifest = _load(batch/'배포기록.json')
    digest = sha(src)
    if manifest['source_sha256'] != digest:
        raise ValueError('배포기록과 같은 배포 당시 작업본을 지정하세요.')
    if 'edited_sha256' in manifest:
        src = batch/'자동반영본.hwpx'
        if sha(src) != manifest['edited_sha256']:
            raise ValueError('배포 당시 자동반영본이 바뀌었습니다.')
    with zipfile.ZipFile(src) as z:
        sections = read_sections(z)
    validate(manifest, sections)
    t = row['target']
    if t['section'] not in sections or check_section(sections[t['section']], t, edits) != 'before':
        raise ValueError('배포본 구역과 수정 전 값을 확인하세요.')
    owners = [d['name'] for d in manifest['departments'] for r in spans(d)
              if r['sec'] == t['section'] and r['start'] <= t['paragraph'] < r['end']]
    if owners:
        if department and department != owners[0]:
            raise ValueError('지정한 부서가 배포 범위와 다릅니다.')
        department = owners[0]
    elif not department or not re.fullmatch(r'[가-힣a-zA-Z0-9· _-]{1,48}', department.strip()):
        raise ValueError('배포 범위 밖 공통 부분입니다. 담당을 확인하고 --department를 지정하세요.')

    # 배포 범위 밖의 공통 표는 어느 부서의 회신으로도 교체되지 않는다.
    path = batch/'추가반영.json'
    if owners:
        record = _load(path) if path.exists() else dict(source_sha256=digest, items=[])
        if record['source_sha256'] != digest:
            raise ValueError('추가반영.json의 배포 기준본이 다릅니다.')
        item = dict(id=row['id'], department=department, target=t, edits=edits)
        for other in record['items']:
            if other['id'] == row['id']:
                raise ValueError('같은 번호의 수정 안내가 있습니다.')
            if other['target'] == t and _addresses(other['edits']) & _addresses(edits):
                raise ValueError('다른 수정 안내와 위치가 겹칩니다.')
        record['items'].append(item)

    notice = _local(project, batch/'추가안내'/f"수정안내_{row['id']}.txt")
    notice.parent.mkdir(exist_ok=True)
    lines = ['[시험용 · 발송 금지]' if manifest['trial'] else '추가 자료 반영 요청',
             f"{department} · {row['id']} · {KINDS[row['kind']]}", '전체 기준본 ' + location(row),
             '아래 내용만 수정하고 표 구조와 문단 수는 유지해 주세요.' if owners else
             '배포 범위 밖 공통 부분입니다. 회신 파일은 그대로 두고 수합 후 반영할 내용을 확인해 주세요.']
    for e in edits:
        addr = f"행 {e['row']} 열 {e['col']} 칸 문단 {e.get('cell_paragraph', 0)}" if 'row' in e else '본문'
        lines.append(f"{addr} (0부터)  {e['before'] or '[빈칸]'} → {e['after']}")
    with notice.open('x', encoding='utf-8-sig') as f:
        f.write('\n'.join(lines) + '\n')
    if owners:
        _save(path, record)
    row.update(status=SENT, department=department, edits=edits, notice=str(notice.relative_to(project)))
    return row['notice'] + ' · 수합 후 final로 대조하세요.'


def _addresses(edits):
    return {(e.get('row'), e.get('col'), e.get('cell_paragraph', 0)) for e in edits}


def _keep_previous(src, rows):
    """구버전으로 다음 건을 작업해 앞서 채운 표가 사라지지 않게 한다."""
    from pending_hwpx import check_hwpx
    for item in rows:
        if 'result' not in item or 'reason' in item:
            continue
        try:
            state = check_hwpx(src, item['target'], item['edits'])
        except ValueError:
            state = None
        if state != 'after':
            raise ValueError(f"{item['id']}의 반영값이 없습니다. 최신본과 이전 위치를 대조하세요.")


def _apply(project, rows, row, args):
    from dept_hwpx import sha
    from pending_hwpx import check_hwpx, patch_hwpx

    if not row.get('target'):
        raise ValueError('locate로 채울 위치를 먼저 기록하세요.')
    src = _local(project, args.src)
    if not src.is_file() or src.suffix.lower() != '.hwpx':
        raise ValueError('검사한 HWPX 사본을 지정하세요.')
    if row['status'] == SENT:
        if args.phase != 'final' or args.edits:
            raise ValueError('수합 대기 건은 --phase final에서 안내한 값으로 대조합니다. --edits는 빼세요.')
        edits = row['edits']
    elif row['status'] == WAIT and args.edits:
        edits = _load(_local(project, args.edits))
    else:
        raise ValueError('자료 대기 상태와 승인한 --edits JSON을 확인하세요.')
    _keep_previous(src, rows)
    if args.phase == 'split':
        if not args.batch:
            raise ValueError('분할한 회차 폴더를 --batch로 지정하세요.')
        return _announce(project, _local(project, args.batch), src, row, edits, args.department)
    if args.batch or args.department:
        raise ValueError('--batch와 --department는 분할 후 안내할 때만 사용합니다.')
    parts = src.relative_to(project).parts
    if args.phase == 'final' and (not (re.match(r'06(?!\d)', parts[0])
                                  or re.match(r'05(?!\d)', parts[0]) and '수합본' in src.stem)
                                  or {'배포', '회신'}.intersection(parts)):
        raise ValueError('05의 수합본 또는 06의 최신 최종본을 지정하세요.')
    if args.phase == 'work' and not re.match(r'02(?!\d)', parts[0]):
        raise ValueError('분할 전에는 02의 최신 작업본을 지정하세요.')
    state = check_hwpx(src, row['target'], edits)
    if state == 'before':
        result = _version(project, src, args.phase)
        patch_hwpx(src, result, row['target'], edits)
    else:
        result = src  # 회신에 이미 반영된 경우 같은 값을 두 번 쓰지 않는다.
    row.update(status=CHECK, result=str(result.relative_to(project)), sha256=sha(result), edits=edits)
    return row['result'] + (' · 이미 반영됨' if state == 'after' else '') + ' · 검사 후 confirm으로 닫으세요.'


def _change(project, args):
    rows = _items(project)
    row = next((r for r in rows if r['id'] == args.id), None)
    message = ''
    if args.action == 'add':
        if row or not re.fullmatch(r'[가-힣a-zA-Z0-9_-]{1,48}', args.id):
            raise ValueError('중복되지 않는 번호를 한글·영문·숫자·밑줄·붙임표로 정하세요.')
        row = dict(id=args.id, kind=args.kind, status=WAIT)
        _locate(row, args)
        rows.append(row)
    elif not row or row['status'] == DONE:
        raise ValueError('진행 중인 대기 항목 번호를 확인하세요.')
    elif args.action == 'locate':
        _locate(row, args)
    elif args.action == 'apply':
        message = _apply(project, rows, row, args)
    elif args.action == 'confirm':
        from dept_hwpx import sha
        if row['status'] != CHECK or sha(_local(project, row['result'])) != row['sha256']:
            raise ValueError('검사 대기 중인 결과와 반영 직후의 파일이 일치해야 합니다.')
        row['status'] = DONE
    elif args.action == 'retry':
        if row['status'] != CHECK:
            raise ValueError('검사 대기 중인 항목만 재시도할 수 있습니다.')
        row['status'] = SENT if 'notice' in row else WAIT
        for k in ('result', 'sha256'):
            del row[k]
        if row['status'] == WAIT:
            del row['edits']
    elif args.action == 'resolve':
        if not args.reason.strip():
            raise ValueError('직접 처리한 결과 또는 유지 사유를 적으세요.')
        row.update(status=DONE, reason=args.reason)
    _save(project/LEDGER, rows)
    if message:
        print(message)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('project', type=Path, metavar='프로젝트')
    sub = parser.add_subparsers(dest='action', required=True)
    sub.add_parser('list', help='대기 자료와 채울 위치 확인')
    for command, help_text in [('add', '나중에 넣을 자료 등록'), ('locate', '위치 지정·수정')]:
        p = sub.add_parser(command, help=help_text)
        p.add_argument('id')
        if command == 'add':
            p.add_argument('kind', choices=KINDS)
        p.add_argument('--chapter', help='장·절')
        p.add_argument('--name', help='표 또는 문단 이름')
        p.add_argument('--page', type=int, help='표지부터 센 쪽(1부터)')
        p.add_argument('--section', type=int, help='구역(0부터)')
        p.add_argument('--paragraph', type=int, help='최상위 문단(0부터)')
        p.add_argument('--table-path', help='표 경로(예 0/1), 본문은 생략')
    p = sub.add_parser('apply', help='승인된 값으로 한 곳만 반영하거나 수정 안내 작성')
    p.add_argument('id')
    p.add_argument('--phase', choices=('work', 'split', 'final'), required=True)
    p.add_argument('--src', type=Path, required=True, help='작업본, 배포 기준본 또는 수합·최종본')
    p.add_argument('--edits', type=Path, help='프로젝트 내 승인한 수정 JSON')
    p.add_argument('--batch', type=Path, help='배포 회차 폴더')
    p.add_argument('--department', help='배포 범위 밖이면 공통 부분 담당 부서')
    sub.add_parser('confirm', help='결과 검사 후 완료').add_argument('id')
    sub.add_parser('retry', help='검사 실패본은 보존하고 재시도 준비').add_argument('id')
    p = sub.add_parser('resolve', help='직접 처리하거나 유지하기로 확인한 결정 기록')
    p.add_argument('id')
    p.add_argument('--reason', required=True)
    args = parser.parse_args(argv)
    project = args.project.resolve()
    if not project.is_dir():
        parser.error('학교 프로젝트 폴더를 지정하세요.')
    try:
        if args.action != 'list':
            _change(project, args)
        print(pending_summary(project))
    except (ValueError, OSError, KeyError, TypeError, SyntaxError, zipfile.BadZipFile) as exc:
        print(f'보류 · {exc}', file=sys.stderr)
        return 1
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
