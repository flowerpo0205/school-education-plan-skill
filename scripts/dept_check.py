"""한글에서 실제 읽은 쪽·표·마지막 본문을 검사한다. 저장하지 않는다.
예: python dept_check.py 수정본.hwpx --baseline 직전.hwpx --out 확인.json
"""
import argparse
from pathlib import Path
from tempfile import TemporaryDirectory

from dept_hwpx import dump, load
from hwp_com import hwp_session, run_timed
from hwpx_verify import check_document, inspect_hwpx


def tables(path):
    return inspect_hwpx(path)[0]


def check_batch(h, paths, baseline=None, parts=None, expected_pages=None, expected_tables=None):
    rows, capture = [], {}
    compare_all = False
    if baseline is not None:
        compare_all = baseline.suffix.lower() == '.hwp'
        base = check_document(h, baseline, capture=capture, original_hwp=compare_all)
        base['role'] = '기준본'
        rows.append(base)
        print(base, flush=True)
        if not base['ok']:
            return rows
        expected_pages, expected_tables = base['pages'], base['tables']
    pages = capture.get('pages', [])
    for path in paths:
        print(path.name, '한글에 불러오는 중', flush=True)
        expected_text = pages if compare_all else None
        if parts is not None:
            first, last, expected_tables = parts[path.name]
            expected_pages = last - first + 1
            expected_text = pages[first-1:last]
        row = check_document(h, path, expected_pages=expected_pages, expected_tables=expected_tables,
                             expected_text=expected_text,
                             expected_last=capture.get('last') if parts is None else None)
        if parts is not None and len(expected_text) != expected_pages:
            row['errors'].append('원문 쪽 범위가 기준본을 벗어납니다.')
            row['ok'] = False
        rows.append(row)
        print(row, flush=True)
    return rows


def worker(paths, baseline, parts, expected_pages, expected_tables, result):
    with hwp_session() as h:
        h.SetMessageBoxMode(0x20000)
        rows = check_batch(h, paths, baseline, parts, expected_pages, expected_tables)
    dump(result, rows)


def part_map(path, paths):
    """파일명별 [원문 첫 쪽, 끝 쪽, 표 수]. 실제 쪽은 1부터, 끝 쪽 포함."""
    mapping = load(path)
    names = [f.name for f in paths]
    if not isinstance(mapping, dict) or len(names) != len(mapping) or set(names) != set(mapping):
        raise ValueError('쪽 범위 JSON과 검사할 HWPX 파일명이 일치해야 합니다.')
    for name, values in mapping.items():
        if (not isinstance(values, list) or len(values) != 3
                or not all(type(v) is int for v in values)
                or not 1 <= values[0] <= values[1] or values[2] < 0):
            raise ValueError(f'{name}의 [첫 쪽, 끝 쪽, 표 수]를 확인하세요.')
    return mapping


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('files', nargs='+', type=Path)
    source = ap.add_mutually_exclusive_group(required=True)
    source.add_argument('--baseline', type=Path, help='직전 HWPX 또는 변환 전 HWP 사본')
    source.add_argument('--initial', action='store_true', help='처음 받은 HWPX의 기준값만 기록')
    source.add_argument('--expected-pages', type=int, help='직접 확인한 쪽 수. --expected-tables도 지정')
    ap.add_argument('--expected-tables', type=int, help='직접 확인한 표 수')
    ap.add_argument('--parts', type=Path, help='분할본 파일명별 [첫 쪽, 끝 쪽, 표 수] JSON')
    ap.add_argument('--out', type=Path)
    ap.add_argument('--timeout', type=int, default=300, help='전체 검사 제한 시간(초, 기본 300)')
    args = ap.parse_args(argv)
    if args.out and (args.out.exists() or args.out.is_symlink()):
        ap.error('새 결과 경로를 지정하세요.')
    if args.timeout <= 0:
        ap.error('제한 시간은 양의 정수(초)로 지정하세요.')
    if ((args.expected_pages is None) != (args.expected_tables is None)
            or args.expected_pages is not None and (args.expected_pages < 1 or args.expected_tables < 0)):
        ap.error('--expected-pages와 --expected-tables에 쪽 수(1 이상)와 표 수(0 이상)를 함께 적으세요.')
    if args.baseline and (not args.baseline.is_file() or args.baseline.suffix.lower() not in ('.hwpx', '.hwp')):
        ap.error('작업 전 HWPX 또는 변환 전 HWP 사본을 지정하세요.')
    if args.parts and not args.baseline:
        ap.error('--parts에는 전체 문서 --baseline도 필요합니다.')
    paths = []
    for p in args.files:
        if p.is_dir():
            # 부서별 배포 폴더의 공통 참고표는 부서 본문이 아니다.
            paths.extend(f for f in sorted(p.rglob('*.hwpx')) if '참고표' not in f.relative_to(p).parts)
        else:
            paths.append(p)
    if not paths or not all(f.is_file() and f.suffix.lower() == '.hwpx' for f in paths):
        ap.error('확인할 HWPX 파일이 없습니다.')
    if args.baseline and any(f.samefile(args.baseline) for f in paths):
        ap.error('기준본과 다른 검사 대상을 지정하세요.')
    if args.initial:
        print('처음 받은 사본을 검사합니다. 직전 버전과의 비교는 하지 않습니다.', flush=True)
    try:
        parts = part_map(args.parts, paths) if args.parts else None
        with TemporaryDirectory() as tmp:
            result = Path(tmp)/'result.json'
            run_timed(worker, (paths, args.baseline, parts, args.expected_pages,
                               args.expected_tables, result), args.timeout)
            rows = load(result)
        if args.out:
            dump(args.out, rows)
    except (OSError, ValueError) as exc:
        ap.exit(1, f'{exc}\n검사 미완료. 한글 확인창과 파일·쪽 범위를 확인한 뒤 다시 실행하세요.\n')
    if not all(row['ok'] for row in rows):
        ap.exit(1, '검사 실패. 덮어쓰기·분할·배포를 멈추고 직전 정상본에서 차이를 확인하세요.\n')


if __name__ == '__main__':
    main()
