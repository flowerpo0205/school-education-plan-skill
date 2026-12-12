# -*- coding: utf-8 -*-
"""지난해 hwp를 사본으로 hwpx·txt로 바꾼다(원본은 건드리지 않음).
사용: python convert.py 원본.hwp 출력폴더 [--timeout 120]
- gencache.EnsureDispatch는 캐시가 깨져 오류가 날 수 있어 dynamic.Dispatch를 쓴다.
- txt는 cp949로 저장된다. 읽을 때 cp949로 디코드.
"""
import argparse
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory
from zipfile import is_zipfile

from hwp_com import check_outputs, hwp_session, open_document, open_path, publish, run_timed

FALLBACK = ('원본을 보관하고 작업 폴더에서 HWP 사본과 새 출력 이름으로 변환하세요.\n'
            '  npx kordoc to-hwpx 문서.hwp -o 문서.hwpx\n'
            '변환본을 한글에서 열어 원본의 쪽 수·마지막 본문·표 수와 대조하세요.')
DEFAULT_TIMEOUT = 120


def save(h, path, fmt):
    print(fmt, '저장 시도', flush=True)
    if not h.SaveAs(str(path), fmt, '') or not path.is_file() or not path.stat().st_size:
        raise OSError(f'{fmt} 저장 실패 또는 빈 파일')


def save_conversion(h, txt, hwpx):
    save(h, txt, 'TEXT')
    save(h, hwpx, 'HWPX')


def probe_document(folder):
    """임시 한 쪽을 실제 HWP로 만든 뒤 변환과 같은 열기·저장 경로를 시험한다."""
    marker = 'HWPX-PROBE-01'
    src, txt, dst = (folder / f'probe.{ext}' for ext in ('hwp', 'txt', 'hwpx'))
    check_outputs([src, txt, dst])
    with hwp_session() as h:
        if not h.SetTextFile(marker, 'TEXT', ''):
            raise OSError('시험 문서 만들기 실패')
        save(h, src, 'HWP')
        h.Clear(1)
        open_path(h, src, 'HWP')
        save_conversion(h, txt, dst)
        h.Clear(1)
        if not is_zipfile(dst):
            raise OSError('저장한 시험 HWPX의 압축 형식 오류')
        open_path(h, dst, 'HWPX')
        h.Run('MoveDocEnd')
        if int(h.PageCount) != 1 or marker not in (h.GetPageText(0, 7) or ''):
            raise OSError('시험 HWPX의 쪽 수 또는 본문 불일치')


def probe(timeout):
    with TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        run_timed(probe_document, (Path(tmp),), timeout)


def _convert_copy(src, txt, hwpx):
    with open_document(src, 'HWP') as h:
        save_conversion(h, txt, hwpx)


def convert(src, out, timeout=DEFAULT_TIMEOUT):
    if not src.is_file() or src.suffix.lower() != '.hwp':
        raise ValueError('변환할 HWP 파일을 확인하세요.')
    out = out.absolute()
    paths = [out / (src.stem + suffix) for suffix in ('_사본.hwp', '.txt', '.hwpx')]
    check_outputs(paths)
    out.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=out, ignore_cleanup_errors=True) as tmp:
        folder = Path(tmp)
        staged = tuple(folder / dst.name for dst in paths)
        shutil.copyfile(src, staged[0])
        run_timed(_convert_copy, staged, timeout)
        publish(folder, paths)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('src', type=Path)
    parser.add_argument('out', type=Path)
    parser.add_argument('--timeout', type=int, default=DEFAULT_TIMEOUT,
                        help='한글 열기부터 종료까지 제한 시간(초, 기본 %(default)s)')
    args = parser.parse_args(argv)
    if args.timeout <= 0:
        parser.error('제한 시간은 양의 정수(초)로 지정하세요.')
    try:
        convert(args.src, args.out, args.timeout)
    except (FileExistsError, ValueError) as exc:
        parser.exit(1, f'{exc}\n')
    except OSError as exc:
        parser.exit(1, f'{exc}\n{FALLBACK}\n')


if __name__ == '__main__':
    main()
