# -*- coding: utf-8 -*-
"""지난해 hwp를 사본으로 hwpx·txt로 바꾼다(원본은 건드리지 않음).
사용: python convert.py 원본.hwp 출력폴더 [--timeout 120]
- gencache.EnsureDispatch는 캐시가 깨져 오류가 날 수 있어 dynamic.Dispatch를 쓴다.
- 한글은 TXT를 CP949로 저장한다. 한글 시간 초과 시 설치된 kordoc으로 한 번
  대체하고 HWPX에서 추출한 본문 TXT는 UTF-8로 저장한다.
"""
import argparse
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
from zipfile import BadZipFile, is_zipfile

from hwp_com import check_outputs, hwp_session, open_document, open_path, publish, run_timed

FALLBACK = ('원본을 보관하고 작업 폴더에서 HWP 사본과 새 출력 이름으로 변환하세요.\n'
            '  npx kordoc to-hwpx 문서.hwp -o 문서.hwpx\n'
            '변환본을 한글에서 열어 원본의 쪽 수·마지막 본문·표 수와 대조하세요.')
DEFAULT_TIMEOUT = 120


def save(h, path, fmt):
    print(fmt, '저장 시도', flush=True)
    if not h.SaveAs(str(path), fmt, '') or not path.is_file() or not path.stat().st_size:
        raise OSError(f'{fmt} 저장 실패 또는 빈 파일')
    print(fmt, '저장 완료', flush=True)


def save_conversion(h, txt, hwpx):
    save(h, txt, 'TEXT')
    save(h, hwpx, 'HWPX')


def page_texts(h):
    h.Run('MoveDocEnd')
    pages = [''.join((h.GetPageText(i, 7) or '').split()) for i in range(int(h.PageCount))]
    if not any(pages):
        raise OSError('시험 문서의 쪽별 본문을 읽을 수 없습니다.')
    return pages


def probe_document(folder, source=None):
    """한글 세션이 만든 파일과 구별하기 위해 열기 전 새 경로에 복사한다."""
    marker = 'HWPX-PROBE-01'
    created, txt, dst = (folder / f'probe.{ext}' for ext in ('hwp', 'txt', 'hwpx'))
    src = folder / ('input' + (source.suffix.lower() if source else '.hwp'))
    check_outputs([created, src, txt, dst])
    with hwp_session() as h:
        if source is None:
            if not h.SetTextFile(marker, 'TEXT', ''):
                raise OSError('시험 문서 만들기 실패')
            save(h, created, 'HWP')
            h.Clear(1)
        shutil.copyfile(source or created, src)
        open_path(h, src, src.suffix[1:].upper())
        before = page_texts(h) if source else None
        save_conversion(h, txt, dst)
        h.Clear(1)
        if not is_zipfile(dst):
            raise OSError('저장한 시험 HWPX의 압축 형식 오류')
        open_path(h, dst, 'HWPX')
        after = page_texts(h)
        matched = after == before if source else len(after) == 1 and marker in after[0]
        if not matched:
            raise OSError('시험 HWPX의 쪽 수 또는 본문 불일치')


def probe(timeout, source=None):
    if source is not None:
        source = source.absolute()
        if source.suffix.lower() not in ('.hwp', '.hwpx') or not source.is_file() or not source.stat().st_size:
            raise ValueError('시험할 HWP 또는 HWPX 사본을 확인하세요.')
    with TemporaryDirectory(dir=source.parent if source else None, ignore_cleanup_errors=True) as tmp:
        run_timed(probe_document, (Path(tmp), source), timeout)


def _convert_copy(src, txt, hwpx):
    with open_document(src, 'HWP') as h:
        save_conversion(h, txt, hwpx)


def find_kordoc(which):
    return which('kordoc') or which('kordoc', path=str(Path('node_modules') / '.bin'))


def _kordoc_copy(src, paths, timeout):
    # Windows에서는 PATH에 없어도 현재 폴더의 동명 프로그램이 먼저 검색될 수 있다.
    cli = find_kordoc(shutil.which)
    if not cli or Path(cli).absolute().parent.resolve() == Path.cwd().resolve():
        raise OSError('설치된 kordoc을 찾지 못했습니다. PATH 또는 프로젝트 node_modules/.bin을 확인하세요.')
    cli = str(Path(cli).absolute())
    if Path(cli).suffix.lower() in ('.cmd', '.bat') and any(c in cli for c in '%!^&|<>'):
        raise OSError('kordoc 실행 경로에 명령 해석 문자가 있습니다. 다른 경로의 설치를 사용하세요.')
    with TemporaryDirectory(dir=paths[0].parent, ignore_cleanup_errors=True) as tmp:
        # 시간 초과한 한글이 쓰다 만 파일과 분리한다. .cmd에는 고정된 이름만 전달한다.
        folder = Path(tmp)
        work = folder / 'work'
        work.mkdir()
        copy = folder / paths[0].name
        shutil.copyfile(src, copy)
        shutil.copyfile(copy, work / 'input.hwp')
        dst = work / 'result.hwpx'
        try:
            subprocess.run([cli, 'to-hwpx', 'input.hwp', '-o', dst.name], cwd=work, check=True,
                           timeout=timeout, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL)
        except subprocess.TimeoutExpired as exc:
            raise OSError(f'kordoc 변환도 {timeout}초 시간 초과. 임시 파일을 확인하세요.') from exc
        except (OSError, subprocess.CalledProcessError) as exc:
            raise OSError('kordoc 변환 실패. 설치 상태와 HWP 사본을 확인하세요.') from exc
        try:
            from hwpx_verify import inspect_hwpx
            from hwpx2txt import paragraphs
            inspect_hwpx(dst)
            text = '\n'.join(paragraphs(dst))
        except (BadZipFile, ImportError, OSError, SyntaxError, ValueError, RuntimeError) as exc:
            raise OSError('kordoc 결과의 압축 형식과 본문을 검증하지 못했습니다.') from exc
        (folder / paths[1].name).write_text(text, encoding='utf-8')
        shutil.copyfile(dst, folder / paths[2].name)
        publish(folder, paths)
    print('[대체] kordoc 변환 완료. 본문 TXT는 UTF-8입니다. 한글에서 dept_check.py --baseline으로 대조하세요.')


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
        try:
            run_timed(_convert_copy, staged, timeout)
        except TimeoutError as exc:
            print(f'[경고] {exc} 설치된 kordoc으로 한 번 대체합니다.', flush=True)
        else:
            publish(folder, paths)
            return
    _kordoc_copy(src, paths, timeout)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('src', type=Path)
    parser.add_argument('out', type=Path)
    parser.add_argument('--timeout', type=int, default=DEFAULT_TIMEOUT,
                        help='한글 열기부터 종료까지 제한 시간(초, 기본 %(default)s). 대체 변환에도 별도 적용')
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
