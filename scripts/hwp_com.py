"""한글 변환 도구의 작업용 COM 인스턴스와 새 파일 저장."""
import argparse
from contextlib import contextmanager
from functools import partial
from multiprocessing import Process
from pathlib import Path
import shutil
import sys
from tempfile import TemporaryDirectory

FILE_CHECKER = 'FilePathCheckerModule'


def _worker(job, *args):
    try:
        job(*args)
    except Exception as exc:
        print(f'한글 작업 실패 ({type(exc).__name__}) {exc}', file=sys.stderr, flush=True)
        raise SystemExit(1) from None


def run_timed(job, args, seconds):
    """경로 확인창이나 저장 대기로 멈추면 이 도구가 시작한 Python 작업만 종료한다."""
    if seconds <= 0:
        raise ValueError('제한 시간은 양의 정수(초)로 지정하세요.')
    worker = Process(target=partial(_worker, job), args=args)
    worker.start()
    try:
        worker.join(seconds)
        if worker.is_alive():
            raise TimeoutError(f'{seconds}초 시간 초과. 작업용 한글 창과 임시 파일이 남았는지 확인하세요.')
        if worker.exitcode:
            raise OSError('한글 작업이 실패했습니다. 위에 표시된 단계와 한글 확인창을 점검하세요.')
    finally:
        if worker.is_alive():
            worker.terminate()
            worker.join(5)


@contextmanager
def hwp_session():
    import pythoncom
    from win32com.client import dynamic

    # 사용자가 열어 둔 창에 연결하지 않는다.
    h = dynamic.Dispatch(pythoncom.CoCreateInstance(
        'HWPFrame.HwpObject', None, pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch))
    completed = False
    try:
        try:
            registered = h.RegisterModule('FilePathCheckDLL', FILE_CHECKER)
        except Exception:
            # 일부 버전은 모듈을 불러오지 못하면 False 대신 COM 오류를 낸다.
            registered = False
        if not registered:
            print(f'[경고] {FILE_CHECKER} 등록 실패. 파일 접근 확인 창에서 작업 경로를 확인하고 '
                  '이번 요청만 허용하세요. 등록 방법은 README.md를 보세요.', flush=True)
        yield h
        completed = True
    finally:
        # 한글이 중간에 종료되면 Clear와 Quit도 실패할 수 있다. 첫 오류를 유지한다.
        cleanup_error = None
        for name, args in [('Clear', (1,)), ('Quit', ())]:
            try:
                getattr(h, name)(*args)
            except Exception as exc:
                cleanup_error = cleanup_error or exc
        if cleanup_error:
            print('작업용 한글 창이 닫혔는지 확인하세요.', file=sys.stderr, flush=True)
            if completed:
                raise cleanup_error


def open_path(h, src, fmt):
    print(fmt or '문서', '열기 시도', flush=True)
    if not h.Open(str(src), fmt, 'forceopen:true'):
        raise OSError('한글 열기 실패')
    print('한글에 불러왔습니다. 쪽 수와 본문은 별도 검증이 필요합니다.', flush=True)


@contextmanager
def open_document(src, fmt=''):
    with hwp_session() as h:
        open_path(h, src, fmt)
        yield h


def check_outputs(paths):
    for dst in paths:
        if dst.exists() or dst.is_symlink():
            raise FileExistsError(f'기존 파일을 보존합니다. 새 출력 이름을 쓰세요. {dst.name}')


def publish(folder, paths):
    # 한글이 저장에 실패했거나 빈 파일을 만들면 결과로 내보내지 않는다.
    for path in paths:
        if not (folder / path.name).stat().st_size:
            raise OSError(f'빈 파일입니다. {path.name}')
    for path in paths:
        with (folder / path.name).open('rb') as src, path.open('xb') as dst:
            shutil.copyfileobj(src, dst)
        print('saved', path.name)


def export(src, dst):
    with open_document(src) as h:
        if dst.suffix == '.pdf':
            params = h.HParameterSet.HFileOpenSave
            h.HAction.GetDefault('FileSaveAs_S', params.HSet)
            params.filename = str(dst)
            params.Format = 'PDF'
            saved = h.HAction.Execute('FileSaveAs_S', params.HSet)
        else:
            saved = h.SaveAs(str(dst), 'TEXT', '')
        if not saved:
            raise OSError('한글 내보내기 실패')


def export_cli(description, suffix, seconds):
    parser = argparse.ArgumentParser(description=description)
    parser.add_argument('src', type=Path)
    parser.add_argument('limit', type=int, nargs='?', default=seconds)
    args = parser.parse_args()
    src = args.src.absolute()
    if not src.is_file() or args.limit <= 0:
        parser.error('입력 파일과 제한 시간(양의 정수, 초)을 확인하세요.')
    dst = src.with_name(src.stem + suffix)
    try:
        check_outputs([dst])
        with TemporaryDirectory(dir=dst.parent, ignore_cleanup_errors=True) as tmp:
            run_timed(export, (src, Path(tmp) / dst.name), args.limit)
            publish(Path(tmp), [dst])
    except FileExistsError as exc:
        parser.exit(1, f'{exc}\n')
    except OSError as exc:
        message = f'{exc}\n'
        if suffix == '.pdf':
            message += ('작업 사본과 새 출력 이름으로 미리보기를 만드세요.\n'
                        '  npx kordoc render 결재문서.hwpx -o 미리보기.svg\n'
                        'SVG의 쪽 수·줄바꿈·여러 쪽 표는 한글과 다를 수 있습니다. '
                        '배포 전 한글에서 실제 인쇄 화면을 확인하세요.\n')
        parser.exit(1, message)
