"""한글 변환 도구의 작업용 COM 인스턴스와 새 파일 저장."""
import argparse
from contextlib import contextmanager
from multiprocessing import Process
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory


@contextmanager
def open_document(src, fmt=''):
    import pythoncom
    from win32com.client import dynamic

    # 사용자가 열어 둔 창에 연결하지 않는다.
    h = dynamic.Dispatch(pythoncom.CoCreateInstance(
        'HWPFrame.HwpObject', None, pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch))
    try:
        h.RegisterModule('FilePathCheckDLL', 'FilePathCheckerModule')
        if not h.Open(str(src), fmt, 'forceopen:true'):
            raise OSError('한글 열기 실패')
        print('open', True, 'pages', h.PageCount, flush=True)
        yield h
    finally:
        try:
            h.Clear(1)
        finally:
            h.Quit()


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
            worker = Process(target=export, args=(src, Path(tmp) / dst.name))
            worker.start()
            worker.join(args.limit)
            if worker.is_alive():
                # 제한 시간이 지나도 이 도구가 시작한 Python 작업만 종료한다.
                worker.terminate()
                worker.join()
                raise TimeoutError('시간 초과. 작업용 한글 창이 남아 있는지 확인하세요.')
            if worker.exitcode:
                raise OSError('한글에서 문서를 열거나 저장하지 못했습니다.')
            publish(Path(tmp), [dst])
    except OSError as exc:
        parser.exit(1, f'{exc}\n')
