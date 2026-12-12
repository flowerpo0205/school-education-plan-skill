"""0단계 도구 점검. --probe를 지정할 때만 한글로 가상 문서나 실제 사본의 저장을 시험한다."""
import argparse
from importlib import import_module
import os
from pathlib import Path
import shutil
import sys

from convert import FALLBACK, find_kordoc, probe
from hwp_com import FILE_CHECKER


def check_python(windows):
    if sys.version_info < (3, 11):
        print('[필수] Python 3.11 이상으로 다시 실행하세요.')
        return False
    print('[확인] Python', sys.version.split()[0])
    # requirements.txt의 배포 이름과 스크립트에서 불러오는 모듈 이름을 구분한다.
    packages = {'lxml': ('lxml.etree',), 'openpyxl': ('openpyxl',), 'PyMuPDF': ('fitz',)}
    if windows:
        packages['pywin32'] = ('pythoncom', 'win32com.client')
    missing = []
    for name, modules in packages.items():
        try:
            for module in modules:
                import_module(module)
        except Exception as exc:
            # DLL 로드 실패 등 한 패키지의 오류로 나머지 점검을 건너뛰지 않는다.
            missing.append(f'{name} ({type(exc).__name__})')
    if missing:
        print('[필수] 불러오기 실패:', ', '.join(missing))
        print('  스킬 폴더에서 python -m pip install -r requirements.txt 실행 후 다시 점검하세요.')
        return False
    print('[확인] Python 패키지:', ', '.join(packages))
    return True


def hwp_registered():
    import winreg

    # 64비트 Python에서 32비트 한글을 쓰는 경우도 있다.
    for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        access = winreg.KEY_READ | view
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'HWPFrame.HwpObject\CLSID', 0, access) as key:
                clsid = winreg.QueryValue(key, None)
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf'CLSID\{clsid}\LocalServer32', 0, access) as key:
                if winreg.QueryValue(key, None):
                    return True
        except OSError:
            continue
    return False


def checker_registered():
    """DLL을 로드하지 않고 현재 사용자의 한글 자동화 경로 등록만 확인한다."""
    try:
        import winreg
    except ImportError:
        return False
    for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        try:
            with winreg.OpenKeyEx(winreg.HKEY_CURRENT_USER, r'Software\HNC\HwpAutomation\Modules',
                                  0, winreg.KEY_READ | view) as key:
                entry = winreg.QueryValueEx(key, FILE_CHECKER)
            if entry[1] != winreg.REG_SZ or not isinstance(entry[0], str):
                continue
            path = Path(entry[0])
            if path.is_absolute() and path.suffix.lower() == '.dll' and path.is_file():
                return True
        except OSError:
            continue
    return False


def has_hwpx_skill():
    this_skill = Path(__file__).resolve().parents[1]
    roots = [base / app / 'skills' for base in (Path.home(), Path.cwd())
             for app in ('.claude', '.agents', '.codex')]
    if os.environ.get('CODEX_HOME'):
        roots.append(Path(os.environ['CODEX_HOME']) / 'skills')
    for root in roots:
        try:
            for folder in root.iterdir():
                if ('hwpx' in folder.name.lower() and (folder / 'SKILL.md').is_file()
                        and folder.resolve() != this_skill):
                    return True
        except OSError:
            continue
    return False


def check_optional():
    skill = has_hwpx_skill()
    cli = find_kordoc(shutil.which)
    print('[권장] HWPX 스킬(기본 폴더명 기준):', '발견' if skill else '미확인')
    print('[권장] kordoc CLI(PATH·현재 폴더의 로컬 설치):', '발견' if cli else '미확인')
    if not skill and not cli:
        print('  다른 위치의 스킬이나 MCP 연결은 사용 중인 앱에서 확인하세요.')
        print('  둘 다 없다면 Node.js 20 이상에서 npx kordoc --help로 시작하세요.')
        print('  프로젝트에 설치하려면 npm install kordoc, MCP 등록은 npx -y kordoc setup을 쓰세요.')
        print('  자세한 설정은 README.md의 필요한 도구 절을 보세요.')


def main(argv=()):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--probe', nargs='?', const=True, type=Path, metavar='사본',
                        help='가상 HWP 또는 지정한 HWP·HWPX 사본의 복제본을 저장한 뒤 다시 열기')
    parser.add_argument('--timeout', type=int, default=30, help='시험 제한 시간(초, 기본 30)')
    args = parser.parse_args(argv)
    if args.timeout <= 0:
        parser.error('제한 시간은 양의 정수(초)로 지정하세요.')
    windows = sys.platform == 'win32'
    packages_ok = check_python(windows)
    registered = windows and hwp_registered()
    if windows:
        if checker_registered():
            print(f'[확인] {FILE_CHECKER} 등록 경로와 DLL 확인. 실제 로드는 --probe에서 확인하세요.')
        else:
            print(f'[경고] {FILE_CHECKER} 미등록 또는 DLL 경로 오류. 파일 접근 확인 창이 뜰 수 있습니다.')
            print('  README.md의 한글 보안 모듈 등록 방법을 확인하세요.')
    if registered:
        print('[확인] 한글 COM 등록 확인. 실제 문서 열림은 dept_check.py로 따로 확인하세요.')
        if not args.probe:
            print('  저장까지 시험하려면 python scripts/check_env.py --probe --timeout 30 을 실행하세요.')
    else:
        print('[필수] Windows 한컴오피스 한글의 COM 등록을 확인할 수 없습니다.')
        print('  convert.py 실행과 최종 쪽 확인은 한글이 설치된 Windows PC에서 진행하세요.')
        print(FALLBACK)
    check_optional()
    if args.probe and registered:
        if not packages_ok:
            print('[보류] 필수 패키지를 점검한 뒤 --probe를 다시 실행하세요.')
            return 1
        src = None if args.probe is True else args.probe
        if src is None:
            print('[시험] 가상 HWP 한 쪽을 새 경로에 복사해 변환합니다.', flush=True)
        else:
            print('[시험] 지정한 사본 옆 임시 폴더에 복제한 문서로 열기와 저장을 시험합니다.', flush=True)
        try:
            probe(args.timeout, src)
        except (OSError, ValueError) as exc:
            print('[실패]', exc)
            if src is None or src.suffix.lower() == '.hwp':
                print(FALLBACK)
            else:
                print('  사본 경로와 한글 확인창을 살피고 HWPX를 dept_check.py로 따로 확인하세요.')
            return 1
        print('[확인] 한글 경로 열기·TEXT/HWPX 저장·다시 열기·쪽별 본문·종료 확인.')
    return 0 if packages_ok and registered else 1


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
