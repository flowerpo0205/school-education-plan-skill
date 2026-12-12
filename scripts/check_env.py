"""0단계 도구 점검. --probe를 지정할 때만 한글로 임시 한 쪽의 변환을 시험한다."""
import argparse
from importlib import import_module
import os
from pathlib import Path
import shutil
import sys

from convert import FALLBACK, probe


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
    cli = shutil.which('kordoc') or shutil.which('kordoc', path=str(Path('node_modules') / '.bin'))
    print('[권장] HWPX 스킬(기본 폴더명 기준):', '발견' if skill else '미확인')
    print('[권장] kordoc CLI(PATH·현재 폴더의 로컬 설치):', '발견' if cli else '미확인')
    if not skill and not cli:
        print('  다른 위치의 스킬이나 MCP 연결은 사용 중인 앱에서 확인하세요.')
        print('  둘 다 없다면 Node.js 20 이상에서 npx kordoc --help로 시작하세요.')
        print('  프로젝트에 설치하려면 npm install kordoc, MCP 등록은 npx -y kordoc setup을 쓰세요.')
        print('  자세한 설정은 README.md의 필요한 도구 절을 보세요.')


def main(argv=()):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--probe', action='store_true', help='한글로 가상 HWP를 만들고 변환 저장 후 다시 열기')
    parser.add_argument('--timeout', type=int, default=30, help='시험 제한 시간(초, 기본 30)')
    args = parser.parse_args(argv)
    if args.timeout <= 0:
        parser.error('제한 시간은 양의 정수(초)로 지정하세요.')
    windows = sys.platform == 'win32'
    packages_ok = check_python(windows)
    registered = windows and hwp_registered()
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
        print('[시험] 한글에서 가상 문서 한 쪽을 HWP로 저장하고 HWPX로 변환합니다.', flush=True)
        try:
            probe(args.timeout)
        except OSError as exc:
            print('[실패]', exc)
            print(FALLBACK)
            return 1
        print('[확인] 한글 경로 열기·TEXT/HWPX 저장·다시 열기·한 쪽 본문·종료 확인.')
    return 0 if packages_ok and registered else 1


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
