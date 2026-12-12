# -*- coding: utf-8 -*-
"""작업용 한글 한 개로 HWPX를 차례로 열어 쪽과 표를 센다. 저장하지 않는다.
사용: python dept_check.py 작업본.hwpx 배포폴더 수합본.hwpx [--out 확인.json]
"""
import argparse
import base64
import json
from pathlib import Path
import zipfile
from lxml import etree


def tables(path):
    with zipfile.ZipFile(path) as z:
        if z.testzip():
            raise ValueError('압축 파일 손상')
        result = 0
        for n in z.namelist():
            if n.startswith('Contents/section') and n.endswith('.xml'):
                result += len(etree.fromstring(z.read(n)).findall('.//{*}tbl'))
        return result


def main():
    import pythoncom
    from win32com.client import dynamic
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('files', nargs='+', type=Path)
    ap.add_argument('--out', type=Path)
    args = ap.parse_args()
    if args.out and args.out.exists():
        ap.error('새 결과 경로를 지정하세요.')
    paths = [f for p in args.files for f in (sorted(p.rglob('*.hwpx')) if p.is_dir() else [p])]
    if not paths or not all(f.is_file() and f.suffix.lower() == '.hwpx' for f in paths):
        ap.error('확인할 HWPX 파일이 없습니다.')
    # 이미 열린 사용자 창에 연결하지 않는다.
    h = dynamic.Dispatch(pythoncom.CoCreateInstance('HWPFrame.HwpObject', None,
                         pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch))
    rows = []
    try:
        # 문서 경로나 개인정보를 한글의 최근 문서 목록에 남기지 않는다.
        h.SetMessageBoxMode(0x20000)
        for f in paths:
            row = {'file': f.name, 'opened': False}
            try:
                row['tables'] = tables(f)
                print(f.name, '한글에 불러오는 중', flush=True)
                data = base64.b64encode(f.read_bytes()).decode('ascii')
                # HWP는 한글의 Base64 문서 입력 형식이다. 파일 내용은 HWPX 원본 그대로다.
                if h.SetTextFile(data, 'HWP', ''):
                    h.Run('MoveDocEnd')
                    row.update(opened=True, pages=int(h.PageCount))
            except (OSError, ValueError, zipfile.BadZipFile, etree.XMLSyntaxError, pythoncom.com_error) as exc:
                row['error'] = type(exc).__name__
            finally:
                h.Clear(1)
            print(row, flush=True)
            rows.append(row)
    finally:
        h.Quit()
    if args.out:
        with args.out.open('x', encoding='utf-8') as out:
            json.dump(rows, out, ensure_ascii=False, indent=2)
    if not all(row['opened'] and row['pages'] > 0 for row in rows):
        raise SystemExit(1)


if __name__ == '__main__':
    main()
