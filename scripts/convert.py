# -*- coding: utf-8 -*-
"""지난해 hwp를 사본으로 hwpx·txt로 바꾼다(원본은 건드리지 않음).
사용: python convert.py 원본.hwp 출력폴더
- gencache.EnsureDispatch는 캐시가 깨져 오류가 날 수 있어 dynamic.Dispatch를 쓴다.
- txt는 cp949로 저장된다. 읽을 때 cp949로 디코드.
"""
import argparse
from pathlib import Path
import shutil
from tempfile import TemporaryDirectory

from hwp_com import check_outputs, open_document, publish


def convert(src, out):
    if not src.is_file() or src.suffix.lower() != '.hwp':
        raise ValueError('변환할 HWP 파일을 확인하세요.')
    out = out.absolute()
    paths = [out / (src.stem + suffix) for suffix in ('_사본.hwp', '.txt', '.hwpx')]
    check_outputs(paths)
    out.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=out) as tmp:
        folder = Path(tmp)
        copy = folder / paths[0].name
        shutil.copyfile(src, copy)
        with open_document(copy, 'HWP') as h:
            for dst, fmt in zip(paths[1:], ('TEXT', 'HWPX')):
                if not h.SaveAs(str(folder / dst.name), fmt, ''):
                    raise OSError(f'{fmt} 저장 실패')
        publish(folder, paths)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('src', type=Path)
    parser.add_argument('out', type=Path)
    args = parser.parse_args()
    try:
        convert(args.src, args.out)
    except (OSError, ValueError) as exc:
        parser.exit(1, f'{exc}\n')
