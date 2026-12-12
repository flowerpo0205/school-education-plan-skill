# -*- coding: utf-8 -*-
"""한글에서 TEXT 사본을 저장한다. 쪽·표 수와 마지막 본문 검사는 dept_check.py로 한다.
사용: python quick_open.py 파일.hwpx [제한초]
"""
from hwp_com import export_cli


if __name__ == '__main__':
    export_cli(__doc__, '_check.txt', 180)
