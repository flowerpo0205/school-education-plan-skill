# -*- coding: utf-8 -*-
"""한글로 열어 텍스트로 저장(빠른 열림 검증). 사용: python quick_open.py 파일.hwpx [제한초]"""
from hwp_com import export_cli


if __name__ == '__main__':
    export_cli(__doc__, '_check.txt', 180)
