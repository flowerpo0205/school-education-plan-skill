# -*- coding: utf-8 -*-
"""한글로 열어 PDF 저장. 사용: python try_render.py 파일.hwpx [제한초]
기본 60초. 실패하면 kordoc SVG 미리보기 절차를 안내한다.
"""
from hwp_com import export_cli


if __name__ == '__main__':
    export_cli(__doc__, '.pdf', 60)
