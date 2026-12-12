"""본문과 표의 글을 문단별로 뽑는다. 메모 내용은 본문에서 뺀다.
사용: python hwpx2txt.py 작업본.hwpx [추가.hwpx ...] 출력폴더 [--positions]
"""
import argparse
from pathlib import Path
import zipfile

from dept_hwpx import P, dump, in_memo, read_sections
from hwpx_edits import passages


def paragraphs(src):
    with zipfile.ZipFile(src) as z:
        sections = read_sections(z)
    yield from section_paragraphs(sections)


def section_paragraphs(sections):
    for _, root in sorted(sections.items()):
        for p in root.iter(P+'p'):
            if in_memo(p):
                continue
            # 메모가 달린 문단도 본문이다. 자식 문단은 그 차례에 별도로 읽는다.
            line = ''.join(''.join(t.itertext()) for t in p.findall(P+'run/'+P+'t')).strip()
            if line:
                yield line


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('src', nargs='+', type=Path)
    parser.add_argument('out', type=Path)
    parser.add_argument('--positions', action='store_true', help='본문·표 문구와 좌표를 _위치.json으로 함께 저장')
    args = parser.parse_args()
    for src in args.src:
        txt = args.out/(src.stem+'.txt')
        positions = args.out/(src.stem+'_위치.json')
        if txt.exists() or (args.positions and positions.exists()):
            parser.error('같은 이름의 결과가 있습니다. 새 출력 폴더를 지정하세요.')
        with zipfile.ZipFile(src) as z:
            sections = read_sections(z)
        lines = list(section_paragraphs(sections))
        if args.positions:
            dump(positions, [dict(sec=p.sec, top=p.top, table_path=p.table_path, row=p.row,
                                  col=p.col, text=p.text) for p in passages(sections)])
        with txt.open('x', encoding='utf-8') as f:
            f.write('\n'.join(lines))
        print(src.stem, len(lines), '문단', sum(map(len, lines)), '글자')
