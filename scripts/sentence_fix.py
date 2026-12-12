"""본문·셀 문장을 순서대로 교체한다. 탭·줄바꿈·표를 넘어 이어 붙이지 않는다.
사용: python sentence_fix.py 입력.hwpx 출력.hwpx fixes.json
교체 규칙은 examples/fixes.json을 참고한다. 같은 문구는 모두 바뀐다.
"""
import argparse
from pathlib import Path
import zipfile

from dept_hwpx import HEAD, ColorStyles, load, read_sections, save_book, xml
from hwpx_edits import edit, passages


def fix(src, dst, rules):
    if any(not r['old'] or not all(isinstance(s, str) and not set(s).intersection('\r\n\t')
                                   for s in (r['old'], r['new'])) for r in rules):
        raise ValueError('한 줄의 원문과 교체 문구를 적으세요.')
    with zipfile.ZipFile(src) as z:
        sections = read_sections(z)
        styles = ColorStyles(xml(z, HEAD))
    hits = [0] * len(rules)
    for part in passages(sections):
        value = part.text
        for i, rule in enumerate(rules):
            hits[i] += value.count(rule['old'])
            value = value.replace(rule['old'], rule['new'])
        if value != part.text:
            edit(part, [(0, len(part.text), dict(status='치환', new=value))], styles, None)
    save_book(src, dst, sections)
    for i, count in enumerate(hits, 1):
        print(i, '번 규칙', f'{count}곳' if count else '경고: 못 찾음')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ('src', 'dst', 'rules'):
        parser.add_argument(arg, type=Path)
    args = parser.parse_args()
    fix(args.src, args.dst, load(args.rules))
