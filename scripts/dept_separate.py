"""공통 간지와 첫 활동이 같은 문단이면, 검토한 쪽 경계에서 사본을 나눈다.
사용: python dept_separate.py 기준.hwpx 분리.hwpx --at 1/4 --line 1
구역/최상위 문단과 활동 첫 줄은 0부터 센다. 한글 쪽별 대조가 별도로 필요하다.
"""
import argparse
from collections import Counter
from itertools import count
from pathlib import Path
import re
import zipfile

from lxml import etree as ET

from dept_hwpx import P, pack, ser, xml


OBJECTS = {P+name for name in ('pic', 'container', 'rect', 'tbl', 'ellipse', 'polygon')}


def signature(root):
    text = ''.join(''.join(t.itertext()) for t in root.iter(P+'t'))
    counts = Counter(n.tag for n in root.iter() if n.tag in OBJECTS or n.tag == P+'ctrl')
    return text, counts


def run_size(run):
    # 바깥 줄의 textpos는 UTF-16 단위다. 개체 속 문단은 세지 않는다.
    size = 0
    for n in run:
        if n.tag == P+'t' and not len(n):
            size += len((n.text or '').encode('utf-16-le')) // 2
        elif n.tag in OBJECTS or (n.tag == P+'ctrl' and len(n) == 1 and n[0].tag == P+'pageHiding'):
            size += 8
        else:
            raise ValueError('구역 설정·필드 또는 복합 제어가 섞인 문단은 한글에서 나누세요.')
    return size


def cut_position(para, line):
    """선택표의 분리 단서와 실제 분리에서 같은 경계 조건을 쓴다."""
    runs = para.findall(P+'run')
    lines = para.find(P+'linesegarray')
    if (lines is None or list(para) != [*runs, lines] or not 0 < line < len(lines)
            or any(n.tag != P+'lineseg' for n in lines)):
        raise ValueError('활동 첫 줄은 직속 줄 정보에서 두 번째 줄(1) 이후로 지정하세요.')
    positions = [int(n.get('textpos', '-1')) for n in lines]
    heights = [int(n.get('vertpos', '-1')) for n in lines]
    if (positions[0] != 0 or any(a >= b for a, b in zip(positions, positions[1:]))
            or not 0 <= heights[line] <= heights[line-1]):
        raise ValueError('줄 시작 순서와 쪽이 바뀌는 세로 위치를 확인하세요.')

    offsets = [0]
    for run in runs:
        offsets.append(offsets[-1] + run_size(run))
    start = positions[line]
    if offsets.count(start) != 1 or positions[-1] >= offsets[-1]:
        raise ValueError('쪽 시작과 글자 조각(run) 경계가 일치하지 않습니다.')
    cut = offsets.index(start)
    if (heights[line] == heights[line-1] != 0
            and not any(run.find(P+'ctrl/'+P+'pageHiding') is not None for run in runs[cut-1:cut+1])):
        raise ValueError('같은 높이의 개체만으로는 쪽 경계를 확인할 수 없습니다.')
    # 새 쪽의 머리말·쪽 번호를 숨기는 제어가 개체 바로 앞의 독립 run에 놓이기도 한다.
    if cut > 1 and len(runs[cut-1]) == 1 and runs[cut-1][0].tag == P+'ctrl':
        cut -= 1
    if (positions[line-1] >= offsets[cut]
            or not any(n.tag in OBJECTS for run in runs[:cut] for n in run)
            or not any(n.tag in OBJECTS or (n.tag == P+'t' and (n.text or '').strip())
                       for run in runs[cut:] for n in run)):
        raise ValueError('간지 개체와 첫 활동을 독립된 두 문단으로 나눌 수 없습니다.')
    return runs, lines, cut, positions, offsets[cut]


def candidate_lines(para):
    """원문에 손대지 않고 분리를 시도할 수 있는 직속 줄 번호를 찾는다."""
    lines = para.find(P+'linesegarray')
    if lines is None or len(lines) < 2:
        return
    for line in range(1, len(lines)):
        try:
            if int(lines[line].get('vertpos', '-1')) > int(lines[line-1].get('vertpos', '-1')):
                continue
            cut_position(para, line)
        except ValueError:
            continue
        yield line


def separate_paragraph(root, top, line):
    paragraphs = root.findall(P+'p')
    if not 0 <= top < len(paragraphs):
        raise ValueError('최상위 문단 번호를 확인하세요.')
    para = paragraphs[top]
    runs, lines, cut, positions, offset = cut_position(para, line)

    activity = ET.Element(P+'p', dict(para.attrib))
    if 'id' in para.attrib:
        ids = {p.get('id') for p in root.iter(P+'p')}
        activity.set('id', next(str(i) for i in count(1) if str(i) not in ids))
    activity.set('pageBreak', '0')
    activity.set('columnBreak', '0')
    activity.extend(runs[cut:])
    if runs[cut-1].find(P+'t') is None:
        ET.SubElement(runs[cut-1], P+'t')
    following = ET.SubElement(activity, lines.tag, dict(lines.attrib))
    for i, segment in enumerate(list(lines)[line:], line):
        segment.set('textpos', str(0 if i == line else positions[i] - offset))
        following.append(segment)
    para.addnext(activity)


def separate(src, dst, at, line):
    if src.suffix.lower() != '.hwpx' or dst.suffix.lower() != '.hwpx' or not re.fullmatch(r'\d+/\d+', at):
        raise ValueError('두 파일은 HWPX, --at은 구역/최상위문단 형식으로 지정하세요.')
    if dst.exists():
        raise FileExistsError('분리 사본은 새 이름을 쓰세요.', dst)
    sec, top = map(int, at.split('/'))
    part = f'Contents/section{sec}.xml'
    with zipfile.ZipFile(src) as z:
        if part not in z.namelist() or len(z.namelist()) != len(set(z.namelist())):
            raise ValueError('입력 문서의 구역 번호와 중복 파일을 확인하세요.')
        root = xml(z, part)
        original = signature(root)
        separate_paragraph(root, top, line)
        section = ser(root)
        if signature(ET.fromstring(section, parser=ET.XMLParser(resolve_entities=False))) != original:
            raise ValueError('분리 전후의 본문·표·그림·제어 수가 다릅니다.')
        entries = {n: section if n == part else z.read(n) for n in z.namelist()}
    pack(dst, entries)
    print(f'간지 {sec}/{top}, 활동 {sec}/{top+1}. {sec}구역의 이후 문단 번호는 1씩 늘어납니다.')
    print('한글에서 직전본과 쪽별 대조 후 반영 좌표를 고치고 선택표를 다시 만드세요.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('src', type=Path)
    parser.add_argument('dst', type=Path)
    parser.add_argument('--at', required=True, help='구역/최상위문단 (0부터)')
    parser.add_argument('--line', type=int, required=True, help='활동이 시작하는 직속 줄 번호 (0부터)')
    try:
        separate(**vars(parser.parse_args()))
    except (ValueError, OSError, zipfile.BadZipFile) as exc:
        parser.error(str(exc))
