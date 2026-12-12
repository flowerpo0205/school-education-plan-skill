"""HWPX 본문과 표 셀의 연속된 글자만 편집한다. 메모는 한글의 MEMO 필드를 쓴다."""
from dataclasses import dataclass
from datetime import datetime
from difflib import SequenceMatcher
from itertools import count

from lxml import etree as ET

from dept_hwpx import P, clear_lines

EXCLUDED = {P + tag for tag in ('header', 'footer', 'drawText', 'fieldBegin', 'footNote',
                                'endNote', 'memo', 'hiddenComment')}


@dataclass(eq=False)
class Passage:
    sec: int
    top: int
    para: ET._Element
    nodes: list
    text: str


def passages(sections):
    """다른 문단·셀·탭·개체를 넘어 문장이 이어지지 않게 한다."""
    for sec, root in sorted(sections.items()):
        for top, outer in enumerate(root.findall(P+'p')):
            for para in outer.iter(P+'p'):
                if any(a.tag in EXCLUDED for a in para.iterancestors()):
                    continue
                nodes = []
                for run in para.findall(P+'run'):
                    for node in run:
                        if node.tag == P+'t' and not len(node):
                            if node.text:
                                nodes.append(node)
                        elif nodes:
                            yield Passage(sec, top, para, nodes, ''.join(n.text for n in nodes))
                            nodes = []
                if nodes:
                    yield Passage(sec, top, para, nodes, ''.join(n.text for n in nodes))


class Memos:
    """필드 번호와 메모 번호가 기존 메모와 중복되지 않게 한다."""

    def __init__(self, sections):
        fields = [f for root in sections.values() for f in root.iter(P+'fieldBegin')]
        used = {f.get('id') for f in fields}
        self.ids = (str(n) for n in count(1) if str(n) not in used)
        orders = [int(f.get('zorder', '0')) for f in fields if f.get('type') == 'MEMO']
        nums = [int(n.text) for f in fields for n in f.iter(P+'integerParam')
                if n.get('name') == 'Number' and (n.text or '').isdigit()]
        self.numbers = count(max([0, *orders, *nums]) + 1)

    def controls(self, row):
        """현재 문장의 앞뒤에 놓을 한 쌍의 한글 제어 요소를 만든다."""
        key, number = next(self.ids), str(next(self.numbers))
        fieldid = str(int.from_bytes(b'%%me', 'big'))
        left, right = ET.Element(P+'ctrl'), ET.Element(P+'ctrl')
        start = ET.SubElement(left, P+'fieldBegin', id=key, type='MEMO', name='',
                              editable='1', dirty='0', zorder=number, fieldid=fieldid, metaTag='')
        ET.SubElement(right, P+'fieldEnd', beginIDRef=key, fieldid=fieldid)
        now = datetime.now().astimezone()
        # Command에는 UTC FILETIME, 화면 표기에는 로컬 시각을 쓴다.
        ticks = (int(now.timestamp()) + 11644473600) * 10_000_000
        command = f'MEMO/65535/{number}/{ticks & 0xffffffff}/{ticks >> 32}//\\;;'
        params = ET.SubElement(start, P+'parameters', cnt='7', name='')
        for name, value in [('Prop', '0'), ('Command', command), ('ID', 'memo'+number),
                            ('Number', number), ('Author', ''), ('MemoShapeIDRef', '65535'),
                            ('CreateDateTime', now.strftime('%Y-%m-%dT%H:%M:%SZ'))]:
            tag = 'integerParam' if name in ('Prop', 'Number') else 'stringParam'
            ET.SubElement(params, P+tag, name=name).text = value
        body = ET.SubElement(start, P+'subList', id='', textDirection='HORIZONTAL',
                             lineWrap='BREAK', vertAlign='TOP', linkListIDRef='0',
                             linkListNextIDRef='0', textWidth='0', textHeight='0',
                             hasTextRef='0', hasNumRef='0')
        para = ET.SubElement(body, P+'p', id='0', paraPrIDRef='0', styleIDRef='0',
                             pageBreak='0', columnBreak='0', merged='0')
        run = ET.SubElement(para, P+'run', charPrIDRef='0')
        ET.SubElement(run, P+'t').text = f"[반영목록 {row['id']}] {row['reason']}"
        return left, right


def _replace_node(node, pieces, styles):
    """뒤쪽부터 처리한다. 한 run에 같이 있던 구역 설정·그림·다른 글은 한 번만 둔다."""
    run = node.getparent()
    pos = run.index(node)
    following = list(run)[pos+1:]
    run.remove(node)
    for child in following:
        run.remove(child)
    base = run.get('charPrIDRef', '0')
    current = run

    def get_run(cid):
        nonlocal current
        if current.get('charPrIDRef', '0') != cid:
            other = ET.Element(P+'run', dict(run.attrib))
            other.set('charPrIDRef', cid)
            current.addnext(other)
            current = other
        return current

    for content, mark in pieces:
        dest = get_run(styles.marked(base) if mark else base)
        if isinstance(content, str):
            ET.SubElement(dest, P+'t', dict(node.attrib)).text = content
        else:
            dest.append(content)
    if following:
        get_run(base).extend(following)
    if not len(run):
        run.getparent().remove(run)


def edit(passage, matches, styles, memos):
    """원래 글자 위치를 기준으로 겹치지 않는 변경들을 한꺼번에 적용한다."""
    pieces = {n: [] for n in passage.nodes}
    spans = []
    pos = 0
    for n in passage.nodes:
        spans.append((pos, pos+len(n.text), n))
        pos += len(n.text)

    def keep(start, stop):
        for a, b, node in spans:
            if a < stop and start < b and start < stop:
                pieces[node].append((node.text[max(a, start)-a:min(b, stop)-a], False))

    def put(offset, value, mark=False):
        # 문장 맨 끝의 추가 글자는 직전 글자 모양을 따른다.
        node = next((n for a, b, n in spans if a <= offset < b), passage.nodes[-1])
        pieces[node].append((value, mark))

    pos = 0
    for start, stop, row in matches:
        keep(pos, start)
        if row['status'] == '메모':
            left, right = memos.controls(row)
            put(start, left)
            keep(start, stop)
            put(stop-1, right)
        else:
            diff = SequenceMatcher(None, row['old'], row['new'], autojunk=False)
            for op, a, b, c, d in diff.get_opcodes():
                if op == 'equal':
                    keep(start+a, start+b)
                elif c < d:
                    put(min(start+a, stop-1), row['new'][c:d], True)
                    row['color'] = styles.color
        pos = stop
    keep(pos, len(passage.text))
    for node in reversed(passage.nodes):
        if pieces[node] != [(node.text, False)]:
            _replace_node(node, pieces[node], styles)
    clear_lines(passage.para)
