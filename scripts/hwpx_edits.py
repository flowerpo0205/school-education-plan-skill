"""HWPX 본문과 표 셀의 연속된 글자만 편집한다. 메모는 한글의 MEMO 필드를 쓴다."""
from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from difflib import SequenceMatcher
from itertools import count

from lxml import etree as ET

from dept_hwpx import P, clear_lines

EXCLUDED = {P + tag for tag in ('header', 'footer', 'masterPage', 'drawText', 'fieldBegin', 'footNote',
                                'endNote', 'memo', 'hiddenComment')}


@dataclass(frozen=True)
class Slot:
    """hp:t의 첫 글과 탭·줄바꿈 등 자식 요소 뒤쪽의 글을 구별해 저장한다."""
    node: ET._Element
    attr: str

    @property
    def text(self):
        return getattr(self.node, self.attr)


@dataclass(eq=False)
class Passage:
    sec: int
    top: int
    para: ET._Element
    nodes: list
    text: str
    table_path: str
    row: int | None
    col: int | None


def _table_paths(outer):
    """최상위 문단 안의 바깥 표, 각 부모 표 안의 중첩 표를 각각 0부터 센다."""
    paths = {}
    counts = Counter()
    for tbl in outer.iter(P+'tbl'):
        parent = next(tbl.iterancestors(P+'tbl'), None)
        prefix = paths[parent]+'/' if parent is not None else ''
        paths[tbl] = prefix + str(counts[parent])
        counts[parent] += 1
    return paths


def _address(para, paths):
    tbl = next(para.iterancestors(P+'tbl'), None)
    if tbl is None:
        return '', None, None
    cell = next(para.iterancestors(P+'tc'), None)
    if cell is not None and next(cell.iterancestors(P+'tbl'), None) is tbl:
        addr = cell.find(P+'cellAddr')
        if addr is not None and all(addr.get(k, '').isdecimal() for k in ('rowAddr', 'colAddr')):
            return paths[tbl], int(addr.get('rowAddr')), int(addr.get('colAddr'))
    return paths[tbl], None, None


def text_slots(node):
    """hp:t 안의 제어 경계마다 None을 두고 글자를 복원할 자리를 반환한다."""
    if node.text:
        yield Slot(node, 'text')
    for child in node:
        yield None
        if child.tail:
            yield Slot(child, 'tail')


def _slots(para):
    for run in para.findall(P+'run'):
        for node in run:
            if node.tag == P+'t':
                yield from text_slots(node)
            else:
                yield None
    yield None


def passages(sections, *, include_auxiliary=False):
    """다른 문단·셀·탭·개체를 넘어 문장이 이어지지 않게 한다."""
    for sec, root in sorted(sections.items()):
        for top, outer in enumerate(root.findall(P+'p')):
            paths = _table_paths(outer)
            starts = {}
            for para in outer.iter(P+'p'):
                if not include_auxiliary and any(a.tag in EXCLUDED for a in para.iterancestors()):
                    continue
                address = _address(para, paths)
                nodes = []
                for slot in _slots(para):
                    if slot is not None:
                        nodes.append(slot)
                    elif nodes:
                        starts[nodes[0].node] = Passage(sec, top, para, nodes,
                                                       ''.join(n.text for n in nodes), *address)
                        nodes = []
            # 표 앞·뒤에 직접 글이 있으면 실제 XML 순서대로 표 안의 문단을 사이에 둔다.
            yield from [starts[n] for n in outer.iter() if n in starts]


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


def _replace_node(slot, pieces, styles):
    """색·메모가 필요할 때만 글을 분리하고, 같은 hp:t에 있던 제어 요소는 순서대로 보존한다."""
    if all(isinstance(content, str) and not mark for content, mark in pieces):
        setattr(slot.node, slot.attr, ''.join(content for content, _ in pieces))
        return
    node = slot.node if slot.attr == 'text' else slot.node.getparent()
    run = node.getparent()
    pos = run.index(node)
    following = list(run)[pos+1:]
    for child in following:
        run.remove(child)
    split = 0 if slot.attr == 'text' else node.index(slot.node)+1
    if split < len(node):
        suffix = ET.Element(P+'t', dict(node.attrib))
        suffix.extend(list(node)[split:])
        following.insert(0, suffix)
    if split:
        slot.node.tail = None
    else:
        run.remove(node)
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
        elif row['status'] in ('치환', '날짜 확인'):
            # 글자 조각이 여러 run에 걸쳐도 날짜 바깥의 문구에 표시색을 묻히지 않는다.
            for a, b, node in spans:
                if a < stop and start < b:
                    lo = max(start, a)-start
                    hi = b-start if b < stop else None
                    value = row['new'][lo:hi]
                    if value:
                        pieces[node].append((value, row['status'] == '날짜 확인'))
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
    clear_lines(passage.para, styles.head)
