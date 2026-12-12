# -*- coding: utf-8 -*-
"""반영목록의 승인·담당을 읽는다. prepare는 요청과 이전 단순 교체 방식에만 쓴다."""
import re
import unicodedata

import openpyxl

from dept_detect import name_key
from dept_hwpx import P, clear_lines
from dept_ranges import spans
from hwpx_edits import EXCLUDED, text_slots


HEADERS = {
    'id': r'번호',
    'location': r'(?:교육계획)?위치.*',
    'old': r'현재문장.*',
    'new': r'(?:바꿀)?제안문장.*',
    'basis': r'.*근거.*',
    'priority': r'중요도',
    'decision': r'(?:사용자|교육과정부장|부장)?확인(?:칸)?',
    'owner': r'(?:담당)?부서(?:명)?',
    'action': r'처리(?:방식|유형)?',
    'memo': r'메모(?:내용)?',
    'sec': r'구역|섹션',
    'top': r'(?:최상위)?문단(?:번호)?',
    'table_path': r'표(?:경로|번호)?',
    'row': r'(?:표|셀)?행(?:번호)?',
    'col': r'(?:표|셀)?열(?:번호)?',
}
APPROVED = {'반영', '승인'}
MEMO = {'메모', '판단필요', '신규사업', '신규사업채택', '학교여건', '검토필요', '미정'}
# 사업명 예외는 직함 주변의 이름 추정에만 적용한다. 원문이나 다른 열은 지우지 않는다.
PROGRAMS = re.compile(r'(?<!\w)살핌이[ 　]*선생님(?!\w)')
CONTACT = re.compile(
    r'@|성명|연락처|담당자|이메일|(?<!\d)0\d{1,2}[-. ]?\d{3,4}[-. ]?\d{4}(?!\d)'
    r'|(?<!\d)\d{6}[- ]?\d{7}(?!\d)|(?:교사|교장|교감|담당|부장|주무관)\s*[:：]')
PERSON = re.compile(
    r'[가-힣]{3}\s*(?:교사|교장|교감|주무관|선생님)\b'
    r'|\b(?:교사|교장|교감|부장|주무관)\s+[가-힣]{3}\b')


def blocked_reason(row):
    """셀별로 검사해 서로 다른 열의 끝과 시작을 이름으로 잘못 잇지 않는다."""
    if row['blocked']:
        return f"{row.get('blocked_columns', '')} 수식·오류 확인 필요".strip()
    for key in HEADERS:
        value = str(row.get(key, ''))
        col = row.get('columns', {}).get(key, key)
        if CONTACT.search(value):
            return f'{col}열 개인정보 의심 (연락처·식별정보)'
        if PERSON.search(PROGRAMS.sub(' ', value)):
            return f'{col}열 개인정보 의심 (직함과 이름)'
    return ''


def needs_memo(row):
    return (bool(row.get('memo'))
            or any(row.get(k, '').replace(' ', '') in MEMO for k in ('action', 'priority'))
            or bool(re.search(r'신규\s*사업\s*채택|학교\s*여건|판단\s*필요', row['new'])))


def read_proposals(path):
    """연도·제목 행이 달라져도 열 제목으로 찾는다. 수식은 승인 값으로 읽지 않는다."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        cols = {}
        rows = []
        seen = set()
        for n, cells in enumerate(wb['반영목록'].iter_rows(), 1):
            values = ['' if c.value is None else str(c.value).strip() for c in cells]
            if not cols:
                titles = [re.sub(r'\s+', '', v) for v in values]
                if '번호' not in titles or '중요도' not in titles:
                    continue
                for key, pattern in HEADERS.items():
                    hits = [i for i, t in enumerate(titles) if re.fullmatch(pattern, t)]
                    if not hits and key in ('owner', 'action', 'memo', 'sec', 'top',
                                            'table_path', 'row', 'col'):
                        continue
                    if len(hits) != 1:
                        raise ValueError(f'반영목록 {n}행의 열 이름 확인 ({pattern})')
                    cols[key] = hits[0]
                continue
            row = {k: values[i] if i < len(values) else '' for k, i in cols.items()}
            if not any(row.values()):
                continue
            if not row['id'].isdigit() or row['id'] in seen:
                raise ValueError(f'반영목록 {n}행의 번호 누락·중복 또는 숫자가 아닌 값')
            seen.add(row['id'])
            row['columns'] = {k: openpyxl.utils.get_column_letter(i+1) for k, i in cols.items()}
            blocked = [openpyxl.utils.get_column_letter(i+1)+'열' for i in cols.values()
                       if i < len(cells) and cells[i].data_type in ('f', 'e')]
            row['blocked'] = bool(blocked)
            row['blocked_columns'] = ', '.join(blocked)
            rows.append(row)
        if not cols:
            raise ValueError('반영목록의 열 제목을 찾지 못했습니다.')
        return rows
    finally:
        wb.close()


def _key(text):
    # 장 번호의 Ⅴ와 V를 함께 찾는다. 본문과 요청 문장은 변환하지 않는다.
    return re.sub(r'\s*-\s*', '-', unicodedata.normalize('NFKC', text.strip().replace('ㆍ', '·')))


def _aliases(depts):
    names = {}
    for d in depts:
        for label in [d['name'], *d.get('aliases', [])]:
            k = _key(label)
            if not k or names.setdefault(k, d['name']) != d['name']:
                raise ValueError('부서 이름 또는 별칭이 비어 있거나 겹칩니다.')
    return names


def _owners(row, names):
    """담당 열이 있으면 우선한다. 없을 때만 위치의 장·절 또는 부서명을 읽는다."""
    if row.get('owner'):
        key = _key(row['owner'])
        # 한 부서 안의 공백·가운뎃점 변형도 배포 직전 범위 대조에 사용한다.
        def resolve(label):
            if label in names:
                return names[label]
            target = name_key(label)
            matches = {v for k, v in names.items() if name_key(k) == target}
            return matches.pop() if len(matches) == 1 else None

        if key in names:
            return {names[key]}
        owners = {resolve(_key(t)) for t in re.split(r'[,、/;\n]', key)}
        return owners if None not in owners else set()
    place = _key(row['location'])
    found = set()
    chapters = {k.split('-')[0] for k in names if re.fullmatch(r'[IVX0-9]+-\d+', k)}
    # 절 범위, 여러 절의 나열, 다른 장과 함께 적힌 위치를 구별한다.
    for m in re.finditer(r'(?<!\w)([IVX0-9]+)-(\d+)((?:\s*[~∼·]\s*(?:\1-)?\d+)*)', place):
        chapter, first, more = m.groups()
        if chapter not in chapters:
            continue
        nums = [int(first)]
        for sign, end in re.findall(r'([~∼·])\s*(\d+)', more.replace(chapter + '-', '')):
            last = int(end)
            if sign == '·':
                nums.append(last)
            elif not 0 < last - nums[-1] <= len(names):
                return set()
            else:
                nums.extend(range(nums[-1] + 1, last + 1))
        for num in nums:
            k = f'{chapter}-{num}'
            if k not in names:
                return set()
            found.add(names[k])
    named = {name for k, name in names.items()
             if not re.fullmatch(r'[IVX0-9]+-\d+', k)
             and re.search(r'(?<!\w)' + re.escape(k) + r'(?!\w)', place)}
    if found and not named.issubset(found):
        return set()
    return found or named


def _simple(row, edit):
    """제안 문장 전체를 재현하는 단 한 번의 단순 치환만 허용한다."""
    old, new = edit['old'], edit['new']
    shape = {
        '연도': r'20\d{2}(?:학?년도?)?',
        '번호': r'(?:제\s*\d+호|(?:제\s*)?\d+(?:[-.]\d+){1,3}호?)',
        '정책명': r'[가-힣A-Za-z0-9][가-힣A-Za-z0-9 ·ㆍ()\-]{1,39}',
    }.get(edit['kind'])
    if not shape or old == new or not all(isinstance(v, str) and re.fullmatch(shape, v)
                                         for v in (old, new)):
        return False
    if edit['kind'] == '정책명' and any(not re.search('[가-힣A-Za-z]', v)
                                 or v.endswith(('다', '함', '임')) for v in (old, new)):
        return False
    return row['old'].count(old) == 1 and row['old'].replace(old, new) == row['new']


def _apply(row, edit, sections, depts, owners):
    if row['priority'] != '필수' or row['decision'] not in APPROVED:
        return '승인한 필수 항목만 자동 반영'
    if not _simple(row, edit):
        return '제안과 치환 규칙 대조 필요'
    sec, i = edit['sec'], edit['top']
    scope = {d['name'] for d in depts for r in spans(d)
             if r['sec'] == sec and r['start'] <= i < r['end']}
    if scope != owners or len(owners) > 1:
        return '담당 범위와 교체 위치 대조 필요'
    tops = sections[sec].findall(P + 'p') if sec in sections else []
    if not 0 <= i < len(tops):
        return '교체 위치 확인 필요'
    # 중첩 표 안에서도 같은 문구가 반복되면 자동 교체하지 않는다.
    top = tops[i]
    target = row['old']
    if ''.join(top.itertext()).count(target) != 1:
        return '현재 문장 누락 또는 중복'
    for node in top.iter(P + 't'):
        slot = next((s for s in text_slots(node) if s and target in s.text), None)
        if slot is None:
            continue
        if any(a.tag in EXCLUDED for a in node.iterancestors()):
            return '글상자·머리말·꼬리말·메모 확인 필요'
        para = next(node.iterancestors(P + 'p'))
        if edit['kind'] != '정책명':
            # 예를 들어 1-1을 고칠 때 11-1과 1-1-2 안의 일부는 건드리지 않는다.
            text = ''.join(para.itertext())
            pos = text.index(target) + target.index(edit['old'])
            before, after = text[:pos], text[pos + len(edit['old']):]
            if re.search(r'\d[-.]?$', before) or re.match(r'[-.]?\d', after):
                return '붙어 있는 숫자 또는 날짜 확인 필요'
        setattr(slot.node, slot.attr, slot.text.replace(target, row['new'], 1))
        clear_lines(para)
        return ''
    return '글자 조각 또는 칸에 걸친 문장 확인 필요'


def _infer(row, owners, depts, sections):
    """한 부서에서 한 번만 나오는 학년도 또는 과제 번호의 단독 변경을 찾는다."""
    if len(owners) != 1 or row['priority'] != '필수' or row['decision'] not in APPROVED:
        return None
    before, after = row['old'], row['new']
    if re.search(r'확인|검토|예정|조건|실적|인용|연혁|설문|시행일|[가-힣]월\s*\d+일', before+after):
        return None
    for kind, pattern in [('연도', r'(?<!\d)20\d{2}학년도'),
                          ('번호', r'(?:정책|과제)\s*(\d+(?:-\d+){1,2})(?![-\d])')]:
        a, b = re.findall(pattern, before), re.findall(pattern, after)
        if len(a) != 1 or len(b) != 1 or a == b or before.replace(a[0], b[0], 1) != after:
            continue
        d = next(d for d in depts if d['name'] in owners)
        hits = []
        for r in spans(d):
            sec = r['sec']
            if sec not in sections:
                return None
            nodes = sections[sec].findall(P+'p')
            hits.extend((sec, i) for i in range(r['start'], r['end'])
                        if before in ''.join(nodes[i].itertext()))
        if len(hits) == 1:
            return dict(kind=kind, old=a[0], new=b[0], sec=hits[0][0], top=hits[0][1])
    return None


def prepare(xlsx, cfg, sections, mode):
    """미승인 포함 여부는 요청에만 적용한다. 미승인 문구는 어느 방식에서도 바꾸지 않는다."""
    if mode not in ('approved', 'all'):
        raise ValueError('요청 방식은 approved 또는 all입니다.')
    rows = read_proposals(xlsx)
    depts = cfg['departments']
    names = _aliases(depts)
    buckets = {d['name']: [] for d in depts}
    overrides = cfg.get('assignments', {})
    edits = {str(e['id']): e for e in cfg.get('replacements', [])}
    if edits and cfg.get('confirmed') is not True:
        raise ValueError('자동 반영 전에 부서 설정을 확인해 주세요.')
    if len(edits) != len(cfg.get('replacements', [])):
        raise ValueError('같은 번호에 교체 규칙이 여러 개입니다.')
    if (set(overrides) | set(edits)) - {r['id'] for r in rows}:
        raise ValueError('설정과 반영목록의 번호가 다릅니다.')
    if any(not isinstance(v, list) or not set(v) <= buckets.keys() for v in overrides.values()):
        raise ValueError('assignments 값은 등록된 부서명의 배열이어야 합니다.')

    log = []
    for row in rows:
        num = row['id']
        owners = set(overrides[num]) if num in overrides else _owners(row, names)
        rec = dict(id=num, status='부장 검토', departments=[d for d in buckets if d in owners],
                   reason='')
        log.append(rec)
        item = {k: row[k] for k in ('id', 'location', 'old', 'new', 'basis', 'priority')}
        if reason := blocked_reason(row):
            rec['reason'] = reason
            continue
        if mode == 'approved' and row['decision'] not in APPROVED:
            rec.update(status='승인 대기', reason='확인 칸 미승인')
            continue
        memo = needs_memo(row)
        cell = any(row.get(k) for k in ('table_path', 'row', 'col'))
        e = None if memo else edits.get(num)
        if cell:
            e = None
            rec['reason'] = '셀 좌표 반영은 apply_changes.py로 처리하세요.'
        elif (not memo and not e and cfg.get('confirmed') is True and cfg.get('auto_detect', True) is True
                and not re.search(r'인용|실적|연혁|실태|설문|부록|학칙|규정|확인', row['location'])):
            e = _infer(row, owners, depts, sections)
        if e:
            rec['reason'] = _apply(row, e, sections, depts, owners)
            if not rec['reason']:
                rec.update(status='자동 반영', reason=f"{e['kind']} 교체 (섹션 {e['sec']}, 문단 {e['top']})")
                continue
        if not owners:
            rec['reason'] = rec['reason'] or '공통 영역 또는 담당 확인 필요'
            continue
        rec.update(status='요청', reason=rec['reason'] or '부서 검토')
        for name in owners:
            buckets[name].append(item)
    return buckets, log
