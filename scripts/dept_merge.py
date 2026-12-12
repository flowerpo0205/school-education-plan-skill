# -*- coding: utf-8 -*-
"""회신의 문장과 표 셀을 배포 전 원래 자리에 수합하고 문장 대조표를 만든다.
사용: python dept_merge.py 작업본.hwpx 배포회차 새결과폴더 [--inbox 받은폴더] [--normalize]
배포회차에 추가반영.json이 있으면 회신과 대조하고 충돌한 부서의 수합을 보류한다.
"""
import argparse
from collections import Counter
import copy
from difflib import SequenceMatcher
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import zipfile

from lxml import etree as ET
from dept_hwpx import (H, HEAD, P, SECTION, clear_lines, in_memo, load, read_sections, report,
                       save_book, scope, sha, text, validate, xml)
from dept_ranges import spans
from pending_hwpx import check_section


def paragraph_parts(p):
    """글자 모양이 달라져 run이 나뉘어도 탭·줄바꿈·개체 전후를 구별한다."""
    groups = [[]]
    controls = []
    for run in p.findall(P+'run'):
        for child in run:
            if child.tag == P+'t':
                groups[-1].append((child, 'text'))
                for token in child:
                    controls.append(token.tag)
                    groups.append([(token, 'tail')])
            elif child.tag not in (P+'secPr', P+'ctrl'):
                controls.append(child.tag)
                groups.append([])
    return controls, groups


def chars(slots):
    return ''.join(getattr(node, field) or '' for node, field in slots)


def replace_text(slots, new):
    # 앞뒤 두 곳을 고쳐도 그 사이의 확정 문구와 표시 색은 배포본의 run에 남겨 둔다.
    old = chars(slots)
    if old == new:
        return
    if not slots:
        raise ValueError('빈 글자 영역에 개체 또는 문장 추가')
    if len(slots) == 1:
        node, field = slots[0]
        setattr(node, field, new)
        return
    owners = [i for i, (node, field) in enumerate(slots) for _ in (getattr(node, field) or '')]
    pieces = [[] for _ in slots]
    for action, a, b, x, y in SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        if action == 'equal':
            for i in range(a, b):
                pieces[owners[i]].append(old[i])
        elif action != 'delete':
            where = owners[min(a, len(owners)-1)] if owners else 0
            pieces[where].append(new[x:y])
    for (node, field), strings in zip(slots, pieces, strict=True):
        setattr(node, field, ''.join(strings))
    if chars(slots) != new:
        raise ValueError('수정 문장 대조 실패')


def body_paragraphs(top):
    return (p for p in top.iter(P+'p') if not in_memo(p))


def memos(top):
    return [text(n) for n in top.iter(P+'fieldBegin') if n.get('type') == 'MEMO']


def structure(root):
    # 문단을 담은 개체와 셀의 실제 순서를 확인한다. 동일한 표 개수만으로는 부족하다.
    tags = {P+k for k in ('p', 'tbl', 'tr', 'tc', 'cellAddr', 'cellSpan', 'subList',
                          'pic', 'drawText', 'header', 'footer', 'secPr', 'container')}
    for e in root.iter():
        if e.tag in tags and not in_memo(e):
            yield (e.tag, e.getparent().tag, tuple(e.get(k) for k in
                   ('rowCnt', 'colCnt', 'rowAddr', 'colAddr', 'rowSpan', 'colSpan')))


def style(p):
    return (p.get('paraPrIDRef'), p.get('styleIDRef'), p.get('pageBreak'), p.get('columnBreak'),
            tuple(run.get('charPrIDRef') for run in p.findall(P+'run')))


def colors(head):
    return {c.get('id'): c.get('textColor', '#000000').upper() for c in head.iter(H+'charPr')}


def colored_lines(top, palette):
    """셀·문단·탭 경계를 지키면서 글자마다 해당 파일의 글자색을 읽는다."""
    for p in body_paragraphs(top):
        for slots in paragraph_parts(p)[1]:
            ink = []
            for node, field in slots:
                run = next(node.iterancestors(P+'run'))
                ink.extend([palette.get(run.get('charPrIDRef', '0'))] * len(getattr(node, field) or ''))
            yield chars(slots), ink


def check_applied(item, before, after):
    # 한 표에 여러 안건이 있어도 해당 셀의 해당 문구만 대조한다.
    new, old, color = item['new'], item['old'], item['color'].upper()
    hits = [i for i, (s, _) in enumerate(before) if new and new in s]
    if len(hits) != 1:
        return '직접 확인', '직접 확인'
    i = hits[0]
    left, right = before[i][0], after[i][0]
    if left.count(new) != 1:
        return '직접 확인', '직접 확인'
    if not right:
        result = '삭제·확인'
    elif old and right == left.replace(new, old, 1):
        result = '이전 문구 복원·확인'
    elif right.count(new) == 1:
        result = '반영 유지' if left == right else '반영 문구 포함·확인'
    else:
        result = '반영 후 수정·확인'
    if not color:
        return result, '표시 없음'
    if right.count(new) != 1:
        ink = after[i][1]
        if None in ink:
            return result, '직접 확인'
        return result, '문구 변경·표시 확인' if color in ink else '표시 정리'
    start, end = left.index(new), right.index(new)
    a = before[i][1][start:start+len(new)]
    b = after[i][1][end:end+len(new)]
    if None in a or None in b or color not in a:
        return result, '직접 확인'
    if color not in b:
        return result, '표시 정리'
    if a == b:
        return result, '표시 유지'
    return result, '표시 남음·확인'


def review_reply(d, sent, got, sent_colors, reply_colors):
    # 한글에서 저장할 때 서식 번호가 바뀔 수 있다. 수합본의 색으로 회신을 판정하지 않는다.
    marks = {'#FF0000'} | {item['color'].upper() for item in d['items'] if item.get('color')}
    lines = []
    counts = []
    for root, palette in [(sent, sent_colors), (got, reply_colors)]:
        blocks = [list(colored_lines(top, palette)) for top in root]
        lines.append(blocks)
        totals = Counter(c for block in blocks for _, ink in block for c in ink)
        counts.append('확인 필요' if None in totals else str(sum(totals[c] for c in marks)))

    results = []
    legacy = None
    for item in d['items']:
        if item.get('status') not in ('반영', '메모'):
            if legacy is None:
                legacy = sentences(sent), sentences(got)
            result = check_sentence(item, *legacy)
            results.append((result, '', ''))
            continue
        i = item['top'] - d['start']
        if item['sec'] != d['sec'] or not 0 <= i < len(sent):
            raise ValueError('담당 범위 밖 변경 항목')
        if item['status'] == '반영':
            result, mark = check_applied(item, lines[0][i], lines[1][i])
            results.append((result, mark, ''))
        else:
            result = check_sentence(item, sentences([sent[i]]), sentences([got[i]]))
            prefix = f"[반영목록 {item['id']}]"
            a, b = ([s for s in memos(top) if s.startswith(prefix)] for top in (sent[i], got[i]))
            memo = '메모 유지' if len(a) == 1 and a == b else '메모 변경·삭제 확인'
            results.append((result, '', memo))
    return '→'.join(counts), results


def compare_part(src, reply, original, d):
    """한 부서 전체를 검사한 뒤에만 변경본을 돌려준다. 다른 부서와 서식 ID를 공유하지 않는다."""
    with zipfile.ZipFile(src) as z, zipfile.ZipFile(reply) as r:
        fname = 'Contents/section0.xml'
        reply_head = xml(r, HEAD)
        if ([n for n in r.namelist() if SECTION.fullmatch(n)] != [fname]
                or reply_head.get('secCnt') != '1'):
            raise ValueError('범위 밖 구역 또는 전체 문서')
        if len(r.namelist()) != len(set(r.namelist())) or r.testzip():
            raise ValueError('회신 압축 파일 오류')
        sent, got = xml(z, fname), xml(r, fname)
        if not len(got) or body_text(sent[0]) != body_text(got[0]):
            raise ValueError('다른 부서 또는 표지 변경')
        if (list(structure(sent)) != list(structure(got)) or len(original) != len(sent)
                or len(sent) != len(got) or any(p.tag != P+'p' for p in got)):
            raise ValueError('범위 또는 문단·표·그림 구조 변경')
        assets = lambda f: {n: f.getinfo(n).CRC for n in f.namelist() if n.startswith('BinData/')}
        if sorted(assets(z).values()) != sorted(assets(r).values()):
            raise ValueError('그림 또는 첨부 변경')
        header_change = z.read(HEAD) != r.read(HEAD)
        head = xml(z, HEAD)
        sent_colors, reply_colors = colors(head), colors(reply_head)
    # 정확한 원본 위치에만 쓴다. 회신 파일의 여백·머리말·필드·그림·서식 번호를 이식하지 않는다.
    updated = [copy.deepcopy(p) for p in original]
    if any(text(a) != text(b) for a, b in zip(original, sent)):
        raise ValueError('배포본과 수합 기준본 불일치')
    fmt, changed = 0, 0
    for before, after, target in zip(sent, got, updated, strict=True):
        for a, b, dest in zip(*map(body_paragraphs, (before, after, target)), strict=True):
            if style(a) != style(b):
                fmt += 1
            keys, old = paragraph_parts(a)
            other, new = paragraph_parts(b)
            if keys != other:
                raise ValueError('탭·줄바꿈 또는 개체 변경')
            if list(map(chars, old)) == list(map(chars, new)):
                continue
            if any(n.tag in (P+'header', P+'footer', P+'drawText') for n in a.iterancestors()):
                raise ValueError('머리말·꼬리말 또는 글상자 변경')
            changed += 1
            for slots, values in zip(paragraph_parts(dest)[1], new, strict=True):
                replace_text(slots, chars(values))
            clear_lines(dest, head)
    extra = []
    if header_change:
        extra.append('서식 정의 차이')
    if fmt:
        extra.append(f'문단·글자 모양 차이 {fmt}곳')
    for tag in ('pagePr', 'margin', 'cellSz', 'cellMargin', 'tc', 'tbl', 'ctrl', 'pic'):
        def attrs(root):
            return [dict(el.attrib) for el in root.iter(P+tag)]
        if attrs(sent) != attrs(got):
            extra.append('용지·표·개체 속성 차이')
            break
    marks, reviews = review_reply(d, sent, got, sent_colors, reply_colors)
    if memos(sent) != memos(got):
        extra.append('메모 차이·회신 원본 확인')
    return updated, changed, ', '.join(extra) or '동일', marks, reviews


def body_text(top):
    return [chars(slots) for p in body_paragraphs(top) for slots in paragraph_parts(p)[1]]


def sentences(paragraphs):
    return [re.sub(r'\s+', '', s) for top in paragraphs for s in body_text(top)]


def check_sentence(item, before, after):
    old, new = (re.sub(r'\s+', '', item[k]) for k in ('old', 'new'))
    if len(before) != len(after) or not old or not new or old == new:
        return '직접 확인'
    old_rows = [i for i, t in enumerate(before) if old in t]
    if len(old_rows) == 1:
        i = old_rows[0]
        if before[i].count(old) == 1 and after[i] == before[i].replace(old, new, 1):
            return '제안 일치'
        if before[i] != after[i] and new in after[i] and new not in before[i]:
            return '제안 포함·확인'
        if not after[i]:
            return '삭제·확인'
        if old in after[i]:
            return '현재 문장 유지'
    if any(new in a and new not in b for a, b in zip(after, before)):
        return '제안 포함·확인'
    return '직접 확인'


def additional_requests(batch, manifest, sections):
    """다른 회차나 부서의 지시를 잘못 적용하지 않도록 배포 당시 문서와 먼저 대조한다."""
    path = batch/'추가반영.json'
    if not path.exists():
        return {}
    data = load(path)
    if (not isinstance(data, dict) or data.get('source_sha256') != manifest['source_sha256']
            or not isinstance(data.get('items'), list)):
        raise ValueError('추가반영.json의 배포 기준본과 항목 목록을 확인하세요.')
    owners = {d['name']: spans(d) for d in manifest['departments']}
    assigned, seen = {}, set()
    for item in data['items']:
        if not isinstance(item, dict) or not isinstance(item.get('target'), dict):
            raise ValueError('추가반영 항목의 위치를 확인하세요.')
        key, name = item.get('id'), item.get('department')
        target = item['target']
        sec, top = target.get('section'), target.get('paragraph')
        if not isinstance(key, str) or not key.strip() or key in seen:
            raise ValueError('추가반영 항목 번호가 비어 있거나 중복됩니다.')
        if (not isinstance(name, str) or type(sec) is not int or type(top) is not int
                or not any(r['sec'] == sec and r['start'] <= top < r['end']
                           for r in owners.get(name, []))):
            raise ValueError(f'추가반영 {key}의 위치가 담당 부서 범위 밖입니다.')
        if check_section(sections[sec], target, item.get('edits')) != 'before':
            raise ValueError(f'추가반영 {key}의 변경 전 값이 배포 기준본과 다릅니다.')
        assigned.setdefault(name, []).append(item)
        seen.add(key)
    return assigned


def review_additions(items, updated, start):
    """기준본을 바꾸기 전에 부서 표지를 포함한 임시 구역에서 회신 내용을 검증한다."""
    part = ET.Element('section')
    part.extend(updated)
    notes = []
    for item in items:
        target = item['target']
        local = dict(target, paragraph=target['paragraph'] - start)
        try:
            state = check_section(part, local, item['edits'])
        except ValueError as exc:
            raise ValueError(f"추가반영 {item['id']} 회신 내용 충돌") from exc
        action = '수합 후 추가반영 필요' if state == 'before' else '반영 확인 필요'
        notes.append(f"{item['id']} {action}")
    return ', '.join(notes)


def merge(src, batch, out, inbox=None, normalize=False):
    manifest = load(batch/'배포기록.json')
    if manifest['source_sha256'] != sha(src):
        raise ValueError('배포 당시 작업본이 아닙니다.')
    if 'edited_sha256' in manifest:
        src = batch/'자동반영본.hwpx'
        if sha(src) != manifest['edited_sha256']:
            raise ValueError('자동 반영본이 바뀌었습니다.')
    deps = manifest['departments']
    with zipfile.ZipFile(src) as z:
        sections = read_sections(z, {part['sec'] for d in deps for part in spans(d)})
    validate(manifest, sections)
    pending = additional_requests(batch, manifest, sections)
    inbox = batch/'회신' if inbox is None else inbox
    replies = [p for p in inbox.iterdir() if p.is_file() and p.suffix.lower() == '.hwpx']
    statuses, checks, ranges = [], [], []
    if out.exists():
        raise FileExistsError('새 수합 폴더를 지정하세요.')
    for d in deps:
        name = d['name']
        additions = pending.get(name, [])
        sent = batch/'배포'/name/f'{name}.hwpx'
        if sha(sent) != d['sha256'] or d['reply'] != f'{name}_회신.hwpx':
            raise ValueError(f'{name} 배포 파일 또는 파일명 규칙 변경')
        matches = [p for p in replies if p.stem.casefold().startswith(f'{name}_회신'.casefold())]
        status, reason, fmt, changed, marks = '미회신', '', '', 0, ''
        reviews = []
        if len(matches) > 1:
            status, reason = '보류', '여러 회신 중 최종본 선택 필요'
        elif matches and matches[0].name != d['reply']:
            status, reason = '보류', '파일명 확인 필요'
        elif matches and len(spans(d)) > 1:
            status, reason = '보류', '여러 구간의 회신은 배포기록의 ranges를 보고 구역·문단별로 직접 대조하세요.'
        elif matches:
            if 'ranges' in d:
                d = dict(d, **spans(d)[0])
                d.pop('ranges')
            original = scope(sections, d)
            try:
                updated, changed, fmt, marks, reviews = compare_part(sent, matches[0], original, d)
                reason = '배포 전 서식 유지'
                if additions:
                    reason += ', ' + review_additions(additions, updated, d['start'])
            except ValueError as exc:
                status, reason, changed = '보류', str(exc), 0
            except (OSError, RuntimeError, KeyError, ET.XMLSyntaxError, zipfile.BadZipFile):
                status, reason = '보류', '압축 파일 또는 XML 오류'
            else:
                for old, new in zip(original, updated):
                    old.getparent().replace(old, new)
                status = '수합'
                if normalize and fmt != '동일':
                    ranges.extend([str(d['sec']), f"{d['start']}:{d['end']}"])
                    reason += ', 1단계 기준 재정렬'
        if additions and status != '수합':
            note = '추가반영 ' + ', '.join(item['id'] for item in additions) + ' 직접 대조 필요'
            reason = ', '.join(filter(None, [reason, note]))
        statuses.append((name, status, changed, fmt, reason, marks))
        for i, row in enumerate(d['items']):
            result = reviews[i] if status == '수합' else (status, '', '')
            checks.append((name, row['id'], row['priority'], row['location'], *result))
    unmatched = sum(not any(p.stem.casefold().startswith(f"{d['name']}_회신".casefold())
                            for d in deps) for p in replies)
    if unmatched:
        statuses.append(('미분류', '보류', '', '', f'파일명 규칙 밖 {unmatched}개. 회신 폴더 확인 필요', ''))
    out.mkdir(parents=True)
    result = out/('시험용_수합본.hwpx' if manifest['trial'] else '수합본.hwpx')
    if ranges:
        with tempfile.TemporaryDirectory(dir=out) as tmp:
            raw = Path(tmp)/'재정렬전.hwpx'
            save_book(src, raw, sections)
            subprocess.run([sys.executable, str(Path(__file__).with_name('normalize.py')),
                            str(raw), str(result), *ranges], check=True)
    else:
        save_book(src, result, sections)
    report(out/'회신현황.csv', ['부서', '상태', '수정 문단', '서식 비교', '처리 내역',
                           '표시 글자 수(배포→회신)'], statuses)
    report(out/'요청점검표.csv', ['부서', '번호', '중요도', '위치', '대조 결과', '회신 색 표시', '회신 메모'], checks)
    print(dict(Counter(r[1] for r in statuses)), dict(Counter(r[4] for r in checks)))
    return statuses, checks


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ('src', 'batch', 'out'):
        parser.add_argument(arg, type=Path)
    parser.add_argument('--inbox', type=Path, help='지정하지 않으면 배포회차 아래 회신 폴더')
    parser.add_argument('--normalize', action='store_true', help='서식 차이가 있는 수합 범위만 1단계 기준 적용')
    merge(**vars(parser.parse_args()))
