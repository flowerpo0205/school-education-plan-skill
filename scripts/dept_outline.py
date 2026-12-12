"""판단재료와 빈 선택표를 만들고 교사가 확정한 F열로만 범위를 미리 본다."""
import argparse
from bisect import bisect_right
from collections import Counter, defaultdict
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import zipfile

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from dept_detect import compact
from dept_evidence import evidence_path, evidence_rows, markdown
from dept_hwpx import HEAD, P, dump, load, read_sections, sha, xml
from dept_ranges import spans, validate
from dept_selection import (COLUMNS, CONFIDENCE, SHEET, STOP, V4_COLUMNS, VERSION,
                            canonical, fingerprint, read_marks, review, roster_names)
from dept_separate import candidate_lines
from hwp_com import check_outputs


def layout_pages(sections):
    """쪽 나눔과 직속 줄 높이의 되감김만 센다. 표·글상자 안의 줄은 따로 세지 않는다."""
    page, previous = 0, None
    for sec, root in sorted(sections.items()):
        for top, p in enumerate(root.iterchildren(P+'p')):
            lines = [int(n.get('vertpos')) for n in p.findall(P+'linesegarray/'+P+'lineseg')
                     if n.get('vertpos') is not None]
            if top == 0 or p.get('pageBreak') == '1':
                page += 1
                previous = None
            elif lines and previous is not None and lines[0] < previous:
                page += 1
            yield (sec, top), page
            if lines:
                page += sum(b < a for a, b in zip(lines, lines[1:]))
                previous = lines[-1]


def page_index(sections, rows, pages):
    """실제 쪽에서 고유하게 찾은 표제 사이만 줄 정보로 추정한다."""
    estimates = dict(layout_pages(sections))
    hits = defaultdict(set)
    if pages is not None:
        pages = [compact(p) for p in pages]
        if not any(pages):
            raise ValueError('쪽별 글이 없습니다. 같은 판의 글자 PDF 또는 한글로 다시 시도하세요.')
        for r in rows:
            key = compact(r['title'])
            if len(key) < 3 or key.startswith('['):
                continue
            found = [n for n, text in enumerate(pages, 1) if key in text]
            if len(found) == 1:
                hits[r['sec'], r['top']].add(found[0])
    anchors = {}
    last = 0
    for pos, values in sorted(hits.items()):
        if len(values) == 1 and min(values) >= last:
            last = anchors[pos] = min(values)
    if pages and not anchors:
        raise ValueError('같은 쪽에서 확인한 제목이 없습니다. PDF 판본 또는 한글 쪽 출력을 확인하세요.')
    limit = len(pages) if pages else max(estimates.values(), default=1)
    next_page, ceilings = limit, {}
    for pos in reversed(estimates):
        next_page = anchors.get(pos, next_page)
        ceilings[pos] = next_page
    # 확인된 쪽이 XML 추정보다 늦게 시작하면 뒤의 추정값에도 그 차이를 반영한다.
    offset, last, starts = 0, 0, []
    for pos, est in estimates.items():
        if pos in anchors:
            offset = anchors[pos] - est
        page = max(last, min(ceilings[pos], est + offset))
        if page != last:
            starts.append([*pos, page])
            last = page
    return starts, limit, anchors


def page_at(starts, sec, top):
    index = bisect_right(starts, [sec, top, float('inf')]) - 1
    return starts[index][2]


def write_outline(src, dest, names=None, pages=None, origin='한글', *, use_dictionary=True):
    evidence = evidence_path(dest)
    check_outputs([dest, evidence])
    if isinstance(names, list) and any(isinstance(d, dict) and 'variant_counts' in d for d in names):
        raise ValueError('--names에는 공개 사전 대신 해당 학교의 부서 목록을 지정하세요.')
    if src.suffix.lower() == '.pdf':
        if pages is not None:
            raise ValueError('PDF 자체가 쪽 기준입니다. 별도 쪽 대조는 HWPX에만 사용하세요.')
        from dept_pdf import pdf_evidence
        rows, paragraphs, locations, info = pdf_evidence(src, names, use_dictionary=use_dictionary)
        roster = [dict(name=d['name'], aliases=d.get('aliases', [])) for d in names or []]
        roster_names(roster)
        metadata = dict(format=VERSION, source_sha256=sha(src), roster=roster,
                        use_dictionary=use_dictionary, **info)
        return _save_outline(dest, rows, paragraphs, locations, metadata, locations, {})
    with zipfile.ZipFile(src) as z:
        sections = read_sections(z)
        rows, paragraphs = evidence_rows(sections, xml(z, HEAD), names, use_dictionary=use_dictionary)
    if not rows:
        raise ValueError('문단이 없습니다. 작업본을 확인하세요.')
    starts, total, anchors = page_index(sections, rows, pages)
    page_numbers = {pos: page_at(starts, *pos) for pos in paragraphs}
    roster = [dict(name=d['name'], aliases=d.get('aliases', [])) for d in names or []]
    source = origin if pages is not None else 'XML 추정'
    roster_names(roster)
    metadata = dict(format=VERSION, source_sha256=sha(src), roster=roster, page_starts=starts,
                    page_count=total, page_source=source)
    metadata['use_dictionary'] = use_dictionary
    positions = {(r['sec'], r['top']) for r in rows}
    cuts = {(s, i): list(candidate_lines(p)) for s, root in sections.items()
            for i, p in enumerate(root.iterchildren(P+'p')) if (s, i) in positions}
    _save_outline(dest, rows, paragraphs, page_numbers, metadata, anchors, cuts)


def _save_outline(dest, rows, paragraphs, page_numbers, metadata, anchors, cuts):
    source = metadata['page_source']
    pdf = metadata.get('pdf_only')
    evidence = evidence_path(dest)
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    ws.append(COLUMNS)
    if pdf:
        ws['D1'] = 'PDF 쪽/줄(0부터)'
    for i, width in enumerate([8, 38, 8, 19, 22, 22, 52, 12, 36, 13, 13], 1):
        ws.column_dimensions[get_column_letter(i)].width = width
        cell = ws.cell(1, i)
        cell.fill = PatternFill('solid', fgColor='08745C' if i == 6 else '213F5B')
        cell.font = Font(color='FFFFFF', bold=True)
    ws.row_dimensions[1].height = 25
    ws.freeze_panes = 'C2'
    levels = DataValidation(type='list', formula1='"' + ','.join(CONFIDENCE) + '"',
                            allow_blank=True, showErrorMessage=True, error='높음, 중간, 낮음 중 선택하세요.')
    ws.add_data_validation(levels)
    for col in 'HJK':
        levels.add(f'{col}2:{col}{len(rows)+1}')
    counts = Counter((r['sec'], r['top']) for r in rows)
    fixed = []
    for n, r in enumerate(rows, 1):
        pos = r['sec'], r['top']
        notes = [r['source'] + r.get('style_note', ''),
                 'PDF 검토 전용' if pdf else source+' 대조' if pos in anchors else '쪽 추정']
        if counts[pos] > 1:
            notes.append('같은 문단 전체 포함 · 한 행만 표시')
        if cuts.get(pos):
            notes.append('간지 분리 후보 줄(0부터) ' + ', '.join(map(str, cuts[pos])))
        r['note'] = ' · '.join(notes)
        fixed.append([n, r['title'], page_numbers[pos], '%d/%d' % pos])
        ws.append([*fixed[-1], None, None, None, None, r['note'], None, None])
        for column in range(1, len(COLUMNS)+1):
            cell = ws.cell(n+1, column)
            if isinstance(cell.value, str):
                cell.data_type = 's'
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        ws.cell(n+1, 6).fill = PatternFill('solid', fgColor='D7F5EA')
        for column in (5, 7, 8, 10, 11):
            ws.cell(n+1, column).fill = PatternFill('solid', fgColor='FFF0BD')
    ws.auto_filter.ref = ws.dimensions
    guide = wb.create_sheet('작성 안내')
    guide.column_dimensions['A'].width = 106
    if pdf:
        guide.append(['PDF 검토 전용입니다. C열은 표지부터 1쪽, D열은 물리 쪽/추출 줄(각각 0부터)입니다.'])
        guide.append(['반영·분할하려면 같은 판의 HWPX에서 선택표를 새로 만들고 시작 위치를 다시 확인하세요.'])
    for line in (f'AI는 {evidence.name}의 차례와 각 제목 뒤 본문을 먼저 읽으세요. 번호는 A열과 같습니다.',
                 '같은 부서가 이어지면 처음 한 행에만 E열 후보 부서, G열 근거(쪽·제목·업무)를 씁니다. 개인명은 빼세요.',
                 'J열 소속 확신과 K열 시작 확신을 따로 적고 H열에는 둘 중 낮은 등급(높음·중간·낮음)을 씁니다.',
                 '끝도 같은 방식입니다. J는 공통 자료인지, K는 앞 구간에서 처음 뺄 위치가 맞는지 판단합니다.',
                 '교사는 H열 중간·낮음만 필터로 확인하고 초록색 F열에 부서명, 끝 또는 유지를 씁니다.',
                 'K열 시작 확신과 H열이 모두 높음인 행만 교사의 일괄 승인 후 빈 F열에 옮깁니다.',
                 'F열만 범위를 정합니다. 유지는 새 경계를 거절합니다. 후보 없는 빈 행과 같이 앞 구간이 이어집니다.',
                 '공통 부분이나 부록의 첫 행에 끝을 쓰면 그 행부터 빠집니다. 빠진 시작은 F열에 직접 추가하세요.',
                 '다른 부서나 끝 뒤에 돌아오면 학교 목록의 같은 이름을 적으세요. 마지막 부서는 끝 표시가 없으면 문서 끝까지 포함합니다.',
                 '쪽은 표지부터 1, 구역/문단은 0부터 셉니다. 쪽 추정 표시는 한글에서 확인하세요.',
                 '같은 위치의 제목은 함께 나뉩니다. 그림만 있는 앞 문단도 필요하면 그 행에서 시작하세요.',
                 '행을 지우거나 정렬하지 마세요. 필터를 풀고 미리보기에서 빠진 부서와 범위를 확인하세요.'):
        if not pdf or not line.startswith(('쪽은', '같은 위치', 'K열', 'F열만', '행을 지우거나')):
            guide.append([line])
    internal = wb.create_sheet('기준')
    internal.sheet_state = 'hidden'
    internal.append([VERSION, fingerprint(fixed, metadata)])
    # 큰 문서에서도 한 셀의 글자 수 제한을 넘지 않게 나눈다.
    raw = json.dumps(metadata, ensure_ascii=False)
    for i in range(0, len(raw), 16000):
        internal.append([raw[i:i+16000]])
        internal.cell(internal.max_row, 1).data_type = 's'
    try:
        material = markdown(rows, paragraphs, page_numbers, metadata)
        with dest.open('xb') as output:
            wb.save(output)
        with evidence.open('x', encoding='utf-8') as output:
            output.write(material)
    finally:
        wb.close()
    estimate = 0 if pdf else len(counts)-len(anchors)
    print(f'{dest.name} · {len(rows)}행 · {source} · 쪽 추정 {estimate}곳.')
    print(f'AI가 {evidence.name} 파일을 읽고 E·G·H·J·K열에 제안하면 교사가 F열로 확정하세요.')


def selected_ranges(marks, sections, roster):
    """두 표시 사이를 원문 좌표 [시작, 끝)로 펼친다. 부서명이 같으면 한 묶음에 붙인다."""
    sizes = {s: len(root.findall(P+'p')) for s, root in sorted(sections.items())}
    groups = defaultdict(list)
    aliases = {d['name']: d.get('aliases', []) for d in roster}
    names = roster_names(roster)
    for i, ((sec, start), name) in enumerate(marks):
        if i and (sec, start) <= marks[i-1][0]:
            raise ValueError(f'{sec}/{start}의 표시가 겹칩니다. 같은 문단에는 한 번만 표시하세요.')
        if name == STOP:
            if i == 0 or marks[i-1][1] == STOP:
                raise ValueError(f'{sec}/{start}의 끝 앞에 시작 부서가 없습니다.')
            continue
        name = canonical(name, names)
        end_sec, end = marks[i+1][0] if i+1 < len(marks) else (max(sizes), sizes[max(sizes)])
        for s, length in sizes.items():
            if sec <= s <= end_sec:
                lo, hi = (start if s == sec else 0), (end if s == end_sec else length)
                if lo < hi:
                    parts = groups[name]
                    if parts and parts[-1]['sec'] == s and parts[-1]['end'] == lo:
                        parts[-1]['end'] = hi
                    else:
                        parts.append(dict(sec=s, start=lo, end=hi))
    return [dict(name=name, aliases=aliases.get(name, []),
                 **(parts[0] if len(parts) == 1 else dict(ranges=parts)))
            for name, parts in groups.items()]


def configuration(src, path, sections):
    if path.suffix.lower() == '.xlsx':
        cfg, marks = read_marks(path)
    elif path.suffix.lower() == '.json':
        cfg = load(path)
    else:
        raise ValueError('부서범위_고르기.xlsx 또는 확인한 범위 JSON을 지정하세요.')
    if not isinstance(cfg, dict) or sha(src) != cfg.get('source_sha256'):
        raise ValueError('선택표와 작업본이 다릅니다. 해당 판에서 선택표를 다시 만드세요.')
    if path.suffix.lower() == '.xlsx':
        cfg.update(confirmed=False, deadline='', reference_tables=[],
                   departments=selected_ranges(marks, sections, cfg['roster']))
    validate(cfg, sections)
    return cfg


def preview(cfg, sections):
    """문단 겹침 검사는 validate에서 마쳤다. 쪽이 겹치면 중간 분할일 수 있다."""
    paras = {s: root.findall(P+'p') for s, root in sorted(sections.items())}
    starts = cfg.get('page_starts') or [[*pos, p] for pos, p in layout_pages(sections)]
    total = cfg.get('page_count', starts[-1][2])
    assigned = defaultdict(list)
    parts = {}
    print('부서 | 쪽 범위(초안) | 구역/시작:끝(제외) | 표 수 ·', cfg.get('page_source', 'XML 추정'))
    for d in cfg['departments']:
        entries = parts[d['name']+'.hwpx'] = []
        for span in spans(d):
            sec, lo, hi = (span[k] for k in ('sec', 'start', 'end'))
            assigned[sec].append((lo, hi))
            first = page_at(starts, sec, lo)
            last = page_at(starts, sec, hi-1)
            if hi < len(paras[sec]):
                after = page_at(starts, sec, hi)
            elif sec == max(paras):
                after = total + 1
            else:
                after = page_at(starts, sec+1, 0)
            last = max(last, after-1)
            count = sum(1 for p in paras[sec][lo:hi] for _ in p.iter(P+'tbl'))
            entries.append([first, last, count])
            print(f"{d['name']} | {first}~{last} | {sec}/{lo}:{hi} | {count}")
            tail = paras[sec][hi-1]
            if (hi < len(paras[sec]) and hi > lo + 1 and last > page_at(starts, sec, hi-2)
                    and not any(n.tag not in {P+'p', P+'run', P+'t', P+'linesegarray', P+'lineseg'}
                                or (n.text or '').strip() for n in tail.iter())):
                print(f'주의 · {sec}/{hi-1}은 다음 쪽의 빈 문단일 수 있습니다. 끝 제외 좌표를 대조하세요.')
        print(f"  {d['name']} · 구간 {len(entries)}개 · 초안 합계 {sum(b-a+1 for a, b, _ in entries)}쪽")
    gaps = []
    for sec, ps in paras.items():
        prev = 0
        for lo, hi in sorted(assigned[sec]) + [(len(ps), len(ps))]:
            if lo > prev:
                gaps.append(f'{sec}/{prev}:{lo}')
            prev = hi
    expected = {d['name'] for d in cfg.get('roster', [])} or set(cfg.get('expected_names', []))
    actual = {d['name'] for d in cfg['departments']}
    print('문단 겹침 없음 · 빈틈(공통·제외 포함)', ', '.join(gaps) or '없음')
    if expected:
        print('미지정 부서(목록 또는 후보 기준)', ', '.join(sorted(expected - actual)) or '없음')
    else:
        print('미지정 부서 확인 불가 · 이름 목록과 후보가 없습니다. 전체 담당을 대조하세요.')
    if cfg.get('roster') and actual - expected:
        print('목록에 없는 입력명', ', '.join(sorted(actual - expected)))
    previous = 0
    for first, last, _ in sorted(item for group in parts.values() for item in group):
        if first <= previous:
            print('주의 · 쪽이 겹칩니다. 한글에서 쪽 중간 분할과 추정 쪽을 대조하세요.')
            break
        previous = last
    return parts


def hwp_outline(src, dest, names, use_dictionary=True):
    from hwp_com import hwp_session
    from hwpx_verify import check_document
    capture = {}
    with hwp_session() as h:
        h.SetMessageBoxMode(0x20000)
        result = check_document(h, src, capture=capture)
    if not result['ok'] or not any(capture['pages']):
        raise ValueError('한글의 쪽별 검사에 실패했습니다. 직전본과 대조하세요.')
    write_outline(src, dest, names, capture['pages'], use_dictionary=use_dictionary)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('src', type=Path)
    ap.add_argument('selection', type=Path, nargs='?', default=Path('부서범위_고르기.xlsx'))
    ap.add_argument('--names', type=Path, help='부서명과 별칭을 적은 JSON')
    ap.add_argument('--no-dictionary', action='store_true', help='공개 사전을 읽지 않고 판단재료 생성')
    page = ap.add_mutually_exclusive_group()
    page.add_argument('--hwp', action='store_true', help='한글에서 쪽별 본문을 읽어 대조')
    page.add_argument('--pdf', type=Path, help='같은 판 PDF로 쪽 위치 대조')
    ap.add_argument('--timeout', type=int, default=300)
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument('--review', action='store_true', help='교사 확정 전 제안과 연속 중복 검사')
    mode.add_argument('--dedupe', type=Path, metavar='사본.xlsx', help='연속 중복인 미확정 AI 제안만 비운 사본')
    mode.add_argument('--approve-high', type=Path, metavar='사본.xlsx', help='교사 일괄 승인 후 H·K 높음만 빈 F에 복사')
    mode.add_argument('--preview', action='store_true', help='표시한 엑셀 또는 범위 JSON 검사')
    ap.add_argument('--json', type=Path, help='선택한 범위 JSON 저장')
    ap.add_argument('--parts', type=Path, help='한글에서 대조할 쪽 범위 초안 JSON 저장')
    args = ap.parse_args(argv)
    path = args.selection
    if args.src.suffix.lower() == '.pdf' and (args.hwp or args.pdf or args.preview or args.approve_high):
        ap.error('PDF는 판단·검토 전용입니다. 반영·분할과 일괄 승인은 HWPX가 필요합니다.')
    if args.no_dictionary and (args.review or args.dedupe or args.approve_high or args.preview):
        ap.error('--no-dictionary는 선택표를 새로 만들 때만 사용하세요.')
    try:
        if args.review or args.dedupe or args.approve_high:
            if args.names or args.pdf or args.hwp or args.json or args.parts:
                ap.error('제안 검사·정리·일괄 승인에는 반영본과 선택표만 지정하세요.')
            return review(args.src, path, dedupe=args.dedupe, approve_high=args.approve_high)
        if args.preview:
            if args.names or args.pdf or args.hwp:
                ap.error('쪽 대조와 부서 목록은 선택표를 만들 때 지정하세요.')
            with zipfile.ZipFile(args.src) as z:
                sections = read_sections(z)
            cfg = configuration(args.src, path, sections)
            parts = preview(cfg, sections)
            if args.json:
                dump(args.json, cfg)
            if args.parts:
                dump(args.parts, parts)
                print('쪽 범위는 초안입니다. 실제 시작·끝 쪽과 표 수를 확인한 뒤 검사에 쓰세요.')
            return
        if args.json or args.parts or path.suffix.lower() != '.xlsx':
            ap.error('새 선택표는 .xlsx로 지정하세요. --json과 --parts는 --preview와 함께 씁니다.')
        names = load(args.names)['departments'] if args.names else None
        check_outputs([path, evidence_path(path)])
        if args.hwp:
            from hwp_com import publish, run_timed
            with TemporaryDirectory(dir=path.parent) as tmp:
                run_timed(hwp_outline, (args.src, Path(tmp)/path.name, names, not args.no_dictionary), args.timeout)
                publish(Path(tmp), [path, evidence_path(path)])
        elif args.pdf:
            import fitz
            with fitz.open(args.pdf) as pdf:
                write_outline(args.src, path, names, [p.get_text() for p in pdf], 'PDF',
                              use_dictionary=not args.no_dictionary)
        else:
            write_outline(args.src, path, names, use_dictionary=not args.no_dictionary)
    except FileExistsError:
        ap.error('기존 파일을 보존합니다. 새 출력 이름을 지정하세요.')
    except (KeyError, TypeError, ValueError, OSError, zipfile.BadZipFile) as exc:
        ap.error(f'{exc} 작업본과 선택표를 확인하세요.')


if __name__ == '__main__':
    main()
