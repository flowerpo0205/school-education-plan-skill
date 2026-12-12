"""01~06 프로젝트의 파일명과 학사일정 시트명으로 준비 자료를 찾고 단계별 질문을 출력한다."""
import argparse
from pathlib import Path
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
import zlib


KINDS = {
    'plan': '작년 교육계획', 'calendar': '학사일정', 'hours': '시수 편제',
    'evaluation': '학교평가 결과', 'policy': '교육청 주요업무계획 PDF',
    'departments': '부서 목록·업무분장표', 'reference': '참고 자료',
}

# 한 파일에 두 자료가 있을 수 있지만 일정표만으로 시수까지 준비됐다고 보지 않는다.
CHECKLIST = (
    (('plan',), (0, 1), 'HWPX/HWP, 필수', '사본을 받을 때까지 문서 편집 보류'),
    (('calendar', 'hours'), (2, 7), '학사일정 계산기 엑셀, 수업일수·시수표 등', '해당 표 유지 후 대기'),
    (('evaluation',), (2, 7), '평가서, 설문 요약, 교내 보고자료', '관련 표·문단 유지 후 대기'),
    (('policy',), (3,), '', '근거 대조와 제안 보류'),
    (('departments',), (5,), '', '차례·본문으로 제안하고 담당 확인'),
    (('reference',), (3,), '다른 교사 반영자료 등, 선택', '생략 가능'),
)

# 각 단계에서 앞선 작업의 산출물도 다시 확인한다. 파일명만으로 승인 여부는 알 수 없다.
PREREQUISITES = {
    1: ('작업본',), 2: ('작업본',), 3: ('작업본',), 4: ('작업본', '반영목록'),
    5: ('작업본', '변경목록'), 6: ('작업본', '배포기록', '부서 회신'),
    7: ('수합본 또는 최종본',),
}
FORMATS = {'.hwpx', '.hwp', '.pdf', '.xlsx', '.xls', '.xlsm', '.json', '.csv',
           '.txt', '.md', '.docx', '.pptx', '.ods'}
HOURS = re.compile(r'시수|편제|시간배당')


def _files(project):
    """프로젝트 직속 파일과 번호 폴더만 조사한다. 링크와 임시 파일은 건너뛴다."""
    for child in project.iterdir():
        if child.is_symlink() or child.name.startswith(('.', '~')):
            continue
        if child.is_file():
            yield '루트', child
        elif re.match(r'0[1-6](?!\d)', child.name) and child.is_dir():
            for path in child.rglob('*'):
                if (path.is_file() and not path.is_symlink()
                        and not any(s.startswith(('.', '~')) for s in path.relative_to(child).parts)):
                    yield child.name[:2], path


def _compact(text):
    return re.sub(r'[\W_]+', '', unicodedata.normalize('NFC', text)).lower()


def _has_hours_sheet(path):
    """학사일정 엑셀의 시트명만 읽는다. 읽을 수 없으면 시수 자료를 따로 묻는다."""
    try:
        with zipfile.ZipFile(path) as book:
            info = book.getinfo('xl/workbook.xml')
            if info.file_size > 2 * 1024 * 1024:
                return False
            root = ET.fromstring(book.read(info))
        return any(HOURS.search(_compact(sheet.get('name', '')))
                   for sheet in root.findall('./{*}sheets/{*}sheet'))
    except (OSError, EOFError, RuntimeError, LookupError, ValueError, zipfile.BadZipFile,
            zlib.error, ET.ParseError):
        return False


def _classify(folder, name, ext):
    if re.search(r'학사일정|학사력|학사달력|수업일수|학사계획', name):
        yield 'calendar'
    if HOURS.search(name):
        yield 'hours'
    if (re.search(r'학교평가|평가서|설문(요약|결과|분석)|교내보고자료', name)
            or folder == '04' and re.search(r'평가|설문|보고', name)):
        yield 'evaluation'
    if ext == '.pdf' and re.search(r'주요업무|교육청업무계획', name):
        yield 'policy'
    if re.search(r'부서(명|목록|현황|일람)|업무분장|교무분장|업무분담표|^departments$', name):
        yield 'departments'
    if re.search(r'참고|반영자료|다른교사', name):
        yield 'reference'


def scan_inputs(project):
    """키별 후보의 상대경로를 반환한다. 본문이나 표 내용은 열지 않는다."""
    found = {key: [] for key in KINDS}
    for folder, path in _files(project):
        ext = path.suffix.lower()
        if ext not in FORMATS:
            continue
        relative = path.relative_to(project)
        name = _compact(path.stem)
        if folder == '02':
            # 작업본의 이름에 '학사일정' 등이 있어도 별도 자료로 세지 않는다.
            if ext == '.hwpx':
                found.setdefault('작업본', []).append(relative)
                continue
            if ext == '.xlsx':
                for label in ('반영목록', '변경목록'):
                    if label in name:
                        found.setdefault(label, []).append(relative)
        if folder == '05':
            if any(part.startswith('시험') or '추가안내' in _compact(part)
                   for part in relative.parts[1:]):
                continue
            if path.name == '배포기록.json':
                found.setdefault('배포기록', []).append(relative)
            if ext == '.hwpx' and ('회신' in relative.parts or name.endswith('회신')):
                found.setdefault('부서 회신', []).append(relative)
            if {'배포', '회신'}.intersection(relative.parts) or name.endswith('회신'):
                continue
            if ext == '.hwpx' and '수합본' in name:
                found.setdefault('수합본 또는 최종본', []).append(relative)
                continue
        if folder == '06':
            if ext == '.hwpx':
                found.setdefault('수합본 또는 최종본', []).append(relative)
            continue
        if folder in ('02', '05') and ext in ('.hwpx', '.hwp', '.pdf') and re.search(r'v\d+', name):
            continue
        if ext == '.json' and re.search(r'(수정|반영|교체|적용)(안|값)?$', name):
            continue
        if (name.endswith(('확인', '검사', '위치', '판단재료'))
                or '변경목록' in name or '반영목록' in name or '부서범위' in name):
            continue
        kinds = list(_classify(folder, name, ext))
        if ('calendar' in kinds and 'hours' not in kinds and ext in ('.xlsx', '.xlsm')
                and _has_hours_sheet(path)):
            kinds.append('hours')
        if not kinds and ext in ('.hwpx', '.hwp') and '주요업무' not in name and (
                folder == '01' or folder == '루트' and re.search(r'교육계획|학교교육과정|작년|지난해', name)):
            kinds.append('plan')
        for kind in kinds:
            found[kind].append(relative)
    return found


def _status(paths):
    if not paths:
        return '없음'
    folders = sorted({p.parts[0][:2] if len(p.parts) > 1 else '루트' for p in paths})
    return f'있음({", ".join(folders)} · {len(paths)}건)'


def checklist(project, stage):
    """표와 질문을 만든다. 대기 목록은 읽기만 하며, 찾은 파일로 자동 해제하지 않는다."""
    found = scan_inputs(project)
    pending = []
    if (project / '대기목록.json').exists() or stage == 7:
        from resume_pending import open_items, pending_summary
        pending = open_items(project)

    lines = [f'## {stage}단계 준비 자료 점검표',
             '파일명과 읽을 수 있는 학사일정 엑셀의 시트명으로 찾은 후보입니다. 연도·내용·확정 여부를 확인해 주세요.',
             '', '| 자료 | 쓰는 단계 | 확인 결과 | 없을 때 처리 |', '|---|---|---|---|']
    missing = []
    for keys, stages, note, action in CHECKLIST:
        if stage and stage not in stages:
            continue
        if stage == 1 and found.get('작업본'):
            continue
        label = '·'.join(KINDS[key] for key in keys)
        if note:
            label += f'({note})'
        when = '·'.join(map(str, stages)) + '단계'
        states = [_status(found[key]) for key in keys]
        if len(keys) > 1:
            states = [f'{KINDS[key]} {state}' for key, state in zip(keys, states)]
        lines.append(f'| {label} | {when} | {" / ".join(states)} | {action} |')
        missing.extend(KINDS[key] for key in keys if not found[key])
    for label in PREREQUISITES.get(stage, ()):
        paths = found.get(label, [])
        if stage == 1 and not paths:
            continue
        lines.append(f'| {label} | {stage}단계 | {_status(paths)} | 경로·진행 단계 확인 |')
        if not paths:
            missing.append(label)

    lines.append('')
    if stage == 7:
        lines.extend([pending_summary(project), '학사일정·시수 편제·학교평가에서 빠진 항목이 없는지도 확인해 주세요.'])
        if pending:
            missing_kinds = [KINDS[k] for k in KINDS if not found[k] and any(
                item['kind'] == k and item.get('status', '자료 대기') == '자료 대기' for item in pending)]
            if missing_kinds:
                lines.append(f"마감 전에 {', '.join(missing_kinds)} 자료를 보내 주세요.")
            lines.append('마감 전에 받은 자료의 반영 여부와 수합·검사 결과를 확인해 주세요.')
    elif any(found.get(item['kind']) and item.get('status', '자료 대기') == '자료 대기'
             for item in pending):
        lines.append('대기 중인 자료 후보가 있습니다. 채울 위치와 내용을 확인하고 지금 반영할까요?')
    if missing:
        lines.append(f'빠진 자료({", ".join(missing)})를 지금 넣을까요, 나중에?')
        if KINDS['plan'] in missing:
            lines.append('작년 교육계획 HWPX/HWP 사본을 받은 뒤 문서 편집을 시작합니다.')
        lines.append('나중에 넣을 자료는 기존 표·문단을 유지하고 채울 위치와 함께 대기 목록에 기록합니다.')
    elif stage == 0:
        lines.append('찾은 자료로 시작할까요? 나중에 넣을 자료가 있으면 알려 주세요.')
    blocked = (stage == 0 and not found['plan']) or (stage == 7 and bool(pending))
    return '\n'.join(lines), int(blocked)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('project', type=Path, metavar='프로젝트')
    parser.add_argument('--stage', type=int, choices=range(8), default=0, help='시작할 단계(기본 0)')
    args = parser.parse_args(argv)
    if not args.project.is_dir():
        parser.error('학교 프로젝트 폴더를 지정하세요.')
    try:
        report, code = checklist(args.project, args.stage)
    except (OSError, ValueError) as exc:
        print(f'프로젝트 폴더와 대기목록.json을 확인하세요. ({type(exc).__name__})', file=sys.stderr)
        return 2
    print(report)
    return code


if __name__ == '__main__':
    raise SystemExit(main())
