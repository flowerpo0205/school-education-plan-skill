# -*- coding: utf-8 -*-
"""교육청 반영본을 부서별 HWPX와 변경 목록, 메모, 작성 안내로 나눈다. 전송 기능 없음.
사용: python dept_split.py 반영본.hwpx 변경목록.xlsx 부서범위_고르기.xlsx 시험 --trial
정식은 --confirm --deadline YYYY-MM-DD, 입력은 확인한 범위 JSON도 허용한다.
"""
import argparse
from collections import Counter
from datetime import date
from pathlib import Path
import shutil
import zipfile

from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from dept_hwpx import (HEAD, P, dump, read_sections, report, save_book, save_part,
                       sha, single_section, xml)
from dept_outline import configuration, preview
from dept_ranges import spans
from dept_requests import _aliases, _owners, prepare


def applied_items(rows, cfg):
    """문구가 들어간 실제 구역과 최상위 문단을 기준으로 딱 한 부서에 배정한다."""
    depts = cfg['departments']
    names = _aliases(depts)
    buckets = {d['name']: [] for d in depts}
    overrides = cfg.get('assignments', {})
    if set(overrides) - {r['id'] for r in rows} or any(
            not isinstance(v, list) or not set(v) <= buckets.keys() for v in overrides.values()):
        raise ValueError('assignments의 안건 번호와 부서명을 확인하세요.')
    log = []
    for row in rows:
        num = row['id']
        rec = dict(id=num, status=row['status'], departments=[], reason=row['reason'])
        log.append(rec)
        if row['status'] not in ('반영', '메모'):
            continue
        owner = next((d['name'] for d in depts for r in spans(d) if r['sec'] == row['sec']
                      and r['start'] <= row['top'] < r['end']), None)
        if not owner:
            rec.update(status='부장 검토', reason='부서 범위 밖')
            continue
        # 메모는 한글 파일에도 있으므로 목록에서만 숨겨 배포할 수 없다.
        expected = _owners(row, names)
        if ((num in overrides and owner not in overrides[num]) or
                ((row.get('owner') or expected) and owner not in expected)):
            raise ValueError(f'{num}번의 담당 부서와 실제 문단 범위가 다릅니다. 배포 전 확인하세요.')
        rec['departments'] = [owner]
        buckets[owner].append(row)
    return buckets, log


def reference_tables(cfg, config, src, xlsx):
    """모든 부서에 복사할 공통 자료를 폴더 생성 전에 확인한다."""
    paths = cfg.get('reference_tables', [])
    if not isinstance(paths, list):
        raise ValueError('reference_tables에는 참고표 경로를 배열로 적으세요.')
    refs = {}
    for name in paths:
        if not isinstance(name, str) or Path(name).anchor:
            raise ValueError('참고표는 범위 설정 파일 기준 상대경로로 적으세요.')
        path = config.parent / name
        if (not path.is_file() or path.suffix.lower() not in ('.xlsx', '.pdf', '.hwpx')
                or path.samefile(src) or path.samefile(xlsx) or path.name.casefold() in refs):
            raise ValueError('참고표 파일의 형식·중복 여부와 경로를 확인하세요. 전체 작업본과 목록은 첨부할 수 없습니다.')
        refs[path.name.casefold()] = path
    return list(refs.values())


def write_changes(folder, items):
    # 전체 목록을 복사한 뒤 숨기지 않고 해당 부서의 행만 새 통합 문서에 쓴다.
    wb = Workbook()
    wb.remove(wb.active)
    for status, title in [('반영', '변경목록'), ('메모', '메모')]:
        ws = wb.create_sheet(title)
        details = (['변경 전', '변경 후', '근거', '표시색'] if status == '반영' else
                   ['현재 문장', '제안 문장', '근거', '메모'])
        ws.append(['번호', '위치', '구역', '문단', '중요도', *details, '표 경로', '행', '열'])
        for item in items:
            if item['status'] != status:
                continue
            ws.append([item[k] for k in ('id', 'location', 'sec', 'top', 'priority', 'old', 'new', 'basis')]
                      + [(item['color'] or '없음') if status == '반영' else item['reason'],
                         item.get('table_path'), item.get('row'), item.get('col')])
            for cell in ws[ws.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = 's'
                cell.alignment = Alignment(wrap_text=True, vertical='top')
        ws.freeze_panes = 'C2'
        ws.auto_filter.ref = ws.dimensions
        for i, width in enumerate((8, 20, 8, 8, 10, 35, 35, 30, 32, 14, 8, 8), 1):
            ws.column_dimensions[get_column_letter(i)].width = width
    wb.save(folder/'변경목록.xlsx')


def write_notes(folder, d, items, cfg, mode, trial):
    mark = '[시험용 · 발송 금지]\n' if trial else ''
    deadline = cfg.get('deadline') or '시험용으로 회신하지 않습니다.'
    if mode == 'applied':
        counts = Counter(item['status'] for item in items)
        colors = sorted({item['color'] for item in items if item['color']})
        label = ', '.join('빨간색' if c.upper() == '#FF0000' else c for c in colors) or '빨간색'
        task = f"""변경목록.xlsx의 변경목록 시트({counts['반영']}건)와 한글 파일의 {label} 글씨를 확인하고 보완해 주십시오.
   메모 시트({counts['메모']}건)의 안건별 답변과 확인을 마친 번호는 회신 메시지에 적어 주십시오.
   회신에서 표시색이나 메모를 지워도 수합본에는 배포 당시 표시가 남아 교육과정부장이 마지막에 정리합니다."""
        write_changes(folder, items)
    else:
        scope = '미승인 제안도 포함합니다. 적용 여부를 검토해 주십시오.' if mode == 'all' else '승인한 항목만 수록했습니다.'
        task = f'반영 요청 {len(items)}건을 검토해 주십시오. {scope}'
    guide = f"""{mark}{d['name']} 학교교육계획 작성 안내

1. {task}
2. 담당 업무와 일정, 빨간색 날짜를 확인해 주십시오. 쪽 번호는 분할 전 전체 문서 기준입니다.
   담당 범위 밖은 수정하지 마십시오. 다른 부서에 전할 의견이나 반영하기 어려운 항목은
   번호와 사유를 회신 메시지에 적어 주십시오.
3. 부서 표지, 문단 구분, 표의 행·열과 서식은 유지하고 해당 문장과 셀 내용을 수정해 주십시오.
   새 문단, 표 또는 그림이 필요하면 회신 메시지에 알려 주십시오.
4. 회신 파일명  {d['reply']}
   회신 기한  {deadline}
"""
    (folder/'작성안내.txt').write_text(guide, encoding='utf-8-sig')
    if mode == 'applied':
        return
    lines = [mark + d['name'] + ' 주요업무 반영 요청', scope, '']
    for item in items:
        lines.extend([f"제{item['id']}호  [{item['priority']}]",
                      '위치       ' + item['location'], '현재 문장  ' + item['old'],
                      '제안 문장  ' + item['new'], '근거       ' + item['basis'], ''])
    if not items:
        lines.append('별도 요청 사항 없음')
    (folder/'반영요청.txt').write_text('\n'.join(lines), encoding='utf-8-sig')


def split(src, xlsx, config, out, mode='applied', trial=False, confirm=False, deadline=None):
    if out.exists():
        raise FileExistsError('배포 회차마다 새 폴더를 지정하세요.')
    with zipfile.ZipFile(src) as z:
        sections = read_sections(z)
        head = xml(z, HEAD)
        cfg = configuration(src, config, sections)
        preview(cfg, sections)
        if confirm or deadline:
            if trial or not (confirm and deadline):
                raise ValueError('정식 분할에만 --confirm과 --deadline을 함께 지정하세요.')
            cfg.update(confirmed=True, deadline=deadline)
        if not trial:
            if cfg.get('confirmed') is not True or not cfg.get('deadline'):
                raise ValueError('부서 범위 확인과 회신 기한이 필요합니다. --confirm --deadline YYYY-MM-DD')
            date.fromisoformat(cfg['deadline'])
        refs = reference_tables(cfg, config, src, xlsx)
        if mode == 'applied':
            from apply_changes import read_changes
            buckets, log = applied_items(read_changes(xlsx, src), cfg)
        elif mode == 'requests':
            buckets, log = prepare(xlsx, dict(cfg, auto_detect=False, replacements=[]), sections, 'approved')
        else:
            buckets, log = prepare(xlsx, cfg, sections, mode)
        counts = Counter(row['status'] for row in log)
        out.mkdir(parents=True)
        (out/'회신').mkdir()
        manifest = dict(source_sha256=cfg['source_sha256'], xlsx_sha256=sha(xlsx),
                        mode=mode, trial=trial, deadline=cfg.get('deadline'),
                        reference_tables=[p.name for p in refs], departments=[])
        if counts['자동 반영']:
            save_book(src, out/'자동반영본.hwpx', sections)
            manifest['edited_sha256'] = sha(out/'자동반영본.hwpx')
        for dep in cfg['departments']:
            name = dep['name']
            folder = out/'배포'/name
            folder.mkdir(parents=True)
            coords = spans(dep)
            parts = [single_section(sections, r, head) for r in coords]
            path = folder/f'{name}.hwpx'
            if len(parts) == 1:
                dep = dict(dep, **coords[0])
                dep.pop('ranges', None)
                save_part(z, path, parts[0])
            else:
                save_part(z, path, parts)
                print(name, '여러 구간을 담은 회신은 자동 수합 보류. 배포기록의 구역·문단별로 대조하세요.')
            d = dict(dep, reply=f'{name}_회신.hwpx', sha256=sha(path), items=buckets[name],
                     tables=sum(1 for part in parts for _ in part.iter(P+'tbl')))
            write_notes(folder, d, d['items'], cfg, mode, trial)
            if refs:
                (folder/'참고표').mkdir()
                for ref in refs:
                    shutil.copyfile(ref, folder/'참고표'/ref.name)
            manifest['departments'].append(d)
            print(name, '표', d['tables'], '안건', len(d['items']))
        report(out/'반영결과.csv', ['번호', '처리', '부서', '사유'],
               ((r['id'], r['status'], ', '.join(r['departments']), r['reason']) for r in log))
        dump(out/'배포기록.json', manifest)
        print(dict(counts), '부서별 안건 합계', sum(map(len, buckets.values())))
    return manifest


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ('src', 'xlsx', 'config', 'out'):
        parser.add_argument(arg, type=Path)
    parser.add_argument('--mode', choices=['applied', 'requests', 'approved', 'all'], default='applied',
                        help='applied 반영본 분할(기본), requests 승인 건 요청만, approved/all은 이전 단순 교체 방식')
    parser.add_argument('--trial', action='store_true', help='범위 확인 전 시험용. 안내에 발송 금지 표시.')
    parser.add_argument('--confirm', action='store_true', help='교사가 범위와 담당을 확인한 경우에만 지정')
    parser.add_argument('--deadline', help='확인한 회신 기한 YYYY-MM-DD')
    try:
        split(**vars(parser.parse_args()))
    except (KeyError, TypeError, ValueError, OSError, zipfile.BadZipFile) as exc:
        parser.error(str(exc))
