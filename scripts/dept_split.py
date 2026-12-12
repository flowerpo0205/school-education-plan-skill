# -*- coding: utf-8 -*-
"""부서별 HWPX, 반영 요청, 작성 안내를 새 폴더에 만든다. 전송 기능 없음.
사용: python dept_split.py 작업본.hwpx 반영목록.xlsx 범위.json 새폴더 [--mode all] [--trial]
"""
import argparse
from collections import Counter
from datetime import date
from pathlib import Path
import zipfile

from dept_hwpx import (P, dump, load, read_sections, report, save_book, save_part,
                       sha, single_section, validate)
from dept_requests import prepare


def write_notes(folder, d, items, cfg, mode, trial):
    mark = '[시험용 · 발송 금지]\n' if trial else ''
    deadline = cfg.get('deadline') or '시험용으로 회신하지 않습니다.'
    scope = '승인한 항목만 수록했습니다.' if mode == 'approved' else '미승인 제안도 포함합니다. 적용 여부를 검토해 주십시오.'
    guide = f"""{mark}{d['name']} 학교교육계획 작성 안내

1. 첨부한 한글 문서에서 담당 업무와 일정, 빨간색 날짜를 확인해 주십시오.
2. 반영 요청 {len(items)}건을 검토해 주십시오. {scope}
   위치의 쪽 번호는 분할 전 전체 문서 기준입니다. 담당 범위 밖의 수정 의견과
   적용하기 어려운 항목은 요청 번호와 사유를 회신 메시지에 적어 주십시오.
3. 부서 표지, 문단 구분, 표의 행·열과 서식은 유지하고 해당 문장과 셀 내용을 수정해 주십시오.
   새 문단, 표 또는 그림이 필요하면 회신 메시지에 알려 주십시오.
4. 회신 파일명  {d['reply']}
   회신 기한  {deadline}
"""
    (folder/'작성안내.txt').write_text(guide, encoding='utf-8-sig')
    lines = [mark + d['name'] + ' 주요업무 반영 요청', scope, '']
    for item in items:
        lines.extend([f"제{item['id']}호  [{item['priority']}]",
                      '위치       ' + item['location'], '현재 문장  ' + item['old'],
                      '제안 문장  ' + item['new'], '근거       ' + item['basis'], ''])
    if not items:
        lines.append('별도 요청 사항 없음')
    (folder/'반영요청.txt').write_text('\n'.join(lines), encoding='utf-8-sig')


def split(src, xlsx, config, out, mode='approved', trial=False):
    cfg = load(config)
    if sha(src) != cfg.get('source_sha256'):
        raise ValueError('감지한 작업본과 다릅니다. 범위를 다시 확인하세요.')
    if not trial:
        if cfg.get('confirmed') is not True or not cfg.get('deadline'):
            raise ValueError('부서 범위 확인(confirmed)과 회신 기한(deadline)이 필요합니다.')
        date.fromisoformat(cfg['deadline'])
    if out.exists():
        raise FileExistsError('배포 회차마다 새 폴더를 지정하세요.')
    with zipfile.ZipFile(src) as z:
        sections = read_sections(z)
        validate(cfg, sections)
        buckets, log = prepare(xlsx, cfg, sections, mode)
        counts = Counter(row['status'] for row in log)
        out.mkdir(parents=True)
        (out/'회신').mkdir()
        manifest = dict(source_sha256=cfg['source_sha256'], xlsx_sha256=sha(xlsx),
                        mode=mode, trial=trial, departments=[])
        if counts['자동 반영']:
            save_book(src, out/'자동반영본.hwpx', sections)
            manifest['edited_sha256'] = sha(out/'자동반영본.hwpx')
        for dep in cfg['departments']:
            name = dep['name']
            folder = out/'배포'/name
            folder.mkdir(parents=True)
            part = single_section(sections, dep)
            path = folder/f'{name}.hwpx'
            save_part(z, path, part)
            d = dict(dep, reply=f'{name}_회신.hwpx', sha256=sha(path), items=buckets[name],
                     tables=sum(1 for _ in part.iter(P+'tbl')))
            write_notes(folder, d, d['items'], cfg, mode, trial)
            manifest['departments'].append(d)
            print(name, '표', d['tables'], '요청', len(d['items']))
        report(out/'반영결과.csv', ['번호', '처리', '부서', '사유'],
               ((r['id'], r['status'], ', '.join(r['departments']), r['reason']) for r in log))
        dump(out/'배포기록.json', manifest)
        print(dict(counts), '부서별 요청 합계', sum(map(len, buckets.values())))
    return manifest


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    for arg in ('src', 'xlsx', 'config', 'out'):
        parser.add_argument(arg, type=Path)
    parser.add_argument('--mode', choices=['approved', 'all'], default='approved')
    parser.add_argument('--trial', action='store_true', help='범위 확인 전 시험용. 안내에 발송 금지 표시.')
    split(**vars(parser.parse_args()))
