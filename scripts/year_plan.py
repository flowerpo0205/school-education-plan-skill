# -*- coding: utf-8 -*-
"""연도 표기를 분류해 검토용 엑셀과 year_plan.json을 만든다.
사용: python year_plan.py years.json year_rules.json 검토목록.xlsx [--out year_plan.json]
- year_rules.json: years.json 번호(i)별 분류. 에이전트가 문맥을 읽고 채운 뒤 사용자 확인을 받는다.
  형식은 examples/year_rules.json. 번호 범위는 "2-3"처럼 써도 된다.
- 적지 않은 번호는 모두 '연도 +shift'(기본 +1).
"""
import argparse
from collections import Counter
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from dept_hwpx import dump, load
from year_scan import LOCATION

parser = argparse.ArgumentParser(description=__doc__)
for name in ('scan', 'rules', 'xlsx'):
    parser.add_argument(name, type=Path)
parser.add_argument('--out', type=Path, default=Path('year_plan.json'))
args = parser.parse_args()
if args.out.resolve() == args.xlsx.resolve() or args.out.exists() or args.xlsx.exists():
    parser.error('검토표와 적용 JSON에 서로 다른 새 이름을 쓰세요. JSON 이름은 --out으로 지정합니다.')
rows = load(args.scan)
rules = load(args.rules)
shift = rules.get('shift', 1)

def ids(v):
    out = set()
    for x in v:
        if isinstance(x, str) and '-' in x:
            a, b = map(int, x.split('-')); out.update(range(a, b + 1))
        else: out.add(int(x))
    return out

keep = {i: note for k, note in rules.get('keep', {}).items() for i in ids([k])}
haksa, sentence, dated = (ids(rules.get(k, [])) for k in ('haksa', 'sentence', 'dated'))
fix = {int(k): v for k, v in rules.get('fix', {}).items()}

out = []
digest = rows[0].get('source_sha256') if rows else None
for x in rows:
    i, y = x['i'], x['year']; new = str(int(y) + shift); cat = f'연도 +{shift}'; note = ''
    if x.get('source_sha256') != digest or i != len(out):
        parser.error('스캔 파일의 기준본 또는 연도 번호가 다릅니다. 다시 스캔하세요.')
    if i in keep: cat, new, note = '그대로', y, keep[i]
    elif i in haksa: cat, new, note = '학사일정', y, '학사일정 표를 새로 채움'
    elif i in sentence: cat, new, note = '문장 고침', y, '문장을 통째로 고침(sentence_fix)'
    elif i in fix:
        old, new, note = fix[i]; cat = '원본 오류'
        if str(old) != y:
            parser.error(f'규칙 fix {i}번의 원래 값이 스캔 결과와 다릅니다.')
    elif i in dated: cat, note = '날짜 확인', '연도만 바꾸고 빨간색 표시 → 요일·날짜는 부서 확인'
    location = {k: x[k] for k in LOCATION if k in x}
    out.append(dict(i=i, chap=x['chap'], page=x['page'], ctx=x['ctx'], old=y, new=str(new),
                    cat=cat, note=note, **location))

wb = Workbook(); ws = wb.active; ws.title = '연도 표기'
ws.append(['번호', '장', '쪽', '지금 문구', '지금', '바꿀 값', '분류', '메모',
           '구역', '최상위 문단', '표 경로', '행', '열', '같은 연도 순번'])
fills = {'그대로': 'EEEEEE', '날짜 확인': 'FDE9E7', '학사일정': 'E8F0FE', '문장 고침': 'FFF4D6', '원본 오류': 'FFE0B2'}
for o in out:
    ws.append([o['i'], o['chap'], o['page'], o['ctx'], o['old'], o['new'], o['cat'], o['note'],
               *(o.get(k) for k in LOCATION)])
    for c in ws[ws.max_row]:
        if isinstance(c.value, str):
            c.data_type = 's'
        c.fill = PatternFill('solid', fgColor=fills.get(o['cat'], 'FFFFFF'))
for c in ws[1]: c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='D9D9D9')
for col, w in zip('ABCDEFGHIJKLMN', [6, 8, 6, 70, 7, 8, 11, 50, 8, 15, 12, 8, 8, 16]):
    ws.column_dimensions[col].width = w
for r in ws.iter_rows(min_row=2): r[3].alignment = Alignment(wrap_text=True, vertical='top')
ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
with args.xlsx.open('xb') as f:
    wb.save(f)
dump(args.out, {'source_sha256': digest, 'items': out, 'extra': rules.get('extra', [])})
print(Counter(o['cat'] for o in out))
