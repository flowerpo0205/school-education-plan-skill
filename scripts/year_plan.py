# -*- coding: utf-8 -*-
"""연도 표기를 분류해 검토용 엑셀과 year_plan.json을 만든다.
사용: python year_plan.py years.json year_rules.json 검토목록.xlsx
- year_rules.json: years.json 번호(i)별 분류. 에이전트가 문맥을 읽고 채운 뒤 사용자 확인을 받는다.
  형식은 examples/year_rules.json. 번호 범위는 "190-206"처럼 써도 된다.
- 적지 않은 번호는 모두 '연도 +shift'(기본 +1).
"""
import json, sys
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

rows = json.load(open(sys.argv[1], encoding='utf-8'))
rules = json.load(open(sys.argv[2], encoding='utf-8'))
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
for x in rows:
    i, y = x['i'], x['year']; new = str(int(y) + shift); cat = f'연도 +{shift}'; note = ''
    if i in keep: cat, new, note = '그대로', y, keep[i]
    elif i in haksa: cat, new, note = '학사일정', y, '학사일정 표를 새로 채움'
    elif i in sentence: cat, new, note = '문장 고침', y, '문장을 통째로 고침(sentence_fix)'
    elif i in fix: _, new, note = fix[i]; cat = '원본 오류'
    elif i in dated: cat, note = '날짜 확인', '연도만 바꾸고 빨간색 표시 → 요일·날짜는 부서 확인'
    out.append(dict(i=i, chap=x['chap'], page=x['page'], ctx=x['ctx'], old=y, new=new, cat=cat, note=note))
json.dump({'items': out, 'extra': rules.get('extra', [])}, open('year_plan.json', 'w', encoding='utf-8'),
          ensure_ascii=False, indent=0)

wb = Workbook(); ws = wb.active; ws.title = '연도 표기'
ws.append(['번호', '장', '쪽', '지금 문구', '지금', '바꿀 값', '분류', '메모'])
fills = {'그대로': 'EEEEEE', '날짜 확인': 'FDE9E7', '학사일정': 'E8F0FE', '문장 고침': 'FFF4D6', '원본 오류': 'FFE0B2'}
for o in out:
    ws.append([o['i'], o['chap'], o['page'], o['ctx'], o['old'], o['new'], o['cat'], o['note']])
    for c in ws[ws.max_row]: c.fill = PatternFill('solid', fgColor=fills.get(o['cat'], 'FFFFFF'))
for c in ws[1]: c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='D9D9D9')
for col, w in zip('ABCDEFGH', [6, 8, 6, 70, 7, 8, 11, 50]): ws.column_dimensions[col].width = w
for r in ws.iter_rows(min_row=2): r[3].alignment = Alignment(wrap_text=True, vertical='top')
ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
wb.save(sys.argv[3])
print(Counter(o['cat'] for o in out))
