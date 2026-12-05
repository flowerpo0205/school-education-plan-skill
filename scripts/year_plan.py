# -*- coding: utf-8 -*-
"""연도 표기 232곳을 분류해 검토용 엑셀을 만든다. 번호는 year_scan.py 순서와 같다."""
import json, re, sys, fitz
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

rows = json.load(open('years.json', encoding='utf-8'))
pages = [re.sub(r'\s', '', p.get_text()) for p in fitz.open('r/full.pdf')]
CHAP_START = {'표지·차례': 1, 'Ⅰ': 5, 'Ⅱ': 19, 'Ⅲ': 41, 'Ⅳ': 85, 'Ⅴ': 88, '부록': 253}

def R(*a):
    s = set()
    for x in a:
        s.update(range(x[0], x[1] + 1) if isinstance(x, tuple) else [x])
    return s

KEEP = {  # 그대로 둠 : 사유
    **{i: '지난해 학교평가 결과를 가리킴(2027 계획에서도 2026이 맞음)' for i in (4, 5, 146)},
    **{i: '중장기 발전계획 기간(2026~2029) — 기간 유지 여부는 따로 결정' for i in (24, 25, 26)},
    **{i: '기기 분실 부담률 표(도입 연도 기준) — 과학정보부 확인' for i in (165, 166)},
    **{i: '안전연수 3년 주기 기간' for i in (175, 176)},
    **{i: '학교 연혁·수상 이력' for i in R((190, 206))},
    **{i: '규정 제정·개정 이력, 시행일, 훈령 날짜' for i in R((207, 214), (216, 219), (221, 226), 231)},
    215: '규정 제목 — 학부모회 규정 개정 때 함께 결정',
    220: '인사관리 규정 안 표 — 교무기획부 확인',
}
HAKSA = R((71, 86))           # 학사일정 표: json으로 새로 채움(2-3단계)
SENTENCE = R(27, 28, 88, 89)  # 문장째 고침(2-2단계)
FIX = {94: ('2026', '2028', '원본 오류: 11~12월에 세우는 것은 다음 해 계획')}
DATED = R(9, 10, (95, 109), 112, (151, 154), (177, 178), (180, 185))  # 요일 붙은 날짜

out = []
for i, x in enumerate(rows):
    y = x['year']; new = str(int(y) + 1); cat = '연도 +1'; note = ''
    if i in KEEP: cat, new, note = '그대로', y, KEEP[i]
    elif i in HAKSA: cat, new, note = '학사일정', y, '학사일정 json으로 표 전체를 새로 채움'
    elif i in SENTENCE: cat, new, note = '문장 고침', y, '근거 고시·적용 연도 문장을 통째로 고침'
    elif i in FIX: _, new, note = FIX[i]; cat = '원본 오류'
    elif i in DATED: cat, note = '날짜 확인', '연도만 바꾸고 빨간색 표시 → 요일·날짜는 부서가 확인'
    key = re.sub(r'\s', '', x['ctx'])
    k2 = key[max(0, key.find(y) - 8): key.find(y) + 12]
    st = CHAP_START[x['chap']]
    pg = next((n + 1 for n in range(st - 1, len(pages)) if k2 in pages[n]), None)
    out.append(dict(i=i, chap=x['chap'], page=pg, ctx=x['ctx'], old=y, new=new, cat=cat, note=note))

json.dump(out, open('year_plan.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=0)

wb = Workbook(); ws = wb.active; ws.title = '연도 표기'
hdr = ['번호', '장', '쪽(v01)', '지금 문구', '지금', '바꿀 값', '분류', '메모']
ws.append(hdr)
fills = {'연도 +1': 'FFFFFF', '날짜 확인': 'FDE9E7', '그대로': 'EEEEEE', '학사일정': 'E8F0FE', '문장 고침': 'FFF4D6', '원본 오류': 'FFE0B2'}
for o in out:
    ws.append([o['i'], o['chap'], o['page'], o['ctx'], o['old'], o['new'], o['cat'], o['note']])
    for c in ws[ws.max_row]:
        c.fill = PatternFill('solid', fgColor=fills[o['cat']])
for c in ws[1]:
    c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='D9D9D9')
for col, w in zip('ABCDEFGH', [6, 8, 8, 70, 7, 8, 11, 55]):
    ws.column_dimensions[col].width = w
for r in ws.iter_rows(min_row=2):
    r[3].alignment = Alignment(wrap_text=True, vertical='top')
ws.freeze_panes = 'A2'; ws.auto_filter.ref = ws.dimensions
wb.save(sys.argv[1])
from collections import Counter
print(Counter(o['cat'] for o in out)); print('page None:', sum(o['page'] is None for o in out))
