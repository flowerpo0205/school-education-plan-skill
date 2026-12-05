# -*- coding: utf-8 -*-
"""1·2학기 주별 수업 시수 운영표를 학사일정 계산기 엑셀로 다시 짠다.
- 머리 3행과 합계 행은 그대로 두고 값만 바꾼다.
- 주 행은 본보기 행(월 시작 행 / 이어지는 행)을 복제해 만든다. 월·월별수업일수 열은 월마다 세로 병합.
- 수업일·시수는 엑셀 값, 날짜·요일 수는 달력으로 계산해 엑셀 수업일과 대조한다.
사용: python weekly_rebuild.py 입력.hwpx 출력.hwpx 학사일정.xlsx
"""
import sys, re, copy, zipfile, datetime as dt
from collections import OrderedDict, Counter
import openpyxl
from lxml import etree
P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
src, dst, xlsx = sys.argv[1:4]
D = dt.date

# ---- 엑셀 읽기 ----
ws = openpyxl.load_workbook(xlsx, data_only=True)['전학년 수업시수(주별)']
weeks = {1: [], 2: []}; totals = {}
for r in ws.iter_rows(min_row=4, values_only=True):
    if r[0] in ('1학기', '2학기', ''):
        sem = 1 if (r[0] == '1학기' or (r[0] == '' and not weeks[2] and not totals.get(1))) else 2
        if r[0] == '2학기': sem = 2
        a, b = r[3].split('~'); m1, d1 = map(int, a.strip(' .').split('.'));
        mon = D(2027, m1, d1)
        weeks[sem].append(dict(month=int(r[1][:-1]), wk=r[2], mon=mon, days=r[4], per=list(r[5:11]), ev=r[11] or ''))
    elif r[0] in ('1학기 계', '2학기 계', '연간 합계'):
        totals[r[0]] = dict(days=r[4], per=list(r[5:11]))

# ---- 달력 (사례: 2027 서울 기준. 학교·연도에 맞게 고친다) ----
START, END = D(2027, 3, 2), D(2027, 12, 31)
SUMMER = (D(2027, 7, 24), D(2027, 8, 16))
OFF = {D(2027, 5, 3), D(2027, 5, 4), D(2027, 5, 5), D(2027, 5, 13), D(2027, 7, 19), D(2027, 9, 13), D(2027, 9, 14),
       D(2027, 9, 15), D(2027, 9, 16), D(2027, 9, 17), D(2027, 10, 4), D(2027, 10, 11), D(2027, 12, 27)}
def school(d): return d.weekday() < 5 and START <= d <= END and not (SUMMER[0] <= d <= SUMMER[1]) and d not in OFF
MONTH_DAYS = {3: 22, 4: 22, 5: 17, 6: 22, 7: 16, 8: 11, 9: 17, 10: 19, 11: 22, 12: 22}  # 월별 수업일수 표와 같음

# 추석 주(수업일 0)는 엑셀에 없지만 표에는 넣는다
weeks[2].insert(4, dict(month=9, wk='', mon=D(2027, 9, 13), days=0, per=[0] * 6,
                        ev='9.13. 자율휴업일, 9.14.~9.16. 추석, 9.17. 자율휴업일'))
for sem in (1, 2):
    for w in weeks[sem]:
        n = sum(school(w['mon'] + dt.timedelta(i)) for i in range(5))
        assert n == w['days'], (w, n)

def day_cells(w, sem):
    out = []
    for i in range(6):
        d = w['mon'] + dt.timedelta(i)
        blank = (sem == 2 and d < D(2027, 8, 17)) or d > END
        out.append('' if blank else str(d.day))
    return out

def wd_counts(sem):
    c = Counter()
    for w in weeks[sem]:
        for i in range(5):
            d = w['mon'] + dt.timedelta(i)
            if school(d): c[i] += 1
    return [str(c[i]) for i in range(5)] + ['0']

# ---- hwpx ----
z = zipfile.ZipFile(src)
root = etree.fromstring(z.read('Contents/section2.xml'))
tops = [p for p in root if p.tag == P + 'p']

def tcs(tr): return {int(tc.find(P + 'cellAddr').get('colAddr')): tc for tc in tr.findall(P + 'tc')}
def set_cell(tc, text):
    ps = [p for p in tc.iter(P + 'p') if p.find('.//' + P + 'p') is None]
    ts = list(ps[0].iter(P + 't'))
    if not ts:
        run = ps[0].find(P + 'run'); ts = [etree.SubElement(run, P + 't')]
    ts[0].text = text
    for t in ts[1:]: t.text = ''
    for p in ps[1:]: p.getparent().remove(p)
    for la in ps[0].findall(P + 'linesegarray'): ps[0].remove(la)

def rebuild(top, sem, tmpl_start, tmpl_cont, total_rows):
    tbl = tops[top].find('.//' + P + 'tbl')
    trs = tbl.findall(P + 'tr')
    assert '요일별' in ''.join(t.text or '' for t in trs[0].iter(P + 't'))
    T_start, T_cont = copy.deepcopy(trs[tmpl_start]), copy.deepcopy(trs[tmpl_cont])
    rowh = int(T_cont[0].find(P + 'cellSz').get('height'))
    tot = [trs[i] for i in total_rows]
    for tr in trs[3:]: tbl.remove(tr)
    # 월 묶음
    groups = OrderedDict()
    for w in weeks[sem]: groups.setdefault(w['month'], []).append(w)
    r = 3; new_rows = []
    for m, ws_ in groups.items():
        for k, w in enumerate(ws_):
            tr = copy.deepcopy(T_start if k == 0 else T_cont); cells = tcs(tr)
            for tc in tr.findall(P + 'tc'): tc.find(P + 'cellAddr').set('rowAddr', str(r))
            if k == 0:
                for c in (0, 20):
                    cells[c].find(P + 'cellSpan').set('rowSpan', str(len(ws_)))
                    cells[c].find(P + 'cellSz').set('height', str(rowh * len(ws_)))
                set_cell(cells[0], str(m)); set_cell(cells[20], str(MONTH_DAYS[m]))
            set_cell(cells[1], str(w['wk']))
            for i, v in enumerate(day_cells(w, sem)): set_cell(cells[2 + i], v)
            for g in range(6):
                set_cell(cells[8 + 2 * g], str(w['days'])); set_cell(cells[9 + 2 * g], str(w['per'][g]))
            set_cell(cells[21], w['ev'])
            tbl.append(tr); r += 1
    # 합계 행
    labels = {1: ['1학기 계'], 2: ['2학기 계', '1학기 계', '연간 합계']}[sem]
    vac = {'1학기 계': '◈여름방학: 24일', '2학기 계': '◈겨울방학: 60일 (봄방학 없음)', '연간 합계': '◈(여름+겨울)방학: 84일'}
    for tr, lab in zip(tot, labels):
        cells = tcs(tr); t = totals[lab]
        wd = wd_counts(1) if lab == '1학기 계' else wd_counts(2) if lab == '2학기 계' else \
            [str(int(a) + int(b)) for a, b in zip(wd_counts(1), wd_counts(2))]
        for i, v in enumerate(wd): set_cell(cells[2 + i], v)
        for g in range(6):
            set_cell(cells[8 + 2 * g], str(t['days'])); set_cell(cells[9 + 2 * g], f"{t['per'][g]:,}")
        set_cell(cells[21], vac[lab])
        for tc in tr.findall(P + 'tc'): tc.find(P + 'cellAddr').set('rowAddr', str(r))
        tbl.append(tr); r += 1
    tbl.set('rowCnt', str(r))
    h = sum(int(tcs(tr)[min(tcs(tr))].find(P + 'cellSz').get('height')) for tr in tbl.findall(P + 'tr')[2:3]) + 3685 + 2126
    h += sum(rowh for _ in weeks[sem]) + sum(int(next(iter(tcs(tr).values())).find(P + 'cellSz').get('height')) for tr in tot)
    tbl.find(P + 'sz').set('height', str(h))
    print(f'{sem}학기 표: 주 {len(weeks[sem])}행, 전체 {r}행')

rebuild(400, 1, 8, 9, [24])
rebuild(402, 2, 6, 7, [25, 26, 27])

def ser(el): return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
    for info in z.infolist():
        d = ser(root) if info.filename == 'Contents/section2.xml' else z.read(info.filename)
        zo.writestr(info, d, compress_type=zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED)
