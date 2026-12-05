# -*- coding: utf-8 -*-
"""학기별 '주별 수업 시수 운영표'를 학사일정 계산기 엑셀(주별 시트)로 다시 짠다.
- 머리 행과 합계 행은 남기고 값만 바꾼다. 주 행은 본보기 행(월 시작 행 / 이어지는 행)을 복제해 만든다.
- 월 열·월별 수업일수 열은 월마다 세로 병합(rowSpan)한다. 행 수가 바뀌어도 된다.
- 수업일·시수는 엑셀 값을 쓰고, 날짜는 달력으로 계산해 엑셀 수업일과 주마다 대조한다(틀리면 멈춤).
사용: python weekly_rebuild.py 입력.hwpx 출력.hwpx 학사일정.xlsx weekly.json   (examples/weekly.json)
엑셀 주별 시트 열: 학기 | 월 | 주 | 기간(m.d. ~ m.d.) | 수업일 | 1~6학년 시수 | 주요 일정, 합계 행 '1학기 계' 등
"""
import sys, re, copy, json, zipfile, datetime as dt
from collections import OrderedDict, Counter
import openpyxl
from lxml import etree
P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
src, dst, xlsx, cfgf = sys.argv[1:5]
cfg = json.load(open(cfgf, encoding='utf-8'))
D = dt.date.fromisoformat
Y = cfg['year']; START, END = D(cfg['start']), D(cfg['end'])
SEM2 = D(cfg['sem2_start'])
VAC = [(D(a), D(b)) for a, b in cfg['vacations']]
OFF = {D(x) for x in cfg['off']}
MONTH_DAYS = {int(k): v for k, v in cfg['month_days'].items()}
COL = cfg['columns']; G = cfg.get('grades', 6)

def ymd(m, d): return dt.date(Y if m >= START.month else Y + 1, m, d)
def school(d): return d.weekday() < 5 and START <= d <= END and not any(a <= d <= b for a, b in VAC) and d not in OFF

ws = openpyxl.load_workbook(xlsx, data_only=True)[cfg['sheet']]
weeks = {1: [], 2: []}; totals = {}; sem = 1
for r in ws.iter_rows(min_row=cfg.get('first_row', 4), values_only=True):
    if r[0] and str(r[0]).endswith(('계', '합계')):
        totals[str(r[0])] = dict(days=r[4], per=list(r[5:5 + G])); continue
    if not r[3]: continue
    if r[0] == '2학기': sem = 2
    m1, d1 = map(int, str(r[3]).split('~')[0].strip(' .').split('.'))
    weeks[sem].append(dict(month=int(str(r[1]).rstrip('월')), wk=r[2], mon=ymd(m1, d1), days=r[4],
                           per=list(r[5:5 + G]), ev=r[5 + G] or ''))
for z_ in cfg.get('zero_weeks', []):  # 수업일 0인 주(엑셀에 없음)를 표에 넣기
    weeks[z_['sem']].insert(z_['index'], dict(month=z_['month'], wk='', mon=D(z_['mon']), days=0, per=[0] * G, ev=z_['ev']))
for s_ in (1, 2):
    for w in weeks[s_]:
        n = sum(school(w['mon'] + dt.timedelta(i)) for i in range(5))
        assert n == w['days'], ('달력과 엑셀 수업일이 다름 — off/vacations 설정 확인', w, n)

def day_cells(w, s_):
    return ['' if ((s_ == 2 and d < SEM2) or d > END) else str(d.day)
            for d in (w['mon'] + dt.timedelta(i) for i in range(6))]
def wd_counts(s_):
    c = Counter(i for w in weeks[s_] for i in range(5) if school(w['mon'] + dt.timedelta(i)))
    return [str(c[i]) for i in range(5)] + ['0']

z = zipfile.ZipFile(src)
root = etree.fromstring(z.read(f"Contents/section{cfg['section']}.xml"))
tops = [p for p in root if p.tag == P + 'p']
def tcs(tr): return {int(tc.find(P + 'cellAddr').get('colAddr')): tc for tc in tr.findall(P + 'tc')}
def row_h(tr):
    one = [tc for tc in tr.findall(P + 'tc') if tc.find(P + 'cellSpan').get('rowSpan') == '1']
    return min(int(tc.find(P + 'cellSz').get('height')) for tc in one) if one else 0
def set_cell(tc, text):
    ps = [p for p in tc.iter(P + 'p') if p.find('.//' + P + 'p') is None]
    ts = list(ps[0].iter(P + 't')) or [etree.SubElement(ps[0].find(P + 'run'), P + 't')]
    ts[0].text = text
    for t in ts[1:]: t.text = ''
    for p in ps[1:]: p.getparent().remove(p)
    for la in ps[0].findall(P + 'linesegarray'): ps[0].remove(la)

for T in cfg['tables']:
    s_ = T['sem']; tbl = tops[T['top']].find('.//' + P + 'tbl'); trs = tbl.findall(P + 'tr'); hdr = T.get('header_rows', 3)
    T_start, T_cont = copy.deepcopy(trs[T['tmpl_start']]), copy.deepcopy(trs[T['tmpl_cont']])
    rowh = row_h(T_cont); tot = [trs[i] for i in T['total_rows']]
    header_h = int(tbl.find(P + 'sz').get('height')) - sum(row_h(tr) for tr in trs[hdr:])
    for tr in trs[hdr:]: tbl.remove(tr)
    groups = OrderedDict()
    for w in weeks[s_]: groups.setdefault(w['month'], []).append(w)
    r = hdr
    for m, wl in groups.items():
        for k, w in enumerate(wl):
            tr = copy.deepcopy(T_start if k == 0 else T_cont); cells = tcs(tr)
            for tc in tr.findall(P + 'tc'): tc.find(P + 'cellAddr').set('rowAddr', str(r))
            if k == 0:
                for c in (COL['month'], COL['month_days']):
                    cells[c].find(P + 'cellSpan').set('rowSpan', str(len(wl)))
                    cells[c].find(P + 'cellSz').set('height', str(rowh * len(wl)))
                set_cell(cells[COL['month']], str(m)); set_cell(cells[COL['month_days']], str(MONTH_DAYS[m]))
            set_cell(cells[COL['week']], str(w['wk']))
            for i, v in enumerate(day_cells(w, s_)): set_cell(cells[COL['day0'] + i], v)
            for g in range(G):
                set_cell(cells[COL['grade0'] + 2 * g], str(w['days'])); set_cell(cells[COL['grade0'] + 2 * g + 1], str(w['per'][g]))
            set_cell(cells[COL['event']], w['ev'])
            tbl.append(tr); r += 1
    for tr, lab in zip(tot, T['total_labels']):
        cells = tcs(tr); t = totals[lab]
        wd = wd_counts(1) if lab.startswith('1') else wd_counts(2) if lab.startswith('2') else \
            [str(int(a) + int(b)) for a, b in zip(wd_counts(1), wd_counts(2))]
        for i, v in enumerate(wd): set_cell(cells[COL['day0'] + i], v)
        for g in range(G):
            set_cell(cells[COL['grade0'] + 2 * g], str(t['days'])); set_cell(cells[COL['grade0'] + 2 * g + 1], f"{t['per'][g]:,}")
        if lab in cfg.get('vacation_notes', {}): set_cell(cells[COL['event']], cfg['vacation_notes'][lab])
        for tc in tr.findall(P + 'tc'): tc.find(P + 'cellAddr').set('rowAddr', str(r))
        tbl.append(tr); r += 1
    tbl.set('rowCnt', str(r))
    tbl.find(P + 'sz').set('height', str(header_h + rowh * len(weeks[s_]) + sum(row_h(tr) for tr in tot)))
    print(f"{s_}학기 표: 주 {len(weeks[s_])}행, 전체 {r}행")

def ser(el): return etree.tostring(el, xml_declaration=True, encoding='UTF-8', standalone=True)
with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
    for info in z.infolist():
        d = ser(root) if info.filename == f"Contents/section{cfg['section']}.xml" else z.read(info.filename)
        zo.writestr(info, d, compress_type=zipfile.ZIP_STORED if info.filename == 'mimetype' else zipfile.ZIP_DEFLATED)
