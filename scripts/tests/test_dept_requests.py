"""가상 자료로 요청 배정 및 승인 조건 확인. python -m unittest discover -s scripts/tests"""
import sys
import unittest
from io import BytesIO
from pathlib import Path

from lxml import etree
from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from dept_requests import P, prepare


def workbook(rows, owner=False):
    wb = Workbook()
    ws = wb.active
    ws.title = '반영목록'
    ws.append(['검토표'])
    ws.append([None, '번호', '교육계획 위치(장·절·쪽)', '현재 문장(2030 기준)', '주요업무 근거',
               '바꿀 제안 문장', '중요도', '사용자 확인'] + (['담당 부서'] if owner else []))
    for i, (location, old, new, priority, approval, *extra) in enumerate(rows, 1):
        ws.append([None, i, location, old, '가상 근거', new, priority, approval, *extra])
    wb.create_sheet('신규 제안').append(['중복 집계 제외'])
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


class RequestTests(unittest.TestCase):
    def setUp(self):
        self.cfg = {'confirmed': True, 'departments': [
            dict(name=name, aliases=[f'Ⅳ-{i}'], sec=2, start=i-1, end=i)
            for i, name in enumerate(['가상부', '탐색부', '관찰부', '기록부'], 1)]}
        self.root = etree.Element('section')
        self.para = etree.SubElement(self.root, P + 'p')
        self.text = etree.SubElement(etree.SubElement(self.para, P + 'run'), P + 't')
        etree.SubElement(self.para, P + 'linesegarray')

    def test_locations(self):
        places = ['Ⅳ-1~Ⅳ-3', 'Ⅳ-1·4', 'Ⅳ-1 12~14쪽\nⅣ-4', 'Ⅳ-11', 'Ⅰ-1', 'Ⅳ-1~4']
        data = workbook([(p, '전', '후', '권장', None) for p in places])
        self.cfg['assignments'] = {'5': ['기록부']}
        buckets, log = prepare(data, self.cfg, {}, 'all')
        self.assertEqual([len(b) for b in buckets.values()], [4, 2, 2, 4])
        self.assertEqual(log[3]['status'], '부장 검토')
        self.assertEqual(log[4]['departments'], ['기록부'])

    def test_authorization_and_privacy(self):
        data = workbook([('Ⅳ-1', '전', '후', '필수', '승인', '관찰부'),
                         ('Ⅳ-2', '연락처', '후', '필수', '반영', '가상부'),
                         ('Ⅳ-3', '전', '후', '필수', '미반영', '가상부'),
                         ('Ⅳ-1', '전', '후', '필수', '="승인"', '기록부')], owner=True)
        buckets, log = prepare(data, self.cfg, {}, 'approved')
        self.assertEqual([len(b) for b in buckets.values()], [0, 0, 1, 0])
        self.assertEqual([r['status'] for r in log], ['요청', '부장 검토', '승인 대기', '부장 검토'])

    def test_simple_replacement(self):
        for kind, old, new in [('정책명', '상상 배움', '상상 탐구'), ('번호', '2-3', '3-4'),
                               ('연도', '2030', '2031')]:
            with self.subTest(kind=kind):
                self.setUp()
                self.cfg['replacements'] = [dict(id='1', kind=kind, old=old, new=new, sec=2, top=0)]
                self.text.text = '○ ' + old + ' 계획'
                data = workbook([('Ⅳ-1', old + ' 계획', new + ' 계획', '필수', '반영')])
                buckets, log = prepare(data, self.cfg, {2: self.root}, 'approved')
                self.assertEqual(self.text.text, '○ ' + new + ' 계획')
                self.assertIsNone(self.para.find(P + 'linesegarray'))
                self.assertFalse(buckets['가상부'])
                self.assertEqual(log[0]['status'], '자동 반영')

    def test_unique_year_and_task_number(self):
        for old, new in [('2030학년도 과제', '2031학년도 과제'),
                         ('과제 5-4 상상', '과제 6-1 상상')]:
            self.text.text = old
            data = workbook([('Ⅳ-1', old, new, '필수', '반영')])
            buckets, log = prepare(data, self.cfg, {2: self.root}, 'approved')
            self.assertEqual(log[0]['status'], '자동 반영')
            self.assertEqual(self.text.text, new)
            self.assertFalse(buckets['가상부'])

    def test_manual_review(self):
        self.cfg['replacements'] = [dict(id='1', kind='연도', old='2030', new='2031', sec=2, top=0)]
        for body, new, grade, approval in [('2030', '2031', '필수', ''),
                                           ('2030', '2031', '권장', '승인'),
                                           ('2030', '2031 수정', '필수', '승인'),
                                           ('2030 2030', '2031', '필수', '승인'),
                                           ('120301', '2031', '필수', '승인')]:
            with self.subTest(body=body, new=new, grade=grade, approval=approval):
                self.text.text = body
                data = workbook([('Ⅳ-1', '2030', new, grade, approval)])
                buckets, log = prepare(data, self.cfg, {2: self.root}, 'all')
                self.assertEqual(self.text.text, body)
                self.assertEqual(log[0]['status'], '요청')
                self.assertEqual(len(buckets['가상부']), 1)


if __name__ == '__main__':
    unittest.main()
