"""부서 경계, 선택 첨부, 요청 전용 모드를 가상 문서로 점검한다."""
from contextlib import redirect_stdout
from io import BytesIO, StringIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from lxml import etree as ET
from openpyxl import Workbook, load_workbook

from test_dept_flow import MAIN, P, PART, chosen_book, make_book, make_workbook, paragraph, read_xml, texts
from dept_detect import scan_section
from dept_split import applied_items, split, write_changes


class DistributionTests(unittest.TestCase):
    def setUp(self):
        folder = Path(self.enterContext(TemporaryDirectory()))
        self.src = folder/'작업본.hwpx'
        self.xlsx = folder/'반영목록.xlsx'
        self.config = folder/'범위.json'
        self.batch = folder/'배포회차'
        make_book(self.src)
        make_workbook(self.xlsx)
        self.cfg = chosen_book(self.src)
        self.cfg.update(confirmed=True, deadline='2031-02-01')
        self.enterContext(redirect_stdout(StringIO()))

    def requests(self):
        self.config.write_text(json.dumps(self.cfg), encoding='utf-8')
        return split(self.src, self.xlsx, self.config, self.batch, mode='requests')

    def test_requests_do_not_edit_even_if_replacements_present(self):
        self.cfg.update(auto_detect=True, replacements=[
            dict(id='1', kind='연도', old='2030', new='2031', sec=1, top=2)])
        ref = self.config.parent/'시수.xlsx'
        Workbook().save(ref)
        self.cfg['reference_tables'] = [ref.name]
        result = self.requests()
        self.assertNotIn('edited_sha256', result)
        self.assertFalse((self.batch/'자동반영본.hwpx').exists())
        self.assertEqual([len(d['items']) for d in result['departments']], [3, 1, 0])
        for d in result['departments']:
            folder = self.batch/'배포'/d['name']
            self.assertEqual((folder/'참고표'/ref.name).read_bytes(), ref.read_bytes())
            self.assertTrue((folder/'반영요청.txt').exists())
        self.assertIn('2030학년도 계획', texts(read_xml(self.batch/'배포'/'탐구부'/'탐구부.hwpx', PART)))

    def test_bad_references_stop_before_distribution(self):
        for files in [[self.src.name], [self.xlsx.name], ['누락.pdf'], ['설정.json']]:
            with self.subTest(files=files):
                self.cfg['reference_tables'] = files
                with self.assertRaisesRegex(ValueError, '참고표'):
                    self.requests()
                self.assertFalse(self.batch.exists())

    def test_owner_mismatch_and_outside_scope(self):
        item = dict(id='1', location='Ⅳ-1', status='메모', sec=1, top=3, owner='기록부', reason='가상')
        with self.assertRaisesRegex(ValueError, '담당 부서'):
            applied_items([item], self.cfg)
        with self.assertRaisesRegex(ValueError, '담당 부서'):
            applied_items([dict(item, owner='', location='Ⅳ-2 기록부')], self.cfg)
        item['owner'] = '탐구부'
        with self.assertRaisesRegex(ValueError, '담당 부서'):
            applied_items([item], dict(self.cfg, assignments={'1': ['기록부']}))
        buckets, log = applied_items([dict(item, top=9)], self.cfg)
        self.assertFalse(any(buckets.values()))
        self.assertEqual(log[0]['status'], '부장 검토')

    def test_department_workbook_contains_only_its_items(self):
        item = dict(id='1', location='Ⅳ-1', status='메모', sec=1, top=3, owner='탐구부',
                    priority='권장', old='기존', new='제안', reason='=답변', color='', basis='가상 근거')
        others = [dict(item, id='2', top=5, owner='기록부'), dict(item, id='3', status='승인 대기')]
        buckets, _ = applied_items([item, *others], self.cfg)
        write_changes(self.config.parent, buckets['탐구부'])
        wb = load_workbook(BytesIO((self.config.parent/'변경목록.xlsx').read_bytes()))
        self.addCleanup(wb.close)
        self.assertEqual(wb['변경목록'].max_row, 1)
        self.assertEqual(wb['메모'].max_row, 2)
        self.assertEqual(wb['메모']['I2'].value, '=답변')
        self.assertEqual(wb['메모']['I2'].data_type, 's')

    def test_memo_text_does_not_change_heading_detection(self):
        section = read_xml(self.src, MAIN)
        before = scan_section(section, 1, {}, {})
        ctrl = ET.SubElement(section[1].find(P+'run'), P+'ctrl')
        field = ET.SubElement(ctrl, P+'fieldBegin', type='MEMO')
        paragraph(ET.SubElement(field, P+'subList'), '가상 안건 채택 여부를 알려 주세요.')
        self.assertEqual(scan_section(section, 1, {}, {}), before)


if __name__ == '__main__':
    unittest.main()
