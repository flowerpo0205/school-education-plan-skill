"""표지와 부서 본문이 다른 구역에 있는 가상 HWPX."""
import json
import zipfile
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from lxml import etree as ET
from openpyxl import load_workbook

from test_dept_flow import H, P, S, make_workbook, paragraph, read_xml, texts
from dept_detect import detect
from dept_hwpx import read_sections
from dept_outline import selected_ranges
from dept_split import applied_items, split, write_changes


def table(run, *cells):
    tbl = ET.SubElement(run, P+'tbl', rowCnt='1', colCnt=str(len(cells)))
    tr = ET.SubElement(tbl, P+'tr')
    for i, value in enumerate(cells):
        cell = ET.SubElement(tr, P+'tc')
        paragraph(ET.SubElement(cell, P+'subList'), value)
        ET.SubElement(cell, P+'cellAddr', rowAddr='0', colAddr=str(i))


def make_cover_book(path):
    first, middle, last = [ET.Element(S+'sec') for _ in range(3)]
    paragraph(first, 'Ⅳ. 부서별 운영 계획')
    ET.SubElement(paragraph(first, '', True), P+'pic')
    run = paragraph(first, '')
    table(run, '10. 물결부')
    table(run, '자료기록부', '가상 표의 내용을 별도로 검토하는 아주 긴 문장입니다.' * 3, '73')
    paragraph(middle, '')
    run = paragraph(last, '물결 탐색')
    for tag, label in [('header', 'Ⅴ. 새 장'), ('footer', '15. 모래부'),
                       ('masterPage', '16. 그림부')]:
        paragraph(ET.SubElement(ET.SubElement(run, P+tag), P+'subList'), label)
    paragraph(last, '활동기록부')
    paragraph(last, '물결 마무리')
    ET.SubElement(paragraph(last, '', True), P+'pic')
    table(paragraph(last, ''), '11 별빛ㆍ관찰부')
    paragraph(last, '별빛 마무리')
    run = paragraph(last, '', True)
    paragraph(ET.SubElement(ET.SubElement(run, P+'drawText'), P+'subList'), '12) 빛살팀')
    paragraph(last, '빛살 마무리')
    paragraph(last, 'Ⅴ. 부록')
    paragraph(last, '부록 내용')
    head = ET.Element(H+'head', secCnt='3')
    hpf = ET.Element('package')
    manifest = ET.SubElement(hpf, 'manifest')
    spine = ET.SubElement(hpf, 'spine')
    with zipfile.ZipFile(path, 'x') as z:
        z.writestr('mimetype', 'application/hwp+zip')
        for key, node in [('header', head), ('section0', first), ('section1', middle), ('section2', last)]:
            href = f'Contents/{key}.xml'
            ET.SubElement(manifest, 'item', id=key, href=href)
            ET.SubElement(spine, 'itemref', idref=key)
            z.writestr(href, ET.tostring(node, encoding='utf-8'))
        z.writestr('Contents/content.hpf', ET.tostring(hpf, encoding='utf-8'))


class CoverRanges(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(self.enterContext(TemporaryDirectory()))
        self.src = self.tmp/'가상.hwpx'
        make_cover_book(self.src)
        self.ranges = [dict(sec=0, start=1, end=3), dict(sec=1, start=0, end=1),
                       dict(sec=2, start=0, end=3)]

    def test_numbered_cover_across_sections(self):
        cfg = detect(self.src)
        self.assertFalse(cfg['confirmed'])
        self.assertFalse(cfg['departments'])
        names = ['물결부', '별빛·관찰부', '빛살팀']
        self.assertEqual([c['candidate'] for c in cfg['candidates']
                          if c['candidate'] in names], names)
        self.assertEqual([(c['sec'], c['top']) for c in cfg['candidates']
                          if c['title'] == '[그림]'], [(0, 1), (2, 3)])
        roster = [dict(name=name, aliases=[f'Ⅳ-{i}']) for i, name in enumerate(names, 10)]
        roster[1]['aliases'].append('별빛ㆍ관찰부')
        marks = [((0, 1), '물결부'), ((2, 3), '별빛·관찰부'), ((2, 6), '빛살팀'), ((2, 8), '끝')]
        with zipfile.ZipFile(self.src) as z:
            cfg['departments'] = selected_ranges(marks, read_sections(z), roster)
        self.assertEqual([d['name'] for d in cfg['departments']], ['물결부', '별빛·관찰부', '빛살팀'])
        a, b, c = cfg['departments']
        self.assertEqual(a['ranges'], self.ranges)
        self.assertIn('Ⅳ-10', a['aliases'])
        self.assertEqual((b['sec'], b['start'], b['end']), (2, 3, 6))
        self.assertIn('Ⅳ-11', b['aliases'])
        self.assertIn('별빛ㆍ관찰부', b['aliases'])
        self.assertEqual((c['start'], c['end']), (6, 8))

    def test_alias_filter_before_end_and_candidates(self):
        cfg = detect(self.src, [dict(name='푸른부', aliases=['10. 물 결 부']),
                                dict(name='관찰팀', aliases=['별빛/관찰부']), dict(name='미등록팀')])
        self.assertEqual([c['candidate'] for c in cfg['candidates'] if c['candidate']], ['푸른부', '관찰팀'])
        marks = [((0, 1), '푸른부'), ((2, 3), '관찰팀'), ((2, 8), '끝')]
        with zipfile.ZipFile(self.src) as z:
            cfg['departments'] = selected_ranges(marks, read_sections(z), [])
        self.assertEqual([d['name'] for d in cfg['departments']], ['푸른부', '관찰팀'])
        a, b = cfg['departments']
        self.assertEqual(a['ranges'], self.ranges)
        self.assertEqual(b['end'], 8)  # 선택하지 않은 빛살팀은 경계를 끊지 않는다.
        self.assertTrue(any('미등록팀' in w for w in cfg['warnings']))
        self.assertTrue(any(c['top'] == 2 and c['sec'] == 0 and '물결부' in c['title']
                            for c in cfg['candidates']))
        self.assertFalse(any('모래부' in c['title'] or '그림부' in c['title'] for c in cfg['candidates']))

    def test_missing_all_retains_candidates(self):
        cfg = detect(self.src, [dict(name='없는부')])
        self.assertEqual(cfg['departments'], [])
        self.assertTrue(any('별빛' in c['title'] for c in cfg['candidates']))
        self.assertTrue(cfg['warnings'])

    def test_unknown_short_title_and_split_number(self):
        root = ET.Element(S+'sec')
        paragraph(root, '별자리연구')
        path = self.tmp/'그밖의제목.hwpx'
        with zipfile.ZipFile(path, 'x') as z:
            z.writestr('Contents/header.xml', ET.tostring(ET.Element(H+'head')))
            z.writestr('Contents/section0.xml', ET.tostring(root))
        cfg = detect(path)
        self.assertFalse(cfg['departments'])
        self.assertEqual(cfg['candidates'][0]['title'], '별자리연구')
        table(paragraph(root, ''), '11.', '해돋이부')
        other = self.tmp/'번호분리.hwpx'
        with zipfile.ZipFile(other, 'x') as z:
            z.writestr('Contents/header.xml', ET.tostring(ET.Element(H+'head')))
            z.writestr('Contents/section0.xml', ET.tostring(root))
        cfg = detect(other)
        self.assertEqual([c['candidate'] for c in cfg['candidates'] if c['candidate']], ['해돋이부'])

    def split(self, cfg):
        book = self.tmp/'목록.xlsx'
        make_workbook(book)
        path = self.tmp/'범위.json'
        path.write_text(json.dumps(cfg), encoding='utf-8')
        return split(self.src, book, path, self.tmp/'회차', mode='requests', trial=True)

    def test_multi_section_distribution(self):
        cfg = detect(self.src)
        cfg['departments'] = [dict(name='물결부', ranges=self.ranges),
                              dict(name='별빛부', ranges=[dict(sec=2, start=3, end=6)])]
        result = self.split(cfg)
        a, b = result['departments']
        self.assertEqual(a['ranges'], self.ranges)
        self.assertEqual(a['tables'], 2)
        self.assertEqual((b['sec'], b['start'], b['end']), (2, 3, 6))
        self.assertNotIn('ranges', b)
        path = self.tmp/'회차'/'배포'/'물결부'/'물결부.hwpx'
        self.assertEqual(read_xml(path, 'Contents/header.xml').get('secCnt'), '3')
        self.assertIn('물결 마무리', texts(read_xml(path, 'Contents/section2.xml')))
        self.assertNotIn('별빛 마무리', texts(read_xml(path, 'Contents/section2.xml')))
        row = dict(id='1', sec=2, top=2, location='물결부', status='메모', reason='확인')
        buckets, log = applied_items([row], cfg)
        self.assertEqual(log[0]['departments'], ['물결부'])
        self.assertEqual(buckets['물결부'], [row])

    def test_cell_address_reaches_both_sheets(self):
        item = dict(id='1', location='물결부', sec=0, top=2, priority='필수', old='봄',
                    new='가을', basis='가상 근거', status='반영', color='#FF0000',
                    table_path='0/1', row=0, col=3)
        write_changes(self.tmp, [item, dict(item, id='2', status='메모', reason='검토')])
        book = load_workbook(self.tmp/'변경목록.xlsx', read_only=True)
        self.addCleanup(book.close)
        for ws in book:
            header, row = ws.values
            self.assertEqual(header[-3:], ('표 경로', '행', '열'))
            self.assertEqual(row[-3:], ('0/1', 0, 3))

    def test_mixed_or_overlapping_ranges_fail_before_writing(self):
        for depts in [[dict(name='구름부', sec=0, start=1, end=2, ranges=self.ranges)],
                      [dict(name='구름부', ranges=self.ranges), dict(name='물결부', sec=2, start=1, end=3)],
                      [dict(name='구름부', ranges=self.ranges[::-1])]]:
            cfg = detect(self.src)
            cfg['departments'] = depts
            with self.subTest(depts=depts), self.assertRaisesRegex(ValueError, '범위'):
                self.split(cfg)
            self.assertFalse((self.tmp/'회차').exists())
