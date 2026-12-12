"""가상 HWPX와 반영목록으로 부서별 배포부터 회신 수합까지 확인한다."""
import csv
import json
import sys
import unittest
import zipfile
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory

from lxml import etree as ET
from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from dept_detect import detect
from dept_hwpx import read_sections
from dept_outline import selected_ranges
from dept_merge import merge
from dept_split import split

P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
H = '{http://www.hancom.co.kr/hwpml/2011/head}'
S = '{http://www.hancom.co.kr/hwpml/2011/section}'
PART = 'Contents/section0.xml'
MAIN = 'Contents/section1.xml'


def paragraph(parent, value, cover=False):
    p = ET.SubElement(parent, P+'p', pageBreak='1' if cover else '0', paraPrIDRef='0')
    run = ET.SubElement(p, P+'run', charPrIDRef='1' if cover else '0')
    if len(parent) == 1 and parent.tag == S+'sec':
        ET.SubElement(run, P+'secPr')
        ET.SubElement(ET.SubElement(run, P+'ctrl'), P+'colPr')
    if value:
        ET.SubElement(run, P+'t').text = value
    ET.SubElement(p, P+'linesegarray')
    return run


def make_book(path):
    # 프로그램이 읽는 요소만 구성한다. 0번 구역과 1번 구역의 다음 장은 배포 범위 밖이다.
    intro, body = ET.Element(S+'sec'), ET.Element(S+'sec')
    paragraph(intro, '전체 차례')
    paragraph(body, 'Ⅳ. 부서별 운영 계획')
    paragraph(body, '1. 탐구부', True)
    paragraph(body, '2030학년도 계획')
    paragraph(body, '함께 읽는다.')
    tbl = ET.SubElement(paragraph(body, ''), P+'tbl', rowCnt='1', colCnt='2')
    row = ET.SubElement(tbl, P+'tr')
    for col, value in enumerate(['시기', '봄']):
        cell = ET.SubElement(row, P+'tc')
        paragraph(ET.SubElement(cell, P+'subList'), value)
        ET.SubElement(cell, P+'cellAddr', rowAddr='0', colAddr=str(col))
        ET.SubElement(cell, P+'cellSpan', rowSpan='1', colSpan='1')
    paragraph(body, '2. 기록부', True)
    paragraph(body, '매주 기록한다.')
    paragraph(body, '3. 관찰부', True)
    paragraph(body, '2030학년도 관찰 계획')
    paragraph(body, 'Ⅴ. 마무리')

    head = ET.Element(H+'head', secCnt='2')
    props = ET.SubElement(head, H+'charProperties', itemCnt='2')
    for i, height in enumerate(['1000', '1500']):
        ET.SubElement(props, H+'charPr', id=str(i), height=height)
    ET.SubElement(ET.SubElement(head, H+'paraProperties', itemCnt='1'), H+'paraPr', id='0')
    hpf = ET.Element('{http://www.idpf.org/2007/opf}package')
    ET.SubElement(ET.SubElement(hpf, 'metadata'), 'title').text = '전체 차례'
    manifest, spine = ET.SubElement(hpf, 'manifest'), ET.SubElement(hpf, 'spine')
    with zipfile.ZipFile(path, 'x') as z:
        z.writestr('mimetype', 'application/hwp+zip')
        for key, name, root in [('header', 'Contents/header.xml', head),
                                ('section0', PART, intro), ('section1', MAIN, body)]:
            ET.SubElement(manifest, 'item', id=key, href=name)
            ET.SubElement(spine, 'itemref', idref=key)
            z.writestr(name, ET.tostring(root, encoding='utf-8'))
        z.writestr('Contents/content.hpf', ET.tostring(hpf, encoding='utf-8'))
        z.writestr('Preview/PrvText.txt', '전체 차례')


def make_workbook(path):
    wb = Workbook()
    ws = wb.active
    ws.title = '반영목록'
    ws.append(['번호', '위치', '현재 문장', '제안 문장', '근거', '중요도', '사용자 확인'])
    ws.append([1, 'Ⅳ-1', '2030학년도 계획', '2031학년도 계획', '가상', '필수', '승인'])
    ws.append([2, 'Ⅳ-1', '함께 읽는다.', '함께 쓴다.', '가상', '권장', '반영'])
    ws.append([3, 'Ⅳ-1', '봄', '가을', '가상', '필수', '승인'])
    ws.append([4, 'Ⅳ-2', '매주 기록한다.', '매달 기록한다.', '가상', '필수', '승인'])
    ws.append([5, 'Ⅳ-3', '2030학년도 관찰 계획', '2031학년도 관찰 계획', '가상', '필수', ''])
    wb.save(path)


def chosen_book(src):
    """가상 교사가 본문 세 표지와 다음 장에 표시한 입력으로 기존 배포·수합을 검사한다."""
    cfg = detect(src)
    assert not cfg['departments']
    roster = [dict(name=name, aliases=[f'Ⅳ-{i}'])
              for i, name in enumerate(('탐구부', '기록부', '관찰부'), 1)]
    marks = [((1, 1), '탐구부'), ((1, 5), '기록부'), ((1, 7), '관찰부'), ((1, 9), '끝')]
    with zipfile.ZipFile(src) as z:
        cfg['departments'] = selected_ranges(marks, read_sections(z), roster)
    return cfg


def read_xml(path, entry):
    with zipfile.ZipFile(path) as z:
        return ET.fromstring(z.read(entry))


def read_csv(path):
    with path.open(encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))


def texts(root):
    return [t.text or '' for t in root.iter(P+'t')]


class DepartmentFlowTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        folder = Path(tmp.name)
        self.src, self.xlsx = folder/'기준.hwpx', folder/'반영목록.xlsx'
        self.config, self.batch, self.out = folder/'범위.json', folder/'배포회차', folder/'결과'
        make_book(self.src)
        make_workbook(self.xlsx)
        self.original = self.src.read_bytes()
        self.cfg = chosen_book(self.src)
        self.assertFalse(self.cfg['confirmed'])
        self.assertEqual([(d['name'], d['sec'], d['start'], d['end'], d['aliases'])
                          for d in self.cfg['departments']],
                         [('탐구부', 1, 1, 5, ['Ⅳ-1']), ('기록부', 1, 5, 7, ['Ⅳ-2']),
                          ('관찰부', 1, 7, 9, ['Ⅳ-3'])])
        self.cfg.update(confirmed=True, deadline='2031-02-01', replacements=[
            dict(id=str(i), kind='연도', old='2030', new='2031', sec=1, top=top)
            for i, top in [(1, 2), (5, 8)]])
        self.enterContext(redirect_stdout(StringIO()))

    def distribute(self):
        self.config.write_text(json.dumps(self.cfg, ensure_ascii=False), encoding='utf-8')
        split(self.src, self.xlsx, self.config, self.batch, mode='approved')

    def sent(self, name):
        return self.batch/'배포'/name/f'{name}.hwpx'

    def reply(self, name, edit, filename=None):
        dest = self.batch/'회신'/(filename or f'{name}_회신.hwpx')
        with zipfile.ZipFile(self.sent(name)) as src, zipfile.ZipFile(dest, 'x') as dst:
            root = ET.fromstring(src.read(PART))
            edit(root)
            for n in src.namelist():
                dst.writestr(n, ET.tostring(root, encoding='utf-8') if n == PART else src.read(n))

    def collect(self):
        merge(self.src, self.batch, self.out)
        self.assertEqual(self.original, self.src.read_bytes())
        result = self.out/'수합본.hwpx'
        with zipfile.ZipFile(result) as z, zipfile.ZipFile(self.src) as src:
            self.assertIsNone(z.testzip())
            self.assertEqual(ET.tostring(ET.fromstring(z.read(PART))),
                             ET.tostring(ET.fromstring(src.read(PART))))
            self.assertEqual(z.read('Contents/header.xml'), src.read('Contents/header.xml'))
        self.status = {r['부서']: r['상태'] for r in read_csv(self.out/'회신현황.csv')}
        self.checks = {r['번호']: r['대조 결과'] for r in read_csv(self.out/'요청점검표.csv')}
        return read_xml(result, MAIN)

    def test_approved_split_and_merge(self):
        self.distribute()
        self.assertEqual([r['처리'] for r in read_csv(self.batch/'반영결과.csv')],
                         ['자동 반영', '요청', '요청', '요청', '승인 대기'])
        path = self.sent('탐구부')
        with zipfile.ZipFile(path) as z:
            self.assertNotIn(MAIN, z.namelist())
            self.assertNotIn('Preview/PrvText.txt', z.namelist())
            self.assertNotIn('전체 차례'.encode(), z.read('Contents/content.hpf'))
        sent = read_xml(path, PART)
        self.assertEqual(texts(sent), ['1. 탐구부', '2031학년도 계획', '함께 읽는다.', '시기', '봄'])
        self.assertEqual(len(list(sent.iter(P+'secPr'))), 1)
        self.assertEqual(sent[0].get('pageBreak'), '0')
        self.assertIn('2030학년도 관찰 계획', texts(read_xml(self.sent('관찰부'), PART)))
        requests = (path.parent/'반영요청.txt').read_text(encoding='utf-8-sig')
        self.assertIn('함께 쓴다.', requests)
        self.assertNotIn('매달 기록한다.', requests)

        def edits(root):
            # 다른 글자 모양으로 run을 나누어 저장해도 원본 서식을 유지한다.
            root[2].find('.//'+P+'t').text = '함께 '
            run = ET.Element(P+'run', charPrIDRef='1')
            ET.SubElement(run, P+'t').text = '쓴다.'
            root[2].insert(1, run)
            root[3].findall('.//'+P+'tc')[1].find('.//'+P+'t').text = '가을'

        def bad_table(root):
            root[1].find('.//'+P+'t').text = '매달 기록한다.'
            ET.SubElement(root[1].find(P+'run'), P+'tbl')

        self.reply('탐구부', edits)
        self.reply('기록부', bad_table)
        body = self.collect()
        self.assertEqual(self.status, {'탐구부': '수합', '기록부': '보류', '관찰부': '미회신'})
        self.assertEqual(self.checks, {'2': '제안 일치', '3': '제안 일치', '4': '보류'})
        self.assertEqual(texts(body), ['Ⅳ. 부서별 운영 계획', '1. 탐구부', '2031학년도 계획',
                                      '함께 쓴다.', '시기', '가을', '2. 기록부', '매주 기록한다.',
                                      '3. 관찰부', '2030학년도 관찰 계획', 'Ⅴ. 마무리'])
        self.assertEqual(body[1].get('pageBreak'), '1')
        self.assertEqual([r.get('charPrIDRef') for r in body[3].iter(P+'run')], ['0'])
        self.assertIsNone(body[3].find(P+'linesegarray'))
        self.assertEqual(len(list(body.iter(P+'tbl'))), 1)

    def test_empty_reply_cell(self):
        self.distribute()

        def clear_last(root):
            root[3].findall('.//'+P+'tc')[1].find('.//'+P+'t').text = ''

        self.reply('탐구부', clear_last)
        self.collect()
        self.assertEqual(self.checks, {'2': '현재 문장 유지', '3': '삭제·확인', '4': '미회신'})

    def test_empty_sentence_keeps_following_cell_aligned(self):
        self.distribute()

        def clear_and_edit(root):
            root[2].find('.//'+P+'t').text = ''
            root[3].findall('.//'+P+'tc')[1].find('.//'+P+'t').text = '가을'

        self.reply('탐구부', clear_and_edit)
        self.collect()
        self.assertEqual(self.checks, {'2': '삭제·확인', '3': '제안 일치', '4': '미회신'})

    def test_wrong_duplicate_and_corrupt_replies(self):
        self.distribute()
        self.reply('기록부', lambda root: None, '탐구부_회신.hwpx')
        self.reply('기록부', lambda root: None)
        self.reply('기록부', lambda root: None, '기록부_회신 (1).hwpx')
        (self.batch/'회신'/'관찰부_회신.hwpx').write_bytes(b'bad zip')
        body = self.collect()
        self.assertEqual(self.status, {'탐구부': '보류', '기록부': '보류', '관찰부': '보류'})
        self.assertEqual(texts(body), texts(read_xml(self.batch/'자동반영본.hwpx', MAIN)))

    def test_require_confirmation_and_unchanged_baseline(self):
        self.cfg['confirmed'] = False
        with self.assertRaises(ValueError):
            self.distribute()
        self.assertFalse(self.batch.exists())
        self.cfg['confirmed'] = True
        self.distribute()
        with self.assertRaises(FileExistsError):
            self.distribute()
        with zipfile.ZipFile(self.batch/'자동반영본.hwpx', 'a') as z:
            z.writestr('extra', b'changed')
        with self.assertRaises(ValueError):
            merge(self.src, self.batch, self.out)
        self.assertFalse(self.out.exists())


if __name__ == '__main__':
    unittest.main()
