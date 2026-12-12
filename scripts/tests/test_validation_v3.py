"""입력 ZIP이 멀쩡해도 한글이 일부만 읽는 사례를 가상 문서로 재현한다."""
import base64
import json
from pathlib import Path
import shutil
import sys
import subprocess
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
import zipfile

from lxml import etree as ET
from openpyxl import Workbook

from test_dept_flow import MAIN, P, PART, make_book, make_workbook, paragraph, read_xml
from test_apply_flow import rewrite
from apply_changes import apply_changes, read_changes
from year_apply import apply_years
import dept_check
from dept_hwpx import HEAD, HPF, clear_lines, pack, save_part, ser, sha, single_section
from dept_merge import merge
from dept_split import split


class Reader:
    def __init__(self, pages, tables=1, fallback=''):
        self.pages = pages
        self.PageCount = len(pages)
        self.tables = tables
        self.fallback = fallback
        self.moved = False

    def SetTextFile(self, data, fmt, opt):
        return True

    def Run(self, cmd):
        self.moved = cmd == 'MoveDocEnd'

    def GetPageText(self, i, scope):
        assert self.moved and scope == 7
        return self.pages[i]

    def GetTextFile(self, fmt, opt):
        if fmt == 'TEXT':
            return self.fallback
        assert fmt == 'HWPML2X'
        if self.tables is None:
            return ''
        return '<HWPML><BODY>' + '<TABLE/>' * self.tables + '</BODY></HWPML>'

    def Clear(self, mode):
        self.moved = False


class ValidationTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(TemporaryDirectory()))
        self.src = self.folder/'가상.hwpx'
        make_book(self.src)

    def check(self, pages, tables=1, fallback='', expected=2, count=1):
        return dept_check.check_document(Reader(pages, tables, fallback), self.src,
                                         expected_pages=expected, expected_tables=count)

    def test_open_is_insufficient_even_when_zip_has_all_tables(self):
        row = self.check(['앞부분'])
        self.assertFalse(row['ok'])
        self.assertEqual(row['pages'], 1)
        self.assertFalse(row['last_found'])
        self.assertIn('쪽', str(row['errors']))
        self.assertIn('마지막', str(row['errors']))
        self.assertFalse(self.check(['앞', '중간'])['ok'])
        self.assertFalse(self.check(['Ⅴ. 마무리'])['ok'])
        self.assertFalse(self.check(['앞', 'Ⅴ. 마무리', ''])['ok'])

    def test_tables_in_memory_and_baseline_are_independent(self):
        pages = ['앞', 'Ⅴ. 마무리']
        self.assertTrue(self.check(pages)['ok'])
        self.assertFalse(self.check(pages, tables=0)['ok'])
        self.assertFalse(self.check(pages, tables=None)['ok'])
        self.assertFalse(self.check(pages, count=2)['ok'])

    def test_last_body_cell_tail_not_blank_footer_or_memo(self):
        def change(root):
            run = paragraph(root, '')
            row = ET.SubElement(ET.SubElement(run, P+'tbl'), P+'tr')
            cell = ET.SubElement(row, P+'tc')
            end = paragraph(ET.SubElement(cell, P+'subList'), '가상')
            ET.SubElement(end.find(P+'t'), P+'lineBreak').tail = '끝칸'
            for tag in ('footer', 'header', 'masterPage', 'fieldBegin'):
                node = ET.SubElement(run, P+tag, type='MEMO')
                paragraph(ET.SubElement(node, P+'subList'), '장식용 글')
            paragraph(root, '  ')
        dst = self.folder/'꼬리.hwpx'
        rewrite(self.src, dst, MAIN, change)
        self.src = dst
        self.assertTrue(self.check(['가상\r\n끝 칸', ''], 2, count=2)['ok'])
        self.assertFalse(self.check(['가상', '장식용 글'], 2, count=2)['ok'])
        self.assertTrue(self.check(['', ''], 2, '가상 끝칸', count=2)['ok'])
        self.assertFalse(self.check(['가상', ''], 2, '가상 끝칸', count=2)['ok'])

    def test_bad_baseline_and_truncated_parts_fail(self):
        a = dept_check.check_document(Reader(['표지', 'Ⅴ. 마무리']), self.src)
        self.assertTrue(a['ok'])
        part = dept_check.check_document(Reader(['이전 내용', 'Ⅴ. 마무리']), self.src,
                                         expected_pages=2, expected_tables=1,
                                         expected_text=['표지', 'Ⅴ. 마무리'])
        self.assertFalse(part['ok'])
        self.assertNotIn('이전 내용', json.dumps(part, ensure_ascii=False))

    def test_lost_xml_ending_even_when_counts_match(self):
        dst = self.folder/'끝누락.hwpx'
        rewrite(self.src, dst, MAIN, lambda root: root.remove(root[-1]))
        h = Reader(['표지', '2030학년도 관찰 계획'])
        original = h.SetTextFile
        def open_file(data, fmt, opt):
            h.pages[-1] = ('2030학년도 관찰 계획' if data == encoded
                           else '2030학년도 관찰 계획 Ⅴ. 마무리')
            return original(data, fmt, opt)
        encoded = base64.b64encode(dst.read_bytes()).decode('ascii')
        h.SetTextFile = open_file
        rows = dept_check.check_batch(h, [dst], baseline=self.src)
        self.assertTrue(rows[0]['ok'])
        self.assertFalse(rows[1]['ok'])
        self.assertTrue(rows[1]['last_found'])
        self.assertIn('기준본의 마지막', str(rows[1]['errors']))

    def test_cli_failure_writes_safe_json_and_returns_nonzero(self):
        report = self.folder/'확인.json'
        def fake_worker(job, args, timeout):
            paths, baseline, parts, pages, tables, result = args
            rows = dept_check.check_batch(Reader(['앞']), paths, baseline, parts, pages, tables)
            result.write_text(json.dumps(rows), encoding='utf-8')
        with patch.object(dept_check, 'run_timed', fake_worker), self.assertRaises(SystemExit) as stop:
            dept_check.main([str(self.src), '--expected-pages', '2', '--expected-tables', '1',
                             '--out', str(report)])
        self.assertEqual(stop.exception.code, 1)
        data = report.read_text(encoding='utf-8')
        self.assertNotIn('마무리', data)
        self.assertFalse(json.loads(data)[0]['ok'])

    def test_part_mapping_keeps_first_last_inclusive_and_rejects_missing_file(self):
        mapping = self.folder/'쪽범위.json'
        mapping.write_text(json.dumps({self.src.name: [2, 3, 1]}), encoding='utf-8')
        parts = dept_check.part_map(mapping, [self.src])
        with self.assertRaises(ValueError):
            dept_check.part_map(mapping, [self.src, self.folder/'누락.hwpx'])
        h = Reader(['표지', 'Ⅴ. 마무리'])
        base = self.folder/'원문.hwpx'
        shutil.copyfile(self.src, base)
        pages = iter([['들어가는 글', '표지', 'Ⅴ. 마무리'], ['표지', 'Ⅴ. 마무리']])
        def open_file(*args):
            h.pages = next(pages)
            h.PageCount = len(h.pages)
            return True
        h.SetTextFile = open_file
        self.assertTrue(all(r['ok'] for r in dept_check.check_batch(h, [self.src], base, parts)))

    def test_master_page_not_left_dangling_and_multiple_sections_kept(self):
        a, b = (read_xml(self.src, n) for n in (PART, MAIN))
        for root in (a, b):
            ET.SubElement(root.find('.//'+P+'secPr'), P+'masterPage', idRef='old')
        for i, roots in enumerate((a, [a, b]), 1):
            dst = self.folder/f'부분{i}.hwpx'
            with zipfile.ZipFile(self.src) as z:
                save_part(z, dst, roots)
            self.assertEqual(read_xml(dst, HEAD).get('secCnt'), str(i))
            for n in (PART, MAIN)[:i]:
                self.assertIsNone(read_xml(dst, n).find('.//'+P+'masterPage'))
            refs = [x.get('idref') for x in read_xml(dst, HPF).findall('.//{*}spine/{*}itemref')]
            self.assertEqual(refs, ['header', 'section0', 'section1'][:i+1])

    def test_master_art_and_all_package_links_are_excluded(self):
        with zipfile.ZipFile(self.src) as z:
            entries = {n: z.read(n) for n in z.namelist()}
        hpf = ET.fromstring(entries[HPF])
        meta = ET.Element('manifest')
        container = ET.Element('container')
        for key, name in [('bg', 'Contents/masterpage0.xml'), ('art', 'BinData/art.png')]:
            ET.SubElement(hpf.find('manifest'), 'item', id=key, href=name)
            ET.SubElement(meta, 'file-entry', {'full-path': name})
            ET.SubElement(container, 'rootfile', {'full-path': name})
        entries.update({HPF: ser(hpf), 'META-INF/manifest.xml': ser(meta),
                        'META-INF/container.xml': ser(container),
                        'Contents/masterpage0.xml': b'<bg binaryItemIDRef="art"/>',
                        'BinData/art.png': b'fictional background'})
        src, dst = self.folder/'바탕쪽.hwpx', self.folder/'배포.hwpx'
        pack(src, entries)
        part = read_xml(src, PART)
        sp = part.find('.//'+P+'secPr')
        sp.set('masterPageCnt', '1')
        ET.SubElement(sp, P+'masterPage', idRef='bg')
        with zipfile.ZipFile(src) as z:
            save_part(z, dst, part)
        with zipfile.ZipFile(dst) as z:
            self.assertNotIn('Contents/masterpage0.xml', z.namelist())
            self.assertNotIn('BinData/art.png', z.namelist())
            for name in (HPF, 'META-INF/manifest.xml', 'META-INF/container.xml'):
                self.assertNotIn(b'art.png', z.read(name))
                self.assertNotIn(b'masterpage0.xml', z.read(name))
        self.assertEqual(read_xml(dst, PART).find('.//'+P+'secPr').get('masterPageCnt'), '0')

    def test_section_controls_in_front_of_wrapped_text_shift_offsets(self):
        body = read_xml(self.src, MAIN)
        old_line(body[3])
        body[3].find(P+'linesegarray/'+P+'lineseg').set('horzsize', '2000')
        body[3].find('.//'+P+'t').text = '가나다라'
        part = single_section({1: body}, dict(sec=1, start=3, end=4))
        self.assertEqual([e.get('textpos') for e in part[0].iter(P+'lineseg')], ['0', '18'])

    def test_multi_section_reply_held_without_partial_application(self):
        xlsx, config, batch = (self.folder/f for f in ('요청.xlsx', '범위.json', '회차'))
        make_workbook(xlsx)
        dep = dict(name='가상부', ranges=[dict(sec=0, start=0, end=1), dict(sec=1, start=0, end=5)])
        cfg = dict(source_sha256=sha(self.src), confirmed=True, deadline='2030-01-01', departments=[dep])
        config.write_text(json.dumps(cfg), encoding='utf-8')
        split(self.src, xlsx, config, batch, mode='requests')
        shutil.copyfile(batch/'배포'/'가상부'/'가상부.hwpx', batch/'회신'/'가상부_회신.hwpx')
        statuses, _ = merge(self.src, batch, self.folder/'수합')
        self.assertEqual(statuses[0][1], '보류')
        self.assertIn('구역', statuses[0][4])


def old_line(para):
    ET.SubElement(para.find(P+'linesegarray'), P+'lineseg', textpos='99', horzsize='30000',
                  vertpos='50', vertsize='1000', textheight='1000', spacing='300')


def mixed(root):
    run = root[4].find(P+'run')
    run.insert(0, ET.Element(P+'t'))
    run[0].text = '긴 표 안내'
    old_line(root[4])
    for cell in run.iter(P+'tc'):
        ET.SubElement(cell, P+'cellSz', width='2500')
        ET.SubElement(cell, P+'cellMargin', left='250', right='250')
        old_line(cell.find('.//'+P+'p'))


class ReflowTests(unittest.TestCase):
    def setUp(self):
        self.d = Path(self.enterContext(TemporaryDirectory()))
        self.src, self.out = self.d/'본문.hwpx', self.d/'수정.hwpx'
        make_book(self.d/'가상.hwpx')
        rewrite(self.d/'가상.hwpx', self.src, MAIN, mixed)

    def tool(self, name, data):
        spec = self.d/'설정.json'
        spec.write_text(json.dumps(data), encoding='utf-8')
        subprocess.run([sys.executable, Path(__file__).resolve().parents[1]/name,
                        self.src, self.out, spec], check=True)
        return read_xml(self.out, MAIN)[4]

    def test_sentence_before_table_and_wrapped_cell(self):
        top = self.tool('sentence_fix.py', [dict(old='긴 표 안내', new='표'),
                                            dict(old='시기', new='가나다라마')])
        self.assertEqual(top.find(P+'run/'+P+'t').text, '표')
        self.assertNotIn('99', [s.get('textpos') for s in top.findall(P+'linesegarray/'+P+'lineseg')])
        cells = list(top.iter(P+'tc'))
        self.assertEqual([s.get('textpos') for s in cells[0].iter(P+'lineseg')], ['0', '2', '4'])
        self.assertEqual([s.get('textpos') for s in cells[1].iter(P+'lineseg')], ['99'])

    def test_teacher_can_look_up_exact_cell_without_unzipping(self):
        script = Path(__file__).resolve().parents[1]/'hwpx2txt.py'
        subprocess.run([sys.executable, script, self.src, self.d, '--positions'], check=True)
        rows = json.loads((self.d/'본문_위치.json').read_text(encoding='utf-8'))
        self.assertEqual([(r['text'], r['table_path'], r['row'], r['col'])
                          for r in rows if r['sec'] == 1 and r['top'] == 4],
                         [('긴 표 안내', '', None, None), ('시기', '0', 0, 0), ('봄', '0', 0, 1)])

    def test_table_fill_reflows_only_edited_cell(self):
        top = self.tool('table_fill.py', [dict(sec=1, top=4, check='시기', cells={'0,1': '가나다라'})])
        cell = list(top.iter(P+'tc'))[1]
        self.assertEqual([s.get('horzsize') for s in cell.iter(P+'lineseg')], ['2000', '2000'])
        self.assertEqual(top.find(P+'linesegarray/'+P+'lineseg').get('textpos'), '99')

    def test_reflow_breaks_and_tail_preserve_control_offsets(self):
        top = read_xml(self.src, MAIN)[4]
        p = top.find('.//'+P+'tc/'+P+'subList/'+P+'p')
        t = p.find(P+'run/'+P+'t')
        t.text = '가'
        ET.SubElement(t, P+'lineBreak').tail = '나다라'
        for _ in range(2):
            clear_lines(p)
        lines = list(p.iter(P+'lineseg'))
        self.assertEqual([int(x.get('textpos')) for x in lines], [0, 2, 4])
        self.assertEqual([int(x.get('vertpos')) for x in lines], [50, 1350, 2650])

    def test_inline_table_counts_as_control_not_descendant_text(self):
        p = read_xml(self.src, MAIN)[4]
        p.find(P+'run/'+P+'t').text = '표'
        tbl = p.find('.//'+P+'tbl')
        ET.SubElement(tbl, P+'pos', treatAsChar='1')
        ET.SubElement(tbl, P+'sz', width='30000', height='4500')
        ET.SubElement(tbl.getparent(), P+'t').text = '뒤'
        clear_lines(p)
        lines = p.findall(P+'linesegarray/'+P+'lineseg')
        self.assertEqual([s.get('textpos') for s in lines], ['0', '1', '9'])
        self.assertGreaterEqual(int(lines[1].get('vertsize')), 4500)
        self.assertEqual(len(list(tbl.iter(P+'lineseg'))), 2)

    def test_marked_edits_regenerate_before_hashing_and_years_reflow_again(self):
        book = Workbook()
        sheet = book.active
        sheet.title = '반영목록'
        sheet.append(['번호', '위치', '근거', '중요도', '현재 문장', '제안 문장', '확인'])
        sheet.append([1, '표 앞', '가상', '필수', '긴 표 안내', '2030', '승인'])
        sheet.append([2, '첫 칸', '가상', '필수', '시기', '2030', '승인'])
        sheet.append([3, '끝 칸', '가상', '필수', '봄', '다시 확인', '메모'])
        src, log = self.d/'안건.xlsx', self.d/'변경.xlsx'
        book.save(src)
        rows = apply_changes(self.src, src, self.out, log)
        self.assertEqual(rows, read_changes(log, self.out))
        before = read_xml(self.out, MAIN)[4]
        self.assertEqual([s.get('textpos') for s in before.iter(P+'lineseg')], ['0', '0', '0'])
        target = self.d/'다음.hwpx'
        items = [dict(i=i, old='2030', new='2031년도' if i in (1, 2) else '2030', cat='지정')
                 for i in range(4)]
        apply_years(self.out, target, dict(items=items))
        after = read_xml(target, MAIN)[4]
        cell = after.find('.//'+P+'tc')
        self.assertEqual([s.get('textpos') for s in cell.iter(P+'lineseg')], ['0', '4'])
        self.assertEqual(''.join(cell.itertext()), '2031년도')
        self.assertEqual(len(list(after.iter(P+'fieldBegin'))), 1)
        self.assertEqual(len(list(after.iter(P+'tbl'))), 1)

    def test_shared_cell_margin_takes_precedence_and_breaks_survive(self):
        def margin(root):
            table = root[4].find('.//'+P+'tbl')
            ET.SubElement(table, P+'inMargin', left='750', right='750')
            table.find('.//'+P+'tc').set('hasMargin', '0')
        prior = self.src
        self.src = self.d/'공통여백.hwpx'
        rewrite(prior, self.src, MAIN, margin)
        top = self.tool('table_fill.py', [dict(sec=1, top=4, check='시기', cells={'0,0':'가나\n다'})])
        first = top.find('.//'+P+'tc')
        self.assertEqual([s.get('textpos') for s in first.iter(P+'lineseg')], ['0', '1', '3'])
        self.assertEqual(first.find('.//'+P+'lineBreak').tail, '다')
