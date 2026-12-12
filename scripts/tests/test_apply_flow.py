"""가상 학교교육계획의 승인·메모부터 부서 회신 수합까지 실제 파일로 검증한다."""
from contextlib import redirect_stdout
from io import BytesIO, StringIO
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
import zipfile

from lxml import etree as ET
from openpyxl import Workbook, load_workbook

from test_dept_flow import MAIN, PART, make_book, read_csv, read_xml
from apply_changes import apply_changes, read_changes
from dept_detect import detect
from dept_hwpx import H, HEAD, P, pack, ser
from dept_merge import body_text, colored_lines, colors, memos, merge
from dept_split import split
from hwpx2txt import paragraphs


def rewrite(src, dst, entry, edit):
    with zipfile.ZipFile(src) as z:
        entries = {n: z.read(n) for n in z.namelist()}
    root = ET.fromstring(entries[entry])
    edit(root)
    entries[entry] = ser(root)
    pack(dst, entries)


def divide_runs(body):
    for p, pieces in [(body[3], ['함께 읽', '는다.']),
                      (body[4].findall('.//'+P+'tc')[1].find('.//'+P+'p'), ['이른 ', '봄 행사'])]:
        p.find('.//'+P+'t').text = pieces[0]
        run = ET.Element(P+'run', charPrIDRef='1')
        ET.SubElement(run, P+'t').text = pieces[1]
        p.insert(1, run)


class ApplyFlowTests(unittest.TestCase):
    def setUp(self):
        self.d = Path(self.enterContext(TemporaryDirectory()))
        self.enterContext(redirect_stdout(StringIO()))
        self.src = self.d/'v07_평가.hwpx'
        self.dst = self.d/'v08_교육청반영.hwpx'
        self.xlsx = self.d/'반영목록.xlsx'
        self.log = self.d/'변경목록.xlsx'
        make_book(self.d/'가상.hwpx')
        rewrite(self.d/'가상.hwpx', self.src, MAIN, divide_runs)
        self.original = self.src.read_bytes()

    def apply(self, data, **options):
        book = Workbook()
        s = book.active
        s.title = '반영목록'
        s.append(['번호', '위치', '근거', '중요도', '현재 문장', '제안 문장', '교육과정부장 확인',
                  '처리 방식', '메모', '구역', '최상위 문단'])
        for i, values in enumerate(data, 1):
            s.append([i, '가상 절', '가상 자료', '권장', *values])
        book.save(self.xlsx)
        rows = apply_changes(self.src, self.xlsx, self.dst, self.log, **options)
        self.assertEqual(self.original, self.src.read_bytes())
        self.assertEqual(rows, read_changes(self.log, self.dst))
        return rows

    def test_apply_split_merge(self):
        rows = self.apply([
            ['함께 읽는다.', '함께 쓴다.', '승인'],
            ['이른 봄 행사', '이른 가을 행사', '반영'],
            ['시기', '활동 시기', '승인', '학교 여건', '일정을 정할 수 있나요?'],
            ['매주 기록한다.', '매달 기록한다.', '승인', '신규 사업'],
            ['2030학년도 관찰 계획', '2031학년도 관찰 계획', ''],
            ['없는 내용', '보완', '승인'],
        ])
        self.assertEqual([r['status'] for r in rows], ['반영', '반영', '메모', '메모', '승인 대기', '못 찾음'])
        self.assertEqual([r['marked'] for r in rows], ['예', '예', '아니요', '아니요', '아니요', '아니요'])
        self.assertEqual([r['top'] for r in rows], [3, 4, 4, 6, None, None])
        root = read_xml(self.dst, MAIN)
        head = read_xml(self.dst, HEAD)
        props = head.find('.//'+H+'charProperties')
        self.assertEqual(int(props.get('itemCnt')), len(props))
        self.assertEqual(len(props), 4)
        self.assertEqual([p.get('height') for p in props], ['1000', '1500'] * 2)
        self.assertEqual(body_text(root[3]), ['함께 쓴다.'])
        self.assertIsNone(root[3].find(P+'linesegarray'))
        self.assertEqual(body_text(root[4])[-2:], ['시기', '이른 가을 행사'])
        self.assertEqual(body_text(root[6]), ['매주 기록한다.'])
        self.assertEqual(body_text(root[8]), ['2030학년도 관찰 계획'])
        marked = ''.join(ch for s, ink in colored_lines(root, colors(head))
                         for ch, color in zip(s, ink) if color == '#FF0000')
        self.assertEqual(marked, '쓴가을')
        self.assertEqual(memos(root[4]), ['[반영목록 3] 일정을 정할 수 있나요?'])
        fields = list(root.iter(P+'fieldBegin'))
        self.assertEqual(len({f.get('id') for f in fields}), 2)
        self.assertEqual([f.get('id') for f in fields], [f.get('beginIDRef') for f in root.iter(P+'fieldEnd')])
        with zipfile.ZipFile(self.dst) as z:
            self.assertIsNone(z.testzip())
            self.assertEqual(z.namelist()[0], 'mimetype')
            self.assertEqual(z.getinfo('mimetype').compress_type, zipfile.ZIP_STORED)
        unchanged = self.dst.read_bytes()

        config, batch, out = self.d/'범위.json', self.d/'1차', self.d/'수합'
        cfg = detect(self.dst)
        cfg.update(confirmed=True, deadline='2031-01-15', reference_tables=['공통시수.xlsx'])
        Workbook().save(self.d/'공통시수.xlsx')
        config.write_text(json.dumps(cfg), encoding='utf-8')
        manifest = split(self.dst, self.log, config, batch)
        self.assertEqual([[i['id'] for i in d['items']] for d in manifest['departments']],
                         [['1', '2', '3'], ['4'], []])
        dep = batch/'배포'/'탐구부'
        self.assertTrue((dep/'참고표'/'공통시수.xlsx').exists())
        sheet = load_workbook(BytesIO((dep/'변경목록.xlsx').read_bytes()))
        self.assertEqual(sheet['변경목록'].max_row, 3)
        self.assertEqual(sheet['메모'].max_row, 2)
        self.assertEqual(sheet['메모']['A2'].value, '3')
        sheet.close()
        sent = dep/'탐구부.hwpx'
        self.assertNotIn('매달', ''.join(read_xml(sent, PART).itertext()))
        guide = (dep/'작성안내.txt').read_text(encoding='utf-8-sig')
        for phrase in ('빨간색', '범위 밖', '탐구부_회신.hwpx', '2031-01-15'):
            self.assertIn(phrase, guide)

        def reply(root):
            for run in root[2].findall(P+'run'):
                run.set('charPrIDRef', '0')
            for t in root[3].iter(P+'t'):
                if t.text == '가을':
                    t.text = '여름'

        rewrite(sent, batch/'회신'/'탐구부_회신.hwpx', PART, reply)
        rewrite(batch/'배포'/'기록부'/'기록부.hwpx', batch/'회신'/'기록부_회신.hwpx', PART,
                lambda root: ET.SubElement(root[1].find(P+'run'), P+'tbl'))
        merge(self.dst, batch, out)
        self.assertEqual(unchanged, self.dst.read_bytes())
        status = read_csv(out/'회신현황.csv')
        self.assertEqual([r['상태'] for r in status], ['수합', '보류', '미회신'])
        self.assertNotEqual(status[0]['서식 비교'], '동일')
        checks = read_csv(out/'요청점검표.csv')
        self.assertEqual(checks[0]['회신 색 표시'], '표시 정리')
        self.assertEqual(checks[1]['대조 결과'], '반영 후 수정·확인')
        self.assertEqual(checks[2]['회신 메모'], '메모 유지')
        merged = read_xml(out/'수합본.hwpx', MAIN)
        self.assertIn('이른 여름 행사', body_text(merged[4]))
        self.assertEqual(memos(merged), memos(root))
        self.assertEqual(body_text(merged[6]), ['매주 기록한다.'])
        self.assertEqual(body_text(merged[9]), body_text(root[9]))
        self.assertEqual(body_text(read_xml(out/'수합본.hwpx', PART)), ['전체 차례'])

    def test_not_approved_missing_duplicate_sensitive_or_overlapping(self):
        rows = self.apply([
            ['학년도', '가상', '승인'], ['시기이른 봄 행사', '다른 칸', '승인'],
            ['함께 읽는다.', '변경', '승인'], ['읽는다.', '추가', '반영'],
            ['기록한다.', '연락처', '승인'], ['가상', '안내', '="승인"'],
            ['2030학년도 계획', '공통', '미반영'], ['봄', '여름', '승인', '미확정'],
            ['기록한다.', '바꿈', '승인', '', '', 1, 2],
        ])
        self.assertEqual([r['status'] for r in rows],
                         ['중복', '못 찾음', '보류', '보류', '보류', '보류', '승인 대기', '보류', '못 찾음'])
        self.assertEqual(rows[4]['new'], '')
        self.assertEqual(body_text(read_xml(self.dst, MAIN)), body_text(read_xml(self.src, MAIN)))

    def test_position_color_and_multiple_changes_in_one_run(self):
        rows = self.apply([['2030', '2031', '승인', '', '', 1, 2],
                           ['계획', '자료 계획', '승인', '', '', 1, 2],
                           ['관찰', '확인', '메모', '', '', 1, 8]], color='#aa1234')
        self.assertEqual([r['color'] for r in rows], ['#AA1234', '#AA1234', ''])
        root = read_xml(self.dst, MAIN)
        self.assertEqual(body_text(root[2]), ['2031학년도 자료 계획'])
        self.assertEqual(body_text(root[8]), ['2030학년도 관찰 계획'])
        self.assertEqual(memos(root[8]), ['[반영목록 3] 확인'])
        with self.assertRaises(ValueError):
            read_changes(self.log, self.src)
        with self.assertRaises(FileExistsError):
            apply_changes(self.src, self.xlsx, self.src, self.d/'새목록.xlsx')
        with self.assertRaises(FileExistsError):
            apply_changes(self.src, self.xlsx, self.d/'새본문.hwpx', self.log)
        self.assertFalse((self.d/'새본문.hwpx').exists())
        book = load_workbook(BytesIO(self.log.read_bytes()))
        book['변경목록']['D2'] = 0
        book.save(self.log)
        with self.assertRaises(ValueError):
            read_changes(self.log, self.dst)

    def test_deletion_and_no_chained_replacement(self):
        rows = self.apply([['이른 봄 행사', '봄 행사', '승인'], ['함께', '다같이', '반영'],
                           ['다같이', '끝', '반영']])
        self.assertEqual(rows[0]['marked'], '아니요')
        self.assertEqual(rows[2]['status'], '못 찾음')
        root = read_xml(self.dst, MAIN)
        self.assertEqual(body_text(root[3]), ['다같이 읽는다.'])
        self.assertIn('봄 행사', body_text(root[4]))

    def test_memo_keeps_body_and_plain_text_excludes_notes(self):
        rows = self.apply([['이른 봄 행사', '가상 안건', '승인', '미정'],
                           ['함께 읽는다.', '검토할 내용', '판단 필요'],
                           ['매주 기록한다.', '다른 내용', '', '메모', '아직 미승인']])
        self.assertEqual([r['status'] for r in rows], ['메모', '메모', '승인 대기'])
        self.assertEqual(list(paragraphs(self.src)), list(paragraphs(self.dst)))
        self.assertEqual(memos(read_xml(self.dst, MAIN)),
                         ['[반영목록 2] 검토할 내용', '[반영목록 1] 가상 안건'])

    def test_year_apply_shared_marking(self):
        plan = self.d/'연도.json'
        plan.write_text(json.dumps({'items': [
            dict(i=0, old='2030', new='2031', cat='날짜 확인'),
            dict(i=1, old='2030', new='2030', cat='그대로')]}), encoding='utf-8')
        script = Path(__file__).resolve().parents[1]/'year_apply.py'
        subprocess.run([sys.executable, script, self.src, self.dst, plan], check=True, capture_output=True)
        root = read_xml(self.dst, MAIN)
        palette = colors(read_xml(self.dst, HEAD))
        self.assertEqual(body_text(root[2]), ['2031학년도 계획'])
        self.assertEqual(body_text(root[8]), ['2030학년도 관찰 계획'])
        self.assertEqual(palette[root[2].find(P+'run').get('charPrIDRef')], '#FF0000')
        self.assertEqual(self.original, self.src.read_bytes())


if __name__ == '__main__':
    unittest.main()
