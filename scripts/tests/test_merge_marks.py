"""가상 회신에서 본문, 글자색, 메모를 별도로 검사한다."""
import copy
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from lxml import etree as ET

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from dept_hwpx import H, HEAD, P, pack, ser
from dept_merge import body_text, compare_part, memos


def run(p, value, style):
    node = ET.SubElement(p, P+'run', charPrIDRef=style)
    ET.SubElement(node, P+'t').text = value
    return node


def write(path, root, palette):
    head = ET.Element(H+'head', secCnt='1')
    props = ET.SubElement(head, H+'charProperties', itemCnt=str(len(palette)))
    for i, color in enumerate(palette):
        ET.SubElement(props, H+'charPr', id=str(i), textColor=color)
    pack(path, {'mimetype': b'application/hwp+zip', HEAD: ser(head), 'Contents/section0.xml': ser(root)})


class MergeMarksTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.sent, self.reply = Path(tmp.name)/'배포.hwpx', Path(tmp.name)/'회신.hwpx'
        self.palette = ['#000000', '#FF0000', '#9A12CD']
        self.part = ET.Element('section')
        run(ET.SubElement(self.part, P+'p'), '가상부', '0')
        top = ET.SubElement(self.part, P+'p')
        tbl = ET.SubElement(ET.SubElement(top, P+'run'), P+'tbl', rowCnt='1', colCnt='2')
        row = ET.SubElement(tbl, P+'tr')
        cells = []
        for col in range(2):
            cell = ET.SubElement(row, P+'tc')
            ET.SubElement(cell, P+'cellAddr', rowAddr='0', colAddr=str(col))
            cells.append(ET.SubElement(ET.SubElement(cell, P+'subList'), P+'p'))
        a, b = cells
        self.left = run(a, '처음 ', '0')
        run(a, '가', '2')
        run(a, '을', '2')
        self.right = run(a, ' 행사', '0')
        self.red = run(b, '봄', '1')
        note = ET.SubElement(self.part, P+'p')
        self.ctrl = ET.SubElement(ET.SubElement(note, P+'run'), P+'ctrl')
        field = ET.SubElement(self.ctrl, P+'fieldBegin', type='MEMO')
        nested = ET.SubElement(ET.SubElement(field, P+'subList'), P+'p')
        self.memo = run(nested, '[반영목록 3] 여름 검토', '1')
        self.body = run(note, '여름', '0')
        self.dept = dict(start=40, sec=1, items=[
            dict(id='1', sec=1, top=41, status='반영', old='봄', new='가을', color='#9A12CD'),
            dict(id='2', sec=1, top=41, status='반영', old='겨울', new='봄', color='#FF0000'),
            dict(id='3', sec=1, top=42, status='메모', old='여름', new='겨울', color='')])
        self.original = copy.deepcopy(self.part)
        write(self.sent, self.part, self.palette)

    def collect(self):
        write(self.reply, self.part, self.palette)
        return compare_part(self.sent, self.reply, self.original, self.dept)

    def test_changed_color_definition_and_edited_memo(self):
        self.palette[2] = '#000000'
        self.memo[0].text = '[반영목록 3] 회신자 답변'
        self.body[0].text = '겨울'
        updated, changed, fmt, counts, result = self.collect()
        self.assertEqual(counts, '3→1')
        self.assertEqual(result[0], ('반영 유지', '표시 정리', ''))
        self.assertEqual(result[1], ('반영 유지', '표시 유지', ''))
        self.assertEqual(result[2], ('제안 일치', '', '메모 변경·삭제 확인'))
        self.assertEqual(changed, 1)
        self.assertIn('서식 정의 차이', fmt)
        self.assertEqual(memos(updated[2]), ['[반영목록 3] 여름 검토'])
        self.assertEqual(body_text(updated[2]), ['겨울'])

    def test_reassigned_style_and_deleted_note(self):
        self.palette.append('#ff0000')
        self.red.set('charPrIDRef', '3')
        self.ctrl.getparent().remove(self.ctrl)
        self.left[0].text = '다음 '
        self.right[0].text = ' 모임'
        updated, changed, fmt, counts, result = self.collect()
        self.assertEqual(counts, '3→3')
        self.assertEqual(changed, 1)
        self.assertEqual(result[1][1], '표시 유지')
        self.assertEqual(result[2][2], '메모 변경·삭제 확인')
        self.assertIn('메모 차이', fmt)
        marked = [r[0].text for r in updated[1].iter(P+'run') if r.get('charPrIDRef') == '2']
        self.assertEqual(marked, ['가', '을'])
        self.assertIn('다음 가을 모임', body_text(updated[1]))

    def test_reverted_text_and_original_memo(self):
        self.red.set('charPrIDRef', '0')
        self.red[0].text = '겨울'
        _, _, _, counts, result = self.collect()
        self.assertEqual(counts, '3→2')
        self.assertEqual(result[1], ('이전 문구 복원·확인', '표시 정리', ''))
        self.assertEqual(result[2][2], '메모 유지')

    def test_cell_address_change_is_held(self):
        self.part.find('.//'+P+'cellAddr').set('colAddr', '1')
        with self.assertRaisesRegex(ValueError, '구조 변경'):
            self.collect()

    def test_outside_scope_is_held(self):
        self.dept['items'][0]['top'] = 39
        with self.assertRaisesRegex(ValueError, '범위 밖'):
            self.collect()


if __name__ == '__main__':
    unittest.main()
