"""가상 문서와 모의 한글로 시간 초과·실제 저장 시험·대체 안내를 재현한다."""
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

from test_dept_flow import make_book
import check_env
import convert
import hwp_com


class ConversionTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(TemporaryDirectory()))
        self.sample = self.folder / '가상.hwpx'
        make_book(self.sample)
        self.log = StringIO()
        self.enterContext(redirect_stdout(self.log))
        self.enterContext(redirect_stderr(self.log))
        client = Mock()
        self.h = client.dynamic.Dispatch.return_value
        self.enterContext(patch.dict(sys.modules, {
            'pythoncom': Mock(), 'win32com': Mock(), 'win32com.client': client}))
        self.h.PageCount = 1

    def test_probe_round_trip_and_missing_text(self):
        def save(path, fmt, options):
            marker = self.h.SetTextFile.call_args.args[0]
            data = self.sample.read_bytes() if fmt == 'HWPX' else marker.encode('ascii')
            Path(path).write_bytes(data)
            return True

        self.h.SaveAs.side_effect = save
        self.h.GetPageText.side_effect = lambda *_: self.h.SetTextFile.call_args.args[0]
        convert.probe_document(self.folder)
        self.assertEqual([call.args[1] for call in self.h.SaveAs.call_args_list],
                         ['HWP', 'TEXT', 'HWPX'])
        self.assertEqual([call.args[1] for call in self.h.Open.call_args_list], ['HWP', 'HWPX'])
        self.h.Quit.assert_called_once()
        self.h.GetPageText.side_effect = None
        self.h.GetPageText.return_value = ''
        with self.assertRaisesRegex(OSError, '본문'):
            subfolder = self.folder / '다시'
            subfolder.mkdir()
            convert.probe_document(subfolder)

    def test_empty_save_is_failure_even_on_success_response(self):
        def empty(path, *_):
            Path(path).touch()
            return True
        self.h.SaveAs.side_effect = empty
        with self.assertRaises(OSError):
            convert.probe_document(self.folder)
        self.h.Quit.assert_called_once()

    def test_probe_opt_in_and_timeout(self):
        with (patch.object(sys, 'platform', 'win32'), patch('check_env.check_python', return_value=True),
              patch('check_env.check_optional'), patch('check_env.hwp_registered', return_value=True),
              patch('hwp_com.Process') as worker):
            self.assertEqual(check_env.main(), 0)
            worker.assert_not_called()
            worker.return_value.is_alive.return_value = True
            self.assertEqual(check_env.main(['--probe', '--timeout', '3']), 1)
            worker.return_value.join.assert_any_call(3)
            worker.return_value.terminate.assert_called_once()
        self.assertIn('시간 초과', self.log.getvalue())
        self.assertIn('npx kordoc to-hwpx 문서.hwp -o 문서.hwpx', self.log.getvalue())

    def test_conversion_timeout_discards_staged_files(self):
        src = self.sample.with_suffix('.hwp')
        src.write_bytes(b'fictional hwp')
        out = self.folder / '변환'
        with patch('hwp_com.Process') as worker, patch('convert.find_kordoc', return_value=None):
            worker.return_value.is_alive.return_value = True
            with self.assertRaises(SystemExit) as failed:
                convert.main([str(src), str(out), '--timeout', '4'])
            self.assertEqual(failed.exception.code, 1)
            worker.return_value.join.assert_any_call(4)
            worker.return_value.terminate.assert_called_once()
        self.assertIn('npx kordoc to-hwpx 문서.hwp -o 문서.hwpx', self.log.getvalue())
        self.assertEqual(list(out.iterdir()), [])
        self.assertEqual(src.read_bytes(), b'fictional hwp')

    def test_direct_conversion_defaults_to_120_seconds(self):
        src = self.sample.with_suffix('.hwp')
        src.write_bytes(b'fictional hwp')
        with patch('hwp_com.Process') as worker:
            worker.return_value.is_alive.return_value = False
            worker.return_value.exitcode = 1
            with self.assertRaises(OSError):
                convert.convert(src, self.folder / '새 변환')
            worker.return_value.join.assert_called_once_with(120)

    def test_pdf_failure_suggests_preview_only(self):
        original = self.sample.read_bytes()
        with patch('hwp_com.Process') as worker, patch.object(sys, 'argv', ['pdf', str(self.sample)]):
            worker.return_value.is_alive.return_value = False
            worker.return_value.exitcode = 1
            with self.assertRaises(SystemExit) as failed:
                hwp_com.export_cli('한글 PDF', '.pdf', 30)
            self.assertEqual(failed.exception.code, 1)
        self.assertIn('npx kordoc render 결재문서.hwpx -o 미리보기.svg', self.log.getvalue())
        self.assertIn('쪽 수', self.log.getvalue())
        self.assertFalse(self.sample.with_suffix('.pdf').exists())
        self.assertEqual(self.sample.read_bytes(), original)

    def test_cleanup_does_not_hide_open_error(self):
        self.h.Open.side_effect = OSError('열기 오류')
        self.h.Clear.side_effect = RuntimeError('정리 오류')
        self.h.Quit.side_effect = RuntimeError('종료 오류')
        with self.assertRaisesRegex(OSError, '열기 오류'):
            hwp_com.export(self.sample, self.sample.with_suffix('.pdf'))
        self.h.Quit.assert_called_once()
