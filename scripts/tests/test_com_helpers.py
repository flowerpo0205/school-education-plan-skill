"""실제 한글 실행 없이 COM 작업 종료와 결과 보존을 확인한다."""
from contextlib import redirect_stderr, redirect_stdout
from io import StringIO
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import convert
import hwp_com


class ComHelpersTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(TemporaryDirectory()))
        self.src = self.folder / "가상 자료 (1)'s.hwpx"
        self.src.write_bytes(b'original')
        self.enterContext(redirect_stdout(StringIO()))
        self.enterContext(redirect_stderr(StringIO()))
        self.pythoncom, client = Mock(), Mock()
        self.hwp = client.dynamic.Dispatch.return_value
        self.enterContext(patch.dict(sys.modules, {
            'pythoncom': self.pythoncom, 'win32com.client': client, 'win32com': Mock()}))

    def test_new_instance_closes_on_open_failure(self):
        self.hwp.Open.return_value = False
        with self.assertRaises(OSError):
            hwp_com.export(self.src, self.src.with_suffix('.txt'))
        self.pythoncom.CoCreateInstance.assert_called_once()
        self.hwp.Open.assert_called_once_with(str(self.src), '', 'forceopen:true')
        self.hwp.SaveAs.assert_not_called()
        self.hwp.Quit.assert_called_once()

    def test_existing_output_prevents_start(self):
        for suffix in ['_check.txt', '.pdf']:
            path = self.folder / (self.src.stem + suffix)
            path.write_bytes(b'previous')
            with patch('hwp_com.Process') as worker, patch.object(sys, 'argv', ['test', str(self.src)]):
                with self.assertRaises(SystemExit) as error:
                    hwp_com.export_cli('test', suffix, 30)
                self.assertEqual(error.exception.code, 1)
                worker.assert_not_called()
            self.assertEqual(path.read_bytes(), b'previous')

    def test_timeout_does_not_publish_partial_result(self):
        with patch('hwp_com.Process') as worker, patch.object(sys, 'argv', ['test', str(self.src), '7']):
            worker.return_value.is_alive.return_value = True
            worker.return_value.start.side_effect = lambda: worker.call_args.kwargs['args'][1].write_bytes(b'partial')
            with self.assertRaises(SystemExit) as error:
                hwp_com.export_cli('test', '.pdf', 30)
            self.assertEqual(error.exception.code, 1)
            worker.return_value.join.assert_any_call(7)
            worker.return_value.terminate.assert_called_once()
        self.assertFalse(self.src.with_suffix('.pdf').exists())
        self.assertEqual(self.src.read_bytes(), b'original')

    def test_conversion_failure_and_retry(self):
        # 같은 프로세스에서 모의 한글을 관찰한다. 시간 제한은 test_conversion_v3에서 확인한다.
        self.enterContext(patch('convert.run_timed', side_effect=lambda job, args, seconds: job(*args)))
        src, out = self.src.with_suffix('.hwp'), self.folder / '변환'
        src.write_bytes(b'old')

        def save(name, fmt, options):
            Path(name).write_bytes(fmt.encode())
            return fmt == 'TEXT'

        self.hwp.SaveAs.side_effect = save
        with self.assertRaises(OSError):
            convert.convert(src, out)
        self.hwp.Quit.assert_called_once()
        self.assertEqual(list(out.iterdir()), [])
        self.hwp.SaveAs.side_effect = lambda *args: save(*args) or True
        convert.convert(src, out)
        self.assertEqual((out / self.src.name).read_bytes(), b'HWPX')
        self.assertEqual((out / (src.stem + '_사본.hwp')).read_bytes(), b'old')
        with self.assertRaises(FileExistsError):
            convert.convert(src, out)
        self.assertEqual(src.read_bytes(), b'old')
