"""도구 설치, COM 실행, 사용자 환경 접근 없이 0단계 안내를 확인한다."""
from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import MagicMock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import check_env


class CheckEnvTests(unittest.TestCase):
    def setUp(self):
        self.output = self.enterContext(redirect_stdout(StringIO()))
        self.load = self.enterContext(patch('check_env.import_module'))
        self.which = self.enterContext(patch('check_env.shutil.which', return_value=None))
        self.root = Path(self.enterContext(TemporaryDirectory()))
        self.enterContext(patch.object(Path, 'home', return_value=self.root))
        self.enterContext(patch.object(Path, 'cwd', return_value=self.root))
        self.enterContext(patch.dict('os.environ', CODEX_HOME=''))

    def test_32bit_com_and_no_optional_tool(self):
        registry = MagicMock(KEY_READ=1, KEY_WOW64_64KEY=256, KEY_WOW64_32KEY=512)
        registry.OpenKey.side_effect = [FileNotFoundError(), MagicMock(), MagicMock()]
        registry.QueryValue.side_effect = ['{test}', 'server']
        with patch.dict(sys.modules, winreg=registry), patch.object(sys, 'platform', 'win32'):
            self.assertEqual(check_env.main(), 0)
        self.assertEqual(registry.OpenKey.call_args.args[1], r'CLSID\{test}\LocalServer32')
        self.assertEqual(registry.OpenKey.call_args.args[3], 513)
        self.load.assert_any_call('pythoncom')
        self.assertIn('dept_check.py', self.output.getvalue())
        self.assertIn('npm install kordoc', self.output.getvalue())

    def test_non_windows_skips_pywin32_and_registry(self):
        self.which.return_value = 'kordoc'
        with patch.object(sys, 'platform', 'linux'), patch('check_env.hwp_registered') as registered:
            self.assertEqual(check_env.main(), 1)
        registered.assert_not_called()
        self.assertEqual([call.args[0] for call in self.load.call_args_list],
                         ['lxml.etree', 'openpyxl', 'fitz'])
        self.assertIn('Windows PC', self.output.getvalue())
        self.assertNotIn('npm install', self.output.getvalue())

    def test_windows_without_com_still_checks_local_cli(self):
        self.which.side_effect = [None, 'kordoc.cmd']
        with patch.object(sys, 'platform', 'win32'), patch('check_env.hwp_registered', return_value=False):
            self.assertEqual(check_env.main(), 1)
        self.which.assert_called_with('kordoc', path=str(Path('node_modules') / '.bin'))
        self.assertIn('convert.py', self.output.getvalue())
        self.assertNotIn('npm install', self.output.getvalue())

    def test_old_python_reports_minimum_without_importing_packages(self):
        with patch.object(sys, 'version_info', (3, 10, 1)):
            self.assertFalse(check_env.check_python(windows=True))
        self.load.assert_not_called()
        self.assertIn('3.11', self.output.getvalue())

    def test_missing_package_is_not_hidden_by_registered_com(self):
        self.load.side_effect = [None, None, ImportError(), OSError()]
        with patch.object(sys, 'platform', 'win32'), patch('check_env.hwp_registered', return_value=True):
            self.assertEqual(check_env.main(), 1)
        for name in ('PyMuPDF', 'pywin32', 'python -m pip install -r requirements.txt'):
            self.assertIn(name, self.output.getvalue())

    def test_skill_needs_manifest(self):
        folder = self.root / '.agents' / 'skills' / 'HWPX-tools'
        folder.mkdir(parents=True)
        self.assertFalse(check_env.has_hwpx_skill())
        (folder / 'SKILL.md').touch()
        with patch.object(check_env, '__file__', str(folder / 'scripts' / 'check_env.py')):
            self.assertFalse(check_env.has_hwpx_skill())
        self.assertTrue(check_env.has_hwpx_skill())
        check_env.check_optional()
        self.assertNotIn('npm install', self.output.getvalue())
