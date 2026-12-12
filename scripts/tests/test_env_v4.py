"""가상 문서와 모의 한글·레지스트리·kordoc만 사용한다."""
from contextlib import nullcontext
from pathlib import Path
import subprocess
import sys
from unittest.mock import MagicMock, Mock

import pytest

from test_dept_flow import make_book
import check_env
import convert
import hwp_com


@pytest.fixture
def sample(tmp_path):
    path = tmp_path / '시험 자료 & 검토.hwpx'
    make_book(path)
    return path


@pytest.fixture
def windows(monkeypatch):
    registry = MagicMock(REG_SZ=1, KEY_READ=1, KEY_WOW64_64KEY=256, KEY_WOW64_32KEY=512)
    registry.OpenKeyEx.side_effect = FileNotFoundError
    monkeypatch.setitem(sys.modules, 'winreg', registry)
    monkeypatch.setattr(sys, 'platform', 'win32')
    monkeypatch.setattr(check_env, 'check_python', lambda _: True)
    monkeypatch.setattr(check_env, 'hwp_registered', lambda: True)
    monkeypatch.setattr(check_env, 'check_optional', lambda: None)
    return registry


def test_module_check_warns_without_running_hangul(windows, tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(convert, 'run_timed', lambda *_: pytest.fail('점검 중 한글 실행'))
    assert check_env.main() == 0
    assert '[경고]' in capsys.readouterr().out
    windows.OpenKeyEx.side_effect = None
    dll = tmp_path / 'FilePathCheckerModule.dll'
    dll.touch()
    for value, kind, warning in [(str(dll), 1, False), (dll.name, 1, True),
                                 (str(dll), 2, True), (str(dll.parent / '누락.dll'), 1, True)]:
        windows.QueryValueEx.return_value = value, kind
        assert check_env.main() == 0
        output = capsys.readouterr().out
        assert 'FilePathCheckerModule' in output
        assert ('[경고]' in output) == warning
    assert windows.OpenKeyEx.call_args.args[1] == r'Software\HNC\HwpAutomation\Modules'
    assert windows.QueryValueEx.call_args.args[1] == 'FilePathCheckerModule'
    windows.SetValueEx.assert_not_called()


@pytest.mark.parametrize('failure', [False, RuntimeError('모듈 로드 오류')])
def test_failed_module_load_allows_manual_confirmation(monkeypatch, capsys, failure):
    client = Mock()
    h = client.dynamic.Dispatch.return_value
    h.RegisterModule.side_effect = [failure]
    for name, module in [('pythoncom', Mock()), ('win32com', Mock()), ('win32com.client', client)]:
        monkeypatch.setitem(sys.modules, name, module)
    with hwp_com.hwp_session() as session:
        assert session is h
    h.RegisterModule.assert_called_once_with('FilePathCheckDLL', 'FilePathCheckerModule')
    h.Quit.assert_called_once()
    assert '[경고]' in capsys.readouterr().out


@pytest.fixture
def hangul(monkeypatch, sample):
    h = Mock(PageCount=2)

    def save(path, fmt, _):
        Path(path).write_bytes(sample.read_bytes() if fmt == 'HWPX' else b'probe')
        return True

    h.SaveAs.side_effect = save
    h.GetPageText.side_effect = ['쪽 하나', '쪽 둘', '쪽하나', '쪽 둘']
    monkeypatch.setattr(convert, 'hwp_session', lambda: nullcontext(h))
    monkeypatch.setattr(convert, 'run_timed', lambda job, args, seconds: job(*args))
    return h


@pytest.mark.parametrize('suffix', ['.hwp', '.hwpx'])
def test_probe_real_copy_does_not_open_or_change_input(windows, hangul, sample, suffix):
    src = sample.with_suffix(suffix)
    if suffix == '.hwp':
        src.write_bytes(b'virtual HWP')
    before = src.read_bytes()
    assert check_env.main(['--probe', str(src), '--timeout', '12']) == 0
    hangul.SetTextFile.assert_not_called()
    assert [c.args[1] for c in hangul.SaveAs.call_args_list] == ['TEXT', 'HWPX']
    assert [c.args[1] for c in hangul.Open.call_args_list] == [suffix[1:].upper(), 'HWPX']
    for command in hangul.Open.call_args_list + hangul.SaveAs.call_args_list:
        tmp = Path(command.args[0])
        assert tmp.parent.parent == src.parent
        assert not tmp.exists()
    assert src.read_bytes() == before


def test_probe_detects_changed_body_and_rejects_invalid_input(windows, hangul, sample, capsys):
    hangul.GetPageText.side_effect = ['위', '아래', '위아', '래']
    assert check_env.main(['--probe', str(sample)]) == 1
    assert '본문' in capsys.readouterr().out
    hangul.Open.reset_mock()
    assert check_env.main(['--probe', str(sample.with_suffix('.hwp'))]) == 1
    hangul.Open.assert_not_called()


def test_virtual_probe_opens_external_copy(hangul, sample):
    hangul.PageCount = 1
    hangul.GetPageText.side_effect = None
    hangul.GetPageText.return_value = 'HWPX-PROBE-01'
    convert.probe_document(sample.parent)
    created = Path(hangul.SaveAs.call_args_list[0].args[0])
    opened = Path(hangul.Open.call_args_list[0].args[0])
    assert opened != created
    assert opened.read_bytes() == created.read_bytes()


@pytest.mark.parametrize('result', ['success', 'timeout', 'damaged', 'error'])
def test_timed_out_conversion_retries_once_in_fresh_folder(sample, monkeypatch, result):
    src, out = sample.with_suffix('.hwp'), sample.parent / '변환'
    src.write_bytes(b'virtual HWP')
    cli = sample.parent / 'tools' / 'kordoc.cmd'
    cli.parent.mkdir()
    cli.touch()
    monkeypatch.setattr('shutil.which', lambda *_args, **_kw: str(cli))

    def timed_out(job, args, seconds):
        args[1].write_bytes(b'partial text')
        args[2].write_bytes(b'partial HWPX')
        raise TimeoutError('시간 초과')

    def fallback(argv, *, cwd, timeout, check, **kwargs):
        assert not kwargs.get('shell')
        assert Path(argv[0]) == cli
        assert argv[1::2] == ['to-hwpx', '-o']
        assert timeout == 7 and check
        assert (Path(cwd) / argv[2]).read_bytes() == src.read_bytes()
        dest = Path(cwd) / argv[4]
        assert not dest.exists()
        assert all('&' not in arg for arg in argv[1:])
        dest.write_bytes(sample.read_bytes() if result == 'success' else b'bad')
        if result == 'timeout':
            raise subprocess.TimeoutExpired(argv, timeout)
        if result == 'error':
            raise subprocess.CalledProcessError(1, argv)

    run = Mock(side_effect=fallback)
    monkeypatch.setattr(convert, 'run_timed', timed_out)
    monkeypatch.setattr(subprocess, 'run', run)
    if result == 'success':
        convert.convert(src, out, 7)
        assert (out / sample.name).read_bytes() == sample.read_bytes()
        assert (out / (src.stem + '_사본.hwp')).read_bytes() == src.read_bytes()
        assert '전체 차례' in (out / sample.with_suffix('.txt').name).read_text(encoding='utf-8')
        with pytest.raises(FileExistsError):
            convert.convert(src, out, 7)
    else:
        with pytest.raises(OSError, match='kordoc'):
            convert.convert(src, out, 7)
        assert list(out.iterdir()) == []
    run.assert_called_once()
    assert src.read_bytes() == b'virtual HWP'


def test_timeout_never_runs_cwd_program(sample, monkeypatch):
    monkeypatch.chdir(sample.parent)
    src, out = sample.with_suffix('.hwp'), sample.parent / '변환'
    src.write_bytes(b'virtual HWP')
    monkeypatch.setattr(convert, 'run_timed', Mock(side_effect=TimeoutError))
    monkeypatch.setattr('shutil.which', Mock(return_value='kordoc.cmd'))
    run = Mock()
    monkeypatch.setattr(subprocess, 'run', run)
    with pytest.raises(OSError, match='kordoc'):
        convert.convert(src, out)
    run.assert_not_called()
    assert list(out.iterdir()) == []
