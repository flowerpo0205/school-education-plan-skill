"""분할 뒤 도착한 자료와 실제 부서 회신을 수합 전에 대조한다."""
from pathlib import Path
import subprocess
import sys

import pytest

from test_dept_flow import (MAIN, P, PART, chosen_book, make_book, make_workbook,
                            read_csv, read_xml, texts)
from test_apply_flow import rewrite
from dept_hwpx import dump, load, sha
from dept_merge import merge
from dept_split import split


@pytest.fixture
def project(tmp_path):
    src, batch, out = tmp_path/'계획.hwpx', tmp_path/'1차', tmp_path/'수합'
    config, xlsx = tmp_path/'범위.json', tmp_path/'목록.xlsx'
    make_book(src)
    make_workbook(xlsx)
    dump(config, chosen_book(src))
    split(src, xlsx, config, batch, mode='requests', confirm=True, deadline='2031-02-01')
    table = dict(id='p01', department='탐구부', target=dict(section=1, paragraph=4, table_path='0'),
                 edits=[dict(row=0, col=1, before='봄', after='가을')])
    body = dict(id='p02', department='기록부', target=dict(section=1, paragraph=6),
                edits=[dict(before='매주 기록한다.', after='매달 기록한다.')])
    return src, batch, out, dict(source_sha256=sha(src), items=[table, body])


def reply(batch, name, edit):
    rewrite(batch/'배포'/name/f'{name}.hwpx', batch/'회신'/f'{name}_회신.hwpx', PART, edit)


@pytest.mark.parametrize('value,status,note', [('봄', '수합', '수합 후 추가반영 필요'),
                                               ('가을', '수합', '반영 확인 필요'),
                                               ('여름', '보류', '충돌')])
def test_merge_cli_checks_table_before_touching_other_paragraphs(project, value, status, note):
    src, batch, out, data = project
    dump(batch/'추가반영.json', data)

    def edit(root):
        root[2].find('.//'+P+'t').text = '함께 쓴다.'
        root[3].findall('.//'+P+'t')[1].text = value

    reply(batch, '탐구부', edit)
    reply(batch, '기록부', lambda root: setattr(root[1].find('.//'+P+'t'), 'text', '매달 기록한다.'))
    script = Path(__file__).resolve().parents[1]/'dept_merge.py'
    subprocess.run([sys.executable, script, src, batch, out], check=True)
    first, second, last = read_csv(out/'회신현황.csv')
    assert first['상태'] == status
    assert 'p01' in first['처리 내역'] and note in first['처리 내역']
    assert 'p02' in second['처리 내역'] and '반영 확인 필요' in second['처리 내역']
    assert last['상태'] == '미회신' and not last['처리 내역']
    body = read_xml(out/'수합본.hwpx', MAIN)
    assert texts(body[6]) == ['매달 기록한다.']
    if status == '보류':
        assert first['수정 문단'] == '0'
        assert texts(body[3]) == ['함께 읽는다.']
        assert texts(body[4]) == ['시기', '봄']
    else:
        assert texts(body[3]) == ['함께 쓴다.']
        assert texts(body[4]) == ['시기', value]
    assert sha(src) == data['source_sha256']


def test_mixed_cells_and_missing_reply_stay_pending(project):
    src, batch, out, data = project
    data['items'][0]['edits'].append(dict(row=0, col=0, before='시기', after='활동 시기'))
    dump(batch/'추가반영.json', data)
    reply(batch, '탐구부', lambda root: setattr(root[3].findall('.//'+P+'t')[1], 'text', '가을'))
    merge(src, batch, out)
    first, second, _ = read_csv(out/'회신현황.csv')
    assert first['상태'] == '보류' and 'p01' in first['처리 내역']
    assert second['상태'] == '미회신' and 'p02' in second['처리 내역']
    assert texts(read_xml(out/'수합본.hwpx', MAIN)) == texts(read_xml(src, MAIN))


@pytest.mark.parametrize('fault', ['부서', '구역', '끝 문단', '다른 기준본', '중복', '기존값'])
def test_wrong_additional_record_stops_before_writing(project, fault):
    src, batch, out, data = project
    first, second = data['items']
    if fault == '부서':
        first['department'] = '기록부'
    elif fault == '구역':
        first['target']['section'] = 0
    elif fault == '끝 문단':
        first['target']['paragraph'] = 5
    elif fault == '다른 기준본':
        data['source_sha256'] = '0' * 64
    elif fault == '중복':
        second['id'] = first['id']
    else:
        first['edits'][0]['before'] = '여름'
    dump(batch/'추가반영.json', data)
    with pytest.raises(ValueError):
        merge(src, batch, out)
    assert not out.exists()


def test_cli_from_split_notices_to_verified_final(tmp_path):
    """같은 회차의 기존값 회신, 승인값 회신, 미배포 공통 부분을 한 최종본에 모은다."""
    def cli(script, *args, code=0):
        path = Path(__file__).resolve().parents[1]/script
        run = subprocess.run([sys.executable, '-X', 'utf8', path, *args], cwd=tmp_path,
                             capture_output=True, encoding='utf-8')
        assert run.returncode == code, run.stdout + run.stderr
        return run.stdout

    def pending(*args, code=0):
        return cli('resume_pending.py', '.', *args, code=code)

    def ledger():
        return {r['id']: r for r in load(tmp_path/'대기목록.json')}

    work, submission = tmp_path/'02 작업본', tmp_path/'05 부서 제출'
    work.mkdir()
    src, config, xlsx = work/'v03_계획.hwpx', work/'범위.json', work/'반영목록.xlsx'
    batch, out = submission/'1차', submission/'1차수합'
    make_book(tmp_path/'계획.hwpx')
    rewrite(tmp_path/'계획.hwpx', src, PART,
            lambda root: setattr(root[0].find('.//'+P+'t'), 'text', '시수 미정'))
    make_workbook(xlsx)
    dump(config, chosen_book(src))
    specs = [
        ('p01', 'calendar', '활동 시기', '1', '4', dict(row=0, col=1, before='봄', after='가을')),
        ('p02', 'evaluation', '평가 기록', '1', '6', dict(before='매주 기록한다.', after='매달 기록한다.')),
        ('p03', 'hours', '공통 시수', '0', '0', dict(before='시수 미정', after='시수 30시간')),
    ]
    for key, kind, name, section, top, edit in specs:
        pending('add', key, kind, '--chapter', '공통' if section == '0' else '부서 계획',
                '--name', name, '--page', '1' if section == '0' else '2',
                '--section', section, '--paragraph', top, *(['--table-path', '0'] if 'row' in edit else []))

    cli('dept_split.py', src, xlsx, config, batch, '--mode', 'requests',
        '--confirm', '--deadline', '2031-02-01')
    fixed = {f: sha(f) for f in [src, batch/'배포기록.json', *(batch/'배포').rglob('*.hwpx')]}
    for key, _, _, _, _, edit in specs:
        file = work/f'{key}.json'
        dump(file, [edit])
        args = ['apply', key, '--phase', 'split', '--src', src, '--batch', batch, '--edits', file]
        if key == 'p03':
            pending(*args, code=1)
            assert ledger()[key]['status'] == '자료 대기'
            args += ['--department', '교육과정부']
        pending(*args)
        row = ledger()[key]
        assert row['status'] == '수합 대기'
        notice = (tmp_path/row['notice']).read_text(encoding='utf-8-sig')
        assert row['department'] in notice and edit['after'] in notice
    assert [i['id'] for i in load(batch/'추가반영.json')['items']] == ['p01', 'p02']

    reply(batch, '탐구부', lambda root: setattr(root[2].find('.//'+P+'t'), 'text', '함께 쓴다.'))
    reply(batch, '기록부', lambda root: setattr(root[1].find('.//'+P+'t'), 'text', '매달 기록한다.'))
    cli('dept_merge.py', src, batch, out)
    merged = out/'수합본.hwpx'
    fixed[merged] = sha(merged)
    assert texts(read_xml(merged, MAIN)[4]) == ['시기', '봄']
    assert texts(read_xml(merged, MAIN)[6]) == ['매달 기록한다.']
    assert '대기 3건' in cli('check_inputs.py', '.', '--stage', '7', code=1)

    pending('apply', 'p02', '--phase', 'final', '--src', merged)
    assert tmp_path/ledger()['p02']['result'] == merged  # 회신에 이미 들어간 문장은 중복 반영하지 않는다.
    pending('confirm', 'p02')
    pending('apply', 'p01', '--phase', 'final', '--src', merged)
    first = tmp_path/ledger()['p01']['result']
    assert first.parent == tmp_path/'06 최종'
    assert texts(read_xml(first, MAIN)[4]) == ['시기', '가을']
    assert texts(read_xml(first, PART)) == ['시수 미정']
    fixed[first] = sha(first)
    pending('confirm', 'p01')
    pending('apply', 'p03', '--phase', 'final', '--src', first)
    final = tmp_path/ledger()['p03']['result']
    assert final != first and final.parent == first.parent
    assert texts(read_xml(final, MAIN)) == texts(read_xml(first, MAIN))
    assert texts(read_xml(final, MAIN)[3]) == ['함께 쓴다.']
    assert texts(read_xml(final, MAIN)[6]) == ['매달 기록한다.']
    assert texts(read_xml(final, PART)) == ['시수 30시간']
    assert '대기 1건' in cli('check_inputs.py', '.', '--stage', '7', code=1)
    pending('confirm', 'p03')
    assert '대기 0건' in cli('check_inputs.py', '.', '--stage', '7')
    assert all(sha(f) == before for f, before in fixed.items())
