"""공개 사전에는 학교별 대응 자료 없이 묶음과 표기별 집계만 남긴다."""
import json
from pathlib import Path
import re
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from dept_detect import name_lookup


PATH = Path(__file__).resolve().parents[2] / 'references' / '부서명사전.json'
DATA = json.loads(PATH.read_text(encoding='utf-8'))
GROUPS = DATA['departments']


def test_dictionary_publishable_fields_and_counts():
    assert set(DATA) == {'_설명', 'sample_school_count', 'min_school_count', 'departments'}
    assert DATA['min_school_count'] == 3
    assert len({g['name'] for g in GROUPS}) == len(GROUPS) == 19
    assert sum(len(g['aliases']) for g in GROUPS) == 274
    assert sum(g['rare_count'] for g in GROUPS) == 780
    for group in GROUPS:
        assert set(group) == {'name', 'aliases', 'variant_counts', 'school_count',
                              'rare_count', 'keywords'}
        counts = group['variant_counts']
        assert len(group['aliases']) == len(counts)
        assert set(group['aliases']) == counts.keys()
        assert 0 < group['school_count'] <= DATA['sample_school_count'] == 569
        assert all(3 <= count <= group['school_count'] for count in counts.values())
        assert group['rare_count'] >= 0 and group['keywords']
        for word in (group['name'], *group['aliases'], *group['keywords']):
            # 짧은 명사만 허용한다. 학교급 표기, 경로, 연락처나 원문 문장을 싣지 않는다.
            assert re.fullmatch(r'[가-힣A-Z1-6·]{2,16}', word)
            assert not re.search(r'초등학교|중학교|고등학교|[0-9]{2}', word)


def test_dictionary_distinguishes_group_frequency_and_rare_only_groups():
    groups = {g['name']: g for g in GROUPS}
    science = groups['과학·정보·디지털']
    assert science['school_count'] == 537
    assert science['variant_counts']['과학정보부'] == 436
    assert science['variant_counts']['과학·정보부'] == 23
    assert '과학실' in science['keywords']
    ecology = groups['생태·환경']
    assert ecology['rare_count'] == 13 and ecology['aliases'] == []
    assert ecology['variant_counts'] == {}


def test_dictionary_is_independent_of_local_roster():
    # 같은 묶음에 속해도 학교가 둘로 운영할 수 있다.
    public = name_lookup(GROUPS)
    local = name_lookup([{'name': '교무기획부'}, {'name': '교무부'}])
    assert public['교무기획부'] is public['교무부']
    assert local['교무기획부'] is not local['교무부']
