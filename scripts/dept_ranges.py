"""부서별 원문 좌표를 한 구역 또는 여러 구역에서 검증한다."""
import re


P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
KEYS = ('sec', 'start', 'end')


def spans(d):
    """구역별 원문 범위를 반환한다. 한 가지 표기만 허용해 누락을 방지한다."""
    if 'cover' in d or ('ranges' in d and any(k in d for k in KEYS)):
        raise ValueError('표지를 포함한 범위는 ranges 또는 sec·start·end 중 한 방식으로만 적으세요.')
    parts = d.get('ranges', [{k: d.get(k) for k in KEYS}])
    if not isinstance(parts, list) or not parts:
        raise ValueError('ranges에 구역별 범위를 한 개 이상 적으세요.')
    previous = -1
    for r in parts:
        if (not isinstance(r, dict) or set(r) != set(KEYS) or
                any(type(r[k]) is not int for k in KEYS) or not 0 <= r['start'] < r['end']
                or r['sec'] <= previous):
            raise ValueError('범위는 구역 순서로 한 번씩 적고 sec·start·end 정수를 확인하세요.')
        previous = r['sec']
    return parts


def validate(cfg, sections):
    if not isinstance(cfg.get('departments'), list) or not cfg['departments']:
        raise ValueError('부서 범위를 먼저 지정하세요.')
    if 'ranges' in cfg or 'requires_adapter' in cfg:
        raise ValueError('범위는 departments 안에서 부서별로 지정하세요. 별도 결합용 설정은 지원하지 않습니다.')
    names, ranges = set(), []
    sizes = {sec: len(root.findall(P+'p')) for sec, root in sections.items()}
    for d in cfg['departments']:
        name = d.get('name', '') if isinstance(d, dict) else ''
        if (not isinstance(name, str) or not re.fullmatch(r'[가-힣A-Za-z0-9·() _-]{1,48}', name)
                or name != name.strip() or name.casefold() in names
                or re.fullmatch(r'(?i)con|prn|aux|nul|(?:com|lpt)\d', name)):
            raise ValueError('부서명이 중복되거나 파일 이름으로 쓸 수 없습니다.')
        names.add(name.casefold())
        for part in spans(d):
            ranges.append((part['sec'], part['start'], part['end'], name))
    ends = {}
    for sec, lo, hi, name in sorted(ranges):
        if sec not in sizes or lo < ends.get(sec, 0) or hi > sizes[sec]:
            raise ValueError(f'{name} 범위가 겹치거나 구역을 벗어납니다.')
        ends[sec] = hi


def scope(sections, d):
    return [p for r in spans(d)
            for p in sections[r['sec']].findall(P+'p')[r['start']:r['end']]]
