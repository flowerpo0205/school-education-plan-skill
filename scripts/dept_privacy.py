"""판단재료용 이름 가림. 원문 XML은 건드리지 않고 제목·발췌를 만들기 전에 적용한다."""
import re

from dept_detect import compact, name_key
from dept_hwpx import P


MASK = '[가림]'
ROLE = (r'성\s*명|이\s*름|담\s*당(?:\s*(?:자명|자|교사|교원))?|책임자|작성자|지도교사|'
        r'교사명?|교감|교장|부장|선생님|주무관|실무사|강사|학생명|위원장|작사(?:자)?|작곡(?:자)?')
PERSON_COLUMN = re.compile(rf'(?:{ROLE})(?:\(?성명\)?|명)?[:：]?')
LABEL = re.compile(rf'(?:{ROLE})(?![가-힣])\s*[:：]?\s*')
HANGUL = r'(?:[가-힣](?:\s+[가-힣]){1,3}|[가-힣]{2,4})(?![가-힣])'
ROLE_FIRST = re.compile(rf'((?:{ROLE})\s*[:：]?\s*)({HANGUL})')
NAME_FIRST = re.compile(rf'(?<![가-힣])({HANGUL})\s*(?:교사|교장|교감|주무관|선생님|강사|작사|작곡)\b')
BY_ORG = re.compile(r'((?:부|팀|실|센터|위원회|모임|공방)\s*[（(])\s*[가-힣](?:\s*[가-힣]){1,3}\s*([）)])')
CONTACT = re.compile(r'[\w.+-]+@[\w.-]+|\b0\d{1,2}[-. ]?\d{3,4}[-. ]?\d{4}\b|\b\d{6}[- ]?\d{7}\b')
ORG = re.compile(r'(?:\d학년|[가-힣a-zA-Z·ㆍ]{2,18})(?:부|팀|실|센터|위원회|모임|공방)')
CARE = re.compile(r'방\s*과\s*후\s*[·ㆍ•∙⋅・․‧･/＆&]\s*(?:돌\s*봄|늘\s*봄)')
WORD = re.compile(r'[가-힣]{2,4}')
# 직함·이름 열이 없는 독립 표기도 보수적으로 가린다. 문장 전체를 성씨로 검색하지 않는다.
SURNAME = re.compile(
    r'[김이박최정강조윤장임한오서신권황안송전고문손양성배백허유남심노하곽구차주우민진지엄채원천방공현함변염여추도소석선설마길연위명기반왕금옥육인맹제모나류홍][가-힣]{1,3}')
WORK = re.compile(r'.*(?:부서|교무|업무|담당|주관|협조|소관|분장|명단|학년|학급|학교|교실|수업|교과|학생|교육|평가|'
                  r'교사|계획|행사|활동|연구|안전|지원|운영|체험|상담|기획|과제|목적|방침|위원회|통신|'
                  r'한글날|방학|인성|한자|진로|전통|인권|모임|비고|시수|학기|문화|지도|행정|학사|'
                  r'연수|돌봄|독서|과학|정보|예산|체육|환경|건강|사업|도서|기록|관리|현황|'
                  r'준비|조사|내용|정리|학습|차례|목차|부록|안내|추진|자료|영역|시기|대상|목표)')


def person_fields(parts):
    """성명 열 전체와 '직함 | 이름'의 오른쪽 칸을 찾는다. 표마다 머리글을 다시 읽는다."""
    columns = {}
    fields = {}
    previous = None
    for key, text, _ in parts:
        if key.tag != P+'tc':
            continue
        row = key.getparent()
        table = row.getparent()
        addr = key.find(P+'cellAddr')
        col = addr.get('colAddr') if addr is not None else row.index(key)
        value = compact(text)
        if PERSON_COLUMN.fullmatch(value):
            if row is table.find(P+'tr') or re.search('성명|이름|담당자', value):
                columns[table, col] = bool(re.search('성명|이름|담당자|교사명', value))
            previous = key
        elif ((table, col) in columns or
              (previous is not None and previous.getparent() is row and
               not re.fullmatch(r'부서명?|직위|직책|순|직급|(?:담당|분장)?업무|내용|비고|연락처|시기|대상', value))):
            fields[key] = columns.get((table, col), False)
            previous = None
    return fields


def redact(groups, roster, *, fields=None):
    """표에서 확인한 이름은 앞서 나온 제목·글상자·본문에서도 가린다."""
    def protected(value):
        return (name_key(value) in roster or ORG.fullmatch(value)
                or PERSON_COLUMN.fullmatch(value) or value in
                ('부서', '업무', '담당업무', '담당부서', '업무분장', '직위', '부서명', '내용', '비고'))

    def work_word(value):
        return protected(value) or WORK.fullmatch(value)

    known = set()
    detect_columns = fields is None
    if detect_columns:
        fields = {}
    for parts in groups:
        if detect_columns:
            fields.update(person_fields(parts))
        for key, text, _ in parts:
            if not text:
                continue
            # 원문 전체에 적용하는 반복 이름은 개별 이름 칸이나 직함 옆의 이름으로 한정한다.
            # 업무 설명 또는 여러 단어를 모두 이름으로 등록하면 다른 문장까지 지워진다.
            if key in fields:
                full = compact(text)
                if (fields[key] and re.fullmatch(r'[가-힣]{2,8}', full)
                        and not protected(full) and not WORK.fullmatch(full)):
                    known.add(full)
                for part in re.split(r'[,·/、()]+', text):
                    value = compact(part)
                    if (SURNAME.fullmatch(value) and not protected(value)
                            and (fields[key] and len(value) == 3 or not WORK.fullmatch(value))):
                        known.add(value)
            for label in LABEL.finditer(text):
                after = text[label.end():]
                value = re.split(r'[\s,·/、()]+', after)[0]
                if (SURNAME.fullmatch(value) and not protected(value)
                        and (len(value) == 3 and not WORK.fullmatch(value)
                             or ':' in label[0] or '：' in label[0])):
                    known.add(value)
                before = text[:label.start()].rstrip().split()
                value = before[-1] if before else ''
                if (len(value) == 3 and SURNAME.fullmatch(value)
                        and not protected(value) and not WORK.fullmatch(value)):
                    known.add(value)

    names = '|'.join(r'\s*'.join(s) for s in sorted(known, key=len, reverse=True))
    repeats = (re.compile(r'(?<![가-힣])(?:' + names +
                          r')(?=[^가-힣]|$|(?:의|이|가|과|는|을|를|와|은|에게|교사|선생님|부장|님)\b)')
               if names else None)

    def clean(key, text):
        if not text:
            return text
        text = CONTACT.sub(MASK, text)
        text = BY_ORG.sub(r'\1' + MASK + r'\2', text)
        # '방과후·돌봄'의 첫 낱말이 성씨+두 글자와 겹친다. 업무 문맥만 보존한다.
        def care_label(start):
            return key not in fields and CARE.match(text, start)

        if repeats:
            text = repeats.sub(lambda m: m[0] if care_label(m.start()) else MASK, text)
        if (key in fields and not protected(compact(text))
                and (fields[key] or not WORK.fullmatch(compact(text)))):
            # 여러 이름·외국어·줄바꿈도 이름 열에서는 통째로 가린다. 병기된 부서는 남긴다.
            orgs = [s for s in re.split(r'[\s,·/、()]+', text)
                    if name_key(s) in roster or ORG.fullmatch(s)]
            return ' '.join([*orgs, MASK])
        # 성씨 목록에 없는 이름도 직함과 함께 적혔으면 가린다.
        def after_role(m):
            value = compact(m[2])
            if (care_label(m.start(2)) or work_word(value) or protected(compact(text[m.start(2):]))
                    or re.match(r'\s*(?:부|실|팀|모임|공방)\b', text[m.end():])):
                return m[0]
            return m[1] + MASK

        def before_role(m):
            return m[0] if work_word(compact(m[1])) else MASK + m[0][len(m[1]):]

        text = NAME_FIRST.sub(before_role, ROLE_FIRST.sub(after_role, text))
        # 표의 독립 2·4글자 업무명을 무조건 지우지 않는다. 병기된 이름은 길이와 무관하게 확인한다.
        def hide(match):
            value = compact(match[0])
            marked = (len(value) == 3 and compact(text) == value
                      or re.search(r'[(,、/·|]\s*$', text[:match.start()])
                      or re.match(r'\s*[,()/、·|]', text[match.end():])
                      or re.search(r'(?:부|팀|실)\s+$', text[:match.start()]))
            if not marked or care_label(match.start()) or work_word(value) or not SURNAME.fullmatch(value):
                return match[0]
            return MASK

        return re.sub(r'(?<![가-힣])' + HANGUL, hide, text) if (
            re.search(r'[(),/、·|]|(?:부|팀|실)\s+', text) or WORD.fullmatch(compact(text))) else text

    for parts in groups:
        parts[:] = [(key, clean(key, text), size) for key, text, size in parts]
