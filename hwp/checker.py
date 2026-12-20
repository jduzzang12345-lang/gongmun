# -*- coding: utf-8 -*-
"""문서 검사: 오타·띄어쓰기·표기 (웹 공문 도우미의 문서 검사와 같은 규칙)
check(text) -> [(종류, 설명, 시작, 길이, 고칠 말 또는 None)]"""
import re

TYPOS = [('되요', '돼요'), ('됬', '됐'), ('몇일', '며칠'), ('금새', '금세'), ('어떻해', '어떻게'), ('역활', '역할'), ('일일히', '일일이'),
         ('틈틈히', '틈틈이'), ('깨끗히', '깨끗이'), ('곰곰히', '곰곰이'), ('꼼꼼이', '꼼꼼히'), ('설겆이', '설거지'), ('왠만', '웬만'),
         ('웬지', '왠지'), ('할껄', '할걸'), ('읍니다', '습니다'), ('있슴', '있음'), ('없슴', '없음'), ('했슴', '했음'), ('됨니다', '됩니다'),
         ('오랫만', '오랜만'), ('희안', '희한'), ('궁시렁', '구시렁'), ('내노라', '내로라'), ('재작년도', '재작년'), ('결제 올', '결재 올'),
         ('요컨데', '요컨대'), ('댓가', '대가'), ('갯수', '개수'), ('촛점', '초점'), ('나룻터', '나루터'), ('뒷편', '뒤편'), ('윗층', '위층'),
         ('윗쪽', '위쪽'), ('아랫층', '아래층'), ('안밖', '안팎'), ('짜집기', '짜깁기'), ('어의없', '어이없'), ('도데체', '도대체'),
         ('연애인', '연예인'), ('애띤', '앳된'), ('통채로', '통째로'), ('개최코자', '개최하고자'), ('추진코자', '추진하고자'), ('협조코자', '협조하고자')]
UNITS = '원|명|개|건|천원|백만원|㎡|m|kg|톤|대|회|가구|세대'


def _jong(c):
    n = ord(c) - 0xAC00
    return -1 if n < 0 or n > 11171 else n % 28


def check(t):
    out = []

    def add(cat, msg, i, n, fix):
        out.append((cat, msg, i, n, fix))
    if not t.strip():
        return out
    body = re.sub(r'^[\s\u3000]+', '', t)
    off = len(t) - len(body)
    lab = [(m.start(), m.end()) for m in re.finditer(r'(?:^|[^가-힣])([가-힣](?: {2,}[가-힣]){1,3})(?=\s*[:：]|\s*$)', body)]
    for m in re.finditer(r'(\S)( {2,})(?=\S)', body):
        if not any(a <= m.start() < b for a, b in lab):
            add('띄어쓰기', '띄어쓰기가 겹쳤습니다', off + m.start() + 1, len(m.group(2)), ' ')
    for m in re.finditer(r' +([,.)」』\]])', t):
        if t[:m.start()].strip():
            add('띄어쓰기', '「%s」 앞에 빈칸이 있습니다' % m.group(1), m.start(), len(m.group(0)), m.group(1))
    for m in re.finditer(r'([(「『\[]) +', t):
        add('띄어쓰기', '「%s」 뒤에 빈칸이 있습니다' % m.group(1), m.start(), len(m.group(0)), m.group(1))
    for m in re.finditer(r'(\d) +%', t):
        add('띄어쓰기', '숫자와 % 는 붙여 씁니다', m.start(), len(m.group(0)), m.group(1) + '%')
    m = re.match(r'([□■○❍●◦ㅇ※])(?=[^\s\u3000])', body)
    if m:
        add('띄어쓰기', '글머리 %s 뒤에 한 칸 띄웁니다' % m.group(1), off, 1, m.group(1) + ' ')
    m = re.match(r'([□■○❍●◦ㅇ※-])[ \u3000]{2,}', body)
    if m:
        add('띄어쓰기', '글머리 %s 뒤 빈칸이 두 칸 이상입니다' % m.group(1), off, len(m.group(0)), m.group(1) + ' ')
    for m in re.finditer(r'(^|[^\d.])((?:19|20)\d\d)[.\-/](\d{1,2})[.\-/](\d{1,2})(?!\d)(\.?)', t):
        s = '%s. %d. %d.' % (m.group(2), int(m.group(3)), int(m.group(4)))
        if m.group(0)[len(m.group(1)):] != s:
            add('표기', '날짜는 「2026. 1. 5.」처럼 씁니다', m.start() + len(m.group(1)), len(m.group(0)) - len(m.group(1)), s)
    for m in re.finditer(r'((?:19|20)\d\d)\. (\d{1,2})\. (\d{1,2})(?![.\d])', t):
        add('표기', '날짜 끝에도 마침표를 찍습니다', m.start(), len(m.group(0)), m.group(0) + '.')
    for m in re.finditer(r'((?:19|20)\d\d)년 ?(\d{1,2})월 ?(\d{1,2})일', t):
        s = '%s. %d. %d.' % (m.group(1), int(m.group(2)), int(m.group(3)))
        add('표기', '공문에서는 「%s」로 줄여 씁니다' % s, m.start(), len(m.group(0)), s)
    for m in re.finditer(r'(오전|오후) ?(\d{1,2})시(?: ?(\d{1,2})분)?', t):
        h = int(m.group(2)) + (12 if m.group(1) == '오후' and int(m.group(2)) < 12 else 0)
        add('표기', '시각은 24시각제 「14:00」처럼 씁니다', m.start(), len(m.group(0)), '%02d:%02d' % (h, int(m.group(3) or 0)))
    for m in re.finditer(r'(^|[^\d,.\-:/])(\d{5,})(?=\s*(?:%s)|$|[\s,.)])' % UNITS, t):
        near = t[max(0, m.start() - 12):m.start() + len(m.group(1))]
        if not m.group(2).startswith('0') and not re.match(r'^(19|20)\d{6}$', m.group(2)) and not re.search(r'(번호|전화|☎|tel|사업자|계좌|코드)', near, re.I):
            add('표기', '큰 숫자에는 쉼표(,)를 넣습니다', m.start() + len(m.group(1)), len(m.group(2)), '{:,}'.format(int(m.group(2))))
    for a, b in TYPOS:
        k = t.find(a)
        while k >= 0:
            add('오타', '「%s」→「%s」' % (a, b), k, len(a), b)
            k = t.find(a, k + len(a))
    for m in re.finditer(r'([가-힣])께(요)?(?=[\s.,!?]|$)', t):
        if _jong(m.group(1)) == 8:
            add('오타', '「%s」→「%s게%s」' % (m.group(0), m.group(1), m.group(2) or ''), m.start(), len(m.group(0)), m.group(1) + '게' + (m.group(2) or ''))
    for m in re.finditer(r'([가-힣])(율|률)', t):
        j = _jong(m.group(1))
        want = '율' if j in (0, 4) else '률'
        if m.group(2) != want and not re.match(r'(규율|법률)', t[m.start():]):
            add('오타', '받침에 따라 「%s」로 씁니다' % (m.group(1) + want), m.start(), 2, m.group(1) + want)
    for m in re.finditer(r'(^|\s)([가-힣]{1,4})\s+\2(?=\s|$|[.,])', t):
        add('오타', '「%s」가 두 번 연달아 나옵니다' % m.group(2), m.start() + len(m.group(1)), len(m.group(0)) - len(m.group(1)), m.group(2))
    for o, c in (('(', ')'), ('「', '」'), ('『', '』'), ('[', ']')):
        n1, n2 = t.count(o), t.count(c)
        if n1 != n2:
            add('괄호', '「%s %s」 짝이 안 맞습니다 (%d개 / %d개)' % (o, c, n1, n2), max(0, t.rfind(o if n1 > n2 else c)), 1, None)
    if re.search(r'(^|\s)끝$', t.strip()):
        add('표기', '「끝」 뒤에 마침표를 찍습니다 (끝.)', t.rfind('끝'), 1, '끝.')
    for m in re.finditer(r'\.{2,}(?!\.)|。', t):
        if m.group(0) not in ('...', '…'):
            add('표기', '마침표가 겹쳤습니다', m.start(), len(m.group(0)), '.')
    seen, res = set(), []
    for x in out:
        k = (x[2], x[0])
        if k not in seen:
            seen.add(k)
            res.append(x)
    return res
