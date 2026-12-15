# -*- coding: utf-8 -*-
"""글 변환 기능 모음 (한글 프로그램과 무관한 순수 함수). 줄 구분은 '\n'."""
import re
import datetime as dt

DAY = '월화수목금토일'  # date.weekday(): 월=0
GANA = '가나다라마바사아자차카타파하'
CIRC = '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'
ROM = 'ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ'
BUL = re.compile(r'^(\s*)(□|■|○|●|◦|-|–|·|※|\*|ㅇ)\s+')
NUM = re.compile(r'^(\s*)(\d{1,3}[.)]|[가-하][.)]|\([0-9]{1,3}\)|\([가-하]\)|[①-⑳]|[Ⅰ-Ⅻ]\.)\s*')


def fmt_d(d):
    return f'{d.year}. {d.month}. {d.day}.({DAY[d.weekday()]})'


def fmt_s(d):
    return f'{d.month}. {d.day}.({DAY[d.weekday()]})'


def comma(s):
    s = str(s).replace(',', '')
    neg = s.startswith('-')
    if neg:
        s = s[1:]
    i, _, f = s.partition('.')
    i = '{:,}'.format(int(i)) if i else '0'
    return ('-' if neg else '') + i + ('.' + f if f else '')


def kor(s):
    s = re.sub(r'\D', '', str(s)).lstrip('0')
    if not s:
        return '영'
    d = '영일이삼사오육칠팔구'
    u = ['천', '백', '십', '']
    big = ['', '만', '억', '조', '경']
    out = ''
    i = 0
    while s:
        g = s[-4:].rjust(4, '0')
        s = s[:-4]
        p = ''.join(d[int(c)] + u[j] for j, c in enumerate(g) if c != '0')
        if p:
            out = p + big[i] + out
        i += 1
    return out


def mk_date(y, m, d):
    try:
        return dt.date(int(y), int(m), int(d))
    except ValueError:
        return None


def age_of(b, today=None):
    t = today or dt.date.today()
    return t.year - b.year - ((t.month, t.day) < (b.month, b.day))


def nums(s):
    out = []
    for m in re.findall(r'-?\d[\d,]*(?:\.\d+)?', s):
        try:
            out.append(float(m.replace(',', '')))
        except ValueError:
            pass
    return out


# ---------- 줄 단위 도구 ----------
def map_lines(f):
    def run(s):
        return '\n'.join(f(l) if l.strip() else l for l in s.split('\n'))
    return run


def strip(l):
    l = BUL.sub(r'\1', l)
    l = NUM.sub(r'\1', l)
    return l.lstrip()


MK = re.compile(r'^\s*(\[(제목|참고\s*\d*|글상자)\]\s*)')


def clean(l):
    """글머리·순번·[제목] 같은 표시를 떼고 앞뒤 공백 정리"""
    return strip(MK.sub('', l)).strip()


def bullet(b, ind):
    return map_lines(lambda l: ind + b + ' ' + strip(l))


def numberer(t):
    def run(s):
        n = 0
        out = []
        for l in s.split('\n'):
            if not l.strip():
                out.append(l)
                continue
            n += 1
            g = GANA[(n - 1) % 14]
            p = {'1.': f'{n}.', '가.': f'{g}.', '1)': f'{n})', '가)': f'{g})',
                 '(1)': f'({n})', '(가)': f'({g})', '①': CIRC[(n - 1) % 20],
                 'Ⅰ.': ROM[min(n - 1, 11)] + '.'}[t]
            m = re.match(r'^\s*', l).group(0)
            out.append(m + p + ' ' + NUM.sub(r'\1', l).lstrip())
        return '\n'.join(out)
    return run


def sort_lines(key, reverse=False):
    def run(s):
        ls = [l for l in s.split('\n') if l.strip()]
        return '\n'.join(sorted(ls, key=key, reverse=reverse))
    return run


# ---------- 숫자·날짜 ----------
def amount(s):
    def rep(m):
        n = m.group(1)
        return f'금{comma(n)}원(금{kor(n)}원)'
    return re.sub(r'(?<![\d.])(\d[\d,]*)(?![\d.])\s*원?', rep, s)


def man_age(s, today=None):
    cy = (today or dt.date.today()).year % 100

    def rep(m):
        y, mo, d = m.group(1), m.group(2), m.group(3)
        if len(y) == 2:
            y = ('19' if int(y) > cy else '20') + y
        b = mk_date(y, mo, d)
        return f'{m.group(0)}({age_of(b, today)})' if b else m.group(0)
    return re.sub(r'(?<!\d)(\d{2}|\d{4})(\d{2})(\d{2})(?!\d)(?!\s*\()', rep, s)


DATE_RE = re.compile(
    r'(?<!\d)((?:19|20)\d{2})(?:(\d{2})(\d{2})|\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})\s*(?:일|\.)?)'
    r'(?:\s*\([월화수목금토일]\))?(?!\d)')


def gong_date(s):
    def rep(m):
        y, a, b, c, d = m.groups()
        x = mk_date(y, a or c, b or d)
        return fmt_d(x) if x else m.group(0)
    return DATE_RE.sub(rep, s)


def add_comma(s):
    return re.sub(r'(?<![\d.,])\d{4,}(\.\d+)?(?![\d,])', lambda m: comma(m.group(0)), s)


def del_comma(s):
    return re.sub(r'(\d),(?=\d{3})', r'\1', s)


def today_str(today=None):
    return fmt_d(today or dt.date.today())


def next_week(today=None):
    t = today or dt.date.today()
    mon = t + dt.timedelta(days=(7 - t.weekday()) or 7)
    fri = mon + dt.timedelta(days=4)
    return f'{fmt_d(mon)} ~ {fmt_s(fri) if mon.year == fri.year else fmt_d(fri)}'


def next_month(today=None):
    t = today or dt.date.today()
    y, m = (t.year + (t.month == 12), t.month % 12 + 1)
    a = dt.date(y, m, 1)
    b = dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)
    return f'{fmt_d(a)} ~ {fmt_s(b)}'


def week_after_next(today=None):
    """차차주: 다다음 주 월~금"""
    t = today or dt.date.today()
    return next_week(t + dt.timedelta(days=7))


def to_md(s):
    """공문(□ ○ - ※) → 마크다운. AI에게 다시 줄 때"""
    out = []
    for l in s.split('\n'):
        t = l.strip()
        if not t:
            out.append(''); continue
        m = re.match(r'^([Ⅰ-Ⅻ])\.\s*(.*)', t)
        if m:
            out.append('## ' + m.group(2)); continue
        if t[:1] in '□■':
            out.append('### ' + t[1:].strip()); continue
        if t[:1] in '○●◦ㅇ':
            out.append('- ' + t[1:].strip()); continue
        if re.match(r'^(-|–|·)\s', t):
            out.append('  - ' + t[1:].strip()); continue
        if t[:1] in '※*':
            out.append('> ' + t[1:].strip()); continue
        out.append(t)
    return '\n'.join(out)


def attach(s):
    """붙임 목록: 줄마다 번호 + '1부.' , 마지막에 '끝.'"""
    ls = [re.sub(r'^\s*(붙임\s*)?(\d+[.)]\s*)?', '', l).strip() for l in s.split('\n') if l.strip()]
    ls = [re.sub(r'\s*\d+부\.?\s*$', '', l) for l in ls]
    if not ls:
        return s
    if len(ls) == 1:
        return '붙임  %s 1부.  끝.' % ls[0]
    out = []
    for i, l in enumerate(ls, 1):
        out.append(('붙임  ' if i == 1 else '      ') + '%d. %s 1부.' % (i, l))
    out[-1] += '  끝.'
    return '\n'.join(out)


def tidy(s):
    """선택 범위 정리: 끊긴 줄 잇기 + 겹친 띄어쓰기 + 빈 줄 정리"""
    return space_clean(enter_clean(s)).strip('\n')


# ---------- 정리 ----------
def enter_clean(s):
    o = []
    for l in s.split('\n'):
        p = o[-1] if o else ''
        if l.strip() and p.strip() and not BUL.match(l) and not NUM.match(l):
            o[-1] = p.rstrip() + ' ' + l.strip()
        else:
            o.append(l)
    return '\n'.join(o)


def space_clean(s):
    out = []
    for l in s.split('\n'):
        m = re.match(r'^\s*', l).group(0)
        out.append(m + re.sub(r'[ \t ]+', ' ', l[len(m):]).rstrip())
    return re.sub(r'\n{3,}', '\n\n', '\n'.join(out))


def gaejo(l):
    for a, b in [(r'(하였|했)(습니다|다|음)\.?\s*$', '함'), (r'합니다\.?\s*$', '함'),
                 (r'(되었|됐)(습니다|다)\.?\s*$', '됨'), (r'됩니다\.?\s*$', '됨'),
                 (r'예정입니다\.?\s*$', '예정'), (r'(입니다|이다)\.?\s*$', '임'),
                 (r'있습니다\.?\s*$', '있음'), (r'없습니다\.?\s*$', '없음')]:
        l2 = re.sub(a, b, l)
        if l2 != l:
            return l2
    return l


def paren(s):
    return '\n'.join(re.sub(r'^(\s*)(.*?)(\s*)$', r'\1(\2)\3', l) if l.strip() else l for l in s.split('\n'))


def md(s):
    """AI 답변(마크다운) → 개조식"""
    out = []
    for l in s.split('\n'):
        l = re.sub(r'\*\*(.+?)\*\*', r'\1', l)
        l = re.sub(r'__(.+?)__', r'\1', l)
        l = re.sub(r'`([^`]+)`', r'\1', l).rstrip()
        if re.match(r'^\s*(---+|\*\*\*+)\s*$', l):
            continue
        if not l.strip():
            if out and out[-1] != '':
                out.append('')
            continue
        m = re.match(r'^#\s+(.*)', l)
        if m:
            out.append(m.group(1)); continue
        m = re.match(r'^#{2}\s+(.*)', l)
        if m:
            out.append('□ ' + re.sub(r'^\d+[.)]\s*', '', m.group(1))); continue
        m = re.match(r'^#{3,}\s+(.*)', l)
        if m:
            out.append(' ○ ' + re.sub(r'^\d+[.)]\s*', '', m.group(1))); continue
        m = re.match(r'^>\s?(.*)', l)
        if m:
            out.append('   ※ ' + m.group(1)); continue
        m = re.match(r'^(\s*)([-*+]|\d+[.)])\s+(.*)', l)
        if m:
            lv = len(m.group(1).replace('\t', '  ')) // 2
            out.append((' ○ ', '  - ', '   · ')[min(lv, 2)] + m.group(3)); continue
        out.append(l.strip())
    while out and out[0] == '':
        out.pop(0)
    return re.sub(r'\n{3,}', '\n\n', '\n'.join(out))


def dedupe(s):
    seen = set()
    out = []
    for l in s.split('\n'):
        k = l.strip()
        if k and k in seen:
            continue
        seen.add(k)
        out.append(l)
    return '\n'.join(out)


# 이름: (함수, 설명, 글머리 단계 또는 None)
# 글머리 단계는 hwp 쪽에서 글꼴·크기·들여쓰기를 정할 때 씁니다.
TOOLS = {
    '□': (bullet('□', ''), '큰 항목', 1),
    '○': (bullet('○', ' '), '주요 내용', 2),
    '-': (bullet('-', '  '), '세부 내용', 3),
    '※': (bullet('※', '   '), '참고', 4),
    '*': (bullet('*', '   '), '주석', 4),
    '글머리 지우기': (map_lines(strip), '□ ○ - ※ * 와 순번 떼기', None),
    '( ) 괄호': (paren, '양쪽에 괄호', None),
    '「 」': (lambda s: '「' + s.strip() + '」', '낫표로 감싸기', None),
    'AI → 개조식': (md, '마크다운 답변을 □ ○ - 로', 'auto'),
    '공문 → AI': (to_md, '□ ○ - ※ 를 마크다운으로 (AI에 다시 줄 때)', None),
    '붙임': (attach, '줄마다 "붙임 1. ○○ 1부." 형식, 끝에 "끝."', None),
    '선택 정리': (tidy, '끊긴 줄 잇기 + 겹친 띄어쓰기·빈 줄 정리', None),
    '금액 한글화': (amount, '12340 → 금12,340원(금일만이천삼백사십원)', None),
    '만나이': (man_age, '930705 → 930705(33)', None),
    '공문 날짜': (gong_date, '20260101 → 2026. 1. 1.(목)', None),
    '콤마 넣기': (add_comma, '1234567 → 1,234,567', None),
    '콤마 빼기': (del_comma, '1,234,567 → 1234567', None),
    '엔터 정리': (enter_clean, '끊긴 줄 잇기', None),
    '여백 정리': (space_clean, '겹친 띄어쓰기 정리', None),
    '빈 줄 없애기': (lambda s: '\n'.join(l for l in s.split('\n') if l.strip()), '빈 줄 삭제', None),
    '중복 줄 제거': (dedupe, '같은 줄은 하나만', None),
    '개조식 어미': (map_lines(gaejo), '~했습니다 → ~함', None),
    '1.': (numberer('1.'), '순번 1. 2. 3.', None),
    '가.': (numberer('가.'), '순번 가. 나. 다.', None),
    '1)': (numberer('1)'), '순번 1) 2)', None),
    '가)': (numberer('가)'), '순번 가) 나)', None),
    '(1)': (numberer('(1)'), '순번 (1) (2)', None),
    '(가)': (numberer('(가)'), '순번 (가) (나)', None),
    '①': (numberer('①'), '순번 ① ②', None),
    'Ⅰ 소제목': (numberer('Ⅰ.'), '소제목 Ⅰ. Ⅱ. Ⅲ.', 0),
    '오름차순': (sort_lines(strip), '가나다 순 정렬', None),
    '내림차순': (sort_lines(strip, True), '역순 정렬', None),
    '짧은 차순': (sort_lines(lambda l: len(strip(l))), '짧은 줄부터', None),
}

INSERTS = {
    '오늘': today_str,
    '다음 주간': next_week,
    '다음 월간': next_month,
    '차주': next_week,
    '차차주': week_after_next,
}


def level_of(line):
    """줄의 글머리 단계 (서식 적용용)"""
    t = line.strip()
    if re.match(r'^[Ⅰ-Ⅻ]\.', t):
        return 0
    if t[:1] in '□■':
        return 1
    if t[:1] in '○●◦ㅇ':
        return 2
    if re.match(r'^(-|–|·)\s', t):
        return 3
    if t[:1] in '※*':
        return 4
    return None


# ---------------- 업무 도구 ----------------
RANK_ORDER = ('장관 차관 실장 도지사 시장 군수 구청장 부지사 부시장 부군수 부구청장 국장 본부장 단장 관장 소장 '
              '과장 담당관 팀장 계장 사무관 주무관 주사 주사보 서기 서기보 연구관 연구사 지도관 지도사 공무직 기간제').split()


def rank_sort(s):
    """직제순 정렬: 줄에 들어 있는 직위(또는 n급) 순서대로, 같은 직위는 원래 순서"""
    def key(item):
        i, l = item
        best = min([k for k, w in enumerate(RANK_ORDER) if w in l] or [999])
        g = re.search(r'(\d)\s*급', l)
        if best == 999 and g:
            best = 500 + int(g.group(1))
        return (best, i)
    ls = [l for l in s.split('\n') if l.strip()]
    return '\n'.join(l for _, l in sorted(enumerate(ls), key=key))


def _num(t):
    t = re.sub(r'[,\s원%]', '', str(t)).replace('△', '-').replace('▲', '-')
    try:
        return float(t)
    except ValueError:
        return None


def _f(v, d=1):
    s = ('%.' + str(d) + 'f') % v
    s = s.rstrip('0').rstrip('.') if '.' in s else s
    return comma(s)


def _rows(s):
    out = []
    for l in s.split('\n'):
        if not l.strip():
            continue
        p = l.split('\t') if '\t' in l else l.split()
        p = [c.strip() for c in p]
        if '\t' not in l:
            k = len(p)
            while k > 0 and _num(p[k - 1]) is not None:
                k -= 1
            if 1 < k < len(p):
                p = [' '.join(p[:k])] + p[k:]
        out.append(p)
    return out


def pct_text(s):
    """퍼센트 분석: '항목 값' → 비율, '항목 이전 이후' → 증감·증감률 문장"""
    rows = [r for r in _rows(s) if len(r) >= 2 and _num(r[1]) is not None]
    if not rows:
        return s
    if all(len(r) >= 3 and _num(r[2]) is not None for r in rows):
        out = []
        for r in rows:
            a, b = _num(r[1]), _num(r[2])
            d = b - a
            rate = (' %s%% %s' % (_f(abs(d / a * 100)), '증가' if d >= 0 else '감소')) if a else ''
            out.append(' ○ %s: %s → %s(%s%s,%s)' % (r[0], _f(a, 2), _f(b, 2), '' if d >= 0 else '△', _f(abs(d), 2), rate))
        return '\n'.join(out)
    tot = sum(_num(r[1]) for r in rows)
    return '\n'.join(' ○ %s: %s(%s%%)' % (r[0], _f(_num(r[1]), 2), _f(_num(r[1]) / tot * 100) if tot else '-') for r in rows)


DOCS = {
    '보고서': ['개요|일시: |장소: |대상: |내용: ', '추진 배경', '주요 내용', '향후 계획'],
    '계획서': ['추진 배경', '추진 개요|기간: |장소: |대상: |내용: ', '세부 추진 계획', '소요 예산|금액: |재원: ', '기대 효과', '행정 사항'],
    '결과보고': ['추진 개요|일시: |장소: |참석: ', '추진 결과', '성과 및 미흡한 점', '향후 조치 계획'],
    '회의자료': ['회의 개요|일시: |장소: |참석: ', '안건', '논의 사항', '결정 사항 및 조치 계획'],
}


def skeleton(kind, memo=''):
    """초안 뼈대 (□ ○). memo 줄은 '주요 내용' 아래 ○ 로"""
    if kind == '협조 공문':
        return ('1. 관련: \n\n2. 위 호와 관련하여 ○○을(를) 아래와 같이 요청하오니 협조하여 주시기 바랍니다.\n'
                '  가. 일시: \n  나. 장소: \n  다. 내용: \n\n붙임  ○○ 1부.  끝.')
    pts = [re.sub(r'^[-*·•○□]\s*', '', l.strip()) for l in memo.split('\n') if l.strip()]
    out, used = [], False
    for sec in DOCS[kind]:
        h, *sub = sec.split('|')
        out.append('□ ' + h)
        if sub:
            out += [' ○ ' + x for x in sub]
        elif not used and pts and re.search('내용|결과|세부|논의|안건', h):
            out += [' ○ ' + p for p in pts]
            used = True
        else:
            out.append(' ○ ')
        out.append('')
    return '\n'.join(out).rstrip()


def table_rows(s):
    """탭·쉼표·두 칸 이상 띄어쓰기·| 로 나뉜 글 → 표 칸"""
    rows = []
    for l in s.split('\n'):
        if not l.strip() or re.match(r'^\s*\|?\s*:?-{3,}', l):
            continue
        if '\t' in l:
            p = l.split('\t')
        elif '|' in l:
            p = l.strip().strip('|').split('|')
        elif re.search(r',(?!\d{3})', l):
            p = re.split(r'\s*,(?!\d{3})\s*', l)
        else:
            p = re.split(r'\s{2,}', l.strip())
        rows.append([c.strip() for c in p])
    n = max((len(r) for r in rows), default=0)
    return [r + [''] * (n - len(r)) for r in rows]


TOOLS['직제순 정렬'] = (rank_sort, '줄을 직위 순서(부시장→과장→팀장→주무관, n급)로', None)
TOOLS['퍼센트 분석'] = (pct_text, '"항목 값" → 비율(%), "항목 이전 이후" → 증감·증감률 문장', 'auto')
