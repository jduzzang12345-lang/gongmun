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
    '『 』': (lambda s: '『' + s.strip() + '』', '겹낫표(액자)로 감싸기', None),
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
    if t[:1] in '○●◦ㅇ❍':
        return 2
    if re.match(r'^(-|–|·|․)(\s|$)', t):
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


def even_label(x):
    """'일시: ' → '일    시 : ' (공문식 항목 이름 너비 맞춤: 4글자 폭)"""
    w = x.strip().rstrip(':：').strip()
    if not w or x.strip() == w:
        return x
    if len(w) == 2:
        w = w[0] + '    ' + w[1]
    elif len(w) == 3:
        w = ' '.join(w)
    return w + ' : '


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
            out += [' ○ ' + even_label(x) for x in sub]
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


# ---------- 정교화: 증감 분석 · 산출근거 · 날짜 형식 · PDF 정리 · 개수 ----------
UNITS = ('백만원|천만원|천원|만원|억원|원|%p|%|개소|가구|세대|시간|개월|명|개|건|회|곳|일|ha|㎡|㎞|km|kg|㎏|톤|t|세|대|점|배|권|부|척|그루|마리')
DELTA_RE = re.compile(r'(-?\d[\d,]*(?:\.\d+)?)\s*(' + UNITS + r')?\s*(?:>|→|->|=>|⇒|에서)\s*'
                      r'(-?\d[\d,]*(?:\.\d+)?)\s*(' + UNITS + r')?(?:으?로)?(?!\s*\()')


def _dec(s):
    m = re.search(r'\.(\d+)', s)
    return len(m.group(1)) if m else 0


def delta(s):
    """2.5명 > 3.5명 → 2.5명 → 3.5명(1.0명, 40.0% 증가) · % 는 %p"""
    def rep(m):
        a, u1, b, u2 = m.groups()
        u = u1 or u2 or ''
        A, B = float(a.replace(',', '')), float(b.replace(',', ''))
        d = max(_dec(a), _dec(b))
        D = B - A
        f = lambda x: comma('%.*f' % (d, abs(x)))
        g = lambda x: ('-' if x < 0 else '') + f(x)
        head = '%s%s → %s%s' % (g(A), u, g(B), u)
        if not D:
            return head + '(변동 없음)'
        dr = '증가' if D > 0 else '감소'
        if u in ('%', '%p'):
            return '%s(%s%%p %s)' % (head, f(D), dr)
        r = ', %.1f%%' % abs(D / A * 100) if A else ''
        return '%s(%s%s%s %s)' % (head, f(D), u, r, dr)
    return DELTA_RE.sub(rep, s)


_CN = r'\d[\d,]*(?:\.\d+)?'
_CU = r'(?:[가-힣%㎡㎏㎞]|[a-wyzA-WYZ]){0,4}'
_COP = r'(?:\s*[×xX*✕÷/+＋]\s*)'
CALC_RE = re.compile(r'(?<![\d.\-/])\(?' + _CN + r'\)?\s*' + _CU + r'(?:' + _COP + r'\(?' + _CN + r'\)?\s*' + _CU + r')+(?!\s*[=＝\d])')


def _calc(e):
    t = []
    for m in re.finditer('(' + _CN + r')|([×xX*✕÷/+＋])', e):
        if m.group(1):
            t.append(float(m.group(1).replace(',', '')))
        else:
            o = m.group(2)
            t.append('*' if o in '×xX*✕' else '/' if o in '÷/' else '+')
    a = [t[0]]
    for i in range(1, len(t) - 1, 2):
        o, v = t[i], t[i + 1]
        if not isinstance(v, float):
            return None
        if o == '*':
            a[-1] *= v
        elif o == '/':
            if not v:
                return None
            a[-1] /= v
        else:
            a.append(v)
    return sum(a)


def calc_basis(s):
    """5,000원 × 10명 × 2회 → … = 100,000원"""
    out = []
    for l in s.split('\n'):
        if re.search(r'[=＝]\s*-?\d', l):
            out.append(l)
            continue

        def rep(m):
            e = m.group(0)
            r = _calc(e)
            if r is None:
                return e
            us = re.findall(_CN + r'\)?\s*(' + _CU + ')', e)
            money = next((u for u in us if u.endswith('원')), '')
            u = money or (us[0] if us and all(x == us[0] for x in us) else '')
            txt = ('%.2f' % r).rstrip('0').rstrip('.')
            return e.rstrip() + ' = ' + comma(txt) + u
        out.append(CALC_RE.sub(rep, l))
    return '\n'.join(out)


def neg_tri(s):
    return re.sub(r'(^|[^\d\w)])[-−](\d[\d,]*(?:\.\d+)?)', r'\1△\2', s)


def up_down(s):
    return re.sub(r'(^|[^\d\w)])([+＋]|[-−△])(\d[\d,]*(?:\.\d+)?)',
                  lambda m: m.group(1) + ('▲' if m.group(2) in '+＋' else '▼') + m.group(3), s)


def date_as(kind):
    def f(s):
        def rep(m):
            y, a, b, c, d = m.groups()
            x = mk_date(y, a or c, b or d)
            if not x:
                return m.group(0)
            if kind == 'iso':
                return x.strftime('%Y-%m-%d')
            if kind == 'kor':
                return '%d년 %d월 %d일' % (x.year, x.month, x.day)
            if kind == 'dot':
                return '%d. %d. %d.' % (x.year, x.month, x.day)
            w = DAY[x.weekday()]
            if kind == 'dot0':
                return '%d.%02d.%02d.' % (x.year, x.month, x.day)
            if kind == 'dots0':
                return '%d. %02d. %02d.' % (x.year, x.month, x.day)
            if kind == 'slash':
                return '%d/%02d/%02d' % (x.year, x.month, x.day)
            if kind == 'isow':
                return '%s(%s)' % (x.strftime('%Y-%m-%d'), w)
            if kind == 'dotw':
                return '%d. %d. %d.(%s)' % (x.year, x.month, x.day, w)
            if kind == 'korw':
                return '%d년 %d월 %d일 %s요일' % (x.year, x.month, x.day, w)
            return "'%02d. %d. %d.(%s)" % (x.year % 100, x.month, x.day, DAY[x.weekday()])
        s = re.sub(r'((?:19|20)\d{2}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일)\s*[월화수목금토일]요일', r'\1', s)
        return DATE_RE.sub(rep, s)
    return f


def pdf_clean(s):
    s = re.sub('[­​‌‍﻿]', '', s)
    s = re.sub('[  - 　]', ' ', s).replace('\r', '')
    s = re.sub(r'([a-zA-Z])-\n([a-z])', r'\1\2', s)
    s = space_clean(enter_clean(s))
    out = []
    for l in s.split('\n'):
        m = re.match(r'^\s*', l).group(0)
        b = l[len(m):]
        b = re.sub(r'\s+([,.)\]」』:;!?%])', r'\1', b)
        b = re.sub(r'([(\[「『])\s+', r'\1', b)
        b = re.sub(r'(\d)\s*,\s+(\d{3})(?!\d)', r'\1,\2', b)
        out.append(m + b)
    return '\n'.join(out).strip('\n')


def count_each(s):
    c = {}
    for w in re.split(r'[\s,，、]+', s):
        if w.strip():
            c[w] = c.get(w, 0) + 1
    if not c:
        return s
    items = sorted(c.items(), key=lambda x: -x[1])
    tot = sum(c.values())
    txt = ', '.join('%s %d개' % (w, n) for w, n in items[:30])
    if len(items) > 30:
        txt += ' 외 %d종' % (len(items) - 30)
    return s.rstrip() + '\n※ 개수: %s (총 %d개)' % (txt, tot)


TOOLS['증감 분석'] = (delta, '2.5명 > 3.5명 → 2.5명 → 3.5명(1.0명, 40.0% 증가) · %는 %p', None)
TOOLS['산출근거'] = (calc_basis, '5,000원 × 10명 × 2회 → 뒤에 = 100,000원', None)
TOOLS['음수 → △'] = (neg_tri, '-40 → △40', None)
TOOLS['증감 ▲▼'] = (up_down, '+230 → ▲230, -40 → ▼40', None)
TOOLS['날짜 2026-01-01'] = (date_as('iso'), '여러 날짜 → 2026-01-01', None)
TOOLS['날짜 2026년 1월 1일'] = (date_as('kor'), '여러 날짜 → 2026년 1월 1일', None)
TOOLS['날짜 요일 빼기'] = (date_as('dot'), '여러 날짜 → 2026. 1. 1.', None)
TOOLS["날짜 '26. 1. 1."] = (date_as('short'), "여러 날짜 → '26. 1. 1.(목)", None)
TOOLS['날짜 2026.01.01.'] = (date_as('dot0'), '여러 날짜 → 2026.01.01.', None)
TOOLS['날짜 2026. 01. 01.'] = (date_as('dots0'), '여러 날짜 → 2026. 01. 01.', None)
TOOLS['날짜 2026/01/01'] = (date_as('slash'), '여러 날짜 → 2026/01/01', None)
TOOLS['날짜 2026-01-01(목)'] = (date_as('isow'), '여러 날짜 → 2026-01-01(목)', None)
TOOLS['날짜 2026. 1. 1.(목)'] = (date_as('dotw'), '여러 날짜 → 2026. 1. 1.(목)', None)
TOOLS['날짜 2026년 1월 1일 목요일'] = (date_as('korw'), '여러 날짜 → 2026년 1월 1일 목요일', None)
TOOLS['PDF 정리'] = (pdf_clean, 'PDF 글: 끊긴 줄·이상한 공백·괄호 앞뒤 공백 한 번에', None)
TOOLS['개수 세기'] = (count_each, '선택한 낱말이 각각 몇 개인지 아래 줄에', None)


# ---------- 금액 비율 분배 (재원별: 국·도·시·군 …) ----------
def parse_ratio(text):
    """'기 5, 도 3, 군 2' 또는 [('기',5),…] → [(이름, 비율>0)]"""
    if not isinstance(text, str):
        return [(n, float(w)) for n, w in text if float(w or 0) > 0]
    out = []
    for name, w in re.findall(r'([^\s\d,:=./]+)\s*[:=]?\s*(\d+(?:\.\d+)?)', text):
        if float(w) > 0:
            out.append((name, float(w)))
    return out


def split_parts(total, ratios, dp=0):
    """total 을 비율대로 나눠 합이 total 과 꼭 같게 (나머지는 가장 큰 몫에)"""
    W = sum(w for _, w in ratios)
    if not W:
        return []
    k = 10 ** dp
    T_ = round(total * k)
    parts = [int(T_ * w // W) for _, w in ratios]
    rest = T_ - sum(parts)
    big = max(range(len(ratios)), key=lambda i: ratios[i][1])
    parts[big] += rest
    return [(n, p / k) for (n, _), p in zip(ratios, parts)]


SPLIT_RE = re.compile(r'(\d[\d,]*(?:\.\d+)?)(\s*(?:천만원|백만원|십만원|억원|만원|천원|원|천|백만)?)(\s*\(([^()]*)\))?')


def split_amount(s, ratios):
    """각 줄 첫 금액 뒤에 (기 225,000, 도 135,000, 군 90,000) 붙이기. 다시 누르면 괄호를 새로 씀"""
    R = parse_ratio(ratios)
    if not R:
        return s
    names = tuple(n for n, _ in R)

    def line(l):
        m = SPLIT_RE.search(l)
        if not m:
            return l
        old = m.group(4)
        if old is not None and not old.strip().startswith(names) and not re.match(r'^\s*[가-힣]{1,3}\s+[\d,]', old):
            keep = m.group(3)
        else:
            keep = ''
        n = m.group(1)
        dp = len(n.split('.')[1]) if '.' in n else 0
        parts = split_parts(float(n.replace(',', '')), R, dp)
        txt = ', '.join('%s %s' % (nm, comma(('%.' + str(dp) + 'f') % v)) for nm, v in parts)
        return l[:m.start()] + n + m.group(2) + keep + '(' + txt + ')' + l[m.end():]
    return '\n'.join(line(l) if l.strip() else l for l in s.split('\n'))


# ---------- 블록: 맨앞·맨뒤 어절, 무작위 정렬 ----------
_LEAD = re.compile(r'^(\s*(?:[□■○●❍◦\-–·․※*▶▷◆◇]\s+)?)')


def drop_first(l):
    """줄 맨 앞 어절 하나 빼기 (글머리·들여쓰기는 남김)"""
    p = _LEAD.match(l).group(1)
    rest = l[len(p):]
    return p + re.sub(r'^\S+\s*', '', rest, count=1)


def drop_last(l):
    """줄 맨 뒤 어절 하나 빼기"""
    p = _LEAD.match(l).group(1)
    rest = l[len(p):].rstrip()
    return p + re.sub(r'\s*\S+$', '', rest, count=1)


def shuffle_lines(s, rnd=None):
    import random
    ls = [l for l in s.split('\n') if l.strip()]
    (rnd or random).shuffle(ls)
    return '\n'.join(ls)


# ---------- 키워드 서식: "네모: 내용" 처럼 적어 두고 한 번에 서식으로 ----------
KW_BUL = {'네모': '□', '사각형': '□', '동그라미': '○', '원': '○', '바': '-', '작은': '-',
          '별': '*', '주석': '*', '당구장': '※', '당구': '※', '참조': '※'}
KW_BOX = {'제목': 'title', '참고': 'ref', '상단박스': 'box', '글상자': 'box', '박스': 'box',
          '소제목': 'sub', '로마소제목': 'roman', '표': 'table', '시간계획표': 'time'}
_KW_LABEL = re.compile(r'^\s*([가-힣][가-힣·/ ]{0,9}?)\s*[:：]\s*(.*)$')
TIME_HEAD = ['시 간', '', '주요 내용', '비 고']


def kw_cells(body):
    """표: 줄 칸 나누기 — ' : ' 가 있으면 그것으로, 없으면 ':' (단, 14:00 처럼 숫자 사이 ':' 는 그대로)"""
    if re.search(r'\s[:：]\s', body) or re.search(r'\s[:：]$', body):
        return [c.strip() for c in re.split(r'(?<=\s)[:：](?=\s|$)', body)]
    return [c.strip() for c in re.split(r'(?<!\d)\s*[:：]\s*|\s*[:：]\s*(?!\d)|(?<=\d)[:：](?=\d+[\'′’분])', body)]


def time_row(body):
    """'14:00:14:05:5':인사 말씀:정부혁신국장' → ['14:00~14:05', "5'", '· 인사 말씀', '정부혁신국장']"""
    m = re.match(r'\s*(\d{1,2}:\d{2})\s*[:~∼\-]\s*(\d{1,2}:\d{2})\s*[:：]?\s*(\d+\s*[\'′’분]?)?\s*[:：]?\s*(.*)$', body)
    if not m:
        c = kw_cells(body)
        return (c + ['', '', '', ''])[:4]
    rest = [c.strip() for c in re.split(r'\s*[:：]\s*', m.group(4), maxsplit=1)] + ['']
    mins = (m.group(3) or '').strip()
    if mins and not re.search(r"[\'′’분]$", mins):
        mins += "'"
    return ['%s~%s' % (m.group(1), m.group(2)), mins, ('· ' + rest[0]) if rest[0] else '', rest[1]]
_KW = re.compile(r'^\s*(%s)\s*[:：]\s*(.*)$' % '|'.join(
    sorted(list(KW_BUL) + list(KW_BOX), key=len, reverse=True)))
KW_HELP = ('네모/사각형: 큰 내용(□) · 동그라미/원: 중간(○) · 바/작은: 작은(-) · 당구장/참조: ※ · 별/주석: *\n'
           '제목: · 참고: · 상단박스: (글상자) · 소제목: (1 2 3 번호 상자) · 로마소제목: (Ⅰ Ⅱ)\n'
           '표: 칸 : 칸 : 칸  (표: 줄이 이어지면 한 표, 빈 줄로 나눔)')


def kw_blocks(s, label_ok=None):
    """[(종류, 내용)] — lines: [줄], title/ref: 글, box: [줄], sub/roman: (번호, 글), table: [[칸]]"""
    out = []
    n_sub = n_rom = 0
    if label_ok is None:   # 키워드 줄이 하나라도 있을 때만 '목적: …' 이름표 줄도 서식으로
        label_ok = any(_KW.match(l) for l in s.split('\n'))

    def add(kind, val):
        if out and out[-1][0] == kind and kind in ('lines', 'table', 'box'):
            out[-1][1].extend(val)
        else:
            out.append((kind, val))

    for l in s.split('\n'):
        m = _KW.match(l)
        if not m and label_ok:
            g = _KW_LABEL.match(l)
            if g and not re.match(r'^\s*[□■○●◦ㅇ\-–·※*]', l):   # '목적: …' 처럼 이름표 줄 → ○ 목적: …
                add('lines', [' ○ %s: %s' % (g.group(1).strip(), g.group(2).strip()) if g.group(2).strip()
                              else ' ○ ' + g.group(1).strip()])
                continue
        if not m:
            if not l.strip():
                if out and out[-1][0] in ('table', 'box'):
                    out.append(('gap', None))
                continue
            add('lines', [l.rstrip()])
            continue
        k, body = m.group(1), m.group(2).strip()
        if k in KW_BUL:
            b = KW_BUL[k]
            ind = {'□': '', '○': ' ', '-': '  '}.get(b, '   ')
            add('lines', [ind + b + ' ' + body])
        elif KW_BOX[k] == 'table':
            if out and out[-1][0] == 'table' and out[-1][1] and out[-1][1][0] == TIME_HEAD:
                out.append(('table', [kw_cells(body)]))
            else:
                add('table', [kw_cells(body)])
        elif KW_BOX[k] == 'time':
            if not (out and out[-1][0] == 'table' and out[-1][1] and out[-1][1][0] == TIME_HEAD):
                out.append(('table', [list(TIME_HEAD)]))
            out[-1][1].append(time_row(body))
        elif KW_BOX[k] == 'sub':
            n_sub += 1
            out.append(('sub', (str(n_sub), body)))
        elif KW_BOX[k] == 'roman':
            n_rom += 1
            out.append(('roman', (ROM[min(n_rom - 1, 11)], body)))
        elif KW_BOX[k] == 'box':
            add('box', [body])
        else:
            out.append((KW_BOX[k], body))
    return [b for b in out if b[0] != 'gap']


def kw_text(s):
    """키워드 서식을 글로만 (웹·한글 없이)"""
    res = []
    for kind, v in kw_blocks(s):
        if kind == 'lines':
            res.extend(v)
        elif kind == 'title':
            res.append('[제목] ' + v)
        elif kind == 'ref':
            res.append('[참고] ' + v)
        elif kind == 'box':
            res.extend('[글상자] ' + x for x in v)
        elif kind in ('sub', 'roman'):
            res.append('%s. %s' % v)
        elif kind == 'table':
            res.extend('\t'.join(r) for r in v)
    return '\n'.join(res)


TOOLS['맨앞 어절 빼기'] = (map_lines(drop_first), '줄마다 맨 앞 낱말 하나 지우기 (남해군 123 → 123)', None)
TOOLS['맨뒤 어절 빼기'] = (map_lines(drop_last), '줄마다 맨 뒤 낱말 하나 지우기', None)
TOOLS['무작위 정렬'] = (shuffle_lines, '줄 순서를 섞기 (추첨·조 편성)', None)
TOOLS['키워드 → 개조식'] = (kw_text, '"네모: 내용" "동그라미: 내용" → □ ○ - (한글에서는 [키워드 서식])', 'auto')


# ---------- 조직도: 들여쓴 목록 → (맨 위, [(부서, [팀…])]) ----------
def org_parse(s):
    """두 칸(또는 탭) 들여쓰기로 단계. 셋째 단계 아래는 '팀(가, 나)' 처럼 괄호로 붙임"""
    root = {'t': '', 'k': []}
    st = [(root, -1)]
    for l in s.split('\n'):
        if not l.strip():
            continue
        d = len(l.replace('\t', '  ')) - len(l.replace('\t', '  ').lstrip())
        d //= 2
        n = {'t': strip(l.strip().lstrip('-*·•').strip()), 'k': []}
        while len(st) > 1 and st[-1][1] >= d:
            st.pop()
        st[-1][0]['k'].append(n)
        st.append((n, d))
    if not root['k']:
        return None
    top = root['k'][0]
    if not top['k'] and len(root['k']) > 1:  # 들여쓰기 없이 여러 줄이면 첫 줄 아래 모두
        top = {'t': root['k'][0]['t'], 'k': root['k'][1:]}

    def flat(n):
        return n['t'] + (' (' + ', '.join(flat(x) for x in n['k']) + ')' if n['k'] else '')
    return top['t'], [(k['t'], [flat(g) for g in k['k']]) for k in top['k']]


def org_rows(top, cols):
    n = max(1, len(cols))
    depth = max([len(g) for _, g in cols] + [0])
    rows = [[top] + [''] * (n - 1)]
    if cols:
        rows.append([k for k, _ in cols])
        for r in range(depth):
            rows.append([g[r] if r < len(g) else '' for _, g in cols])
    return rows


# ---------- 서식 템플릿 (키워드 서식으로 적어 두고 한 번에 넣기) ----------
TEMPLATES = {
    '3단 계획': '''제목: 0000 계획(안)
로마소제목: 추진 배경
네모: 
동그라미: 
로마소제목: 추진 계획
네모: 
동그라미: 
바: 
로마소제목: 향후 계획
네모: ''',
    '5단 계획': '''제목: 0000 계획(안)
로마소제목: 추진 근거 및 배경
네모: 근거: 
네모: 배경: 
로마소제목: 사업 개요
동그라미: 기간: 
동그라미: 장소: 
동그라미: 대상: 
동그라미: 내용: 
동그라미: 예산: 
로마소제목: 세부 추진 계획
네모: 
동그라미: 
바: 
로마소제목: 추진 일정
표: 구분 : 1월 : 2월 : 3월 : 4월
표: 계획 수립 : ● :  :  : 
표: 추진 :  : ● : ● : 
표: 결과 보고 :  :  :  : ●
로마소제목: 행정 사항
네모: ''',
    '사전 검토': '''제목: 0000 사전 검토 보고
로마소제목: 검토 배경
네모: 
로마소제목: 주요 내용
네모: 
동그라미: 
로마소제목: 검토 의견
네모: 
로마소제목: 조치 계획
네모: ''',
    '행사 계획': '''제목: 0000 행사 계획(안)
로마소제목: 행사 개요
동그라미: 일시: 0000. 00. 00.(0) 00:00~00:00
동그라미: 장소: 
동그라미: 참석: 
동그라미: 내용: 
로마소제목: 세부 진행
표: 시간 : 내용 : 담당 : 비고
표: 00:00~00:10 : 개회 및 국민의례 : 사회자 : 
표: 00:10~00:20 : 인사 말씀 :  : 
표: 00:20~00:50 : 주요 행사 :  : 
표: 00:50~01:00 : 폐회 : 사회자 : 
로마소제목: 행정 사항
네모: 협조 사항: 
네모: 소요 예산: ''',
    '동향 보고': '''제목: 0000 동향 보고
로마소제목: 개요
네모: 
로마소제목: 주요 동향
네모: 
동그라미: 
로마소제목: 향후 전망 및 대응
네모: ''',
    '메모 보고': '''제목: 0000 보고
네모: 
네모: 
네모: 
당구장: ''',
    '보도자료': '''표: 보도 일시 : 0000. 00. 00.(0) : 담당 부서 : 
표: 담당자 :  : 연락처 : 
제목: 보도자료 제목
바: 부제목
동그라미: 
동그라미: 
동그라미: 
참고: 붙임 자료''',
    '간담회 결과': '''제목: 0000 간담회 결과 보고
로마소제목: 개요
동그라미: 일시: 
동그라미: 장소: 
동그라미: 참석: 
로마소제목: 주요 건의 사항
네모: 
로마소제목: 조치 계획
네모: ''',
    '장소 안내': '''제목: 0000 장소 안내
네모: 장소: 
네모: 주소: 
네모: 교통: 
네모: 주차: 
당구장: 약도는 아래에 그림으로 넣으세요''',
    '참석자 명단': '''제목: 0000 참석자 명단
표: 연번 : 소속 : 직위 : 성명 : 비고
''' + '\n'.join('표: %d :  :  :  : ' % i for i in range(1, 11)),
}

SECTIONS = ['추진 근거', '추진 배경', '사업 개요', '세부 추진', '추진 일정', '기대 효과', '행정 사항', '향후 계획']

FONT_PRESETS = [('바탕14', '바탕', 14, False), ('헤드18', 'HY헤드라인M', 18, False),
                ('명조15', '휴먼명조', 15, False), ('고딕14', '맑은 고딕', 14, True), ('고딕12', '맑은 고딕', 12, False)]


# ---------- 편리: ChatGPT 요청문 · 공문 순화 · 날짜 계산 · 회신문 · 메일 머지 ----------
GPT_PLANS = {
    '우수사례 공모 계획': '''제목: 0000 우수사례 공모 계획(안)
로마소제목: 추진 배경
네모: 
로마소제목: 공모 개요
동그라미: 공모 기간: 
동그라미: 공모 대상: 
동그라미: 공모 분야: 
동그라미: 접수 방법: 
로마소제목: 심사 및 시상
네모: 심사 방법: 
네모: 시상 내역: 
표: 구분 : 인원 : 상금 : 비고
표: 최우수 :  :  : 
표: 우수 :  :  : 
표: 장려 :  :  : 
로마소제목: 추진 일정
표: 구분 : 일정 : 비고
표: 공모 안내 :  : 
표: 접수 :  : 
표: 심사·시상 :  : 
로마소제목: 행정 사항
네모: ''',
    '워크숍 행사 계획': '''제목: 0000 워크숍 개최 계획(안)
로마소제목: 개요
동그라미: 일시: 
동그라미: 장소: 
동그라미: 참석: 
동그라미: 주제: 
로마소제목: 세부 진행
표: 시간 : 내용 : 담당 : 비고
표: 00:00~00:10 : 개회 및 인사 :  : 
표: 00:10~00:50 : 주제 발표 :  : 
표: 00:50~01:30 : 분임 토의 :  : 
표: 01:30~01:50 : 결과 공유 및 마무리 :  : 
로마소제목: 소요 예산
네모: 
로마소제목: 행정 사항
네모: ''',
    '간담회 계획': '''제목: 0000 간담회 개최 계획(안)
로마소제목: 추진 배경
네모: 
로마소제목: 간담회 개요
동그라미: 일시: 
동그라미: 장소: 
동그라미: 참석: 
동그라미: 주요 안건: 
로마소제목: 진행 순서
표: 시간 : 내용 : 비고
표: 00:00~00:10 : 인사 말씀 : 
표: 00:10~00:50 : 안건 논의 및 건의 사항 청취 : 
표: 00:50~01:00 : 마무리 : 
로마소제목: 행정 사항
네모: ''',
    '영상회의 개최 계획': '''제목: 0000 영상회의 개최 계획
네모: 회의 개요
동그라미: 목적: 
동그라미: 일시·방식: 0000. 00. 00.(0) 00:00~00:00 / 영상회의
동그라미: 참석: 
동그라미: 주요 내용: 
바: 
바: 
네모: 시간 계획
표: 시간 : 내용 : 담당
표: 00:00~00:05 : 인사 말씀 : 
표: 00:05~00:25 : 안건 보고 : 
표: 00:25~00:50 : 토의 : 
표: 00:50~00:55 : 마무리 말씀 : 
네모: 협조 사항
동그라미: 영상회의 접속 점검: 회의 30분 전''',
    '전문가 심사 계획': '''제목: 0000 전문가 심사 계획(안)
로마소제목: 심사 개요
동그라미: 일시: 
동그라미: 장소: 
동그라미: 대상: 
동그라미: 심사위원: 
로마소제목: 심사 기준
표: 평가 항목 : 배점 : 비고
표: 계획의 적정성 :  : 
표: 실현 가능성 :  : 
표: 기대 효과 :  : 
표: 합계 : 100 : 
로마소제목: 심사 방법
네모: 
로마소제목: 행정 사항
네모: 심사 수당: 
네모: 보안 및 공정성 유지: ''',
    '추진방향 협의 계획': '''제목: 0000 추진방향 협의 계획
로마소제목: 협의 배경
네모: 
로마소제목: 협의 개요
동그라미: 일시: 
동그라미: 장소: 
동그라미: 참석: 
로마소제목: 협의 안건
네모: 
동그라미: 
로마소제목: 향후 계획
네모: ''',
    '경진대회 개최 계획': '''제목: 0000 경진대회 개최 계획(안)
로마소제목: 추진 배경
네모: 
로마소제목: 대회 개요
동그라미: 일시: 
동그라미: 장소: 
동그라미: 참가 대상: 
동그라미: 경연 분야: 
로마소제목: 심사 및 시상
네모: 심사 방법: 
표: 구분 : 팀(명) : 시상 내역
표: 대상 :  : 
표: 최우수 :  : 
표: 우수 :  : 
로마소제목: 추진 일정
표: 구분 : 일정
표: 참가 신청 : 
표: 예선 : 
표: 본선·시상 : 
로마소제목: 행정 사항
네모: ''',
    '구성·운영 계획': '''제목: 0000 구성·운영 계획(안)
로마소제목: 추진 근거
네모: 
로마소제목: 구성
동그라미: 위원장: 
동그라미: 위원: 
동그라미: 임기: 
로마소제목: 주요 기능
네모: 
로마소제목: 운영 방법
네모: 회의: 
네모: 수당: 
로마소제목: 향후 계획
네모: ''',
}

GPT_HEAD = '[입력내용]\n%s\n\n위 내용을 아래 서식을 참고해서 보고서를 만들어줘\n\n'
GPT_TAIL = ('\n\n[만드는 규칙]\n'
            '- 줄 맨 앞의 "제목:", "로마소제목:", "네모:", "동그라미:", "바:", "당구장:", "표:" 같은 머리말은 '
            '그대로 두고 그 뒤만 채워줘. 기호(□ ○ -)로 바꾸지 말고 한글 머리말 그대로.\n'
            '- 표: 줄은 칸을 " : " 로 나눠. 마크다운 표나 ** 같은 꾸밈은 쓰지 마.\n'
            '- 문장은 개조식(~함, ~임, ~예정)으로 짧게. 입력내용에 없는 숫자·날짜·이름은 지어내지 말고 ○○로 비워.\n'
            '- 설명이나 인사말 없이 결과만, 코드 블록 하나 안에 답해줘.')
GPT_JOBS = {
    '사업 제목 20개': ('아래 사업 내용을 보고 공문·보고서에 쓸 사업 제목(사업명)을 20개 지어줘. '
                   '짧고 부르기 쉬운 것, 영문 약칭이 들어간 것, 시민 눈높이 표현 등 다양하게. '
                   '한 줄에 하나, 번호 없이 "네모: 제목" 형식으로만.\n\n[사업 내용]\n%s'),
    '어투 변환': ('아래 글을 공문서 어투로 바꿔줘. 개조식 어미(~함, ~임, ~예정), 행정 순화어(금번→이번, 익일→다음 날 등)를 쓰고 '
              '줄 구성과 맨 앞 기호는 그대로 둬. 설명 없이 결과만.\n\n[글]\n%s'),
    'G서식 변신': ('아래 글을 보고서로 다시 짜줘. 줄마다 맨 앞에 "제목:", "로마소제목:", "네모:", "동그라미:", "바:", '
                '"당구장:", "표:" 머리말 중 알맞은 것을 붙여. 표: 줄은 칸을 " : " 로 나눠.' + GPT_TAIL[13:] + '\n\n[글]\n%s'),
    '회신 공문': ('아래 받은 공문에 대한 회신 공문 본문을 써줘. "1. 관련: 기관명 문서번호(날짜) 「제목」" 으로 시작하고 '
              '"2. 위 호와 관련하여 ~ 다음과 같이 회신합니다." 뒤에 가. 나. 다. 로 내용을 적어. 모르는 값은 ○○.\n\n[받은 공문]\n%s'),
}


def gpt_prompt(name, memo=''):
    """범피스식 ChatGPT 요청문: [입력내용] + 서식(키워드) + 규칙"""
    memo = (memo or '').strip()
    if name in GPT_JOBS:
        return GPT_JOBS[name] % (memo or '(여기에 내용을 적으세요)')
    tpl = GPT_PLANS.get(name) or TEMPLATES.get(name) or ''
    return GPT_HEAD % (memo or '(여기에 내용을 적으세요: 무엇을, 언제, 어디서, 누가)') + tpl + GPT_TAIL


def gpt_answer(s):
    """ChatGPT 답에서 코드 울타리·** 꾸밈을 걷어 키워드 서식 글로"""
    s = re.sub(r'^```[a-zA-Z]*\s*\n?|\n?```\s*$', '', (s or '').strip(), flags=re.M)
    s = re.sub(r'\*\*(.+?)\*\*', r'\1', s)
    return '\n'.join(re.sub(r'^\s*(?:[-*]\s+)(?=(%s)\s*[:：])' % '|'.join(list(KW_BUL) + list(KW_BOX)), '', l)
                     for l in s.split('\n')).strip()


# 자주 쓰는 행정 용어 → 쉬운 말 (어색해질 수 있는 낱말은 넣지 않음)
PURIFY = [
    ('금번', '이번'), ('익일', '다음 날'), ('익월', '다음 달'), ('금일', '오늘'), ('명일', '내일'),
    ('금년', '올해'), ('명년', '내년'), ('상기와 같이', '위와 같이'), ('상기 ', '위 '), ('하기와 같이', '아래와 같이'),
    ('하기 사항', '아래 사항'), ('송부합니다', '보냅니다'), ('송부하오니', '보내오니'), ('송부하여', '보내'),
    ('송부', '보냄'), ('시달합니다', '알립니다'), ('수범사례', '모범 사례'), ('내방', '방문'), ('시건장치', '잠금장치'),
    ('시건', '잠금'), ('적의 조치', '알맞게 조치'), ('가료', '치료'), ('견출지', '찾아보기표'), ('노견', '갓길'),
    ('감안하여', '고려하여'), ('감안', '고려'), ('가일층', '한층 더'), ('소정의', '정해진'), ('득하여', '받아'),
    ('득한', '받은'), ('미연에', '미리'), ('에 의거하여', '에 따라'), ('에 의거', '에 따라'), ('별첨', '붙임'),
    ('첨부와 같이', '붙임과 같이'), ('일부인', '날짜 도장'), ('수순', '절차'), ('차기', '다음'),
    ('요망', '바람'), ('불요', '필요 없음'), ('기 제출', '이미 제출'), ('기 시행', '이미 시행'),
]


def purify(s):
    s = re.sub(r'(\S)코자', r'\1하고자', s)
    for a, b in PURIFY:
        s = s.replace(a, b)
    return s


TOOLS['공문 순화'] = (purify, '금번→이번, 익일→다음 날, 송부→보냄 등 행정 용어를 쉬운 말로', None)

# 관공서 공휴일 (대체공휴일 포함). 바뀌면 날짜 계산기에서 고쳐 쓸 수 있음
HOLIDAYS = '''2026-01-01 2026-02-16 2026-02-17 2026-02-18 2026-03-02 2026-05-01 2026-05-05 2026-05-25
2026-06-03 2026-07-17 2026-08-17 2026-09-24 2026-09-25 2026-10-05 2026-10-09 2026-12-25
2027-01-01 2027-02-08 2027-02-09 2027-03-01 2027-05-03 2027-05-05 2027-05-13 2027-07-19
2027-08-16 2027-09-14 2027-09-15 2027-09-16 2027-10-04 2027-10-11 2027-12-27'''


def parse_date(s, today=None):
    import datetime as _d
    s = (s or '').strip()
    if s in ('', '오늘'):
        return today or _d.date.today()
    m = re.search(r"(\d{2,4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})", s) or re.search(r'^(\d{4})(\d{2})(\d{2})$', s)
    if not m:
        return None
    y = int(m.group(1))
    y += 2000 if y < 100 else 0
    try:
        return _d.date(y, int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def holiday_set(text=None):
    import datetime as _d
    out = set()
    for t in re.findall(r'\d{4}-\d{2}-\d{2}', text if text is not None else HOLIDAYS):
        out.add(_d.date.fromisoformat(t))
    return out


def is_workday(d, hol):
    return d.weekday() < 5 and d not in hol


def add_days(d, n, work=False, hol=()):
    """n일 뒤(앞). work=True면 토·일·공휴일을 빼고 셈 (시작일은 세지 않음)"""
    import datetime as _d
    if not work:
        return d + _d.timedelta(days=n)
    step = 1 if n >= 0 else -1
    k = abs(n)
    while k:
        d += _d.timedelta(days=step)
        if is_workday(d, hol):
            k -= 1
    return d


def days_between(a, b, hol=()):
    """(달력 일수, 근무일 수) — a 다음 날부터 b까지"""
    import datetime as _d
    if b < a:
        a, b = b, a
    n = (b - a).days
    w = sum(1 for i in range(1, n + 1) if is_workday(a + _d.timedelta(days=i), hol))
    return n, w


def dstr(d):
    return '%d. %d. %d.(%s)' % (d.year, d.month, d.day, '월화수목금토일'[d.weekday()])


def reply_letter(text):
    """받은 공문 글에서 기관·문서번호·날짜·제목을 찾아 회신문 뼈대로"""
    t = text or ''
    no = re.search(r'([가-힣A-Za-z]+(?:[가-힣A-Za-z0-9]*)-\d+)', t)
    dt = re.search(r'(\d{4})\s*[.\-년]\s*(\d{1,2})\s*[.\-월]\s*(\d{1,2})', t)
    ti = re.search(r'제\s*목\s*[:：]?\s*(.+)', t) or re.search(r'「(.+?)」', t)
    org = re.search(r'([가-힣]+(?:시|군|구|도|청|부|처|원|공단|공사|위원회))(?:장)?\s', t)
    rel = '%s %s(%s)' % (org.group(1) if org else '○○○',
                         no.group(1) if no else '○○과-0000',
                         '%s. %d. %d.' % (dt.group(1), int(dt.group(2)), int(dt.group(3))) if dt else '0000. 0. 0.')
    title = ti.group(1).strip() if ti else '○○○○'
    title = re.sub(r'^[「\[]|[」\]]$', '', title)
    return ('제목: %s 회신\n\n1. 관련: %s 「%s」\n'
            '2. 위 호와 관련하여 ○○○에 대하여 다음과 같이 회신합니다.\n'
            '  가. \n  나. \n  다. \n\n붙임  ○○○ 1부.  끝.' % (title, rel, title))


def mail_merge(template, data):
    """틀의 {열이름} 을 표(첫 줄 = 열이름, 탭·쉼표 구분)의 각 줄 값으로 채운 글 목록"""
    rows = [l for l in (data or '').split('\n') if l.strip()]
    if len(rows) < 2:
        return []
    sp = (lambda l: l.split('\t')) if '\t' in rows[0] else (lambda l: [c for c in l.split(',')])
    head = [h.strip() for h in sp(rows[0])]
    out = []
    for r in rows[1:]:
        cells = [c.strip() for c in sp(r)]
        val = dict(zip(head, cells + [''] * len(head)))
        out.append(re.sub(r'\{([^{}]+)\}', lambda m: val.get(m.group(1).strip(), m.group(0)), template))
    return out


# ---------- 증감 문장: 30명 > 40명 → 30명→40명으로 33% 증가(10명 ↑) ----------
_RO = {'%': '로', '%p': '로', 'kg': '으로', '㎏': '으로', 'g': '으로', 't': '으로', '톤': '으로', 'm': '로', 'km': '로',
       '㎞': '로', '㎡': '로', 'ha': '로', 'L': '로'}


def josa_ro(word):
    """뒤에 붙을 '으로/로'"""
    w = word.strip()
    for u, j in _RO.items():
        if w.endswith(u) and not re.search(r'[가-힣]$', w):
            return j
    c = w[-1:] if w else ''
    if '가' <= c <= '힣':
        b = (ord(c) - 0xAC00) % 28
        return '로' if b in (0, 8) else '으로'
    if c.isdigit():
        return '으로' if c in '36' else '로'
    return '로'


def delta_sentence(s, dec=0):
    """dec=0 정수 %, 1 소수 첫째 자리. 단위가 % 면 %p 도 함께"""
    def rep(m):
        a, u1, b, u2 = m.groups()
        u = u1 or u2 or ''
        A, B = float(a.replace(',', '')), float(b.replace(',', ''))
        d = max(_dec(a), _dec(b))
        D = B - A
        num = lambda x: ('-' if x < 0 else '') + comma('%.*f' % (d, abs(x)))
        tail = '%s%s' % (num(B), u)
        head = '%s%s→%s%s' % (num(A), u, tail, josa_ro(tail))
        if not D:
            return head + ' 변동 없음'
        dr, ar = ('증가', '↑') if D > 0 else ('감소', '↓')
        pct = ' %s%% %s' % (comma('%.*f' % (dec, abs(D / A * 100))), dr) if A else ' ' + dr
        if u in ('%', '%p'):
            dd = comma('%.*f' % (dec, abs(D)))
            return '%s%s(%s%%p %s)' % (head, pct, dd, ar)
        return '%s%s(%s%s %s)' % (head, pct, comma('%.*f' % (d, abs(D))), u, ar)
    return DELTA_RE.sub(rep, s)


TOOLS['증감 문장 정수'] = (lambda s: delta_sentence(s, 0), '30명 > 40명 → 30명→40명으로 33% 증가(10명 ↑) · %는 %p', None)
TOOLS['증감 문장 소수'] = (lambda s: delta_sentence(s, 1), '68.7kg > 73.1kg → 68.7kg→73.1kg으로 6.4% 증가(4.4kg ↑)', None)


def photo_caption(path):
    """'1번사진(교육 현장).png' → '교육 현장' / 괄호 없으면 파일 이름"""
    import os
    stem = os.path.splitext(os.path.basename(path))[0]
    m = re.findall(r'\(([^()]*)\)', stem)
    return m[-1].strip() if m else re.sub(r'^\d+\s*[.\-_ ]?\s*', '', stem).strip() or stem


# ---------- 빈 조직도 (N단 × 층) · 회의실 배치도 (U자) : 칸 배치 → hwp.layout_table ----------
def org_blank_layout(n, layers, top=''):
    """n = 부서(단) 수, layers = 한 단의 칸 수(층). 한 줄에 4단까지, 남는 단은 다음 줄 가운데.
    돌려줌: [[(글, 모양, 칸수), ...], ...]  모양: None·box·top·dept"""
    n, layers = max(1, int(n)), max(1, int(layers))
    k = min(n, 4)
    W = 6 * k - 2                                    # 상자 4칸 + 사이 2칸
    rows = [[(None, None, (W - 4) // 2), (top, 'top', 4), (None, None, (W - 4) // 2)], [(None, None, W)]]
    left = n
    while left > 0:
        m = min(left, k)
        off = (k - m) * 3
        for li in range(layers):
            row = [(None, None, off)] if off else []
            for j in range(m):
                row.append(('', 'dept' if li == 0 else 'box', 4))
                if j < m - 1:
                    row.append((None, None, 2))
            rest = W - off - 4 * m - 2 * (m - 1)
            if rest:
                row.append((None, None, rest))
            rows.append(row)
        left -= m
        if left > 0:
            rows.append([(None, None, W)])
    return rows


def seat_people(table):
    """참석 명단 표(줄×칸 글) → [(소속, 직위, 성명)]. 첫 줄에 소속·직위(직급)·성명(이름) 제목이 있으면 그 칸을 씀"""
    if not table:
        return []
    head = [re.sub(r'\s', '', c) for c in table[0]]

    def col(*names):
        for i, c in enumerate(head):
            if any(n in c for n in names):
                return i
        return None
    ci, cj, cn = col('소속', '기관', '부서'), col('직위', '직급', '직책'), col('성명', '이름')
    if cj == ci:
        cj = None
    if cn in (ci, cj):
        cn = None
    body = table[1:] if any(x is not None for x in (ci, cj, cn)) else table
    if ci is None and cj is None and cn is None:     # 제목 줄이 없으면: 숫자 칸 빼고 앞에서부터 소속·직위·성명
        out = []
        for r in body:
            c = [x.strip() for x in r if x.strip() and not re.fullmatch(r'\d+\.?', x.strip())]
            if c:
                out.append(tuple((c + ['', '', ''])[:3]))
        return out
    g = lambda r, i: r[i].strip() if i is not None and i < len(r) else ''
    return [(g(r, ci), g(r, cj), g(r, cn)) for r in body if any(g(r, i) for i in (ci, cj, cn))]


def seat_label(p, name=False):
    a, b, c = p
    t = '\n'.join(x for x in (a, b) if x)
    if name and c:
        t += ('\n' if t else '') + c
    return t or c


def seat_layout(people, name=False, chair='주재'):
    """U자 회의실: 첫 사람은 아래 가운데(주재), 나머지는 왼쪽·오른쪽 번갈아 위에서부터. 12칸 너비"""
    if not people:
        return []
    head, rest = people[0], people[1:]
    L, R = rest[0::2], rest[1::2]
    n = max(len(L), len(R), 1)
    rows = [[(None, None, 4), ('스크린', 'box', 4), (None, None, 4)], [(None, None, 12)]]
    for i in range(n):
        lt = seat_label(L[i], name) if i < len(L) else None
        rt = seat_label(R[i], name) if i < len(R) else None
        rows.append([(lt, 'box' if lt else None, 3), ('', 'seat' if lt else None, 1), ('', 'gray', 1), (None, None, 2),
                     ('', 'gray', 1), ('', 'seat' if rt else None, 1), (rt, 'box' if rt else None, 3)])
    rows.append([(None, None, 4), ('', 'gray', 4), (None, None, 4)])
    rows.append([(None, None, 5), ('', 'seat', 2), (None, None, 5)])
    rows.append([(None, None, 3), (seat_label(head, name) + ('\n(%s)' % chair if chair else ''), 'top', 6), (None, None, 3)])
    return rows
