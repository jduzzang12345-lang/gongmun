# -*- coding: utf-8 -*-
"""표에서 ↘ 로 드래그한 칸들(행렬)에 하는 계산 — 한글 없이도 시험할 수 있는 순수 함수.

M: [[칸 글, ...], ...]  (블록의 줄 × 칸)
각 함수는 새 행렬을 돌려준다. 바뀐 칸만 한글에 다시 쓴다.
"""
import re

NUM = re.compile(r'^\s*([△▲▽▼+\-−]?)\s*([\d,]*\d(?:\.\d+)?)\s*([^\d\s]*)\s*$')


def val(s):
    """'1,234', '△12', '3.5%', '24명' → 숫자. 숫자가 아니면 None"""
    m = NUM.match(str(s or ''))
    if not m:
        return None
    v = float(m.group(2).replace(',', ''))
    return -v if m.group(1) in ('△', '▽', '▼', '-', '−') else v


def unit(s):
    m = NUM.match(str(s or ''))
    return m.group(3) if m else ''


def decs(*ss):
    d = 0
    for s in ss:
        m = re.search(r'\.(\d+)', str(s or ''))
        if m:
            d = max(d, len(m.group(1)))
    return d


def num(v, d=0):
    """콤마 넣은 숫자 글"""
    s = ('{:,.%df}' % d).format(abs(v))
    return s


def copy(M):
    return [list(r) for r in M]


# ---------- 칸 채우기 ----------
def seq(M):
    """왼쪽 위 칸 숫자부터 1씩 더해 블록 끝까지 (줄 우선). 숫자가 없으면 1부터"""
    out = copy(M)
    first = val(M[0][0]) if M and M[0] else None
    n = int(first) if first is not None else 1
    for r in out:
        for j in range(len(r)):
            r[j] = str(n)
            n += 1
    return out


def commas(M):
    out = copy(M)
    for r in out:
        for j, c in enumerate(r):
            r[j] = re.sub(r'\d[\d,]*(?:\.\d+)?', lambda m: _comma(m.group(0)), c)
    return out


def _comma(s):
    s = s.replace(',', '')
    i, _, f = s.partition('.')
    return '{:,}'.format(int(i)) + ('.' + f if f else '')


def _colsum(M, j, rows):
    vs = [val(M[i][j]) for i in rows if j < len(M[i])]
    vs = [v for v in vs if v is not None]
    if not vs:
        return None
    d = decs(*[M[i][j] for i in rows if j < len(M[i])])
    return num(sum(vs), d), unit(next((M[i][j] for i in rows if j < len(M[i]) and val(M[i][j]) is not None), ''))


def sum_bottom(M):
    """맨 아래 줄 = 위 칸들의 합 (줄이 하나면 맨 끝 칸 = 앞 칸들의 합)"""
    out = copy(M)
    if len(M) == 1:
        r = M[0]
        vs = [val(c) for c in r[:-1] if val(c) is not None]
        if vs:
            out[0][-1] = num(sum(vs), decs(*r[:-1]))
        return out
    for j in range(len(M[-1])):
        s = _colsum(M, j, range(len(M) - 1))
        if s:
            out[-1][j] = s[0] + s[1]
    return out


def sum_top(M):
    """역합계: 맨 윗줄 = 아래 칸들의 합 (줄이 하나면 맨 앞 칸 = 뒤 칸들의 합)"""
    out = copy(M)
    if len(M) == 1:
        r = M[0]
        vs = [val(c) for c in r[1:] if val(c) is not None]
        if vs:
            out[0][0] = num(sum(vs), decs(*r[1:]))
        return out
    for j in range(len(M[0])):
        s = _colsum(M, j, range(1, len(M)))
        if s:
            out[0][j] = s[0] + s[1]
    return out


def prepend(M, t):
    return [[t + c for c in r] for r in M]


def append(M, t):
    return [[c + t for c in r] for r in M]


def swap(M, old, new):
    return [[c.replace(old, new) for c in r] for r in M]


# ---------- 증감 (A, B → 셋째 칸) ----------
DELTA_MODES = {
    'B-A': '24년-23년 값 (음수는 -)',
    'B-A △': '음수는 △ 로',
    'B-A △%': '증감률 % (음수는 △)',
    'B-A △%p': '%p 차이 (비율끼리)',
    '▲▽': '증가 ▲ / 감소 ▽',
    '↑↓': '증가 ↑ / 감소 ↓',
}


def delta(M, mode):
    """줄마다 A=뒤에서 셋째 칸, B=뒤에서 둘째 칸, 결과=맨 끝 칸. 숫자가 아닌 줄(머리줄)은 그대로"""
    out = copy(M)
    for i, r in enumerate(M):
        if len(r) < 3:
            continue
        a, b = val(r[-3]), val(r[-2])
        if a is None or b is None or (_year(r[-3]) and _year(r[-2])):
            continue
        d = decs(r[-3], r[-2])
        diff = round(b - a, max(d, 0) + 4)
        u = unit(r[-2]) if unit(r[-2]) == unit(r[-3]) else ''
        if mode == 'B-A':
            s = ('-' if diff < 0 else '') + num(diff, d) + u
        elif mode == 'B-A △':
            s = ('△' if diff < 0 else '') + num(diff, d) + u
        elif mode == 'B-A △%':
            if a == 0:
                s = '-'
            else:
                p = (b - a) / abs(a) * 100
                s = ('△' if p < 0 else '') + num(p, 1) + '%'
        elif mode == 'B-A △%p':
            s = ('△' if diff < 0 else '') + num(diff, max(d, 1) if '.' in (r[-3] + r[-2]) else d) + '%p'
        elif mode == '▲▽':
            s = ('▽' if diff < 0 else ('▲' if diff > 0 else '')) + num(diff, d) + u
            s = s if diff else '-'
        elif mode == '↑↓':
            s = ('↓' if diff < 0 else ('↑' if diff > 0 else '')) + num(diff, d) + u
            s = s if diff else '-'
        else:
            raise ValueError(mode)
        out[i][-1] = s
    return out


def _year(s):
    """머리줄의 '2023', '2024년', "'24년" 같은 연도는 계산하지 않음"""
    s = str(s)
    if not re.match(r"^\s*'?(19|20)?\d{2}\s*년?\s*$", s):
        return False
    return bool(re.search(r"년|'", s)) or 1900 <= int(re.sub(r'\D', '', s)) <= 2100


def ratio(M):
    """다중비율: 맨 끝 칸 = 바로 앞 칸 값 ÷ 그 칸들 합계 × 100 (%)"""
    out = copy(M)
    rows = [i for i, r in enumerate(M) if len(r) >= 2 and val(r[-2]) is not None]
    tot = sum(val(M[i][-2]) for i in rows)
    if not tot:
        return out
    for i in rows:
        out[i][-1] = num(val(M[i][-2]) / tot * 100, 1) + '%'
    return out


OPS = {
    '순번 채우기': (seq, '왼쪽 위 칸 숫자부터 1씩 늘려 채우기'),
    '칸 콤마': (commas, '숫자에 세 자리 콤마 10000 → 10,000'),
    '합계 ↓': (sum_bottom, '맨 아래 줄에 위 칸들의 합계'),
    '역합계 ↑': (sum_top, '맨 윗줄(합계 줄)에 아래 칸들의 합계'),
    '다중비율': (ratio, '맨 끝 칸에 앞 칸 값의 비율(%)'),
}


# ---------- 범피스 표 탭에 있던 계산 더 ----------
def uncomma(M):
    return [[re.sub(r'(?<=\d),(?=\d{3})', '', c) for c in r] for r in M]


def product(M):
    """줄마다 맨 끝 칸 = 앞 칸 숫자들의 곱 (단가 × 개수 → 금액)"""
    out = copy(M)
    for i, r in enumerate(M):
        vs = [val(c) for c in r[:-1] if val(c) is not None]
        if len(vs) >= 2:
            p = 1.0
            for v in vs:
                p *= v
            out[i][-1] = num(p, decs(*r[:-1]))
    return out


def avg_bottom(M):
    """맨 아래 줄 = 위 칸들의 평균 (소수 한 자리까지)"""
    out = copy(M)
    for j in range(len(M[-1])):
        vs = [val(M[i][j]) for i in range(len(M) - 1) if j < len(M[i]) and val(M[i][j]) is not None]
        if vs:
            a = sum(vs) / len(vs)
            d = max(decs(*[M[i][j] for i in range(len(M) - 1) if j < len(M[i])]), 0 if a == int(a) else 1)
            out[-1][j] = num(a, d)
    return out


def sum_left(M):
    """←합: 줄마다 맨 앞 칸 = 뒤 칸들의 합"""
    out = copy(M)
    for i, r in enumerate(M):
        vs = [val(c) for c in r[1:] if val(c) is not None]
        if vs:
            out[i][0] = num(sum(vs), decs(*r[1:]))
    return out


def sum_right(M):
    """합→: 줄마다 맨 끝 칸 = 앞 칸들의 합"""
    out = copy(M)
    for i, r in enumerate(M):
        vs = [val(c) for c in r[:-1] if val(c) is not None]
        if vs:
            out[i][-1] = num(sum(vs), decs(*r[:-1]))
    return out


def scale(M, k):
    """숫자 칸을 k배 (÷천 = 0.001, ×천 = 1000)"""
    out = copy(M)
    for i, r in enumerate(M):
        for j, c in enumerate(r):
            v = val(c)
            if v is None:
                continue
            x = v * k
            d = 0 if abs(x - round(x)) < 1e-9 else min(3, max(1, decs(c)))
            out[i][j] = ('△' if x < 0 and '△' in c else ('-' if x < 0 else '')) + num(x, d) + unit(c)
    return out


def with_pct(M):
    """15 → 15(30%): 숫자 칸마다 같은 칸 묶음 합계 대비 비율을 괄호로"""
    cells = [(i, j, val(c)) for i, r in enumerate(M) for j, c in enumerate(r) if val(c) is not None and '(' not in c]
    tot = sum(v for _, _, v in cells)
    out = copy(M)
    if not tot:
        return out
    for i, j, v in cells:
        out[i][j] = M[i][j].strip() + '(' + num(v / tot * 100, 0) + '%)'
    return out


def no_space(M):
    return [[re.sub(r'\s+', '', c) for c in r] for r in M]


def unparen(M):
    """괄호와 괄호 안 글 지우기: 15(30%) → 15"""
    return [[re.sub(r'\s*[(（][^()（）]*[)）]', '', c) for c in r] for r in M]


OPS.update({
    '콤마 빼기': (uncomma, '10,000 → 10000'),
    '곱': (product, '[단가 | 개수 | 금액] ↘ 드래그: 금액 칸 = 단가 × 개수'),
    '평균 ↓': (avg_bottom, '맨 아래 줄에 위 칸들의 평균'),
    '←합': (sum_left, '줄마다 맨 앞 칸에 뒤 칸들의 합 (왼쪽 방향 합계)'),
    '합→': (sum_right, '줄마다 맨 끝 칸에 앞 칸들의 합'),
    '÷천': (lambda M: scale(M, 0.001), '숫자를 1,000으로 나누기 (원 → 천원)'),
    '×천': (lambda M: scale(M, 1000), '숫자에 1,000 곱하기 (천원 → 원)'),
    '값(비율%)': (with_pct, '15 → 15(30%): 선택한 숫자 합계 대비 비율을 괄호로'),
    '공백 빼기': (no_space, '칸 안의 띄어쓰기 모두 지우기'),
    '괄호 빼기': (unparen, '15(30%) → 15: 괄호와 그 안 글 지우기'),
})


def _share(M, axis):
    """다중비율: 숫자 칸마다 같은 줄(axis='row') 또는 같은 열(axis='col') 합계 대비 비율을 아래 줄에 (31.1%)"""
    out = copy(M)
    cells = [(i, j, val(c)) for i, r in enumerate(M) for j, c in enumerate(r)
             if val(c) is not None and '(' not in c and not _year(c)]
    tot = {}
    for i, j, v in cells:
        k = i if axis == 'row' else j
        tot[k] = tot.get(k, 0) + v
    for i, j, v in cells:
        t = tot[i if axis == 'row' else j]
        if t:
            out[i][j] = M[i][j].strip() + '\r\n(' + num(v / t * 100, 1) + '%)'
    return out


OPS.update({
    '가로 비율': (lambda M: _share(M, 'row'), '숫자 칸마다 같은 줄 합계 대비 비율 37 → 37 (31.1%)'),
    '세로 비율': (lambda M: _share(M, 'col'), '숫자 칸마다 같은 열 합계 대비 비율 37 → 37 (21.1%)'),
})


_H_PRICE = re.compile(r'단\s*가')
_H_QTY = re.compile(r'수\s*량|개\s*수|인\s*원|일\s*수|횟\s*수|면\s*적')
_H_AMT = re.compile(r'금\s*액|합계\s*액|소요\s*액|예\s*산|사업비')
_H_SKIP = re.compile(r'순\s*번|번\s*호|연\s*번|단\s*가|비\s*율|%|률|연\s*도|년|월|일자|전화|코드')
_R_SUM = re.compile(r'^(합\s*계|총\s*계|소\s*계|계|총\s*합|합)$')


def auto_plan(T):
    """표 글 행렬 → [((줄, 칸), 값)]: 단가×수량=금액, 합계 줄 = 위 숫자 합 (드래그 없는 자동 계산)"""
    if len(T) < 2:
        return []
    head = T[0]
    w = max(len(r) for r in T)
    hc = lambda rx: next((j for j, h in enumerate(head) if rx.search(h)), None)
    pj, qj, aj = hc(_H_PRICE), hc(_H_QTY), hc(_H_AMT)
    plan, val = [], {}
    is_sum = lambda r: bool(r) and any(_R_SUM.match(c.replace(' ', '')) for c in r[:2] if c)
    for i, r in enumerate(T[1:], 1):
        if is_sum(r):
            continue
        if None not in (pj, qj, aj) and max(pj, qj, aj) < len(r):
            a, b = val_(r[pj]), val_(r[qj])
            if a is not None and b is not None and (not r[aj] or val_(r[aj]) is not None):
                v = num(a * b, decs(r[pj], r[qj]))
                plan.append(((i, aj), v))
                val[(i, aj)] = a * b
    top = 1  # 합계는 제목 줄 아래 전부
    for i, r in enumerate(T[1:], 1):
        if not is_sum(r):
            continue
        for j in range(w):
            if j >= len(r) or (j < len(head) and _H_SKIP.search(head[j]) and j != aj) or (r[j] and val_(r[j]) is None):
                continue
            col = [(k, T[k][j]) for k in range(top, i) if j < len(T[k]) and not is_sum(T[k])]
            vs = [val.get((k, j), val_(t)) for k, t in col]
            vs = [v for v in vs if v is not None]
            if vs:
                plan.append(((i, j), num(sum(vs), decs(*[t for _, t in col]))))
    return plan


def val_(t):
    return val(t) if t and t.strip() else None
