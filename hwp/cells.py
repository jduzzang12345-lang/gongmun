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
