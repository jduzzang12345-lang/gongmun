# -*- coding: utf-8 -*-
"""간단 팔레트: 한글 오른쪽에 붙여 두고 한 번 클릭으로 쓰는 좁은 버튼판.
버튼 글자는 짧게, 자세한 설명은 마우스를 올리면 아래 알림 칸에 나옵니다.
모든 동작은 App(app.py)의 기존 기능을 그대로 부릅니다."""
import tkinter as tk
from tkinter import simpledialog

import transforms as T
import cells as C
from hwp_bridge import BORDERS, PAPER

INK = '#1d2b28'
GREEN = '#00463c'
LIME = '#e6f5c8'
LINE = '#9aa5a2'
CORAL = '#e0533d'
SOFT = '#dff1e6'   # 강조 단추 (연초록)
HEAD = '#eaf6ef'   # 탭 줄
EDGE = '#c9ded3'   # 단추 테두리
F1 = ('맑은 고딕', 9, 'bold')
F2 = ('맑은 고딕', 8, 'bold')
FBIG = ('맑은 고딕', 12, 'bold')

# 아래쪽 탭 고르기: (이름, 그림 글자)
PAGES = [('가이드', '?'), ('문서 만들기', '▤'), ('글머리·서식', '□'), ('글 다듬기', '가'),
         ('숫자·날짜', '1'), ('표·엑셀', '▦'), ('검사·파일', '✓'), ('업무 도구', '✎')]
TAB_SHORT = {'문서 만들기': '문서작성', '글머리·서식': '글머리', '글 다듬기': '다듬기', '업무 도구': '업무도구'}
PAGE_FN = {'가이드': 'guide', '문서 만들기': 'make', '글머리·서식': 'fmt', '글 다듬기': 'tidy',
           '숫자·날짜': 'num', '표·엑셀': 'tbl', '검사·파일': 'chk', '업무 도구': 'tools'}
OLD_PAGE = {'양식': '문서 만들기', '표': '표·엑셀', '표세부': '표·엑셀', '블록': '글 다듬기', '글자': '글머리·서식',
            '문서': '글머리·서식', '문자': '글머리·서식', '편리': '업무 도구', '엑셀': '표·엑셀', 'AI': '글 다듬기'}


# ---------- 그림 단추 그리기 (w, h = 단추 크기) ----------
def _frame(w, h):
    return w * .2, h * .2, w * .8, h * .8


def draw_border(spec):
    """표 모양 미리보기: (위, 아래, 왼, 오른, 안가로, 안세로) — None 그대로(회색), 0 없음, 음수 점선, 'D' 두 줄"""
    def d(cv, w, h):
        x0, y0, x1, y1 = _frame(w, h)
        xs = [x0 + (x1 - x0) * k / 3 for k in (1, 2)]
        ys = [y0 + (y1 - y0) * k / 3 for k in (1, 2)]
        segs = [(spec[0], [(x0, y0, x1, y0)]), (spec[1], [(x0, y1, x1, y1)]), (spec[2], [(x0, y0, x0, y1)]),
                (spec[3], [(x1, y0, x1, y1)]), (spec[4], [(x0, y, x1, y) for y in ys]),
                (spec[5], [(x, y0, x, y1) for x in xs])]
        for v, ls in segs:
            for (a, b, c, e) in ls:
                if v is None:
                    cv.create_line(a, b, c, e, fill='#c3cac8')
                elif v == 0:
                    cv.create_line(a, b, c, e, fill='#e3e7e6', dash=(1, 3))
                elif v == 'D':
                    o = 2 if b == e else 0
                    p = 2 if a == c else 0
                    cv.create_line(a - p, b - o, c - p, e - o, fill=INK)
                    cv.create_line(a + p, b + o, c + p, e + o, fill=INK)
                else:
                    cv.create_line(a, b, c, e, fill=INK, width=1 if abs(v) < .3 else (2 if abs(v) < .6 else 3),
                                   dash=(2, 2) if v < 0 else None)
    return d


def draw_valign(where):
    def d(cv, w, h):
        x0, y0, x1, y1 = _frame(w, h)
        cv.create_rectangle(x0, y0, x1, y1, outline=INK)
        y = {'top': y0 + 4, 'center': (y0 + y1) / 2, 'bottom': y1 - 4}[where]
        cv.create_line(x0 + 4, y, x1 - 4, y, fill=GREEN, width=3)
    return d


def draw_align(where):
    def d(cv, w, h):
        x0, y0, x1, y1 = w * .18, h * .22, w * .82, h * .78
        for i, k in enumerate((1, .6, 1, .7)):
            ln = (x1 - x0) * (1 if where == 'justify' else k)
            y = y0 + (y1 - y0) * i / 3
            a = {'left': x0, 'right': x1 - ln, 'center': (x0 + x1 - ln) / 2, 'justify': x0}[where]
            cv.create_line(a, y, a + ln, y, fill=INK, width=2)
    return d


def draw_box(rgb, width):
    def d(cv, w, h):
        x0, y0, x1, y1 = _frame(w, h)
        cv.create_rectangle(x0, y0, x1, y1, outline=hexc(rgb), width=2 if width < .6 else 3)
    return d


def draw_table_op(kind):
    """줄·칸 더하기·지우기, 합치기·나누기 그림"""
    def d(cv, w, h):
        x0, y0, x1, y1 = _frame(w, h)
        xm, ym = (x0 + x1) / 2, (y0 + y1) / 2
        hl = {'row_up': (x0, y0, x1, ym), 'row_dn': (x0, ym, x1, y1), 'col_l': (x0, y0, xm, y1),
              'col_r': (xm, y0, x1, y1), 'row_del': (x0, ym, x1, y1), 'col_del': (xm, y0, x1, y1)}.get(kind)
        if hl:
            cv.create_rectangle(*hl, fill='#cfe8a8' if 'del' not in kind else '#ffd0c8', outline='')
        if kind == 'merge':
            cv.create_rectangle(x0, y0, x1, y1, fill='#cfe8a8', outline=INK)
            cv.create_text(xm, ym, text='합', font=F2, fill=INK)
            return
        cv.create_rectangle(x0, y0, x1, y1, outline=INK)
        if kind in ('split', 'half'):
            cv.create_line(xm, y0, xm, y1, fill=CORAL, width=2, dash=(3, 2))
            if kind == 'split':
                cv.create_line(x0, ym, x1, ym, fill=CORAL, width=2, dash=(3, 2))
            return
        if kind in ('same_w', 'same_h'):
            if kind == 'same_w':
                for k in (1, 2):
                    x = x0 + (x1 - x0) * k / 3
                    cv.create_line(x, y0, x, y1, fill=INK)
                cv.create_text(xm, y1 + 5, text='↔', font=F2, fill=GREEN)
            else:
                for k in (1, 2):
                    y = y0 + (y1 - y0) * k / 3
                    cv.create_line(x0, y, x1, y, fill=INK)
                cv.create_text(x1 + 5, ym, text='↕', font=F2, fill=GREEN)
            return
        cv.create_line(xm, y0, xm, y1, fill=INK)
        cv.create_line(x0, ym, x1, ym, fill=INK)
        mark = '×' if 'del' in kind else '+'
        cx, cy = {'row_up': (xm, y0 + (ym - y0) / 2), 'row_dn': (xm, ym + (y1 - ym) / 2), 'col_l': (x0 + (xm - x0) / 2, ym),
                  'col_r': (xm + (x1 - xm) / 2, ym), 'row_del': (xm, ym + (y1 - ym) / 2), 'col_del': (xm + (x1 - xm) / 2, ym)}[kind]
        cv.create_text(cx, cy, text=mark, font=('맑은 고딕', 10, 'bold'), fill=CORAL if mark == '×' else GREEN)
    return d

BORDER_SHORT = {'격자': '격자', '바깥 굵게': '바깥\n굵게', '공문식': '공문식', '위아래만': '위아래',
                '가로선만': '가로선', '점선 안쪽': '점선', '없음': '선\n없음', '겉 진하게 속 연하게': '겉진\n속연',
                '샌드위치': '샌드\n위치', '아래 두 줄': '아래\n두줄', '아래 굵게': '아래\n굵게', '안쪽 점선만': '안\n점선',
                '겉 굵게 안 점선': '겉굵\n안점', '점선 격자': '점선\n격자', '겉만 굵게': '겉만\n굵게', '겉만 얇게': '겉만\n얇게',
                '아래 이중선': '아래\n이중', '투명': '투명'}

CELL_SHORT = [('순번 채우기', '순번'), ('칸 콤마', '콤마'), ('콤마 빼기', '콤마\n빼기'), ('곱', '곱'),
              ('합계 ↓', '합계↓'), ('역합계 ↑', '↑합'), ('←합', '←합'), ('합→', '합→'), ('평균 ↓', '평균'),
              ('÷천', '÷천'), ('×천', '×천'), ('다중비율', '비율'), ('가로 비율', '가로\n비율'), ('세로 비율', '세로\n비율'), ('값(비율%)', '값\n(%)'),
              ('괄호 빼기', '괄호\n빼기'), ('공백 빼기', '공백\n빼기')]

MARKS = [('노랑', (255, 242, 0)), ('주황', (255, 192, 128)), ('연두', (180, 240, 120)), ('하늘', (150, 220, 255)),
         ('분홍', (255, 170, 210))]


def pastel(c):
    """진한 바탕색 → (연한 바탕, 진한 글자색) 같은 색 계열로"""
    r, g, b = (int(c[i:i + 2], 16) for i in (1, 3, 5))
    lt = tuple(int(v + (255 - v) * 0.8) for v in (r, g, b))
    dk = tuple(int(v * 0.62) for v in (r, g, b))
    return '#%02x%02x%02x' % lt, '#%02x%02x%02x' % dk


def hexc(rgb):
    return '#%02x%02x%02x' % rgb


class Compact:
    COLS = 6

    def __init__(self, app, parent):
        self.a = app
        self.frame = tk.Frame(parent, bg='white')
        self.pages = {}
        self.tabs = {}

        # 맨 위 빠른 줄
        q = tk.Frame(self.frame, bg='white')
        q.pack(fill='x', padx=3, pady=(3, 1))
        for i, (t, cmd, key) in enumerate([
                ('↶', lambda: app.do_act('Undo', '되돌렸습니다'), '↶ 되돌리기'),
                ('↷', lambda: app.do_act('Redo', '다시 실행했습니다'), '↷ 다시'),
                ('선택정리', lambda: app.run('선택 정리'), '선택 정리'),
                ('표 밖', lambda: app.do_act('CloseEx', '밖으로 나왔습니다'), '표 밖으로'),
                ('단축\n키', app.shortcuts, '단축키')]):
            self.tile(q, 0, i, t, cmd, style='green' if i == 2 else ('dark' if i == 4 else 'light'), key=key,
                      font=FBIG if i < 2 else (F2 if i == 4 else F1))
        for c in range(5):
            q.columnconfigure(c, weight=1, uniform='q')

        self.body = tk.Frame(self.frame, bg='white')

        # 아래 탭 고르기
        bar = tk.Frame(self.frame, bg=HEAD)
        bar.pack(fill='x', side='bottom', padx=3, pady=(2, 3))
        for i, (n, ic) in enumerate(PAGES):
            l = tk.Label(bar, text='%s\n%s' % (ic, TAB_SHORT.get(n, n)), font=F2, bg=HEAD, fg='#5d7a70', cursor='hand2', pady=2)
            l.grid(row=i // 4, column=i % 4, sticky='nsew', padx=1, pady=1)
            l.bind('<Button-1>', lambda e, n=n: self.show(n))
            self.tabs[n] = l
            bar.columnconfigure(i % 4, weight=1, uniform='t')
        self.body.pack(fill='both', expand=True, padx=3)   # 탭 줄을 먼저 놓아 긴 쪽에도 가려지지 않게
        # 쪽이 길면 마우스 휠·막대로 내려 보기
        self.cv = tk.Canvas(self.body, bg='white', highlightthickness=0, bd=0)
        self.sb = tk.Scrollbar(self.body, orient='vertical', command=self.cv.yview, width=9)
        self.cv.configure(yscrollcommand=self._sb_set)
        self.cv.pack(side='left', fill='both', expand=True)
        self.win = self.cv.create_window(0, 0, anchor='nw')
        self.cv.bind('<Configure>', lambda e: (self.cv.itemconfigure(self.win, width=e.width), self._fit()))

        def wheel(e):
            if self.sb.winfo_ismapped():
                self.cv.yview_scroll(-1 if (getattr(e, 'delta', 0) > 0 or e.num == 4) else 1, 'units')
        self.cv.bind('<Enter>', lambda e: [self.cv.bind_all(k, wheel) for k in ('<MouseWheel>', '<Button-4>', '<Button-5>')])
        self.cv.bind('<Leave>', lambda e: [self.cv.unbind_all(k) for k in ('<MouseWheel>', '<Button-4>', '<Button-5>')])

        for n, _ in PAGES:
            if n != '자세히':
                f = tk.Frame(self.cv, bg='white')
                f.bind('<Configure>', lambda e: self._fit())
                getattr(self, 'pg_' + PAGE_FN[n])(f)
                self.pages[n] = f
        self.cur = None
        p = app.conf.get('page')
        p = OLD_PAGE.get(p, p)
        self.show(p if p in self.pages else '가이드')

    # ---------- 쪽 (웹 공문 도우미와 같은 분류) ----------
    def sub(self, f, cols=None, title=None):
        """쪽 안에 칸 묶음 하나 (위에서 아래로 쌓임)"""
        if title:
            tk.Label(f, text=title, bg='white', fg=GREEN, font=F1, anchor='w').pack(fill='x', pady=(6, 0))
        g = tk.Frame(f, bg='white')
        g.pack(fill='x')
        for c in range(cols or self.COLS):
            g.columnconfigure(c, weight=1, uniform='c')
        return g

    def pg_guide(self, f):
        a = self.a
        tk.Label(f, text='① 한글에서 고칠 글을 드래그 (안 고르면 지금 줄)\n② 아래 탭에서 버튼 누르기\n③ 잘못되면 ↶ 되돌리기',
                 bg=HEAD, fg=GREEN, font=F1, justify='left', anchor='w', padx=6, pady=5).pack(fill='x', pady=(2, 4))
        g = self.sub(f, title='이럴 땐 여기로 (누르면 그 쪽으로 갑니다)')
        go = lambda n: (lambda: self.show(n))
        self.rows(g, 0, [
            ('보고서 뼈대·ChatGPT 초안·보고자 머리말', go('문서 만들기'), 6, '가이드 문서 만들기', 'green'),
            ('□ ○ - 글머리·제목·글꼴·자간·형광·특수문자', go('글머리·서식'), 6, '가이드 글머리', 'light'),
            ('엔터 정리·공문 순화·정렬·번호·AI로 다듬기', go('글 다듬기'), 6, '가이드 글 다듬기', 'light'),
            ('금액 한글·콤마·공문 날짜·증감 문장', go('숫자·날짜'), 6, '가이드 숫자', 'light'),
            ('표정리·테두리·칸 계산·엑셀 버튼판', go('표·엑셀'), 6, '가이드 표', 'light'),
            ('자간 사냥·사진 표·용량 줄이기·문서 검사', go('검사·파일'), 6, '가이드 검사', 'light'),
            ('직제순·조직도·회신문·메일 머지·메모장', go('업무 도구'), 6, '가이드 업무', 'light'),
        ])
        g = self.sub(f, title='처음이면')
        self.rows(g, 0, [('실습 예제 문서 만들기', a.practice, 4, '실습 예제', 'green'),
                         ('단축키', a.shortcuts, 2, '단축키', 'light'),
                         ('웹 공문 도우미 (휴대폰·PC)', a.open_web, 6, '웹', 'light')])
        tk.Label(f, text='버튼에 마우스를 올리면 아래에 설명이 나옵니다.\n[자세히]를 누르면 큰 화면으로 바뀝니다.',
                 bg='white', fg='#5d7a70', font=F2, justify='left', anchor='w').pack(fill='x', pady=(6, 0))

    def pg_make(self, f):
        a = self.a
        g = self.sub(f, title='문서 양식 (빈 줄에서 누르면 뼈대가 한 번에)')
        self.rows(g, 0, [(n, (lambda n=n: a.template(n)), 2, '양식', 'green' if i < 2 else 'dark')
                         for i, n in enumerate(T.TEMPLATES)])
        g = self.sub(f, title='소제목 넣기 (Ⅰ Ⅱ Ⅲ 번호 자동)')
        self.rows(g, 0, [(n.replace(' ', '\n'), (lambda n=n: a.add_section(n)), 1, '소제목 넣기', 'light') for n in T.SECTIONS]
                  + [('번호\n처음', a.sec_reset, 1, '소제목 번호 처음부터', 'light')])
        g = self.sub(f, title='ChatGPT로 초안 (요청문 → 답 복사 → G서식 변신)')
        r = self.rows(g, 0, [
            ('G서식 변신!', a.gpt_paste, 4, 'G서식 변신', 'dark', {'bg': '#ffd8cf', 'fg': '#b3261e', 'font': ('맑은 고딕', 12, 'bold')}),
            ('주의\n사항', a.gpt_warn, 2, 'AI 주의사항', 'dark', {'bg': '#d62c1a', 'fg': 'white'}),
            ('사업제목\n20개', lambda: a.gpt_window('사업 제목 20개'), 2, '사업 제목 20개', 'dark', {'bg': '#e8711c', 'fg': 'white'}),
            ('어투\n변환', lambda: a.gpt_window('어투 변환'), 2, '어투 변환', 'dark', {'bg': '#e8711c', 'fg': 'white'}),
            ('글→\nG서식', lambda: a.gpt_window('G서식 변신'), 2, 'G서식 요청', 'dark', {'bg': '#e8711c', 'fg': 'white'}),
        ])
        self.rows(g, r, [(k.replace(' 계획', '\n계획').replace('·운영', '운영'), (lambda k=k: a.gpt_window(k)), 2,
                          k, 'green') for k in T.GPT_PLANS])
        g = self.sub(f, title='AI 없이 초안 뼈대 (커서 자리에)')
        self.rows(g, 0, [(k, (lambda k=k: a.draft(k)), 2, '초안 뼈대', 'light') for k in list(T.DOCS) + ['협조 공문']])
        g = self.sub(f, title='표지·참고·붙임·로고')
        self.rows(g, 0, [('표지', a.cover, 2, '표지', 'green'), ('참고', lambda: a.run('참고'), 2, '참고', 'green'),
                         ('붙임', lambda: a.run('붙임 상자'), 2, '붙임 상자', 'green'),
                         ('붙임\n목록', lambda: a.run('붙임'), 2, '붙임', 'light'), ('끝.', lambda: a.run('끝.'), 2),
                         ('로고', a.logo, 1, '로고 넣기'), ('로고\n바꾸기', a.logo_change, 1, '로고 바꾸기', 'light')])
        g = self.sub(f, title='보고자 (머리말)')
        self.rows(g, 0, [('~과/직위\n(010)', lambda: a.hdr('line'), 2, '머리말 한 줄', 'light'),
                         ('12.17.\n직위(이름)', lambda: a.hdr('date'), 2, '머리말 날짜', 'light'),
                         ('<붙임1>', lambda: a.hdr('att'), 2, '머리말 붙임', 'light', {'fg': '#1f5fbf'}),
                         ('날짜│국장\n　　│과장', lambda: a.hdr('date2'), 2, '머리말 날짜 2줄', 'light'),
                         ('실장\n과장', lambda: a.hdr('two'), 1, '머리말 2줄', 'light'),
                         ('실장\n과장·과장', lambda: a.hdr('three'), 1, '머리말 3줄', 'light'),
                         ('보고자\n줄 고치기', a.rpt_edit, 2, '보고자 줄', 'green'),
                         ('머리\n15·10', lambda: a.hmargin(15, 10), 1, '머리말 여백', 'light', {'fg': '#c0392b'}),
                         ('머리\n8·17', lambda: a.hmargin(8, 17), 1, '머리말 여백', 'light', {'fg': '#c0392b'}),
                         ('머리\n3·22', lambda: a.hmargin(3, 22), 1, '머리말 여백', 'light', {'fg': '#c0392b'}),
                         ('머리말\n지우기', a.hremove, 1, '머리말 지우기', 'light', {'fg': '#c0392b'}),
                         ('탈출', a.hexit, 1, '머리말 탈출', 'dark')])

    def pg_fmt(self, f):
        a = self.a
        run = lambda n: (lambda: a.run(n))
        g = self.sub(f, title='글머리 (단계별 글꼴·내어쓰기 자동)')
        for i, b in enumerate(['□', '○', '-', '*', '※']):
            self.tile(g, 0, i, b, run(b), font=FBIG, key=b)
        self.tile(g, 0, 5, '글머리\n지움', run('글머리 지우기'), style='light', key='글머리 지우기')
        self.rows(g, 1, [
            ('제목', run('제목'), 2, None, 'green'), ('Ⅰ 소제목', run('Ⅰ 소제목'), 2), ('글상자', run('글상자'), 2, None, 'green'),
            ('보고자', run('보고자'), 2), ('서식맞춤', run('서식 맞추기'), 2, '서식 맞추기'), ('끝.', run('끝.'), 2),
            ('( )', run('( ) 괄호'), 1, '( ) 괄호'), ('「 」', run('「 」')), ('『 』', run('『 』')),
            ('작은\n괄호', lambda: a.emph('small'), 1, '작은 괄호'), ('굵은\n괄호', lambda: a.emph('bold'), 1, '굵은 괄호'),
            ('노랑\n강조', lambda: a.emph('mark'), 1, '노랑 강조', None, {'bg': '#fff2a8', 'fg': INK}),
        ])
        g = self.sub(f, title='글꼴 (드래그한 글)')
        self.rows(g, 0, [(l, (lambda l=l, fa=fa, sz=sz, b=b: a.font(l, fa, sz, b)), 1, '글꼴', 'light')
                         for l, fa, sz, b in T.FONT_PRESETS])
        self.p_char(self.sub(f))
        g = self.sub(f, 8, '특수문자 (커서 자리에)')
        for i, ch in enumerate(a.SPECIAL):
            self.tile(g, i // 8, i % 8, ch, lambda c=ch: a.put_char(c), style='light', font=('맑은 고딕', 10), key='문자 ' + ch)

    def pg_tidy(self, f):
        a = self.a
        run = lambda n: (lambda: a.run(n))
        g = self.sub(f, title='줄 정리 (드래그한 글, 없으면 문서 전체)')
        self.rows(g, 0, [
            ('엔터정리', run('엔터 정리'), 2, '엔터 정리', 'green'), ('여백정리', run('여백 정리'), 2, '여백 정리'),
            ('PDF\n정리', run('PDF 정리'), 2, 'PDF 정리'),
            ('빈줄\n삭제', run('빈 줄 없애기'), 1, '빈 줄 없애기'), ('중복\n삭제', run('중복 줄 제거'), 1, '중복 줄 제거'),
            ('맨앞제거', run('맨앞 어절 빼기'), 2, '맨앞 어절 빼기'), ('맨뒤제거', run('맨뒤 어절 빼기'), 2, '맨뒤 어절 빼기'),
        ])
        g = self.sub(f, title='문장 다듬기')
        self.rows(g, 0, [('공문\n순화', a.purify, 2, '공문 순화', 'green'), ('개조식\n어미', run('개조식 어미'), 2, '개조식 어미'),
                         ('AI→\n개조식', run('AI → 개조식'), 2, 'AI → 개조식'),
                         ('키워드 서식 ⬇', a.kw_apply, 4, '키워드 서식 넣기', 'green'),
                         ('키워드\n예제', a.kw_example, 2, '키워드 예제', 'light'), ('글 → 표', run('글 → 표'), 6, '글 → 표')])
        g = self.sub(f, title='번호·정렬')
        self.rows(g, 0, [(t, run(t)) for t in ['1.', '가.', '1)', '가)', '(1)', '(가)']] +
                  [('오름차순', run('오름차순'), 2), ('내림차순', run('내림차순'), 2), ('짧은차순', run('짧은 차순'), 2, '짧은 차순'),
                   ('섞기', run('무작위 정렬'), 2, '무작위 정렬'), ('직제순', run('직제순 정렬'), 2, '직제순 정렬'),
                   ('개수\n세기', run('개수 세기'), 2, '개수 세기')])
        self.p_ai(self.sub(f, title='AI로 다듬기'))

    def pg_num(self, f):
        a = self.a
        run = lambda n: (lambda: a.run(n))
        g = self.sub(f, title='금액·숫자 (드래그한 숫자)')
        self.rows(g, 0, [
            ('금액한글', run('금액 한글화'), 2, '금액 한글화', 'green'), ('콤마', run('콤마 넣기'), 1, '콤마 넣기'),
            ('콤마\n빼기', run('콤마 빼기'), 1, '콤마 빼기'), ('금액비율', a.split_win, 2, '금액 비율'),
            ('블록계산', run('블록 합계'), 2, '블록 합계'), ('만나이', run('만나이')), ('%\n분석', run('퍼센트 분석'), 1, '퍼센트 분석'),
            ('음수\n→△', run('음수 → △'), 1, '음수 → △'), ('▲▼', run('증감 ▲▼'), 1, '증감 ▲▼')])
        g = self.sub(f, title='증감·산출근거')
        self.rows(g, 0, [('증감 문장\n(정수)', run('증감 문장 정수'), 2, '증감 문장 정수', 'green'),
                         ('증감 문장\n(소수)', run('증감 문장 소수'), 2, '증감 문장 소수'),
                         ('증감\n괄호식', run('증감 분석'), 2, '증감 분석'), ('산출근거 계산', run('산출근거'), 6, '산출근거')])
        dates = ['공문 날짜', '날짜 2026-01-01', '날짜 2026.01.01.', '날짜 2026. 01. 01.', '날짜 요일 빼기', '날짜 2026/01/01',
                 '날짜 2026-01-01(목)', '날짜 2026. 1. 1.(목)', "날짜 '26. 1. 1.", '날짜 2026년 1월 1일', '날짜 2026년 1월 1일 목요일']
        g = self.sub(f, title='날짜')
        self.rows(g, 0, [('공문\n날짜', run('공문 날짜'), 2, '공문 날짜', 'green'), ('날짜 형식 ▾', lambda: self.popup([(n, run(n)) for n in dates]), 2, '날짜 형식'),
                         ('오늘', run('오늘'), 2), ('차주', run('차주'), 2), ('차차주', run('차차주'), 2),
                         ('다음\n달', run('다음 월간'), 2, '다음 월간'),
                         ('날짜\n계산기', a.date_calc, 3, '날짜 계산기', 'green'), ('각종\n날짜 넣기', self.date_menu, 3, '날짜 넣기', 'light')])

    def pg_tbl(self, f):
        a = self.a
        self.p_table(self.sub(f))
        g = self.sub(f, title='표 양식 (커서 자리에)')
        self.rows(g, 0, [(n.replace('행사계획표', '행사\n계획표').replace('보고자 칸', '보고자\n칸'), (lambda n=n: a.preset(n)), 1, n, 'light')
                         for n in ['진행표', '일정표', '순서도', '행사계획표', '보고자 칸']] + [('조직도', a.org, 1, '조직도', 'green'),
                        ('단위\n넣기', a.unit_line, 1, '단위 넣기', 'light'), ('조직도\n그리기', a.org_draw_win, 1, '조직도 그리기', 'light')])
        self.p_detail(self.sub(f, title='줄·칸·배경 더 보기'))
        g = self.sub(f, title='엑셀 (엑셀 프로그램을 직접 정리)')
        self.rows(g, 0, [('엑셀 버튼판 열기 ▣', self.excel_window, 6, '엑셀 창 따로', 'dark', {'bg': '#1d6f42', 'fg': 'white'})])

    def pg_chk(self, f):
        a = self.a
        g = self.sub(f, title='검사·맞춤')
        self.rows(g, 0, [('★ 문서 검사 (오타·띄어쓰기·표기)', a.check_win, 6, '문서 검사', 'dark', {'bg': '#00463c', 'fg': 'white'}),
                         ('★ 부서 문서 취합', a.gather_window, 6, '문서 취합', 'dark', {'bg': '#00463c', 'fg': 'white'}),
                         ('서식 점검\n(글자·문단·쪽)', lambda: a.inspect_win(), 3, '서식 점검', 'green'), ('여백 기준\n맞추기', a.margin_win, 3, '여백 기준', 'green'),
                         ('문단 다듬기 (내어쓰기 자동)', a.polish_win, 6, '문단 다듬기', 'green'),
                         ('목차 쪽 번호 맞추기', a.toc_pages, 6, '목차 쪽 번호', 'green'),
                         ('자간 사냥 (꼬리 줄 당기기)', lambda: a.hunt(), 4, '자간 사냥', 'green'), ('사냥\n설정', a.hunt_opt, 2, '사냥 설정', 'light'),
                         ('웹 문서 검사 (PDF·파일 넣기)', a.open_web, 6, '문서 검사', 'light')])
        g = self.sub(f, title='사진 표 (설명 = 파일 이름 괄호 안 글)')
        self.rows(g, 0, [('사진 표\n만들기…', a.photo_window, 2, '사진 표', 'green'),
                         ('사진\n2장', lambda: a.photo_make(cols=2), 1, '사진 2장', 'light'),
                         ('사진\n3장', lambda: a.photo_make(cols=3), 1, '사진 3장', 'light'),
                         ('2장\n설명없이', lambda: a.photo_make(cols=2, cap=False), 1, '사진 2장', 'light'),
                         ('3장\n설명없이', lambda: a.photo_make(cols=3, cap=False), 1, '사진 3장', 'light')])
        g = self.sub(f, title='파일 용량·기관 양식')
        self.rows(g, 0, [('지금 문서\n용량 줄이기', a.shrink_current, 3, '지금 문서 줄이기', 'green'),
                         ('파일 골라\n용량 줄이기', a.shrink_pick, 3, '용량 줄이기', 'light'),
                         ('양식 등록', a.form_register, 3, None, 'light'), ('→ 양식 문서', a.form_make, 3, '선택한 글 → 양식 문서', 'light')])
        g = self.sub(f, title='용지 여백 (문서 전체)')
        self.rows(g, 0, [(k.split(' ')[0], (lambda k=k: self.paper(k)), 3, '용지 ' + k, 'light') for k in PAPER])

    def pg_tools(self, f):
        a = self.a
        run = lambda n: (lambda: a.run(n))
        g = self.sub(f, title='업무 도구')
        self.rows(g, 0, [
            ('★ 부서 문서 취합', a.gather_window, 4, '문서 취합', 'dark', {'bg': '#00463c', 'fg': 'white'}), ('서식\n점검', lambda: a.inspect_win(), 2, '서식 점검', 'green'),
            ('날짜\n계산기', a.date_calc, 2, '날짜 계산기', 'green'), ('회신문\n만들기', a.reply, 2, '회신문', 'green'),
            ('메일\n머지', a.merge_window, 2, '메일 머지', 'green'), ('메모장', a.memo, 2, '메모장', 'light'),
            ('직제순\n정렬', run('직제순 정렬'), 2, '직제순 정렬', 'light'), ('%\n분석', run('퍼센트 분석'), 2, '퍼센트 분석', 'light'),
            ('엑셀 버튼판 열기 ▣', self.excel_window, 6, '엑셀 창 따로', 'dark', {'bg': '#1d6f42', 'fg': 'white'})])
        g = self.sub(f, title='조직도·회의실 배치도')
        self.rows(g, 0, [('조직도\n(목록→표)', a.org, 2, '조직도', 'green'), ('조직도\n예시', a.org_example, 2, '조직도 예시', 'light'),
                         ('빈 조직도\nN단×층', a.org_blank_win, 2, '빈 조직도', 'green'),
                         ('조직도\n그리기 판', a.org_draw_win, 2, '조직도 그리기', 'green'),
                         ('참석자\n명단 양식', lambda: a.template('참석자 명단'), 2, '참석자 명단 양식', 'light'),
                         ('회의실 배치도\n(U자)', lambda: a.seat_plan(False), 2, '회의실 배치도', 'green'),
                         ('배치도\n+이름', lambda: a.seat_plan(True), 2, '회의실 배치도', 'light')])
        g = self.sub(f, title='연습·연결')
        self.rows(g, 0, [('실습 예제 문서', a.practice, 3, '실습 예제', 'green'), ('단축키 모음', a.shortcuts, 3, '단축키', 'light'),
                         ('웹 공문 도우미 열기', a.open_web, 6, '웹', 'light')])

    # ---------- 공통 ----------
    def show(self, name):
        if name == '자세히':
            return self.a.set_mode('detail')
        if self.cur:
            pass
            self.tabs[self.cur].configure(fg='#5d7a70', bg=HEAD)
        self.cv.itemconfigure(self.win, window=self.pages[name])
        self.cv.yview_moveto(0)
        self.cv.after_idle(self._fit)
        self.tabs[name].configure(fg=GREEN, bg=SOFT)
        self.cur = name
        self.a.conf['page'] = name

    def _sb_set(self, lo, hi):
        self.sb.set(lo, hi)

    def _fit(self):
        """쪽 높이에 맞춰 스크롤 범위·막대 보이기"""
        if not self.cur:
            return
        f = self.pages[self.cur]
        h = f.winfo_reqheight()
        self.cv.configure(scrollregion=(0, 0, self.cv.winfo_width(), h))
        need = h > self.cv.winfo_height() + 2
        if need and not self.sb.winfo_ismapped():
            self.sb.pack(side='right', fill='y', before=self.cv)
        elif not need and self.sb.winfo_ismapped():
            self.sb.pack_forget()
            self.cv.yview_moveto(0)

    def tile(self, g, r, c, text, cmd, span=1, style='dark', key=None, bg=None, fg=None, font=None):
        """style: dark(검정) light(흰) green(강조) 또는 bg 색 지정"""
        plain = bg is None
        if not plain and fg == 'white' and bg.startswith('#') and len(bg) == 7:   # 진한 색 단추 → 같은 색 연하게
            bg, fg = pastel(bg)
        if bg is None:   # 밝은 단추: 보통은 흰 바탕, 강조는 연초록
            bg = {'dark': 'white', 'light': 'white', 'green': SOFT}[style]
        if fg is None:
            fg = GREEN if style == 'green' else INK
        if font is None:
            font = F2 if '\n' in text or len(text) > 4 * span else F1
        l = tk.Label(g, text=text, bg=bg, fg=fg, font=font, cursor='hand2', bd=0, relief='flat',
                     highlightthickness=1, highlightbackground=(GREEN if style == 'green' else EDGE) if plain else bg,
                     pady=3, padx=0)
        l.grid(row=r, column=c, columnspan=span, sticky='nsew', padx=1, pady=1)
        k = key or text.replace('\n', '')
        d = self.a.desc(k)

        def enter(e):
            l.configure(bg=LIME, fg=INK)
            self.a.say('%s: %s' % (k, d) if d else k, hover=True)

        def leave(e):
            l.configure(bg=bg, fg=fg)

        def click(e):
            l.configure(bg='#c9e79a')
            l.after(120, lambda: l.configure(bg=LIME))
            cmd()
        l.bind('<Enter>', enter)
        l.bind('<Leave>', leave)
        l.bind('<Button-1>', click)
        return l

    def itile(self, g, r, c, draw, cmd, key, span=1):
        """그림 단추"""
        cv = tk.Canvas(g, height=30, width=10, bg='white', highlightthickness=1, highlightbackground=LINE,
                       cursor='hand2', bd=0)
        cv.grid(row=r, column=c, columnspan=span, sticky='nsew', padx=1, pady=1)

        def paint(e=None):
            cv.delete('all')
            draw(cv, cv.winfo_width(), cv.winfo_height())
        d = self.a.desc(key)

        def enter(e):
            cv.configure(bg=LIME, highlightbackground=GREEN)
            self.a.say('%s: %s' % (key, d) if d else key, hover=True)

        def click(e):
            cv.configure(bg='#c9e79a')
            cv.after(120, lambda: cv.configure(bg=LIME))
            cmd()
        cv.bind('<Configure>', paint)
        cv.bind('<Enter>', enter)
        cv.bind('<Leave>', lambda e: cv.configure(bg='white', highlightbackground=LINE))
        cv.bind('<Button-1>', click)
        return cv

    def icons(self, f, r, items, cols=None):
        """items: [(그림, 동작, key)] 를 6칸씩. 돌려줌: 다음 줄"""
        cols = cols or self.COLS
        for i, (dr, cmd, key) in enumerate(items):
            self.itile(f, r + i // cols, i % cols, dr, cmd, key)
        return r + (len(items) + cols - 1) // cols

    def rows(self, f, start, items, style='dark'):
        """items: [(글, 동작, 칸수, key, style|None)] 를 6칸씩 채워 넣기. 돌려줌: 다음 줄 번호"""
        r, c = start, 0
        for it in items:
            if it is None:  # 줄 바꿈
                if c:
                    r, c = r + 1, 0
                continue
            text, cmd, span = it[0], it[1], it[2] if len(it) > 2 else 1
            key = it[3] if len(it) > 3 else None
            st = it[4] if len(it) > 4 and it[4] else style
            kw = it[5] if len(it) > 5 else {}
            if c + span > self.COLS:
                r, c = r + 1, 0
            self.tile(f, r, c, text, cmd, span, st, key, **kw)
            c += span
        return r + 1

    def head(self, f, r, text):
        tk.Label(f, text=text, bg='white', fg=GREEN, font=F2, anchor='w').grid(
            row=r, column=0, columnspan=self.COLS, sticky='w', pady=(3, 0))
        return r + 1

    def popup(self, items):
        m = tk.Menu(self.a.root, tearoff=0, font=('맑은 고딕', 9))
        for label, cmd in items:
            m.add_command(label=label, command=cmd)
        x, y = self.a.root.winfo_pointerxy()
        m.tk_popup(x, y)

    def date_menu(self):
        import datetime as _d
        d = _d.date.today()
        mon = d - _d.timedelta(days=d.weekday())
        fri = mon + _d.timedelta(days=4)
        w = '월화수목금토일'[d.weekday()]
        opts = ['%d. %d. %d.(%s)' % (d.year, d.month, d.day, w), '%d. %d. %d.' % (d.year, d.month, d.day),
                '%d-%02d-%02d' % (d.year, d.month, d.day), '%d년 %d월 %d일' % (d.year, d.month, d.day),
                "'%02d. %d. %d.(%s)" % (d.year % 100, d.month, d.day, w), '%d. %d.(%s)' % (d.month, d.day, w),
                '%d%02d%02d' % (d.year, d.month, d.day),
                '%d. %d.(월) ~ %d. %d.(금)' % (mon.month, mon.day, fri.month, fri.day),
                '%d. %d. %d.(%s) %s' % (d.year, d.month, d.day, w, _d.datetime.now().strftime('%H:%M'))]
        self.popup([(o, (lambda o=o: self.a.guard(lambda: (self.a.hwp.insert_at_cursor(o), self.a.say('넣었습니다: ' + o)))))
                    for o in opts] + [('날짜 계산기…', self.a.date_calc)])

    # ---------- 쪽마다 ----------
    def p_form(self, f):
        a = self.a
        r = self.head(f, 0, '문서 양식 (빈 줄에서 누르면 뼈대가 한 번에)')
        names = list(T.TEMPLATES)
        r = self.rows(f, r, [(n, (lambda n=n: a.template(n)), 2, '양식', 'green' if i < 2 else 'dark')
                             for i, n in enumerate(names)])
        r = self.head(f, r, '소제목 넣기 (Ⅰ Ⅱ Ⅲ 번호 자동)')
        r = self.rows(f, r, [(n.replace(' ', '\n'), (lambda n=n: a.add_section(n)), 1, '소제목 넣기', 'light') for n in T.SECTIONS]
                      + [('번호\n처음', a.sec_reset, 1, '소제목 번호 처음부터', 'light')])
        r = self.head(f, r, '글꼴 (드래그한 글)')
        r = self.rows(f, r, [(l, (lambda l=l, fa=fa, sz=sz, b=b: a.font(l, fa, sz, b)), 1, '글꼴', 'light')
                             for l, fa, sz, b in T.FONT_PRESETS] +
                      [('표지', a.cover, 1, '표지', 'green')])
        r = self.head(f, r, '표·기타')
        r = self.rows(f, r, [(n.replace('행사계획표', '행사\n계획표').replace('보고자 칸', '보고자\n칸'), (lambda n=n: a.preset(n)), 1, n, 'light')
                         for n in ['진행표', '일정표', '순서도', '행사계획표', '보고자 칸']] +
                  [('조직도', a.org, 1, '조직도', 'green'),
                   ('참고', lambda: a.run('참고'), 2, '참고'), ('붙임', lambda: a.run('붙임 상자'), 2, '붙임 상자'),
                   ('로고', a.logo, 2, '로고 넣기')])

        r = self.head(f, r, '사진 표 (설명 = 파일 이름 괄호 안 글)')
        r = self.rows(f, r, [('사진 표\n만들기…', a.photo_window, 2, '사진 표', 'green'),
                             ('사진\n2장', lambda: a.photo_make(cols=2), 1, '사진 2장', 'light'),
                             ('사진\n3장', lambda: a.photo_make(cols=3), 1, '사진 3장', 'light'),
                             ('2장\n설명없이', lambda: a.photo_make(cols=2, cap=False), 1, '사진 2장', 'light'),
                             ('3장\n설명없이', lambda: a.photo_make(cols=3, cap=False), 1, '사진 3장', 'light')])
        r = self.head(f, r, '보고자 (머리말)')
        self.rows(f, r, [('~과/직위\n(010)', lambda: a.hdr('line'), 2, '머리말 한 줄', 'light'),
                         ('12.17.\n직위(이름)', lambda: a.hdr('date'), 2, '머리말 날짜', 'light'),
                         ('<붙임1>', lambda: a.hdr('att'), 2, '머리말 붙임', 'light', {'fg': '#1f5fbf'}),
                         ('날짜│국장\n　　│과장', lambda: a.hdr('date2'), 2, '머리말 날짜 2줄', 'light'),
                         ('실장\n과장', lambda: a.hdr('two'), 1, '머리말 2줄', 'light'),
                         ('실장\n과장·과장', lambda: a.hdr('three'), 1, '머리말 3줄', 'light'),
                         ('보고자\n줄 고치기', a.rpt_edit, 2, '보고자 줄', 'green'),
                         ('머리\n15·10', lambda: a.hmargin(15, 10), 1, '머리말 여백', 'dark', {'fg': '#ff6b6b'}),
                         ('머리\n8·17', lambda: a.hmargin(8, 17), 1, '머리말 여백', 'dark', {'fg': '#ff6b6b'}),
                         ('머리\n3·22', lambda: a.hmargin(3, 22), 1, '머리말 여백', 'dark', {'fg': '#ff6b6b'}),
                         ('머리말\n지우기', a.hremove, 1, '머리말 지우기', 'light', {'fg': '#c0392b'}),
                         ('탈출', a.hexit, 1, '머리말 탈출', 'dark'),
                         ('편리\n쪽 ▶', lambda: self.show('편리'), 1, None, 'light')])

    def p_block(self, f):
        a = self.a
        run = lambda n: (lambda: a.run(n))
        r = self.rows(f, 0, [
            ('금액한글', run('금액 한글화'), 2, '금액 한글화'), ('콤마', run('콤마 넣기'), 1, '콤마 넣기'),
            ('콤마\n빼기', run('콤마 빼기'), 1, '콤마 빼기'), ('금액비율', a.split_win, 2, '금액 비율'),
            ('공문\n날짜', run('공문 날짜'), 1, '공문 날짜'), ('만나이', run('만나이')), ('오늘', run('오늘')),
            ('다음\n달', run('다음 월간'), 1, '다음 월간'), ('블록계산', run('블록 합계'), 2, '블록 합계'),
            ('차주', run('차주')), ('차차주', run('차차주')), ('엔터정리', run('엔터 정리'), 2, '엔터 정리'),
            ('여백정리', run('여백 정리'), 2, '여백 정리'),
            ('오름차순', run('오름차순'), 2), ('내림차순', run('내림차순'), 2), ('짧은차순', run('짧은 차순'), 2, '짧은 차순'),
            ('맨앞제거', run('맨앞 어절 빼기'), 2, '맨앞 어절 빼기'), ('맨뒤제거', run('맨뒤 어절 빼기'), 2, '맨뒤 어절 빼기'),
            ('섞기', run('무작위 정렬'), 2, '무작위 정렬'),
        ])
        for i, (n, rgb) in enumerate(MARKS):
            self.tile(f, r, i, '가', lambda rgb=rgb, n=n: a.mark(rgb, n), bg=hexc(rgb), fg=INK, key='형광 ' + n,
                      font=('맑은 고딕', 11, 'bold'))
        self.tile(f, r, 5, '형광\n지움', lambda: a.mark(None, '지우기'), style='light', key='형광 지우기')
        r = self.rows(f, r + 1, [
            ('빈줄\n삭제', run('빈 줄 없애기'), 1, '빈 줄 없애기'), ('중복\n삭제', run('중복 줄 제거'), 1, '중복 줄 제거'),
            ('개조식\n어미', run('개조식 어미'), 2, '개조식 어미'), ('AI→\n개조식', run('AI → 개조식'), 2, 'AI → 개조식'),
        ] + [(t, run(t)) for t in ['1.', '가.', '1)', '가)', '(1)', '(가)']])
        self.rows(f, r, [('키워드 서식 ⬇', a.kw_apply, 4, '키워드 서식 넣기', 'green'),
                         ('키워드\n예제', a.kw_example, 2, '키워드 예제', 'light')])

    def p_doc(self, f):
        a = self.a
        run = lambda n: (lambda: a.run(n))
        for i, b in enumerate(['□', '○', '-', '*', '※']):
            self.tile(f, 0, i, b, run(b), font=FBIG, key=b)
        self.tile(f, 0, 5, '글머리\n지움', run('글머리 지우기'), style='light', key='글머리 지우기')
        r = self.rows(f, 1, [
            ('제목', run('제목'), 2, None, 'green'), ('Ⅰ 소제목', run('Ⅰ 소제목'), 2), ('글상자', run('글상자'), 2, None, 'green'),
            ('참고', run('참고'), 2, None, 'green'), ('붙임', run('붙임 상자'), 2, '붙임 상자', 'green'), ('끝.', run('끝.'), 2),
            ('붙임\n목록', run('붙임'), 2, '붙임', 'light'),
            ('보고자', run('보고자'), 2), ('서식맞춤', run('서식 맞추기'), 2, '서식 맞추기'), ('로고', a.logo, 1, '로고 넣기'),
            ('로고\n바꾸기', a.logo_change, 1, '로고 바꾸기', 'light'),
            ('( )', run('( ) 괄호'), 1, '( ) 괄호'), ('「 」', run('「 」')), ('『 』', run('『 』')),
            ('작은\n괄호', lambda: a.emph('small'), 1, '작은 괄호'), ('굵은\n괄호', lambda: a.emph('bold'), 1, '굵은 괄호'),
            ('노랑\n강조', lambda: a.emph('mark'), 1, '노랑 강조', None, {'bg': '#fff2a8', 'fg': INK}),
        ])
        r = self.head(f, r, '선택한 글 계산·분석')
        dates = ['공문 날짜', '날짜 2026-01-01', '날짜 2026.01.01.', '날짜 2026. 01. 01.', '날짜 요일 빼기', '날짜 2026/01/01',
                 '날짜 2026-01-01(목)', '날짜 2026. 1. 1.(목)', "날짜 '26. 1. 1.", '날짜 2026년 1월 1일', '날짜 2026년 1월 1일 목요일']
        r = self.rows(f, r, [
            ('증감\n문장 ▾', lambda: self.popup([('30명→40명으로 33% 증가(10명 ↑)  — 정수', run('증감 문장 정수')),
                                                 ('68.7kg→73.1kg으로 6.4% 증가(4.4kg ↑)  — 소수', run('증감 문장 소수')),
                                                 ('2.5명 → 3.5명(1명, 40.0% 증가)  — 괄호식', run('증감 분석'))]), 1, '증감 문장 정수'), ('산출\n근거', run('산출근거'), 1, '산출근거'),
            ('음수\n→△', run('음수 → △'), 1, '음수 → △'), ('▲▼', run('증감 ▲▼'), 1, '증감 ▲▼'),
            ('%\n분석', run('퍼센트 분석'), 1, '퍼센트 분석'), ('직제순', run('직제순 정렬'), 1, '직제순 정렬'),
            ('글 → 표', run('글 → 표'), 2), ('PDF\n정리', run('PDF 정리'), 1, 'PDF 정리'),
            ('개수\n세기', run('개수 세기'), 1, '개수 세기'),
            ('날짜 ▾', lambda: self.popup([(n, run(n)) for n in dates]), 2, '날짜 형식'),
        ])
        r = self.head(f, r, '표지·표 서식 원클릭 (커서 자리에)')
        self.rows(f, r, [('표지', a.cover, 2, '표지', 'green')] +
                  [(n.replace('행사계획표', '행사\n계획표').replace('보고자 칸', '보고자\n칸'), (lambda n=n: a.preset(n)), 1, n, 'light')
                   for n in ['진행표', '일정표', '순서도', '행사계획표']] +
                  [('보고자 칸', lambda: a.preset('보고자 칸'), 2, '보고자 칸', 'light'),
                   ('조직도', a.org, 2, '조직도', 'green'), ('조직도\n예시', a.org_example, 2, '조직도 예시', 'light')])

    def p_table(self, f):
        a = self.a
        r = self.head(f, 0, '표 모양 (표 전체 / 선택 칸)')
        self.tile(f, r, 0, '표정리 All In One ★', a.table_aio, 6, 'green', key='표정리 All In One')
        r += 1
        self.whole_l = self.tile(f, r, 0, '', self.toggle_whole, 6, 'light', key='표 전체')
        self._whole_show()
        r += 1
        r = self.icons(f, r, [(draw_border(v), (lambda k=k: a.tbl('table_border', k, '테두리: ' + k, a.whole.get())), k)
                              for k, v in BORDERS.items()])
        r = self.head(f, r, '칸 계산 (표에서 ↘ 드래그)')
        items = [(s, (lambda n=n: a.cell_op(n)), 1, n, 'green' if n in ('곱', '합계 ↓') else 'light') for n, s in CELL_SHORT]
        items.append(('증감\n▾', lambda: self.popup([('%s   %s' % (n, d), (lambda n=n: a.cell_op('표 증감', n)))
                                                    for n, d in C.DELTA_MODES.items()]), 1, '표 증감', 'light'))
        r = self.rows(f, r, items)
        r = self.head(f, r, '칸 글')
        r = self.icons(f, r, [
            (draw_valign('top'), lambda: a.tbl('cell_valign', 'top', '세로 정렬: 위', False), '상단'),
            (draw_valign('center'), lambda: a.tbl('cell_valign', 'center', '세로 정렬: 가운데', False), '중단'),
            (draw_valign('bottom'), lambda: a.tbl('cell_valign', 'bottom', '세로 정렬: 아래', False), '하단'),
            (draw_align('left'), lambda: a.tbl('cell_align', 'left', '칸 글자: 왼쪽', False), '칸 왼쪽'),
            (draw_align('center'), lambda: a.tbl('cell_align', 'center', '칸 글자: 가운데', False), '칸 가운데'),
            (draw_align('right'), lambda: a.tbl('cell_align', 'right', '칸 글자: 오른쪽', False), '칸 오른쪽')])
        self.rows(f, r, [
            ('한줄', lambda: a.one_line(False)), ('한줄\n취소', lambda: a.one_line(True), 1, '한줄 취소'),
            ('캡션', lambda: a.hw('caption', '캡션을 넣었습니다. 캡션 글을 고쳐 쓰세요.'), 1, '캡션 넣기'),
            ('굵게', lambda: a.tbl('cell_font', True, '칸 글자: 굵게', False)),
            ('보통', lambda: a.tbl('cell_font', False, '칸 글자: 보통', False)),
            ('표밖', lambda: a.do_act('CloseEx', '밖으로 나왔습니다'), 1, '표 밖으로'),
            ('앞붙임', lambda: a.cell_op('앞에 붙이기'), 2, '앞에 붙이기'),
            ('뒤붙임', lambda: a.cell_op('뒤에 붙이기'), 2, '뒤에 붙이기'),
            ('칸 바꾸기', lambda: a.cell_op('칸 안 바꾸기'), 2, '칸 안 바꾸기'),
        ], style='light')

    def toggle_whole(self):
        self.a.whole.set(not self.a.whole.get())
        self._whole_show()

    def _whole_show(self):
        self.whole_l.configure(text='적용: ' + ('■ 표 전체   □ 선택한 칸만' if self.a.whole.get() else '□ 표 전체   ■ 선택한 칸만'))

    def p_detail(self, f):
        a = self.a
        r = self.rows(f, 0, [('새 표 넣기', self.new_table, 3, '새 표', 'green'),
                             ('표 밖으로', lambda: a.do_act('CloseEx', '밖으로 나왔습니다'), 3, '표 밖으로', 'light')])
        r = self.head(f, r, '칸 배경 (선택한 칸)')
        fills = [(n, rgb) for n, rgb in a.FILLS] + [('없음', None)]
        for i, (n, rgb) in enumerate(fills):
            self.tile(f, r + i // 6, i % 6, '가' if rgb else '없음', lambda rgb=rgb, n=n: a.tbl('cell_fill', rgb, '배경색: ' + n, False),
                      style='light', bg=hexc(rgb) if rgb else 'white', fg=INK, key='배경 ' + n, font=('맑은 고딕', 11, 'bold') if rgb else F2)
        r += (len(fills) + 5) // 6
        r = self.head(f, r, '테두리 박스 (선택한 칸 묶음 바깥)')
        r = self.icons(f, r, [(draw_box(rgb, w), (lambda rgb=rgb, w=w, n=n: a.box(rgb, w, n)), '테두리 박스 ' + n)
                              for n, rgb, w in [('검정', (0, 0, 0), 0.4), ('파랑', (0, 51, 204), 0.4), ('빨강', (204, 0, 0), 0.4),
                                                ('검정 굵게', (0, 0, 0), 0.7), ('파랑 굵게', (0, 51, 204), 0.7),
                                                ('빨강 굵게', (204, 0, 0), 0.7)]])
        r = self.head(f, r, '줄·칸')
        acts = [('row_up', 'TableInsertUpperRow', '위에 줄'), ('row_dn', 'TableInsertLowerRow', '아래 줄'),
                ('col_l', 'TableInsertLeftColumn', '왼쪽 칸'), ('col_r', 'TableInsertRightColumn', '오른쪽 칸'),
                ('row_del', 'TableDeleteRow', '줄 지우기'), ('col_del', 'TableDeleteColumn', '칸 지우기'),
                ('merge', 'TableMergeCell', '칸 합치기'), ('split', 'TableSplitCell', '칸 나누기'),
                ('same_w', 'TableDistributeCellWidth', '너비 같게'), ('same_h', 'TableDistributeCellHeight', '높이 같게')]
        items = [(draw_table_op(d), (lambda ac=ac, k=k: a.do_act(ac, k + ' 했습니다', table=True)), k) for d, ac, k in acts]
        items += [(draw_table_op('half'), lambda: a.hw('split_cells', '칸을 세로로 반 갈랐습니다'), '반으로 가르기'),
                  (draw_box((0, 0, 0), 0.7), lambda: a.hw('merge_box', '칸을 합치고 바깥 테두리를 진하게 했습니다'), '합치고 진하게')]
        r = self.icons(f, r, items)
        r = self.head(f, r, '용지 여백 (문서 전체)')
        self.rows(f, r, [(k.split(' ')[0], (lambda k=k: self.paper(k)), 3 if i < 2 else 3, '용지 ' + k, 'light')
                         for i, k in enumerate(PAPER)])

    def paper(self, k):
        self.a.paper.set(k)
        self.a.paper_apply()

    def new_table(self):
        s = simpledialog.askstring('새 표', '줄 × 칸 (예: 4x5)', initialvalue='%dx%d' % (self.a.rows.get(), self.a.cols.get()),
                                   parent=self.a.root)
        if not s:
            return
        import re
        m = re.match(r'\s*(\d+)\s*[x×*,\s]\s*(\d+)', s)
        if not m:
            return self.a.say('예: 4x5 처럼 적어 주세요.', True)
        self.a.rows.set(int(m.group(1)))
        self.a.cols.set(int(m.group(2)))
        self.a.new_table()

    def p_char(self, f):
        a = self.a
        act = lambda n, d: (lambda: a.do_act(n, d))
        r = self.head(f, 0, '글자 (드래그한 글)')
        r = self.rows(f, r, [
            ('크게', act('CharShapeHeightIncrease', '글자를 키웠습니다'), 1, '글자 크게'),
            ('작게', act('CharShapeHeightDecrease', '글자를 줄였습니다'), 1, '글자 작게'),
            ('진하게', act('CharShapeBold', '진하게 했습니다'), 1, '진하게'),
            ('밑줄', act('CharShapeUnderline', '밑줄을 바꿨습니다'), 1, '밑줄'),
            ('장평+', act('CharShapeWidthIncrease', '장평을 넓혔습니다'), 1, '장평 넓게'),
            ('장평−', act('CharShapeWidthDecrease', '장평을 좁혔습니다'), 1, '장평 좁게'),
            ('자간−1', lambda: a.space(-1), 1, '자간 −1'), ('자간+1', lambda: a.space(1), 1, '자간 +1'),
            ('자간0', lambda: a.space(None), 1, '자간 0'),
            ('자간\n사냥', lambda: a.hunt(), 1, '자간 사냥'), ('사냥\n설정', a.hunt_opt, 1, '사냥 설정'),
            ('서식\n지움', lambda: a.hw('plain_chars', '기본 글자로 바꿨습니다'), 1, '서식 지우기'),
            ('윗첨자\n*', lambda: a.hw('star_super', '윗첨자 * 를 넣었습니다'), 1, '윗첨자 *'),
            ('「 」', lambda: a.run('「 」')),
        ])
        r = self.head(f, r, '문단 (커서가 있는 문단·드래그한 곳)')
        r = self.icons(f, r, [(draw_align(w), act(ac, t + ' 정렬'), '문단 ' + t) for w, ac, t in
                              [('left', 'ParagraphShapeAlignLeft', '왼쪽'), ('center', 'ParagraphShapeAlignCenter', '가운데'),
                               ('right', 'ParagraphShapeAlignRight', '오른쪽'), ('justify', 'ParagraphShapeAlignJustify', '양쪽')]], cols=4)
        r = self.rows(f, r, [
            ('줄간격\n+', act('ParagraphShapeIncreaseLineSpacing', '줄 간격을 넓혔습니다'), 1, '줄간격 넓게'),
            ('줄간격\n−', act('ParagraphShapeDecreaseLineSpacing', '줄 간격을 좁혔습니다'), 1, '줄간격 좁게'),
            ('내어\n쓰기', lambda: a.do_act('ParagraphShapeIndentAtCaret', '여기서 내어쓰기를 했습니다'), 1, '여기서 내어쓰기'),
            ('어절\n정리', lambda: a.hw('keep_words', '낱말이 줄 끝에서 안 잘리게 정리했습니다 (자간 -10%)'), 1, '어절 정리'),
            ('어절\n해제', lambda: a.hw('unkeep_words', '어절 정리를 풀었습니다 (자간 0)'), 1, '어절 정리 해제'),
            ('한줄', lambda: a.one_line(False)), ('한줄\n취소', lambda: a.one_line(True), 1, '한줄 취소'),
            ('끝.', lambda: a.run('끝.')),
        ])
        r = self.head(f, r, '형광')
        for i, (n, rgb) in enumerate(MARKS):
            self.tile(f, r, i, '가', lambda rgb=rgb, n=n: a.mark(rgb, n), bg=hexc(rgb), fg=INK, key='형광 ' + n,
                      font=('맑은 고딕', 11, 'bold'))
        self.tile(f, r, 5, '지움', lambda: a.mark(None, '지우기'), style='light', key='형광 지우기')

    def p_sym(self, f):
        a = self.a
        tk.Label(f, text='누르면 커서 자리에 들어갑니다', bg='white', fg=GREEN, font=F2).grid(
            row=0, column=0, columnspan=8, sticky='w')
        for i, ch in enumerate(a.SPECIAL):
            self.tile(f, 1 + i // 8, i % 8, ch, lambda c=ch: a.put_char(c), style='light',
                      font=('맑은 고딕', 10), key='문자 ' + ch)

    def p_work(self, f):
        a = self.a
        r = self.head(f, 0, 'ChatGPT로 보고서 초안 (요청문 → 답 복사 → G서식 변신)')
        r = self.rows(f, r, [
            ('G서식 변신!', a.gpt_paste, 4, 'G서식 변신', 'dark', {'bg': '#ffd8cf', 'fg': '#b3261e', 'font': ('맑은 고딕', 12, 'bold')}),
            ('주의\n사항', a.gpt_warn, 2, 'AI 주의사항', 'dark', {'bg': '#d62c1a', 'fg': 'white'}),
            ('사업제목\n20개', lambda: a.gpt_window('사업 제목 20개'), 2, '사업 제목 20개', 'dark', {'bg': '#e8711c', 'fg': 'white'}),
            ('어투\n변환', lambda: a.gpt_window('어투 변환'), 2, '어투 변환', 'dark', {'bg': '#e8711c', 'fg': 'white'}),
            ('글→\nG서식', lambda: a.gpt_window('G서식 변신'), 2, 'G서식 요청', 'dark', {'bg': '#e8711c', 'fg': 'white'}),
        ])
        r = self.rows(f, r, [(k.replace(' 계획', '\n계획').replace('·운영', '운영'), (lambda k=k: a.gpt_window(k)), 2,
                              k, 'green') for k in T.GPT_PLANS])
        r = self.head(f, r, '편리 도구')
        r = self.rows(f, r, [
            ('날짜\n계산기', a.date_calc, 2, '날짜 계산기', 'light'), ('회신문\n만들기', a.reply, 2, '회신문', 'light'),
            ('공문\n순화', a.purify, 2, '공문 순화', 'light'), ('메일\n머지', a.merge_window, 2, '메일 머지', 'light'),
            ('메모장', a.memo, 2, '메모장', 'light'),
            ('각종\n날짜 넣기', self.date_menu, 2, '날짜 넣기', 'light'), ('ChatGPT\n프롬프트', lambda: a.gpt_window('5단 계획'), 2, 'ChatGPT 프롬프트', 'light'),
        ])
        r = self.head(f, r, '초안 뼈대 (커서 자리에)')
        r = self.rows(f, r, [(k, (lambda k=k: a.draft(k)), 2, '초안 뼈대', 'green' if i == 0 else 'dark')
                             for i, k in enumerate(list(T.DOCS) + ['협조 공문'])])
        r = self.head(f, r, '연습·양식·용량')
        self.rows(f, r, [
            ('실습 예제 문서', a.practice, 6, '실습 예제', 'green'),
            ('조직도', a.org, 3, '조직도', 'green'), ('조직도 예시', a.org_example, 3, '조직도 예시', 'light'),
            ('양식 등록', a.form_register, 3, None, 'light'), ('→ 양식 문서', a.form_make, 3, '선택한 글 → 양식 문서', 'light'),
            ('용량 줄이기', a.shrink_current, 3, '지금 문서 줄이기', 'light'),
            ('파일 골라', a.shrink_pick, 3, '용량 줄이기', 'light'),
            ('웹 공문 도우미 열기', a.open_web, 6, '웹', 'light'),
        ])

    def p_excel(self, f, alone=False):
        a = self.a
        tk.Label(f, text='엑셀에서 칸을 고르고 누르세요 · 엑셀이 없으면 새로 엽니다\n※ 복사본으로 작업하세요 (서식·삭제는 되돌리기 안 됨)',
                 bg='#fff4d6', fg='#c0392b', font=F2, anchor='w', justify='left').grid(row=0, column=0, columnspan=6, sticky='ew')
        r = 1
        X = lambda fn, msg, *arg: (lambda: a.xrun(lambda: msg % getattr(a.xl, fn)(*arg) if '%' in msg else
                                                   (getattr(a.xl, fn)(*arg), msg)[1], None))
        x = lambda fn, t: (lambda: a.xrun(lambda: getattr(a.xl, fn)(), t))
        r = self.head(f, r, '① 서식')
        r = self.rows(f, r, [
            ('병합하고\n제목서식', x('title', '제목(병합·20·진하게)'), 2, '엑셀 제목', 'green'),
            ('항목\n서식', x('header', '항목 서식(노랑·진하게)'), 1, '엑셀 항목', 'dark', {'bg': '#ffe600', 'fg': INK}),
            ('기본\n글자', x('plain', '기본 글자'), 1, '엑셀 기본', 'green'),
            ('예시\n글자', x('italic_sky', '예시 글자(기울임·하늘색)'), 1, '엑셀 예시', 'light', {'fg': '#3a8fd6'}),
            ('너비\n맞춤', x('autofit', '열 너비 맞춤'), 1, '엑셀 너비', 'green'),
        ])
        r = self.rows(f, r, [('맑은\n고딕', X('font_size', '맑은 고딕', 11), 1, '엑셀 글꼴')] +
                      [(lab, X('font_size', '글자 %s' % lab.replace('\n', ' '), sz, b, col), 1, '엑셀 글자 크기', 'light',
                        {'fg': '#1f5fbf'} if col else {})
                       for lab, sz, b, col in [('10', 10, False, None), ('11', 11, False, None), ('11\n진하게', 11, True, None),
                                               ('11\n파랑', 11, True, (31, 95, 191)), ('14', 14, True, None)]] +
                      [(lab, X('font_size', '글자 %s' % lab, sz, True), 1, '엑셀 글자 크기', 'light') for lab, sz in [('16', 16), ('20', 20)]] +
                      [('취소선', x('strike', '취소선'), 1, '엑셀 취소선', 'light'),
                       ('병합\n해제', x('unmerge', '병합 해제'), 1, '엑셀 병합 해제', 'light'),
                       ('앞 0\n그대로', x('as_text', '보이는 대로 입력(텍스트)'), 1, '엑셀 텍스트', 'light'),
                       ('일반\n형식', x('as_general', '일반 형식'), 1, '엑셀 일반', 'light')], style='dark')
        r = self.head(f, r, '② 배경색')
        fills = [(n, rgb) for n, rgb in a.FILLS] + [('없음', None)]
        for i, (n, rgb) in enumerate(fills):
            self.tile(f, r + i // 6, i % 6, n, lambda rgb=rgb, n=n: a.xrun(lambda: a.xl.fill(rgb), '배경색 ' + n),
                      style='light', bg=hexc(rgb) if rgb else 'white', fg=INK, key='엑셀 배경 ' + n)
        r += (len(fills) + 5) // 6
        r = self.head(f, r, '③ 테두리')
        r = self.rows(f, r, [(BORDER_SHORT.get(k, k), (lambda k=k: a.xrun(lambda: a.xl.border(k), '테두리 ' + k)), 1,
                              '엑셀 테두리 ' + k, 'light') for k in ['격자', '바깥 굵게', '겉 굵게 안 점선', '점선 격자', '겉만 굵게', '겉만 얇게',
                                                         '공문식', '가로선만', '아래 이중선', '투명', '없음']])
        if not alone:
            r = self.head(f, r, '정리·계산·정렬·취합·인쇄 등 전체 버튼은 ↓')
            self.rows(f, r, [('엑셀 창 따로 띄우기 ▣', self.excel_window, 6, '엑셀 창', 'green'),
                             ('20xx-\nxx-xx', a.x_dates, 1, '엑셀 날짜', 'dark', {'bg': '#4a7cf0', 'fg': 'white'}),
                             ('각각\n카운트', a.x_count, 1, '엑셀 개수', 'dark', {'bg': '#8a2be2', 'fg': 'white'}),
                             ('↓ 직제순', a.x_rank, 1, '엑셀 직제순', 'dark', {'bg': '#2f6fd6', 'fg': 'white'}),
                             ('산출\n근거', a.x_calc, 1, '엑셀 산출근거', 'dark', {'bg': '#e8457f', 'fg': 'white'}),
                             ('파일\n취합', a.x_gather, 1, '파일 취합', 'dark', {'bg': '#e8457f', 'fg': 'white'}),
                             ('↶ 되돌\n리기', lambda: a.xrun(lambda: '엑셀: 되돌렸습니다 (%s)' % a.xl.undo(), None), 1,
                              '엑셀 되돌리기', 'light')])
            return
        r = self.head(f, r, '④ 정리 (취합 후 정리)')
        r = self.rows(f, r, [
            ('20xx-\nxx-xx', a.x_dates, 1, '엑셀 날짜', 'dark', {'bg': '#4a7cf0', 'fg': 'white'}),
            ('2번째 열\n비면 행삭제', lambda: a.x_blank_n(2), 2, '엑셀 빈 줄', 'dark', {'bg': '#e5484d', 'fg': 'white'}),
            ('3번째 열\n비면 행삭제', lambda: a.x_blank_n(3), 2, '엑셀 빈 줄', 'dark', {'bg': '#e5484d', 'fg': 'white'}),
            ('N번째\n…', a.x_blank_ask, 1, '엑셀 빈 줄', 'dark', {'bg': '#e5484d', 'fg': 'white'}),
            ('공백\n정리', X('trim', '엑셀: %d칸의 공백을 정리했습니다.'), 1, '엑셀 공백'),
            ('숫자만', X('digits', '엑셀: %d칸에서 숫자만 남겼습니다.'), 1, '엑셀 숫자만'),
            ('천원', X('unit', '엑셀: %d칸을 천원 단위로 바꿨습니다.', 1000), 1, '엑셀 천원'),
            ('백만원', X('unit', '엑셀: %d칸을 백만원 단위로 바꿨습니다.', 10 ** 6), 1, '엑셀 백만원'),
            ('순번\n넣기', X('numbering', '엑셀: 순번 %d개를 넣었습니다.'), 1, '엑셀 순번'),
            ('만나이\n→', X('age_right', '엑셀: 오른쪽 칸에 만 나이 %d개를 넣었습니다.'), 1, '엑셀 만나이'),
        ], style='dark')
        r = self.head(f, r, '⑤ 계산·세기')
        r = self.rows(f, r, [
            ('각각\n카운트', a.x_count, 1, '엑셀 개수', 'dark', {'bg': '#8a2be2', 'fg': 'white'}),
            ('개수→\n새시트', X('count_sheet', '엑셀: %d가지 값의 개수를 새 시트에 적었습니다.'), 1, '엑셀 개수 새 시트', 'dark', {'bg': '#8a2be2', 'fg': 'white'}),
            ('산출근거\n→계산', a.x_calc, 2, '엑셀 산출근거', 'dark', {'bg': '#e8457f', 'fg': 'white'}),
            ('아래\n합계', X('stat_below', '엑셀: %d열 아래에 합계 수식을 넣었습니다.', '합계'), 1, '엑셀 아래 합계'),
            ('아래\n개수', X('stat_below', '엑셀: %d열 아래에 개수 수식을 넣었습니다.', '개수'), 1, '엑셀 아래 개수'),
            ('아래\n평균', X('stat_below', '엑셀: %d열 아래에 평균 수식을 넣었습니다.', '평균'), 1, '엑셀 아래 평균'),
            ('아래\n중위값', X('stat_below', '엑셀: %d열 아래에 중위값 수식을 넣었습니다.', '중위값'), 1, '엑셀 아래 중위값'),
        ], style='dark')
        r = self.head(f, r, '⑥ 정렬·취합·붙이기')
        r = self.rows(f, r, [
            ('↓ 직제순', a.x_rank, 1, '엑셀 직제순', 'dark', {'bg': '#2f6fd6', 'fg': 'white'}),
            ('↓ 1열\n순서로', X('order_by_first', '엑셀: 1열 순서대로 %d줄을 맞췄습니다. (엑셀 되돌리기 가능)'), 1, '엑셀 1열 순서', 'dark', {'bg': '#2f6fd6', 'fg': 'white'}),
            ('↓ 랜덤', X('shuffle_rows', '엑셀: %d줄을 무작위로 섞었습니다. (엑셀 되돌리기 가능)'), 1, '엑셀 랜덤', 'dark', {'bg': '#2f6fd6', 'fg': 'white'}),
            ('파일\n취합', a.x_gather, 1, '파일 취합', 'dark', {'bg': '#e8457f', 'fg': 'white'}),
            ('값만\n붙임', x('paste_values', '값만 붙여넣기'), 1, '엑셀 값만 붙임', 'dark', {'bg': '#f07b1d', 'fg': 'white'}),
            ('서식\n붙임', x('paste_formats', '서식만 붙여넣기'), 1, '엑셀 서식 붙임', 'dark', {'bg': '#f07b1d', 'fg': 'white'}),
        ])
        r = self.head(f, r, '⑦ 화면·인쇄·보호')
        r = self.rows(f, r, [
            ('인쇄범위\n자동지정', x('print_area', '선택 범위를 인쇄 범위로(가로 1쪽)'), 2, '엑셀 인쇄범위', 'light'),
            ('기본화면\n돌아가기', x('normal_view', '기본 화면'), 2, '엑셀 기본화면', 'light'),
            ('보호·숨김\n전부해제', a.x_unlock, 2, '엑셀 보호 해제', 'light'),
        ])
        self.rows(f, r, [('↶ 엑셀 되돌리기 (값을 바꾼 것 1번)', lambda: a.xrun(lambda: '엑셀: 되돌렸습니다 (%s)' % a.xl.undo(), None),
                          6, '엑셀 되돌리기', 'light')])

    def excel_window(self):
        """범피스처럼 엑셀 버튼판을 따로 띄우기"""
        w = getattr(self, '_xw', None)
        if w is not None and w.winfo_exists():
            w.deiconify()
            w.lift()
            return
        w = self._xw = tk.Toplevel(self.a.root)
        w.title('엑셀 버튼판')
        w.attributes('-topmost', True)
        w.configure(bg='white')
        tk.Label(w, text='엑셀 버튼판', bg='#e3f2e8', fg='#1d6f42', font=('맑은 고딕', 10, 'bold'), pady=3).pack(fill='x')
        f = tk.Frame(w, bg='white', padx=3, pady=2)
        f.pack(fill='both', expand=True)
        for c in range(self.COLS):
            f.columnconfigure(c, weight=1, uniform='c')
        self.p_excel(f, alone=True)
        g = self.a.conf.get('geo_x')
        if g:
            w.geometry(g)
        else:
            w.update_idletasks()
            w.geometry('300x%d+%d+40' % (min(w.winfo_reqheight(), w.winfo_screenheight() - 80),
                                         max(0, w.winfo_screenwidth() - 300 - 270)))
        w.protocol('WM_DELETE_WINDOW', lambda: (self.a.conf.__setitem__('geo_x', w.geometry()), w.destroy()))
        self.a.xrun(lambda: self.a.xl.connect() and '엑셀과 연결했습니다. 칸을 고르고 버튼을 누르세요.', None)

    def p_ai(self, f):
        a = self.a
        r = self.head(f, 0, '드래그한 글을 AI로')
        r = self.rows(f, r, [(k, (lambda k=k: a.ai_job(k)), 3, 'AI ' + k, 'green' if i == 0 else 'dark')
                             for i, k in enumerate(['개조식으로', '문장 다듬기', '맞춤법', '요약'])])
        r = self.rows(f, r, [('직접 요청…', self.ask_ai, 3, 'AI 직접 요청'), ('AI 초안…', self.ai_draft, 3, 'AI 초안')])
        r = self.head(f, r, '무료 사이트로 (복사 → 열기 → 답 복사 → 넣기)')
        self.rows(f, r, [('요청문 복사+열기', a.ai_copy_last, 6, 'AI 복사', 'light'),
                         ('복사한 답 넣기', a.ai_paste, 6, 'AI 붙이기', 'green'),
                         ('API 키', a.ai_key_set, 3, 'AI 키', 'light'), ('■ 멈춤', a.ai_stop, 3, None, 'light')])

    def ask_ai(self):
        s = simpledialog.askstring('AI 직접 요청', '드래그한 글을 어떻게 할까요?\n(예: 더 공손하게 / 표로 정리 / 300자로)',
                                   parent=self.a.root)
        if s:
            self.a.ai_q.set(s)
            self.a.ai_job('직접 요청')

    def ai_draft(self):
        s = simpledialog.askstring('AI 초안', '어떤 문서? (%s)' % ' / '.join(T.DOCS), initialvalue=self.a.ai_kind.get(),
                                   parent=self.a.root)
        if s and s in T.DOCS:
            self.a.ai_kind.set(s)
            self.a.ai_draft()
        elif s:
            self.a.say('이 중에서 골라 적어 주세요: ' + ' / '.join(T.DOCS), True)
