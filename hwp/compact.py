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
F1 = ('맑은 고딕', 9, 'bold')
F2 = ('맑은 고딕', 8, 'bold')
FBIG = ('맑은 고딕', 12, 'bold')

# 아래쪽 탭 고르기: (이름, 그림 글자)
PAGES = [('블록', '가'), ('문서', '□'), ('표', '▦'), ('표세부', '⊞'), ('글자', 'Aa'),
         ('문자', '※'), ('업무', '✎'), ('엑셀', 'X'), ('AI', '✦'), ('자세히', '☰')]

BORDER_SHORT = {'격자': '격자', '바깥 굵게': '바깥\n굵게', '공문식': '공문식', '위아래만': '위아래',
                '가로선만': '가로선', '점선 안쪽': '점선', '없음': '선\n없음', '겉 진하게 속 연하게': '겉진\n속연',
                '샌드위치': '샌드\n위치', '아래 두 줄': '아래\n두줄', '아래 굵게': '아래\n굵게', '안쪽 점선만': '안\n점선'}

CELL_SHORT = [('순번 채우기', '순번'), ('칸 콤마', '콤마'), ('콤마 빼기', '콤마\n빼기'), ('곱', '곱'),
              ('합계 ↓', '합계↓'), ('역합계 ↑', '↑합'), ('←합', '←합'), ('합→', '합→'), ('평균 ↓', '평균'),
              ('÷천', '÷천'), ('×천', '×천'), ('다중비율', '비율'), ('값(비율%)', '값\n(%)'),
              ('괄호 빼기', '괄호\n빼기'), ('공백 빼기', '공백\n빼기')]

MARKS = [('노랑', (255, 242, 0)), ('주황', (255, 192, 128)), ('연두', (180, 240, 120)), ('하늘', (150, 220, 255)),
         ('분홍', (255, 170, 210))]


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
                ('표 밖', lambda: app.do_act('CloseEx', '밖으로 나왔습니다'), '표 밖으로')]):
            self.tile(q, 0, i, t, cmd, style='green' if i == 2 else 'light', key=key, font=FBIG if i < 2 else F1)
        for c in range(4):
            q.columnconfigure(c, weight=1, uniform='q')

        self.body = tk.Frame(self.frame, bg='white')
        self.body.pack(fill='both', expand=True, padx=3)

        # 아래 탭 고르기
        bar = tk.Frame(self.frame, bg='#f2f4f3')
        bar.pack(fill='x', side='bottom', padx=3, pady=(2, 3))
        for i, (n, ic) in enumerate(PAGES):
            l = tk.Label(bar, text='%s\n%s' % (ic, n), font=F2, bg='#f2f4f3', fg='#8a9592', cursor='hand2', pady=2)
            l.grid(row=i // 5, column=i % 5, sticky='nsew', padx=1, pady=1)
            l.bind('<Button-1>', lambda e, n=n: self.show(n))
            self.tabs[n] = l
            bar.columnconfigure(i % 5, weight=1, uniform='t')

        for n, _ in PAGES:
            if n != '자세히':
                f = tk.Frame(self.body, bg='white')
                for c in range(self.COLS if n != '문자' else 8):
                    f.columnconfigure(c, weight=1, uniform='c')
                getattr(self, 'p_' + {'블록': 'block', '문서': 'doc', '표': 'table', '표세부': 'detail',
                                       '글자': 'char', '문자': 'sym', '업무': 'work', '엑셀': 'excel',
                                       'AI': 'ai'}[n])(f)
                self.pages[n] = f
        self.cur = None
        self.show(app.conf.get('page', '블록') if app.conf.get('page') in self.pages else '블록')

    # ---------- 공통 ----------
    def show(self, name):
        if name == '자세히':
            return self.a.set_mode('detail')
        if self.cur:
            self.pages[self.cur].pack_forget()
            self.tabs[self.cur].configure(fg='#8a9592', bg='#f2f4f3')
        self.pages[name].pack(fill='both', expand=True)
        self.tabs[name].configure(fg='white', bg=GREEN)
        self.cur = name
        self.a.conf['page'] = name

    def tile(self, g, r, c, text, cmd, span=1, style='dark', key=None, bg=None, fg=None, font=None):
        """style: dark(검정) light(흰) green(강조) 또는 bg 색 지정"""
        if bg is None:
            bg = {'dark': INK, 'light': 'white', 'green': GREEN}[style]
        if fg is None:
            fg = 'white' if style in ('dark', 'green') and bg in (INK, GREEN) else INK
        if font is None:
            font = F2 if '\n' in text or len(text) > 4 * span else F1
        l = tk.Label(g, text=text, bg=bg, fg=fg, font=font, cursor='hand2', bd=1,
                     relief='solid' if style == 'light' or bg not in (INK, GREEN) else 'flat',
                     highlightthickness=0, pady=3, padx=0)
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

    # ---------- 쪽마다 ----------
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
            self.tile(f, r, i, '형광', lambda rgb=rgb, n=n: a.mark(rgb, n), bg=hexc(rgb), fg=INK, key='형광 ' + n)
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
            ('참고', run('참고'), 2), ('붙임', run('붙임'), 2), ('끝.', run('끝.'), 2),
            ('보고자', run('보고자'), 2), ('서식맞춤', run('서식 맞추기'), 2, '서식 맞추기'), ('특수문자', a.special, 2),
            ('( )', run('( ) 괄호'), 1, '( ) 괄호'), ('「 」', run('「 」')), ('『 』', run('『 』')),
            ('작은\n괄호', lambda: a.emph('small'), 1, '작은 괄호'), ('굵은\n괄호', lambda: a.emph('bold'), 1, '굵은 괄호'),
            ('노랑\n강조', lambda: a.emph('mark'), 1, '노랑 강조', None, {'bg': '#fff2a8', 'fg': INK}),
        ])
        r = self.head(f, r, '선택한 글 계산·분석')
        dates = ['공문 날짜', '날짜 2026-01-01', '날짜 2026년 1월 1일', '날짜 요일 빼기', "날짜 '26. 1. 1."]
        self.rows(f, r, [
            ('증감\n분석', run('증감 분석'), 1, '증감 분석'), ('산출\n근거', run('산출근거'), 1, '산출근거'),
            ('음수\n→△', run('음수 → △'), 1, '음수 → △'), ('▲▼', run('증감 ▲▼'), 1, '증감 ▲▼'),
            ('%\n분석', run('퍼센트 분석'), 1, '퍼센트 분석'), ('직제순', run('직제순 정렬'), 1, '직제순 정렬'),
            ('글 → 표', run('글 → 표'), 2), ('PDF\n정리', run('PDF 정리'), 1, 'PDF 정리'),
            ('개수\n세기', run('개수 세기'), 1, '개수 세기'),
            ('날짜 ▾', lambda: self.popup([(n, run(n)) for n in dates]), 2, '날짜 형식'),
        ])

    def p_table(self, f):
        a = self.a
        r = self.head(f, 0, '표 모양 (표 전체 / 선택 칸)')
        self.whole_l = self.tile(f, r, 0, '', self.toggle_whole, 6, 'light', key='표 전체')
        self._whole_show()
        r += 1
        items = [(BORDER_SHORT.get(k, k), (lambda k=k: a.tbl('table_border', k, '테두리: ' + k, a.whole.get())), 1, k, 'light')
                 for k in BORDERS]
        r = self.rows(f, r, items)
        r = self.head(f, r, '칸 계산 (표에서 ↘ 드래그)')
        items = [(s, (lambda n=n: a.cell_op(n)), 1, n, 'green' if n in ('곱', '합계 ↓') else 'light') for n, s in CELL_SHORT]
        items.append(('증감\n▾', lambda: self.popup([('%s   %s' % (n, d), (lambda n=n: a.cell_op('표 증감', n)))
                                                    for n, d in C.DELTA_MODES.items()]), 1, '표 증감', 'light'))
        r = self.rows(f, r, items)
        r = self.head(f, r, '칸 글')
        self.rows(f, r, [
            ('상단', lambda: a.tbl('cell_valign', 'top', '세로 정렬: 위', False)),
            ('중단', lambda: a.tbl('cell_valign', 'center', '세로 정렬: 가운데', False)),
            ('하단', lambda: a.tbl('cell_valign', 'bottom', '세로 정렬: 아래', False)),
            ('한줄', lambda: a.one_line(False)), ('한줄\n취소', lambda: a.one_line(True), 1, '한줄 취소'),
            ('캡션', lambda: a.hw('caption', '캡션을 넣었습니다. 캡션 글을 고쳐 쓰세요.'), 1, '캡션 넣기'),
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
            self.tile(f, r + i // 6, i % 6, n, lambda rgb=rgb, n=n: a.tbl('cell_fill', rgb, '배경색: ' + n, False),
                      style='light', bg=hexc(rgb) if rgb else 'white', fg=INK, key='배경 ' + n)
        r += (len(fills) + 5) // 6
        r = self.head(f, r, '칸 글자 · 테두리 박스')
        r = self.rows(f, r, [
            ('왼쪽', lambda: a.tbl('cell_align', 'left', '칸 글자: 왼쪽', False)),
            ('가운데', lambda: a.tbl('cell_align', 'center', '칸 글자: 가운데', False)),
            ('오른쪽', lambda: a.tbl('cell_align', 'right', '칸 글자: 오른쪽', False)),
            ('굵게', lambda: a.tbl('cell_font', True, '칸 글자: 굵게', False)),
            ('보통', lambda: a.tbl('cell_font', False, '칸 글자: 보통', False)),
            ('흰\n배경', lambda: a.tbl('cell_fill', (255, 255, 255), '배경색: 흰색', False), 1, '배경 흰색'),
        ] + [(n, (lambda rgb=rgb, w=w, n=n: a.box(rgb, w, n)), 1, '테두리 박스 ' + n, 'light', {'fg': hexc(rgb)})
             for n, rgb, w in [('□검정', (0, 0, 0), 0.4), ('□파랑', (0, 51, 204), 0.4), ('□빨강', (204, 0, 0), 0.4),
                               ('□굵게', (0, 0, 0), 0.7)]]
          + [('합치고\n진하게', lambda: a.hw('merge_box', '칸을 합치고 바깥 테두리를 진하게 했습니다'), 2, '합치고 진하게')],
            style='light')
        r = self.head(f, r, '줄·칸')
        acts = [('위\n줄+', 'TableInsertUpperRow', '위에 줄'), ('아래\n줄+', 'TableInsertLowerRow', '아래 줄'),
                ('왼\n칸+', 'TableInsertLeftColumn', '왼쪽 칸'), ('오른\n칸+', 'TableInsertRightColumn', '오른쪽 칸'),
                ('줄\n삭제', 'TableDeleteRow', '줄 지우기'), ('칸\n삭제', 'TableDeleteColumn', '칸 지우기'),
                ('합치기', 'TableMergeCell', '칸 합치기'), ('나누기', 'TableSplitCell', '칸 나누기'),
                ('너비\n같게', 'TableDistributeCellWidth', '너비 같게'), ('높이\n같게', 'TableDistributeCellHeight', '높이 같게')]
        items = [(t, (lambda ac=ac, k=k: a.do_act(ac, k + ' 했습니다', table=True)), 1, k) for t, ac, k in acts]
        items += [('반으로\n가르기', lambda: a.hw('split_cells', '칸을 세로로 반 갈랐습니다'), 2, '반으로 가르기')]
        r = self.rows(f, r, items, style='light')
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
            ('서식\n지움', lambda: a.hw('plain_chars', '기본 글자로 바꿨습니다'), 1, '서식 지우기'),
            ('윗첨자\n*', lambda: a.hw('star_super', '윗첨자 * 를 넣었습니다'), 1, '윗첨자 *'),
            ('「 」', lambda: a.run('「 」')),
        ])
        r = self.head(f, r, '문단 (커서가 있는 문단·드래그한 곳)')
        r = self.rows(f, r, [
            ('왼쪽', act('ParagraphShapeAlignLeft', '왼쪽 정렬'), 1, '문단 왼쪽'),
            ('가운데', act('ParagraphShapeAlignCenter', '가운데 정렬'), 1, '문단 가운데'),
            ('오른쪽', act('ParagraphShapeAlignRight', '오른쪽 정렬'), 1, '문단 오른쪽'),
            ('양쪽', act('ParagraphShapeAlignJustify', '양쪽 정렬'), 1, '문단 양쪽'),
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
            self.tile(f, r, i, n, lambda rgb=rgb, n=n: a.mark(rgb, n), bg=hexc(rgb), fg=INK, key='형광 ' + n)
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
        r = self.head(f, 0, '초안 뼈대 (커서 자리에)')
        r = self.rows(f, r, [(k, (lambda k=k: a.draft(k)), 2, '초안 뼈대', 'green' if i == 0 else 'dark')
                             for i, k in enumerate(list(T.DOCS) + ['협조 공문'])])
        r = self.head(f, r, '연습·양식·용량')
        self.rows(f, r, [
            ('실습 예제 문서', a.practice, 6, '실습 예제', 'green'),
            ('양식 등록', a.form_register, 3, None, 'light'), ('→ 양식 문서', a.form_make, 3, '선택한 글 → 양식 문서', 'light'),
            ('용량 줄이기', a.shrink_current, 3, '지금 문서 줄이기', 'light'),
            ('파일 골라', a.shrink_pick, 3, '용량 줄이기', 'light'),
            ('웹 공문 도우미 열기', a.open_web, 6, '웹', 'light'),
        ])

    def p_excel(self, f):
        a = self.a
        tk.Label(f, text='엑셀에서 칸을 고르고 누르세요 (Ctrl+Z 안 됨)', bg='#fff4d6', fg=INK, font=F2,
                 anchor='w').grid(row=0, column=0, columnspan=6, sticky='ew')
        x = lambda fn, t: (lambda: a.xrun(lambda: getattr(a.xl, fn)(), t))
        r = self.rows(f, 1, [
            ('제목\n병합', x('title', '제목(병합)'), 1, '엑셀 제목'), ('머리행', x('header', '머리행')),
            ('기본\n글자', x('plain', '기본 글자')), ('기울임', x('italic', '기울임')),
            ('하늘\n글자', x('sky', '하늘색 글자')), ('너비\n맞춤', x('autofit', '열 너비 맞춤')),
        ], style='light')
        fills = [(n, rgb) for n, rgb in a.FILLS] + [('없음', None)]
        for i, (n, rgb) in enumerate(fills):
            self.tile(f, r + i // 6, i % 6, n, lambda rgb=rgb, n=n: a.xrun(lambda: a.xl.fill(rgb), '배경색 ' + n),
                      style='light', bg=hexc(rgb) if rgb else 'white', fg=INK, key='엑셀 배경 ' + n)
        r += (len(fills) + 5) // 6
        r = self.rows(f, r, [(BORDER_SHORT.get(k, k), (lambda k=k: a.xrun(lambda: a.xl.border(k), '테두리 ' + k)), 1,
                              '엑셀 테두리 ' + k, 'light') for k in ['격자', '바깥 굵게', '공문식', '가로선만', '없음']])
        self.rows(f, r, [
            ('날짜\n정리', a.x_dates, 1, '엑셀 날짜'), ('개수\n세기', a.x_count, 1, '엑셀 개수'),
            ('직제순', a.x_rank, 1, '엑셀 직제순'), ('산출\n근거', a.x_calc, 1, '엑셀 산출근거'),
            ('빈줄\n삭제', a.x_blank, 1, '엑셀 빈 줄'), ('취합', a.x_gather, 1, '파일 취합'),
            ('↶ 엑셀 되돌리기', lambda: a.xrun(lambda: '엑셀: 되돌렸습니다 (%s)' % a.xl.undo(), None), 6, '엑셀 되돌리기', 'light'),
        ])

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
