# -*- coding: utf-8 -*-
"""공문 도우미 (한글용) - 한글 위에 떠 있는 버튼 창.
한글에서 글을 드래그(블록)한 뒤 버튼을 누르면 그 자리에서 바뀝니다.
블록이 없으면 커서가 있는 문단 전체에 적용됩니다."""
import os
import sys
import tkinter as tk
from tkinter import ttk

import transforms as T
from hwp_bridge import Hwp, HwpError

GREEN = '#00463c'
LIME = '#e6f5c8'
CORAL = '#ff6f59'
FONT = ('맑은 고딕', 10)
FONT_B = ('맑은 고딕', 10, 'bold')

TABS = [
    ('글머리', ['제목', '글상자', '참고', '□', '○', '-', '※', '*', 'Ⅰ 소제목', '서식 맞추기', '글머리 지우기',
               'AI → 개조식', '( ) 괄호', '「 」', '끝.']),
    ('숫자·날짜', ['금액 한글화', '공문 날짜', '만나이', '콤마 넣기', '콤마 빼기',
                 '오늘', '다음 주간', '다음 월간', '블록 합계']),
    ('정리', ['엔터 정리', '여백 정리', '개조식 어미', '빈 줄 없애기', '중복 줄 제거']),
    ('순번·정렬', ['1.', '가.', '1)', '가)', '(1)', '(가)', '①', '오름차순', '내림차순', '짧은 차순']),
]
STRONG = {'제목', '글상자', '참고', 'AI → 개조식', '금액 한글화', '공문 날짜', '엔터 정리', '서식 맞추기'}
HELP = {
    '제목': '선택한 줄을 테두리·배경이 있는 보고서 제목 상자(표)로',
    '글상자': '선택한 줄을 위아래 굵은 선 회색 상자(표)로. 여러 줄은 한 상자에',
    '참고': '선택한 줄 앞에 [참고] 칸을 붙여 참고자료 머리로',
    '서식 맞추기': '선택한 줄의 □ ○ - ※ 에 맞춰 글꼴·크기·내어쓰기만 다시 적용',
    '끝.': '선택한 글 끝에 두 칸 띄우고 "끝." 붙이기',
    '블록 합계': '선택한 숫자의 합계·평균을 보여 주고 합계를 클립보드에 복사',
    '오늘': '커서 위치에 오늘 날짜 넣기',
    '다음 주간': '커서 위치에 다음 주 월~금 넣기',
    '다음 월간': '커서 위치에 다음 달 1일~말일 넣기',
}


class App:
    def __init__(self, root):
        self.root = root
        self.hwp = Hwp()
        root.title('공문 도우미 (한글)')
        root.attributes('-topmost', True)
        root.geometry('330x470')
        root.minsize(280, 380)
        root.configure(bg='white')

        st = ttk.Style()
        try:
            st.theme_use('clam')
        except tk.TclError:
            pass
        st.configure('TNotebook', background='white', borderwidth=0)
        st.configure('TNotebook.Tab', font=FONT, padding=(10, 5))
        st.map('TNotebook.Tab', background=[('selected', LIME)])

        top = tk.Frame(root, bg=GREEN)
        top.pack(fill='x')
        tk.Label(top, text='공문 도우미', bg=GREEN, fg='white', font=('맑은 고딕', 13, 'bold')).pack(side='left', padx=10, pady=8)
        self.conn = tk.Label(top, text='연결 안 됨', bg=GREEN, fg=LIME, font=FONT)
        self.conn.pack(side='right', padx=6)
        tk.Button(top, text='연결', command=self.connect, font=FONT, bg=CORAL, fg='black',
                  relief='flat', padx=8).pack(side='right', padx=4, pady=6)

        self.fmt = tk.BooleanVar(value=True)
        self.pin = tk.BooleanVar(value=True)
        opt = tk.Frame(root, bg='white')
        opt.pack(fill='x', padx=8, pady=(6, 0))
        tk.Checkbutton(opt, text='글머리 서식(글꼴·크기·내어쓰기) 적용', variable=self.fmt,
                       bg='white', font=FONT).pack(anchor='w')
        tk.Checkbutton(opt, text='항상 위에 표시', variable=self.pin, bg='white', font=FONT,
                       command=lambda: root.attributes('-topmost', self.pin.get())).pack(anchor='w')

        nb = ttk.Notebook(root)
        nb.pack(fill='both', expand=True, padx=8, pady=6)
        for name, items in TABS:
            f = tk.Frame(nb, bg='white')
            nb.add(f, text=name)
            for i, it in enumerate(items):
                strong = it in STRONG
                b = tk.Button(f, text=it, font=FONT_B if strong else FONT,
                              bg=GREEN if strong else 'white', fg='white' if strong else 'black',
                              activebackground=LIME, relief='solid', bd=1, height=2,
                              command=lambda n=it: self.run(n))
                b.grid(row=i // 3, column=i % 3, sticky='nsew', padx=3, pady=3)
                b.bind('<Enter>', lambda e, n=it: self.say(n + ': ' + self.desc(n), False))
            for c in range(3):
                f.columnconfigure(c, weight=1)

        self.msg = tk.Label(root, text='한글에서 글을 드래그한 뒤 버튼을 누르세요.\n블록이 없으면 커서가 있는 문단에 적용됩니다.',
                            bg=LIME, fg='black', font=FONT, justify='left', anchor='w', wraplength=300, padx=8, pady=6)
        self.msg.pack(fill='x', side='bottom')
        root.bind('<Configure>', lambda e: self.msg.configure(wraplength=max(200, root.winfo_width() - 24)))
        root.after(300, lambda: self.connect(quiet=True))

    # ---------- 도움 ----------
    def desc(self, n):
        if n in HELP:
            return HELP[n]
        if n in T.TOOLS:
            return T.TOOLS[n][1]
        return ''

    def say(self, text, warn=False):
        self.msg.configure(text=text, bg='#ffe1db' if warn else LIME)

    def connect(self, quiet=False):
        try:
            self.hwp.connect()
            self.conn.configure(text='한글 연결됨')
            if not quiet:
                self.say('한글과 연결했습니다.')
        except HwpError as e:
            self.conn.configure(text='연결 안 됨')
            if not quiet:
                self.say(str(e), True)
        except Exception as e:
            self.conn.configure(text='연결 안 됨')
            self.say('연결 실패: %s' % e, True)

    # ---------- 실행 ----------
    def run(self, name):
        try:
            self._run(name)
            self.conn.configure(text='한글 연결됨')
        except HwpError as e:
            self.conn.configure(text='연결 안 됨')
            self.say(str(e), True)
        except Exception as e:
            self.say('처리하지 못했습니다: %s\n(한글이 바쁜 상태면 잠시 뒤 다시 눌러 주세요)' % e, True)

    def _run(self, name):
        h = self.hwp
        if name in T.INSERTS:
            s = T.INSERTS[name]()
            h.insert_at_cursor(s)
            return self.say('넣었습니다: ' + s)

        text = h.selected_text()
        had = bool(text.strip())
        if not had:
            h.select_paragraph()
            text = h.selected_text()
            if not text.strip():
                return self.say('바꿀 글이 없습니다. 한글에서 글을 드래그해 주세요.', True)

        if name == '블록 합계':
            v = T.nums(text)
            if not v:
                return self.say('선택한 곳에 숫자가 없습니다.', True)
            s = sum(v)
            f = lambda x: T.comma(('%.2f' % x).rstrip('0').rstrip('.'))
            self.root.clipboard_clear()
            self.root.clipboard_append(f(s))
            return self.say('숫자 %d개 · 합계 %s · 평균 %s · 최대 %s · 최소 %s\n(합계를 클립보드에 복사했습니다)'
                            % (len(v), f(s), f(s / len(v)), f(max(v)), f(min(v))))

        body = text.rstrip('\n')
        tail = text[len(body):]
        if name in ('제목', '글상자', '참고'):
            ls = [T.clean(l) for l in body.split('\n') if l.strip()]
            if not ls:
                return self.say('바꿀 글이 없습니다.', True)
            if name == '제목':
                h.title_box(' '.join(ls), True, bool(tail))
            elif name == '글상자':
                h.text_box(ls, True, bool(tail))
            else:
                h.ref_box(' '.join(ls), '참고', True, bool(tail))
            return self.say('%s 서식을 넣었습니다. 되돌리려면 한글에서 Ctrl+Z' % name)
        if name == '서식 맞추기':
            res = body
        elif name == '끝.':
            res = body.rstrip() + '  끝.'
        else:
            res = T.TOOLS[name][0](body)
        if res == body and name != '서식 맞추기':
            return self.say('바뀐 내용이 없습니다.')

        levels = None
        lv = T.TOOLS.get(name, (None, None, 'auto' if name == '서식 맞추기' else None))[2]
        if lv is not None and self.fmt.get():
            levels = [T.level_of(l) for l in res.split('\n')]
        h.replace(res + tail, levels=levels, had_block=True)
        self.say('적용했습니다: %s\n되돌리려면 한글에서 Ctrl+Z' % name)


def main():
    root = tk.Tk()
    try:
        root.iconbitmap(default=os.path.join(getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__))), 'icon.ico'))
    except tk.TclError:
        pass
    App(root)
    root.mainloop()


if __name__ == '__main__':
    main()
