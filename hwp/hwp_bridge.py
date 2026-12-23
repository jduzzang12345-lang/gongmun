# -*- coding: utf-8 -*-
"""열려 있는 한글(HWP) 창과 연결해 선택한 글을 읽고 바꿉니다. 윈도우 + 한컴오피스 한글 필요."""
import os
import re
import pythoncom
import win32com.client as win32

# 글머리 단계별 서식: (글꼴, 크기 pt, 굵게, 내어쓰기 em)
STYLE = {
    0: ('HY헤드라인M', 16, True, 1.6),   # Ⅰ. 소제목
    1: ('HY헤드라인M', 16, False, 1.5),  # □
    2: ('휴먼명조', 15, False, 2.0),     # ○
    3: ('휴먼명조', 15, False, 2.0),     # -
    4: ('맑은 고딕', 12, False, 3.0),    # ※ *
}


_CELL = re.compile(r'(?<![A-Za-z])\(?([A-Z]{1,3})(\d{1,4})\)?(?![A-Za-z\d])')  # KeyIndicator 의 칸 주소: (B2) 또는 B2 (한글 버전마다 다름)


class HwpError(Exception):
    pass


class Hwp:
    def __init__(self):
        self.hwp = None

    # ---------- 연결 ----------
    def connect(self, launch=True):
        """실행 중인 한글을 찾아 연결. 없으면 한글을 새로 켭니다(launch=False면 HwpError)."""
        pythoncom.CoInitialize()
        ctx = pythoncom.CreateBindCtx(0)
        rot = pythoncom.GetRunningObjectTable()
        for mk in rot.EnumRunning():
            try:
                name = mk.GetDisplayName(ctx, mk)
            except pythoncom.com_error:
                continue
            if name.startswith('!HwpObject'):
                obj = rot.GetObject(mk)
                self.hwp = win32.Dispatch(obj.QueryInterface(pythoncom.IID_IDispatch))
                return True
        self.hwp = None
        if launch:
            try:
                h = win32.Dispatch('HWPFrame.HwpObject')
                try:
                    h.XHwpWindows.Item(0).Visible = True
                except Exception:
                    pass
                self.hwp = h
                self.launched = True
                return True
            except Exception:
                pass
        raise HwpError('한글을 찾지 못했습니다. 한글을 먼저 켜 주세요.')

    def ok(self):
        if self.hwp is None:
            self.connect()
        try:
            _ = self.hwp.Version
        except Exception:
            self.connect()
        return self.hwp

    # ---------- 읽기 ----------
    def selected_text(self):
        h = self.ok()
        t = h.GetTextFile('TEXT', 'saveblock') or ''
        return t.replace('\r\n', '\n').replace('\r', '\n')

    def select_paragraph(self):
        h = self.ok()
        h.HAction.Run('MoveParaBegin')
        h.HAction.Run('MoveSelParaEnd')

    # ---------- 쓰기 ----------
    def _insert(self, text):
        h = self.hwp
        p = h.HParameterSet.HInsertText
        h.HAction.GetDefault('InsertText', p.HSet)
        p.Text = text
        h.HAction.Execute('InsertText', p.HSet)

    def _char(self, face, size, bold):
        h = self.hwp
        cs = h.HParameterSet.HCharShape
        h.HAction.GetDefault('CharShape', cs.HSet)
        for k in ('Hangul', 'Latin', 'Hanja', 'Japanese', 'Other', 'Symbol', 'User'):
            setattr(cs, 'FaceName' + k, face)
            setattr(cs, 'FontType' + k, 1)
        cs.Height = int(size * 100)
        cs.Bold = 1 if bold else 0
        h.HAction.Execute('CharShape', cs.HSet)

    measure = None  # (글꼴, pt, 굵게, 글자) -> 폭(pt). 프로그램 화면이 실제 글꼴로 재서 넣어 줌

    def hang_pt(self, line, face, size, bold, hang_em):
        """둘째 줄이 글머리 뒤 첫 글자와 맞도록: 줄 앞 '␣○␣' 의 실제 폭(pt)"""
        m = re.match(r'^(\s*(?:□|■|○|●|◦|ㅇ|-|–|·|※|\*|\d{1,3}[.)]|[가-하][.)]|[①-⑳]|[Ⅰ-Ⅻ]\.)\s+)', line)
        if not m:
            return hang_em * size
        pre = m.group(1)
        if self.measure:
            try:
                w = self.measure(face, size, bold, pre)
                if w and w > 0:
                    return w
            except Exception:
                pass
        return sum(0.5 if c in ' \t\u00a0-–·*' or c.isascii() else 1.0 for c in pre) * size

    line_pct = 160      # 글머리 줄 줄간격(%) — 등록한 기관 양식이 있으면 그 값
    style_over = None   # 등록한 기관 양식의 단계별 (글꼴, 크기, 굵게, 내어쓰기 em)

    def _para(self, hang_pt, prev_pt=0):
        h = self.hwp
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        ps.Indentation = -int(round(hang_pt * 100))  # 음수 = 내어쓰기 (단위 1/100pt)
        for k, v in (('LineSpacingType', 0), ('LineSpacing', int(self.line_pct)), ('PrevSpacing', int(prev_pt * 100))):
            try:
                setattr(ps, k, v)  # 줄간격 % · 문단 위 간격
            except Exception:
                pass
        h.HAction.Execute('ParagraphShape', ps.HSet)

    lead_sp = {2: 2, 3: 4, 4: 4}  # 글머리 앞 칸 수 (○, -, ※). 기관 양식을 등록하면 양식 것을 씀

    def replace(self, text, levels=None, had_block=True):
        """선택한 블록을 text로 바꿉니다. levels: 줄마다 글머리 단계(None이면 서식 그대로)."""
        h = self.ok()
        trailing = text.endswith('\n')
        lines = text.rstrip('\n').split('\n')
        if had_block:
            h.HAction.Run('Delete')
        lead = getattr(self, 'lead_sp', None)
        for i, line in enumerate(lines):
            lv = levels[i] if levels else None
            if lead and lv in lead and line.strip():
                line = ' ' * lead[lv] + line.lstrip(' \u3000\u00a0')  # 업무서식: ○ 앞 두 칸, - ·※ 앞 네 칸
            st = self.style_over or STYLE
            if lv in st:
                face, size, bold, hang = st[lv]
                prev = 6 if lv in (0, 1) and i > 0 and lines[i - 1].strip() else 0
                try:
                    self._para(self.hang_pt(line, face, size, bold, hang), prev)
                except Exception:
                    pass
                try:
                    self._char(face, size, bold)
                except Exception:
                    pass
            if line:
                self._insert(line)
            if i < len(lines) - 1 or trailing:
                h.HAction.Run('BreakPara')

    def insert_picture(self, path):
        """커서 자리에 그림(로고) 넣기 — 문서 안에 포함, 원래 크기"""
        h = self.ok()
        if not h.InsertPicture(path, True, 0):
            raise RuntimeError('그림을 넣지 못했습니다: ' + path)
        _try(h.HAction.Run, 'Cancel')

    def insert_at_cursor(self, text):
        self.ok()
        self._insert(text)


# ---------------- 표로 만드는 서식 (제목·글상자·참고) ----------------
def _try(f, *a):
    try:
        f(*a)
        return True
    except Exception:
        return False


def _try_val(f, *a):
    try:
        return f(*a)
    except Exception:
        return None


class _Boxes:
    def _set(self, obj, name, val):
        _try(setattr, obj, name, val)

    def _table(self, cols=1, widths_mm=None):
        """커서 위치에 '글자처럼 취급' 표를 만들고 첫 칸으로 들어갑니다."""
        h = self.hwp
        p = h.HParameterSet.HTableCreation
        h.HAction.GetDefault('TableCreate', p.HSet)
        p.Rows = 1
        p.Cols = cols
        p.HeightType = 0
        if not widths_mm:
            tw = _try_val(self._text_w_mm)
            if tw:
                widths_mm = [tw / cols] * cols
        if widths_mm:
            p.WidthType = 0
            p.WidthValue = h.MiliToHwpUnit(sum(widths_mm))
            p.CreateItemArray('ColWidth', cols)
            for i, w in enumerate(widths_mm):
                p.ColWidth.SetItem(i, h.MiliToHwpUnit(w))
        else:
            p.WidthType = 2  # 단에 맞춤
        _try(setattr, p.TableProperties, 'TreatAsChar', 1)
        if not h.HAction.Execute('TableCreate', p.HSet):
            raise RuntimeError('표를 만들 수 없는 위치입니다')

    def _text_w_mm(self):
        """지금 쪽의 글 들어가는 너비(mm) = 용지 폭 - 왼쪽·오른쪽 여백 - 제본 여백 (조금 여유)"""
        h = self.hwp
        sd = h.HParameterSet.HSecDef
        h.HAction.GetDefault('PageSetup', sd.HSet)
        d = sd.PageDef
        pw = int(d.PaperHeight if int(getattr(d, 'Landscape', 0) or 0) else d.PaperWidth)
        w = pw - int(d.LeftMargin) - int(d.RightMargin) - int(getattr(d, 'GutterLen', 0) or 0)
        mm = w / 283.465 - 1.0
        return mm if 40 < mm < 400 else None

    def _cell(self, fill=None, top=0.12, bottom=0.12, left=0.12, right=0.12, color=(0, 0, 0)):
        """현재 칸의 테두리(mm, 0이면 없음)와 배경색"""
        h = self.hwp
        h.HAction.Run('TableCellBlock')
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        for side, w in (('Top', top), ('Bottom', bottom), ('Left', left), ('Right', right)):
            self._set(p, 'BorderType' + side, h.HwpLineType('Solid' if w else 'None'))
            if w:
                self._set(p, 'BorderWidth' + side, h.HwpLineWidth('%smm' % w))
                self._set(p, 'BorderColor' + side, h.RGBColor(*color))
        if fill:
            f = p.FillAttr
            self._set(f, 'type', h.BrushType('NullBrush|WinBrush'))
            self._set(f, 'WinBrushFaceColor', h.RGBColor(*fill))
            self._set(f, 'WinBrushHatchColor', h.RGBColor(153, 153, 153))
            self._set(f, 'WinBrushFaceStyle', h.HatchStyle('None'))
            self._set(f, 'WindowsBrush', 1)
        h.HAction.Execute('CellBorderFill', p.HSet)
        h.HAction.Run('Cancel')

    def _cell_w(self, unit=None):
        """지금 칸의 너비를 읽거나(unit=None) 바꾸기 (HWP 단위)"""
        h = self.hwp
        p = h.HParameterSet.HShapeObject
        h.HAction.GetDefault('TablePropertyDialog', p.HSet)
        if unit is None:
            return int(p.ShapeTableCell.Width)
        p.HSet.SetItem('ShapeType', 3)
        p.HSet.SetItem('ShapeCellSize', 1)
        p.ShapeTableCell.Width = int(unit)
        h.HAction.Execute('TablePropertyDialog', p.HSet)

    def _col_widths(self, mm):
        """한 줄짜리 표의 칸 너비를 mm로 (None 칸은 남은 너비). 커서는 첫 칸에 있어야 하고, 끝나면 첫 칸으로 돌아옵니다."""
        h = self.hwp
        n = len(mm)
        cur = []
        for i in range(n):
            cur.append(self._cell_w())
            if i < n - 1:
                h.HAction.Run('TableRightCell')
        total = sum(cur)
        fixed = [h.MiliToHwpUnit(m) if m else None for m in mm]
        rest = max(h.MiliToHwpUnit(10), total - sum(f for f in fixed if f)) // max(1, fixed.count(None))
        h.HAction.Run('TableColBegin')
        for i in range(n):
            self._cell_w(fixed[i] or rest)
            if i < n - 1:
                h.HAction.Run('TableRightCell')
        h.HAction.Run('TableColBegin')

    def _align(self, center):
        h = self.hwp
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        ps.AlignType = 3 if center else 1  # 3 가운데, 1 왼쪽
        ps.Indentation = 0
        h.HAction.Execute('ParagraphShape', ps.HSet)

    def _leave(self):
        """표 밖(표 바로 뒤)으로 나옵니다. 한글에 따라 표 앞에 서는 경우가 있어 문단 끝으로 옮김"""
        self.hwp.HAction.Run('CloseEx')
        self.hwp.HAction.Run('MoveParaEnd')

    def _start(self, had_block):
        if had_block:
            self.hwp.HAction.Run('Delete')

    def title_box(self, text, had_block=True, trailing=False):
        """제목 상자: 테두리 + 연한 남색 배경 + 가운데 굵은 제목"""
        self.ok()
        self._start(had_block)
        try:
            self._table()
            _try(lambda: self._cell(fill=(233, 238, 248), top=0.4, bottom=0.4, left=0.4, right=0.4))
            _try(self._align, True)
            _try(self._char, 'HY헤드라인M', 20, False)
            self._insert(text)
            self._leave()
        except Exception:
            _try(self._align, True)
            _try(self._char, 'HY헤드라인M', 20, False)
            self._insert(text)
        if trailing:
            self.hwp.HAction.Run('BreakPara')

    def text_box(self, lines, had_block=True, trailing=False):
        """글상자: 위아래 굵은 선 + 회색 배경, 여러 줄은 한 상자 안에"""
        self.ok()
        self._start(had_block)
        try:
            self._table()
            _try(lambda: self._cell(fill=(242, 242, 242), top=0.5, bottom=0.5, left=0, right=0))
            _try(self._align, False)
            _try(self._char, '휴먼명조', 14, False)
            for i, l in enumerate(lines):
                if i:
                    self.hwp.HAction.Run('BreakPara')
                self._insert(l)
            self._leave()
        except Exception:
            _try(self._char, '휴먼명조', 14, False)
            self._insert('\r\n'.join(lines))
        if trailing:
            self.hwp.HAction.Run('BreakPara')

    def ref_box(self, text, label='참고', had_block=True, trailing=False, dark=False):
        """참고·붙임 머리: 남색 칸(흰 글) + 위아래 남색 선 제목 칸.
        dark=True(번호 소제목)면 번호 칸 + 밑줄 제목"""
        self.ok()
        self._start(had_block)
        navy = (31, 56, 100)
        lw = 12 if dark else 10 + 5 * len(label)
        tw = _try_val(self._text_w_mm)
        try:
            self._table(2, [lw, tw - lw] if tw else None)
            if not tw:
                _try(self._col_widths, [lw, None])
            _try(lambda: self._cell(fill=navy, top=0.4, bottom=0.4, left=0.4, right=0.4, color=navy))
            _try(self._align, True)
            _try(self._char, '맑은 고딕', 15, True)
            _try(lambda: self._cs(TextColor=self.hwp.RGBColor(255, 255, 255)))
            self._insert(label)
            self.hwp.HAction.Run('TableRightCell')
            _try(lambda: self._cell(top=0 if dark else 0.4, bottom=0.4, left=0, right=0, color=navy))
            _try(self._align, False)
            _try(self._char, '맑은 고딕', 15, True)
            _try(lambda: self._cs(TextColor=self.hwp.RGBColor(0, 0, 0)))
            self._insert(' ' + text)
            self._leave()
        except Exception:
            _try(self._char, '맑은 고딕', 15, True)
            self._insert('[%s] %s' % (label, text))
        if trailing:
            self.hwp.HAction.Run('BreakPara')


for _k, _v in list(vars(_Boxes).items()):
    if callable(_v):
        setattr(Hwp, _k, _v)


# ---------------- 표 편집 · 용지 · 기타 ----------------
# 테두리 모양: (바깥 위, 아래, 왼쪽, 오른쪽, 안쪽 가로, 안쪽 세로) mm, 0 = 없음, 음수 = 점선
BORDERS = {
    '격자':      (0.12, 0.12, 0.12, 0.12, 0.12, 0.12),
    '바깥 굵게':  (0.4, 0.4, 0.4, 0.4, 0.12, 0.12),
    '공문식':    (0.4, 0.4, 0, 0, 0.12, 0.12),
    '위아래만':   (0.4, 0.4, 0, 0, 0, 0),
    '가로선만':   (0.12, 0.12, 0, 0, 0.12, 0),
    '점선 안쪽':  (0.4, 0.4, 0, 0, -0.12, -0.12),
    '없음':      (0, 0, 0, 0, 0, 0),
    '겉 진하게 속 연하게': (0.5, 0.5, 0.5, 0.5, 0.1, 0.1),
    '샌드위치':   (0.5, 0.5, 0, 0, 0.1, 0),
    '아래 두 줄': (None, 'D', None, None, None, None),
    '아래 굵게':  (None, 0.5, None, None, None, None),
    '안쪽 점선만': (None, None, None, None, -0.12, -0.12),
}
# 선택한 칸에만 쓰는 모양 (표 전체 체크와 상관없이)
# 표지 칸: (높이 mm, 종류)
COVER_ROWS = [(38, 'blank'), (2.2, 'bar'), (50, 'title'), (2.2, 'bar'), (88, 'date'), (32, 'logo')]
BORDER_PART = {'아래 두 줄', '아래 굵게'}
# 조직도 직급 상자: (배경, 글자색, 굵게)
ORG_LEVEL = {
    '장관': ((31, 56, 100), (255, 255, 255), True),
    '차관': ((46, 117, 182), (255, 255, 255), True),
    '실': ((89, 89, 89), (255, 255, 255), True),
    '국': ((217, 217, 217), (0, 0, 0), True),
    '과': (None, (0, 0, 0), False),
}

PAPER = {
    '공문 (위20 아래10 좌우20)': (20, 10, 20, 20, 10, 10),
    '보고서 (위15 아래15 좌우20)': (15, 15, 20, 20, 10, 10),
    '좁게 (위아래 10 좌우15)': (10, 10, 15, 15, 5, 5),
    '한글 기본 (20 15 30 30)': (20, 15, 30, 30, 15, 15),
}


class _Extra:
    def act(self, name):
        """한글 동작 이름으로 바로 실행 (Undo, Redo, CloseEx, TableInsertLowerRow 등)"""
        h = self.ok()
        if not h.HAction.Run(name):
            raise RuntimeError('지금 위치에서는 할 수 없습니다 (%s)' % name)

    def insert_right(self, text):
        """오른쪽 정렬된 한 줄을 커서 위치에 넣기 (보고자·작성일 등)"""
        h = self.ok()
        h.HAction.Run('BreakPara')
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        ps.AlignType = 2  # 2 오른쪽
        ps.Indentation = 0
        h.HAction.Execute('ParagraphShape', ps.HSet)
        _try(self._char, '휴먼명조', 13, False)
        self._insert(text)

    def page_setup(self, top, bottom, left, right, header, footer):
        h = self.ok()
        sd = h.HParameterSet.HSecDef
        h.HAction.GetDefault('PageSetup', sd.HSet)
        pd = sd.PageDef
        pd.TopMargin = h.MiliToHwpUnit(top)
        pd.BottomMargin = h.MiliToHwpUnit(bottom)
        pd.LeftMargin = h.MiliToHwpUnit(left)
        pd.RightMargin = h.MiliToHwpUnit(right)
        pd.HeaderLen = h.MiliToHwpUnit(header)
        pd.FooterLen = h.MiliToHwpUnit(footer)
        _try(sd.HSet.SetItem, 'ApplyClass', 24)
        _try(sd.HSet.SetItem, 'ApplyTo', 3)  # 문서 전체
        if not h.HAction.Execute('PageSetup', sd.HSet):
            raise RuntimeError('용지 설정을 바꾸지 못했습니다')

    # ----- 표 -----
    def _in_table_block(self, whole):
        """whole이면 커서가 있는 표 전체 칸을 블록으로, 아니면 지금 선택(없으면 지금 칸)"""
        h = self.ok()
        if whole:
            if not h.HAction.Run('TableCellBlock'):
                raise RuntimeError('커서를 표 안에 두고 눌러 주세요.')
            h.HAction.Run('TableCellBlockExtend')
            h.HAction.Run('TableCellBlockExtend')
        else:
            sel = h.GetTextFile('TEXT', 'saveblock') or ''
            if not sel:
                if not h.HAction.Run('TableCellBlock'):
                    raise RuntimeError('커서를 표 안에 두고 눌러 주세요.')

    # ----- 표 칸 블록 읽고 쓰기 (↘ 드래그한 칸들) -----
    def _addr(self):
        """지금 칸 주소 (줄, 칸) — 1부터. 표 밖이면 None"""
        try:
            k = self.hwp.KeyIndicator()
            m = _CELL.search(str(k[-1]))
        except Exception:
            return None
        if not m:
            return None
        col = 0
        for ch in m.group(1):
            col = col * 26 + ord(ch) - 64
        return int(m.group(2)), col

    def _sel_lists(self):
        h = self.hwp
        s = h.CreateSet('ListParaPos')
        e = h.CreateSet('ListParaPos')
        try:
            if h.GetSelectedPosBySet(s, e):
                return int(s.Item('List')), int(e.Item('List'))
        except Exception:
            pass
        try:  # 칸 블록(F5)일 때 위 방법이 안 되는 한글 버전이 있음
            r = h.GetSelectedPos()
            if r and r[0]:
                return int(r[1]), int(r[4])
        except Exception:
            pass
        return None

    def block_cells(self):
        """선택한 칸들을 줄×칸 행렬로. [[(list_id, 글), ...], ...]"""
        h = self.ok()
        lists = self._sel_lists()
        if lists is None:
            diag = self._diag()
            if not h.HAction.Run('TableCellBlock'):
                raise RuntimeError('표 안에서 칸들을 ↘ 방향으로 드래그한 뒤 눌러 주세요.\n[점검] ' + diag)
            lists = self._sel_lists()
            if lists is None:
                raise RuntimeError('선택한 칸을 읽지 못했습니다.')
        a, b = min(lists), max(lists)
        h.HAction.Run('Cancel')
        h.SetPos(a, 0, 0)
        p1 = self._addr()
        h.SetPos(b, 0, 0)
        p2 = self._addr()
        if p1 and p2:
            # 칸 번호(list)는 표를 고친 순서에 따라 뒤섞일 수 있어 → 표 안을 실제로 걸어 다니며 읽기
            rows = _try_val(self._walk_cells, lists[0], lists[1])
            if rows:
                return rows
        if not p1 or not p2:
            try:
                ki = str(self.hwp.KeyIndicator()[-1])
            except Exception:
                ki = '?'
            raise RuntimeError('칸 주소를 읽지 못했습니다 (한글 표시: %s). 이 문구를 알려 주세요.' % ki)
        r1, r2 = sorted((p1[0], p2[0]))
        c1, c2 = sorted((p1[1], p2[1]))
        grid = {}
        for lid in range(a, b + 1):
            if not h.SetPos(lid, 0, 0):
                continue
            ad = self._addr()
            if ad and r1 <= ad[0] <= r2 and c1 <= ad[1] <= c2 and ad not in grid:
                grid[ad] = (lid, self._cell_text())
        rows = []
        for r in range(r1, r2 + 1):
            row = [grid[(r, c)] for c in range(c1, c2 + 1) if (r, c) in grid]
            if row:
                rows.append(row)
        if not rows:
            raise RuntimeError('선택한 칸을 읽지 못했습니다.')
        h.SetPos(a, 0, 0)
        return rows

    def has_cell_block(self):
        """표 칸을 블록(드래그)으로 잡아 두었는지"""
        self.ok()
        try:
            return bool(self._addr()) and self._sel_lists() is not None
        except Exception:
            return False

    def table_grid(self):
        """커서가 있는 표 전체를 줄×칸으로: [[(list_id, 글), ...], ...] (드래그 필요 없음)"""
        h = self.ok()
        h.HAction.Run('Cancel')
        if not self._addr():
            raise RuntimeError('표 안 아무 칸에나 커서를 두고 눌러 주세요.')
        cur = h.GetPos()[0]
        col, _ = self.line_cells('col')
        rows = []
        for lid, _t in col:
            h.SetPos(lid, 0, 0)
            r, _k = self.line_cells('row')
            rows.append(r)
        h.SetPos(cur, 0, 0)
        return rows

    def _walk_cells(self, s_lid, e_lid):
        """블록 첫 칸·끝 칸 주소로 사각형을 정하고, 왼쪽 위 칸부터 오른쪽·아래로 옮겨 가며 읽기"""
        h = self.hwp
        h.SetPos(s_lid, 0, 0)
        p1 = self._addr()
        h.SetPos(e_lid, 0, 0)
        p2 = self._addr()
        if not p1 or not p2:
            return None
        r1, r2 = sorted((p1[0], p2[0]))
        c1, c2 = sorted((p1[1], p2[1]))
        h.SetPos(s_lid, 0, 0)
        for _ in range(200):  # 왼쪽 위 칸으로
            ad = self._addr()
            if not ad or (ad[0] <= r1 and ad[1] <= c1):
                break
            mv = 'TableUpperCell' if ad[0] > r1 else 'TableLeftCell'
            if not h.HAction.Run(mv) or self._addr() == ad:
                return None
        if self._addr() != (r1, c1):
            return None
        rows = []
        for r in range(r1, r2 + 1):
            start = h.GetPos()[0]
            row, seen = [], set()
            for _ in range(c2 - c1 + 1):
                lid = h.GetPos()[0]
                ad = self._addr()
                if not ad or ad[0] != r or ad[1] > c2 or lid in seen:
                    break
                seen.add(lid)
                row.append((lid, self._cell_text()))
                if ad[1] >= c2 or not h.HAction.Run('TableRightCell'):
                    break
            if row:
                rows.append(row)
            if r < r2:
                h.SetPos(start, 0, 0)
                if not h.HAction.Run('TableLowerCell'):
                    break
        h.SetPos(s_lid, 0, 0)
        return rows or None

    def line_cells(self, axis='row'):
        """커서가 있는 칸의 줄(row) 또는 칸 열(col) 전체: ([(list_id, 글), ...], 지금 칸 순번)"""
        h = self.ok()
        h.HAction.Run('Cancel')
        cur = h.GetPos()[0]
        a0 = self._addr()
        if not a0:
            raise RuntimeError('표 안 칸에 커서를 두고 눌러 주세요.')
        h.HAction.Run('TableColBegin' if axis == 'row' else 'TableRowBegin')
        out, seen = [], set()
        for _ in range(300):
            lid = h.GetPos()[0]
            ad = self._addr()
            if not ad or lid in seen or (axis == 'row' and ad[0] != a0[0]) or (axis != 'row' and ad[1] != a0[1]):
                break
            seen.add(lid)
            out.append((lid, self._cell_text()))
            if not h.HAction.Run('TableRightCell' if axis == 'row' else 'TableLowerCell'):
                break
        h.SetPos(cur, 0, 0)
        ids = [l for l, _ in out]
        return out, (ids.index(cur) if cur in ids else len(out) - 1)

    def add_line_after(self, lid, axis='row'):
        """lid 칸 뒤에 새 칸 열(axis=row) 또는 새 줄(axis=col)을 만들고 그 새 칸의 list_id"""
        h = self.ok()
        h.SetPos(lid, 0, 0)
        if not h.HAction.Run('TableInsertRightColumn' if axis == 'row' else 'TableInsertLowerRow'):
            raise RuntimeError('표에 칸을 더 만들 수 없습니다.')
        h.SetPos(lid, 0, 0)
        if not h.HAction.Run('TableRightCell' if axis == 'row' else 'TableLowerCell'):
            raise RuntimeError('새 칸으로 가지 못했습니다.')
        return h.GetPos()[0]

    def write_at(self, lid, v):
        h = self.ok()
        h.SetPos(lid, 0, 0)
        h.HAction.Run('MoveListBegin')
        h.HAction.Run('MoveSelListEnd')
        if (h.GetTextFile('TEXT', 'saveblock') or '').strip():
            h.HAction.Run('Delete')
        else:
            h.HAction.Run('Cancel')
        self._insert(v)

    def write_beside(self, cells, vals, where='right'):
        """블록 바로 오른쪽(줄마다) 또는 바로 아래(칸마다) 칸에 값 쓰기. 쓴 칸 수"""
        h = self.ok()
        n = 0
        if where == 'right':
            targets = [row[-1][0] for row in cells]
            move = 'TableRightCell'
        else:
            targets = [lid for lid, _ in cells[-1]]
            move = 'TableLowerCell'
        for lid, v in zip(targets, vals):
            if v is None:
                continue
            h.SetPos(lid, 0, 0)
            a = self._addr()
            if not h.HAction.Run(move):
                continue
            b = self._addr()
            if not a or not b or (where == 'right' and (b[0] != a[0] or b[1] != a[1] + 1)) or \
                    (where != 'right' and (b[1] != a[1] or b[0] <= a[0])):
                continue
            h.HAction.Run('MoveListBegin')
            h.HAction.Run('MoveSelListEnd')
            if (h.GetTextFile('TEXT', 'saveblock') or '').strip():
                h.HAction.Run('Delete')
            else:
                h.HAction.Run('Cancel')
            self._insert(v)
            n += 1
        return n

    def _diag(self):
        """칸을 못 읽었을 때 원인 찾기용: 연결된 문서·선택 상태·칸 주소"""
        h = self.hwp
        out = []
        for k, f in (('문서', lambda: os.path.basename(h.Path) or '(새 문서)'), ('선택', lambda: h.SelectionMode),
                     ('칸', lambda: h.KeyIndicator()[-1]), ('위치', lambda: tuple(h.GetPos())),
                     ('창', lambda: h.XHwpDocuments.Count)):
            try:
                out.append('%s=%s' % (k, f()))
            except Exception as e:
                out.append('%s=?' % k)
        return ', '.join(map(str, out))

    def _cell_text(self):
        h = self.hwp
        h.HAction.Run('MoveListBegin')
        h.HAction.Run('MoveSelListEnd')
        t = h.GetTextFile('TEXT', 'saveblock') or ''
        h.HAction.Run('Cancel')
        return t.replace('\r\n', '\n').replace('\r', '\n').strip('\n')

    def write_cells(self, cells, new):
        """cells: block_cells() 결과, new: 같은 모양의 글 행렬. 바뀐 칸만 고쳐 씀. 바꾼 칸 수"""
        h = self.ok()
        n = 0
        for row, nrow in zip(cells, new):
            for (lid, old), t in zip(row, nrow):
                if t == old:
                    continue
                h.SetPos(lid, 0, 0)
                h.HAction.Run('MoveListBegin')
                h.HAction.Run('MoveSelListEnd')
                if old:
                    h.HAction.Run('Delete')
                else:
                    h.HAction.Run('Cancel')
                if t:
                    self._insert(t)
                n += 1
        return n

    def caption(self):
        """커서가 있는 표에 캡션 달기"""
        h = self.ok()
        ctrl = h.ParentCtrl
        if ctrl is None or getattr(ctrl, 'CtrlID', '') != 'tbl':
            raise RuntimeError('커서를 표 안에 두고 눌러 주세요.')
        h.SetPosBySet(ctrl.GetAnchorPos(0))
        h.FindCtrl()
        if not h.HAction.Run('ShapeObjAttachCaption'):
            h.HAction.Run('Cancel')
            raise RuntimeError('캡션을 넣지 못했습니다.')

    # ----- 글자 강조 (선택한 글) -----
    def _cs(self, **kw):
        """선택한 글의 글자 모양 바꾸기. size_delta=pt, 그 밖은 CharShape 항목 그대로"""
        h = self.hwp
        cs = h.HParameterSet.HCharShape
        h.HAction.GetDefault('CharShape', cs.HSet)
        d = kw.pop('size_delta', 0)
        if d:
            try:
                cs.Height = max(100, int(cs.Height) + int(d * 100))
            except Exception:
                pass
        for k, v in kw.items():
            try:
                setattr(cs, k, v)
            except Exception:
                pass
        h.HAction.Execute('CharShape', cs.HSet)

    def _reselect(self, n):
        h = self.hwp
        for _ in range(n):
            h.HAction.Run('MoveSelLeft')

    def wrap_style(self, kind):
        """kind: 'small' (괄호+글자 -2pt), 'bold' (괄호+진하게), 'mark' (연노랑 배경+진하게)"""
        h = self.ok()
        t = self.selected_text().strip('\n')
        if not t:
            raise RuntimeError('강조할 글을 드래그해 주세요.')
        if '\n' in t:
            raise RuntimeError('한 줄 안의 글만 드래그해 주세요.')
        if kind == 'mark':
            self._cs(Bold=1, ShadeColor=h.RGBColor(255, 242, 153))
            return
        new = t if (t.startswith('(') and t.endswith(')')) else '(' + t + ')'
        h.HAction.Run('Delete')
        self._insert(new)
        self._reselect(len(new))
        if kind == 'small':
            self._cs(size_delta=-2)
        else:
            self._cs(Bold=1)
        h.HAction.Run('Cancel')

    def plain_chars(self):
        """진하게·기울임·밑줄·취소선·색·배경·위아래첨자 모두 없애기"""
        h = self.ok()
        if not (self.selected_text() or '').strip():
            raise RuntimeError('글을 드래그해 주세요.')
        self._cs(Bold=0, Italic=0, UnderlineType=0, StrikeOutType=0, SuperScript=0, SubScript=0,
                 TextColor=h.RGBColor(0, 0, 0), ShadeColor=0xFFFFFFFF, OutlineType=0, ShadowType=0)

    def keep_words(self):
        """줄 끝에서 낱말이 잘리지 않게(어절 단위) + 자간 -10%.
        글머리(• ○ - 등)와 항목명(지원대상 : )은 자간을 그대로 둬서 첫 글자 자리·내어쓰기 줄이 어긋나지 않게"""
        h = self.ok()
        sel = self._sel_paras()
        if not sel:
            pos = h.GetPos()
            sel = (pos[0], pos[1], pos[1])
        lid, p1, p2 = sel
        h.HAction.Run('Cancel')
        for pi in range(p1, p2 + 1):
            if not h.SetPos(lid, pi, 0):
                break
            h.HAction.Run('MoveSelParaEnd')
            t = (self.selected_text() or '').split('\n')[0]
            ps = h.HParameterSet.HParaShape
            h.HAction.GetDefault('ParagraphShape', ps.HSet)
            for k, v in (('BreakNonLatinWord', 0), ('BreakLatinWord', 0)):
                _try(setattr, ps, k, v)
            h.HAction.Execute('ParagraphShape', ps.HSet)
            h.HAction.Run('Cancel')
            n = len(polish_prefix(t, True)) if t else 0
            if n >= len(t.rstrip()):
                continue
            try:
                h.SelectText(pi, n, pi, len(t))
            except Exception:
                h.SetPos(lid, pi, n)
                h.HAction.Run('MoveSelParaEnd')
            self._cs(**{'Spacing' + k: -10 for k in ('Hangul', 'Latin', 'Hanja', 'Japanese', 'Other', 'Symbol', 'User')})
            h.HAction.Run('Cancel')
        h.SetPos(lid, p1, 0)

    def star_super(self):
        """커서 자리에 윗첨자 * 넣기"""
        h = self.ok()
        self._insert('*')
        h.HAction.Run('MoveSelLeft')
        self._cs(SuperScript=1)
        h.HAction.Run('Cancel')
        h.HAction.Run('MoveRight')

    # ----- 칸 세로 정렬·한 줄·테두리 박스 -----
    def cell_valign(self, where, whole=False):
        """where: 'top' | 'center' | 'bottom' — 선택한 칸(없으면 지금 칸)"""
        h = self.ok()
        self._in_table_block(False)
        act = {'top': 'TableVAlignTop', 'center': 'TableVAlignCenter', 'bottom': 'TableVAlignBottom'}[where]
        ok = h.HAction.Run(act)
        h.HAction.Run('Cancel')
        if not ok:
            raise RuntimeError('세로 정렬을 바꾸지 못했습니다')

    def _line_no(self):
        try:
            return int(self.hwp.KeyIndicator()[5])
        except Exception:
            return None

    def one_line(self, undo=False):
        """선택한 칸마다 글이 두 줄로 넘어가면 자간·장평을 줄여 한 줄로. undo면 자간 0·장평 100 으로"""
        cells = self.block_cells()
        h = self.hwp
        langs = ('Hangul', 'Latin', 'Hanja', 'Japanese', 'Other', 'Symbol', 'User')
        fixed = 0
        for row in cells:
            for lid, text in row:
                if not text.strip():
                    continue
                h.SetPos(lid, 0, 0)
                if undo:
                    h.HAction.Run('MoveListBegin')
                    h.HAction.Run('MoveSelListEnd')
                    kw = {'Spacing' + k: 0 for k in langs}
                    kw.update({'Ratio' + k: 100 for k in langs})
                    self._cs(**kw)
                    h.HAction.Run('Cancel')
                    fixed += 1
                    continue
                sp, ra = 0, 100
                for _ in range(12):
                    h.HAction.Run('MoveListBegin')
                    a = self._line_no()
                    h.HAction.Run('MoveListEnd')
                    b = self._line_no()
                    if a is None or b is None or a == b:
                        break
                    if sp > -25:
                        sp -= 5
                    elif ra > 70:
                        ra -= 5
                    else:
                        break
                    h.HAction.Run('MoveListBegin')
                    h.HAction.Run('MoveSelListEnd')
                    kw = {'Spacing' + k: sp for k in langs}
                    kw.update({'Ratio' + k: ra for k in langs})
                    self._cs(**kw)
                    h.HAction.Run('Cancel')
                if sp or ra != 100:
                    fixed += 1
        return fixed

    def box_border(self, rgb, width=0.4):
        """선택한 칸 묶음의 바깥 테두리만 색·굵기 바꾸기 (조직도 상자 등)"""
        h = self.ok()
        self._in_table_block(False)
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        for n in ('Top', 'Bottom', 'Left', 'Right'):
            for t, wd, c in (('BorderType' + n, 'BorderWidth' + n, 'BorderColor' + n),
                             ('Type' + n, 'Width' + n, 'Color' + n)):
                self._set(p, t, h.HwpLineType('Solid'))
                self._set(p, wd, h.HwpLineWidth('%smm' % width))
                self._set(p, c, h.RGBColor(*rgb))
        ok = h.HAction.Execute('CellBorderFill', p.HSet)
        h.HAction.Run('Cancel')
        if not ok:
            raise RuntimeError('테두리를 바꾸지 못했습니다')

    def new_doc(self):
        h = self.ok()
        h.HAction.Run('FileNew')
        try:
            docs = h.XHwpDocuments
            docs.Item(docs.Count - 1).SetActive_XHwpDocument()
        except Exception:
            pass

    def _line(self, p, key, w):
        h = self.hwp
        if w is None:
            return
        if w == 'D':
            kind, w = 'DoubleSlim', 0.5
        else:
            kind = 'None' if not w else ('Dot' if w < 0 else 'Solid')
            w = abs(w)
        names = {'Top': ['Top'], 'Bottom': ['Bottom'], 'Left': ['Left'], 'Right': ['Right'],
                 'Horz': ['Horz'], 'Vert': ['Vert']}[key]
        for n in names:
            for t, wd, c in (('BorderType' + n, 'BorderWidth' + n, 'BorderColor' + n),
                             ('Type' + n, 'Width' + n, 'Color' + n)):
                self._set(p, t, h.HwpLineType(kind))
                if w:
                    self._set(p, wd, h.HwpLineWidth('%smm' % w))
                    self._set(p, c, h.RGBColor(0, 0, 0))

    def table_border(self, style, whole=True):
        h = self.ok()
        top, bottom, left, right, horz, vert = BORDERS[style]
        self._in_table_block(whole and style not in BORDER_PART)
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        for k, w in (('Top', top), ('Bottom', bottom), ('Left', left), ('Right', right), ('Horz', horz), ('Vert', vert)):
            self._line(p, k, w)
        ok = h.HAction.Execute('CellBorderFill', p.HSet)
        h.HAction.Run('Cancel')
        if not ok:
            raise RuntimeError('테두리를 바꾸지 못했습니다')

    def cell_fill(self, rgb, whole=False):
        h = self.ok()
        self._in_table_block(whole)
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        f = p.FillAttr
        if rgb:
            self._set(f, 'type', h.BrushType('NullBrush|WinBrush'))
            self._set(f, 'WinBrushFaceColor', h.RGBColor(*rgb))
            self._set(f, 'WinBrushHatchColor', h.RGBColor(153, 153, 153))
            self._set(f, 'WinBrushFaceStyle', h.HatchStyle('None'))
            self._set(f, 'WindowsBrush', 1)
        else:
            self._set(f, 'type', h.BrushType('NullBrush'))
            self._set(f, 'WindowsBrush', 0)
        ok = h.HAction.Execute('CellBorderFill', p.HSet)
        h.HAction.Run('Cancel')
        if not ok:
            raise RuntimeError('배경색을 바꾸지 못했습니다')

    def cell_align(self, where, whole=False):
        """where: 'left' | 'center' | 'right'"""
        h = self.ok()
        self._in_table_block(whole)
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        ps.AlignType = {'left': 1, 'center': 3, 'right': 2}[where]
        ps.Indentation = 0
        h.HAction.Execute('ParagraphShape', ps.HSet)
        h.HAction.Run('Cancel')

    def cell_font(self, bold=None, size_delta=0, whole=False):
        h = self.ok()
        self._in_table_block(whole)
        cs = h.HParameterSet.HCharShape
        h.HAction.GetDefault('CharShape', cs.HSet)
        if bold is not None:
            cs.Bold = 1 if bold else 0
        if size_delta:
            cs.Height = max(600, int(cs.Height or 1000) + size_delta * 100)
        h.HAction.Execute('CharShape', cs.HSet)
        h.HAction.Run('Cancel')

    def new_table(self, rows, cols):
        """커서 위치에 공문식 표 만들기 (머리행 하늘색)"""
        h = self.ok()
        p = h.HParameterSet.HTableCreation
        h.HAction.GetDefault('TableCreate', p.HSet)
        p.Rows = rows
        p.Cols = cols
        p.WidthType = 2
        p.HeightType = 0
        _try(setattr, p.TableProperties, 'TreatAsChar', 1)
        if not h.HAction.Execute('TableCreate', p.HSet):
            raise RuntimeError('표를 만들 수 없는 위치입니다')
        _try(self.table_border, '공문식', True)
        _try(self._head_row, cols)

    def _head_row(self, cols, bold=False):
        """지금 커서가 있는 표의 첫 줄을 하늘색으로 (커서는 첫 칸에 있어야 함)"""
        h = self.hwp
        if not h.HAction.Run('TableCellBlock'):
            return
        h.HAction.Run('TableCellBlockExtend')
        for _ in range(cols - 1):
            h.HAction.Run('TableRightCell')
        p2 = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p2.HSet)
        f = p2.FillAttr
        self._set(f, 'type', h.BrushType('NullBrush|WinBrush'))
        self._set(f, 'WinBrushFaceColor', h.RGBColor(219, 229, 241))
        self._set(f, 'WinBrushFaceStyle', h.HatchStyle('None'))
        self._set(f, 'WindowsBrush', 1)
        h.HAction.Execute('CellBorderFill', p2.HSet)
        if bold:
            _try(self._char_bold)
            ps = h.HParameterSet.HParaShape
            h.HAction.GetDefault('ParagraphShape', ps.HSet)
            ps.AlignType = 3
            h.HAction.Execute('ParagraphShape', ps.HSet)
        h.HAction.Run('Cancel')

    def _char_bold(self):
        h = self.hwp
        cs = h.HParameterSet.HCharShape
        h.HAction.GetDefault('CharShape', cs.HSet)
        cs.Bold = 1
        h.HAction.Execute('CharShape', cs.HSet)

    # ----- 형광·자간·칸 가르기 (블록탭·글자탭) -----
    def highlight(self, rgb):
        """드래그한 글에 형광(배경색). rgb None이면 지우기"""
        h = self.ok()
        if not (self.selected_text() or '').strip():
            raise RuntimeError('형광을 칠할 글을 드래그해 주세요.')
        self._cs(ShadeColor=h.RGBColor(*rgb) if rgb else 0xFFFFFFFF)

    def spacing(self, delta):
        """자간 바꾸기: delta=+1/-1 (%), None이면 0으로. 돌려줌: 새 자간"""
        h = self.ok()
        if not (self.selected_text() or '').strip():
            self.select_paragraph()
        cs = h.HParameterSet.HCharShape
        h.HAction.GetDefault('CharShape', cs.HSet)
        try:
            cur = int(cs.SpacingHangul)
        except Exception:
            cur = 0
        new = 0 if delta is None else max(-50, min(50, cur + delta))
        self._cs(**{'Spacing' + k: new for k in ('Hangul', 'Latin', 'Hanja', 'Japanese', 'Other', 'Symbol', 'User')})
        return new

    def unkeep_words(self):
        """어절 정리 해제: 글자 단위 줄바꿈 + 자간 0"""
        h = self.ok()
        if not (self.selected_text() or '').strip():
            self.select_paragraph()
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        _try(setattr, ps, 'BreakNonLatinWord', 1)
        h.HAction.Execute('ParagraphShape', ps.HSet)
        self._cs(**{'Spacing' + k: 0 for k in ('Hangul', 'Latin', 'Hanja', 'Japanese', 'Other', 'Symbol', 'User')})

    def split_cells(self, cols=2, rows=0):
        """지금 칸(또는 선택한 칸)을 세로로 cols칸, 가로로 rows줄로 가르기 (0 = 안 가름)"""
        h = self.ok()
        p = h.HParameterSet.HTableSplitCell
        h.HAction.GetDefault('TableSplitCell', p.HSet)
        self._set(p, 'Cols', cols)
        self._set(p, 'Rows', rows)
        self._set(p, 'DistributeHeight', 0)
        self._set(p, 'Merge', 0)
        if not h.HAction.Execute('TableSplitCell', p.HSet):
            raise RuntimeError('커서를 표 칸 안에 두고 눌러 주세요.')

    def merge_box(self, rgb=(0, 0, 0), width=0.5):
        """선택한 칸 합치고 바깥 테두리 진하게 (조직도)"""
        h = self.ok()
        if not h.HAction.Run('TableMergeCell'):
            raise RuntimeError('표에서 합칠 칸들을 드래그해 주세요.')
        self.box_border(rgb, width)

    def kw_apply(self, blocks, formify=None, level_of=None, had_block=True):
        """키워드 서식 블록을 선택한 자리(또는 커서 자리)에 차례로 넣기"""
        h = self.ok()
        if had_block:
            h.HAction.Run('Delete')
        for kind, v in blocks:
            if kind == 'lines':
                t = '\n'.join(v)
                if formify:
                    t = formify(t)
                lv = [level_of(l) for l in t.split('\n')] if level_of else None
                self.replace(t + '\n', levels=lv, had_block=False)
            elif kind == 'title':
                self.title_box(v, False, True)
            elif kind == 'ref':
                self.ref_box(v, '참고', False, True)
            elif kind == 'box':
                self.text_box(v, False, True)
            elif kind in ('sub', 'roman'):
                self.ref_box(v[1], v[0], False, True, dark=True)
            elif kind == 'table':
                self.text_to_table(v, False)
                self._leave()
                h.HAction.Run('BreakPara')

    def _cell_h(self, mm):
        h = self.hwp
        p = h.HParameterSet.HShapeObject
        h.HAction.GetDefault('TablePropertyDialog', p.HSet)
        p.HSet.SetItem('ShapeType', 3)
        p.HSet.SetItem('ShapeCellSize', 1)
        p.ShapeTableCell.Height = h.MiliToHwpUnit(mm)
        h.HAction.Execute('TablePropertyDialog', p.HSet)

    def _vcenter(self):
        h = self.hwp
        h.HAction.Run('TableCellBlock')
        h.HAction.Run('TableVAlignCenter')
        h.HAction.Run('Cancel')

    def cover(self, title='제목', dept='○○과', had_block=False, logo=None):
        """표지: 보이지 않는 한 칸짜리 표로 쪽을 나눠
        위 여백 / 파란 줄 / 큰 제목 / 파란 줄 / 날짜 / 로고(없으면 부서 이름). 끝나면 다음 쪽."""
        import datetime
        h = self.ok()
        self._start(had_block)
        p = h.HParameterSet.HTableCreation
        h.HAction.GetDefault('TableCreate', p.HSet)
        p.Rows = len(COVER_ROWS)
        p.Cols = 1
        p.WidthType = 2
        p.HeightType = 0
        _try(setattr, p.TableProperties, 'TreatAsChar', 1)
        if not h.HAction.Execute('TableCreate', p.HSet):
            raise RuntimeError('표지를 만들 수 없는 위치입니다')
        d = datetime.date.today()
        blue = (47, 84, 160)
        for i, (mm, kind) in enumerate(COVER_ROWS):
            if i:
                h.HAction.Run('TableLowerCell')
            _try(self._cell_h, mm)
            _try(lambda: self._cell(fill=blue if kind == 'bar' else None, top=0, bottom=0, left=0, right=0))
            if kind == 'bar':
                continue
            _try(self._vcenter)
            _try(self._align, True)
            if kind == 'title':
                _try(self._char, 'HY헤드라인M', 26, False)
                self._insert(title)
            elif kind == 'date':
                _try(self._char, '맑은 고딕', 18, True)
                self._insert('%d.  %d.' % (d.year, d.month))
            elif kind == 'logo':
                if not (logo and _try(lambda: self.insert_picture(logo))):
                    _try(self._char, '맑은 고딕', 20, True)
                    self._insert(dept)
        self._leave()
        _try(self._align, False)
        _try(self._char, '휴먼명조', 15, False)
        h.HAction.Run('BreakPage')

    def _row_block(self, n):
        h = self.hwp
        h.HAction.Run('TableColBegin')
        h.HAction.Run('TableCellBlock')
        h.HAction.Run('TableCellBlockExtend')
        for _ in range(n - 1):
            h.HAction.Run('TableRightCell')

    def _fill_block(self, rgb):
        h = self.hwp
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        f = p.FillAttr
        self._set(f, 'type', h.BrushType('NullBrush|WinBrush'))
        self._set(f, 'WinBrushFaceColor', h.RGBColor(*rgb))
        self._set(f, 'WinBrushFaceStyle', h.HatchStyle('None'))
        self._set(f, 'WindowsBrush', 1)
        h.HAction.Execute('CellBorderFill', p.HSet)

    def org_table(self, rows, had_block=True):
        """조직도 표: 맨 위 줄은 합쳐서 남색·흰 글, 둘째 줄(부서) 하늘색, 아래는 팀. 모두 가운데."""
        h = self.ok()
        n = len(rows[0])
        self.text_to_table(rows, had_block)
        # 표 전체 가운데·세로 가운데
        _try(lambda: (self._in_table_block(True), h.HAction.Run('TableVAlignCenter'), h.HAction.Run('Cancel')))
        _try(self.cell_align, 'center', True)
        h.HAction.Run('Cancel')
        # 첫 칸으로
        for _ in range(len(rows)):
            h.HAction.Run('TableUpperCell')
        h.HAction.Run('TableColBegin')
        # 맨 위 줄: 합치기 + 남색 + 흰 글
        if n > 1:
            _try(self._row_block, n)
            _try(h.HAction.Run, 'TableMergeCell')
            h.HAction.Run('Cancel')
        _try(lambda: self._cell(fill=(31, 56, 100), top=0.4, bottom=0.4, left=0.4, right=0.4, color=(31, 56, 100)))
        h.HAction.Run('TableCellBlock')
        _try(lambda: self._cs(TextColor=h.RGBColor(255, 255, 255), Bold=1, size_delta=2))
        h.HAction.Run('Cancel')
        # 둘째 줄: 부서
        if len(rows) > 1:
            h.HAction.Run('TableLowerCell')
            _try(self._row_block, n)
            _try(self._fill_block, (219, 229, 241))
            _try(lambda: self._cs(Bold=1, TextColor=h.RGBColor(0, 0, 0)))
            h.HAction.Run('Cancel')
            if len(rows) > 2:  # 셋째 줄부터는 보통 글·흰 배경
                h.HAction.Run('TableLowerCell')
                h.HAction.Run('TableColBegin')
                h.HAction.Run('TableCellBlock')
                h.HAction.Run('TableCellBlockExtend')
                for _ in range(len(rows) - 3):
                    h.HAction.Run('TableLowerCell')
                for _ in range(n - 1):
                    h.HAction.Run('TableRightCell')
                _try(self._fill_block, (255, 255, 255))
                _try(lambda: self._cs(Bold=0, TextColor=h.RGBColor(0, 0, 0)))
                h.HAction.Run('Cancel')
        self._leave()

    def font_preset(self, face, size, bold):
        """드래그한 글(없으면 지금 문단)을 글꼴·크기로"""
        h = self.ok()
        if not (self.selected_text() or '').strip():
            self.select_paragraph()
        self._char(face, size, bold)
        h.HAction.Run('Cancel')

    def text_to_table(self, rows, had_block=True):
        """글(줄·칸 목록)을 지운 자리에 공문식 표로 넣기"""
        h = self.ok()
        if not rows:
            raise RuntimeError('표로 만들 글이 없습니다')
        if had_block:
            h.HAction.Run('Delete')
        nr, nc = len(rows), max(len(r) for r in rows)
        p = h.HParameterSet.HTableCreation
        h.HAction.GetDefault('TableCreate', p.HSet)
        p.Rows = nr
        p.Cols = nc
        p.WidthType = 2
        p.HeightType = 0
        _try(setattr, p.TableProperties, 'TreatAsChar', 1)
        if not h.HAction.Execute('TableCreate', p.HSet):
            raise RuntimeError('표를 만들 수 없는 위치입니다')
        cells = [c for r in rows for c in (r + [''] * (nc - len(r)))]
        for i, c in enumerate(cells):
            if c:
                self._insert(c)
            if i < len(cells) - 1:
                h.HAction.Run('TableRightCell')
        _try(self.table_border, '공문식', True)
        # 첫 칸으로 돌아가서 머리행 색칠
        for _ in range(nr - 1):
            h.HAction.Run('TableUpperCell')
        h.HAction.Run('TableColBegin')
        _try(self._head_row, nc, True)


for _k, _v in list(vars(_Extra).items()):
    if callable(_v):
        setattr(Hwp, _k, _v)


# ---------------- 사진 표 · 머리말 보고자 ----------------
def pic_size(path):
    """그림 파일의 (가로, 세로) 픽셀 — PNG·JPEG·GIF·BMP, 모르면 None"""
    import struct
    try:
        with open(path, 'rb') as f:
            head = f.read(26)
            if head[:8] == b'\x89PNG\r\n\x1a\n':
                return struct.unpack('>II', head[16:24])
            if head[:6] in (b'GIF87a', b'GIF89a'):
                return struct.unpack('<HH', head[6:10])
            if head[:2] == b'BM':
                w, h = struct.unpack('<ii', head[18:26])
                return w, abs(h)
            if head[:2] == b'\xff\xd8':
                f.seek(2)
                while True:
                    b = f.read(1)
                    while b and b != b'\xff':
                        b = f.read(1)
                    while b == b'\xff':
                        b = f.read(1)
                    if not b:
                        return None
                    m = b[0]
                    if m in (0xD8, 0x01) or 0xD0 <= m <= 0xD7:
                        continue
                    ln = struct.unpack('>H', f.read(2))[0]
                    if 0xC0 <= m <= 0xCF and m not in (0xC4, 0xC8, 0xCC):
                        f.read(1)
                        h, w = struct.unpack('>HH', f.read(4))
                        return w, h
                    f.seek(ln - 2, 1)
    except Exception:
        return None
    return None


PHOTO_H = {'소': 40, '중': 55, '대': 75}           # 사진 칸 높이(mm)
PHOTO_LINE = {'위아래 진하게': '공문식', '점선': '점선 안쪽', '투명': '없음', '격자': '격자'}
BODY_W = 165                                        # 본문 폭(mm) 어림


def photo_fit(path, box_w, box_h):
    s = pic_size(path)
    if not s or not s[0] or not s[1]:
        return box_w, box_h
    r = s[0] / float(s[1])
    w, h = box_w, box_w / r
    if h > box_h:
        h, w = box_h, box_h * r
    return round(w, 1), round(h, 1)


LAYOUT_STYLE = {'box': dict(top=0.3, bottom=0.3, left=0.3, right=0.3),
                'seat': dict(top=0.4, bottom=0.4, left=0.4, right=0.4),
                'top': dict(top=0.5, bottom=0.5, left=0.5, right=0.5, fill=(242, 242, 242)),
                'dept': dict(top=0.3, bottom=0.3, left=0.3, right=0.3, fill=(219, 229, 241)),
                'gray': dict(top=0, bottom=0, left=0, right=0, fill=(191, 191, 191))}



_PL_BULLET = re.compile(r'^([\s\u3000]*(?:[□■◆◇○●◦ㅇ❍❏▪▶►•∙‧\-–·․※*]|\d{1,3}[.)]|[가-하][.)]|\(\d{1,2}\)|\([가-하]\)|[Ⅰ-Ⅻ]\.)\s+|[\s\u3000]*[①-⑳❶-❿]\s*)')
_PL_LABEL = re.compile(r'^([^:：\n]{1,12}?)\s*[:：]\s+')


def polish_prefix(text, label=True):
    """둘째 줄을 맞출 앞부분: '␣○␣' (+ 짧은 항목명 '일 시 : ')"""
    m = _PL_BULLET.match(text)
    if not m:
        return ''
    pre = m.group(1)
    if label:
        lm = _PL_LABEL.match(text[len(pre):])
        if lm and len(re.sub(r'\s', '', lm.group(1))) <= 6:
            pre += lm.group(0)
    return pre


def polish_width(measure, pre, face, size, bold):
    """앞부분 폭(pt): 이 PC의 실제 글꼴로, 없으면 한글 1칸·공백/영문 반 칸"""
    if measure:
        try:
            w = measure(face, size, bold, pre)
            if w and w > 0:
                return w
        except Exception:
            pass
    return sum(0.5 if (c in ' \t\u00a0-–·․*()' or c.isascii()) else 1.0 for c in pre) * size


TYPO_PAIRS = [('되요', '돼요'), ('됬', '됐'), ('몇일', '며칠'), ('금새', '금세'), ('어떻해', '어떻게'), ('역활', '역할'), ('일일히', '일일이'), ('틈틈히', '틈틈이'), ('깨끗히', '깨끗이'), ('곰곰히', '곰곰이'), ('꼼꼼이', '꼼꼼히'), ('설겆이', '설거지'), ('왠만', '웬만'), ('웬지', '왠지'), ('할껄', '할걸'), ('읍니다', '습니다'), ('있슴', '있음'), ('없슴', '없음'), ('했슴', '했음'), ('됨니다', '됩니다'), ('됬다', '됐다'), ('오랫만', '오랜만'), ('희안', '희한'), ('궁시렁', '구시렁'), ('내노라', '내로라'), ('재작년도', '재작년'), ('결제 올', '결재 올'), ('요컨데', '요컨대'), ('댓가', '대가'), ('갯수', '개수'), ('촛점', '초점'), ('나룻터', '나루터'), ('뒷편', '뒤편'), ('윗층', '위층'), ('윗쪽', '위쪽'), ('아랫층', '아래층'), ('안밖', '안팎'), ('짜집기', '짜깁기'), ('어의없', '어이없'), ('도데체', '도대체'), ('연애인', '연예인'), ('애띤', '앳된'), ('통채로', '통째로'), ('개최코자', '개최하고자'), ('추진코자', '추진하고자'), ('협조코자', '협조하고자')]


_TOC_LINE = re.compile(r'^(.*?[^\s.·…‥ㆍ\u2024\u2025\u2026\u00b7])(?:[ \u3000]*\t+|[ \u3000]*(?:[…‥\u2025\u2026]{2,}|[.·ㆍ\u2024\u00b7…‥\u2025\u2026]{3,})[ \u3000]*)[ \u3000\t]*(\d{1,4})?[ \u3000]*$')


def toc_norm(t):
    """비교용: 글머리·띄어쓰기·문장부호를 뺀 글 (영문은 소문자)"""
    t = re.sub(r'^[\s\u3000]*(?:[□■◆◇○●◦ㅇ❍❏▪▶►•∙‧\-–·※*]|[Ⅰ-Ⅻ]\.?|\d{1,3}[.)]|[가-하][.)])[\s\u3000]*', '', t)
    return re.sub(r'[^0-9A-Za-z가-힣一-龥]', '', t).lower()


_TOC_LAB = re.compile(r'^(붙임|별지|별첨|서식|참고|별표)(\d{1,3})')


def _bigr(s):
    return [s[i:i + 2] for i in range(len(s) - 1)] or [s]


def toc_dice(a, b):
    """두 글의 비슷한 정도 0~1 (두 글자씩 겹치는 비율)"""
    A, B = _bigr(a), _bigr(b)
    pool = list(B)
    hit = 0
    for x in A:
        if x in pool:
            pool.remove(x)
            hit += 1
    return 2 * hit / (len(A) + len(B))


def toc_score(t, n):
    """목차 제목 t 와 본문 글 n(둘 다 toc_norm) → 비슷하면 점수(>0), 아니면 0
    붙임 번호가 같으면 글자가 조금 달라도(학년도/년도) 찾음"""
    if not t or not n:
        return 0
    if n == t or (len(t) >= 4 and t in n and len(n) <= len(t) + 20) or (len(n) >= 6 and n in t and len(n) >= len(t) * 0.7):
        return 2
    lt, ln = _TOC_LAB.match(t), _TOC_LAB.match(n)
    if lt:
        if not ln or ln.group(0) != lt.group(0):
            return 0
        d = toc_dice(t[len(lt.group(0)):], n[len(ln.group(0)):]) if len(n) > len(ln.group(0)) + 1 else 0.5
        return 1 + d if d >= 0.3 else 0
    if len(t) >= 6:
        d = toc_dice(t, n[:len(t) + 20])
        return d if d >= 0.75 else 0
    return 0


def toc_find(entries, paras, hit=None):
    """entries: [(idx, 제목)], paras: [(idx, 글, 쪽)] (목차 뒤 문단) → {idx: 쪽 또는 None}
    hit 이 dict면 {목차 idx: (본문 idx, 점수)} 도 채움"""
    out = {}
    for i, title in entries:
        t = toc_norm(title)
        page = None
        if len(t) >= 2:
            best, bj = 0, None
            for j, txt, pg in paras:
                sc = toc_score(t, toc_norm(txt))
                if sc >= 2:
                    page, best, bj = pg, sc, j
                    break
                if sc > best:
                    best, page, bj = sc, pg, j
            if hit is not None and bj is not None:
                hit[i] = (bj, best)
        out[i] = page
    return out


_TOC_SKIP = re.compile(r'^[\s\u3000]*(?:[❍○●◦ㅇ•∙‧·\-–※*▶►]|\d{1,2}[.)]|[가-하][.)]|\(\d)')


def toc_missing(toc, P, last, hit, sig):
    """본문에 있는데 목차에 없는 제목 찾기. toc: [(idx, 제목, 쪽)], P: [(idx, 글, 쪽)], hit: {목차 idx: (본문 idx, 점수)},
    sig(본문 idx) → 모양 표시. 돌려줌: [(붙일 목차 idx, 제목, 쪽)] (목차에 있는 제목과 같은 모양인 문단만)"""
    good = {i: j for i, (j, sc) in hit.items() if sc >= 2}
    if not good:
        return []
    kinds = set(filter(None, (sig(j) for j in good.values())))
    used = set(j for j, _ in hit.values())
    norms = [toc_norm(t) for _, t, _ in toc]
    order = sorted(good.items(), key=lambda x: x[1])  # 본문 순서대로 (목차 idx, 본문 idx)
    out = []
    for j, txt, pg in P:
        if j <= last or j in used:
            continue
        t = txt.strip()
        n = toc_norm(t)
        if not (4 <= len(n) and len(t) <= 60) or _TOC_SKIP.match(t) or '\t' in t:
            continue
        if any(toc_score(x, n) for x in norms if x):
            continue
        if sig(j) not in kinds:
            continue
        prev = [ti for ti, bj in order if bj < j]
        anchor = prev[-1] if prev else None
        if anchor is None:
            continue
        out.append((anchor, t, pg, j))
    return out


class _More:
    def photo_table(self, items, cols=2, caption=True, line='위아래 진하게', size='중', had_block=False):
        """items: [(그림 경로, 설명)] → 사진 cols장씩 + (설명 줄) 표"""
        h = self.ok()
        if had_block:
            h.HAction.Run('Delete')
        n = len(items)
        prow = (n + cols - 1) // cols
        nr = prow * (2 if caption else 1)
        p = h.HParameterSet.HTableCreation
        h.HAction.GetDefault('TableCreate', p.HSet)
        p.Rows, p.Cols = nr, cols
        p.WidthType = 2
        p.HeightType = 0
        _try(setattr, p.TableProperties, 'TreatAsChar', 1)
        if not h.HAction.Execute('TableCreate', p.HSet):
            raise RuntimeError('표를 만들 수 없는 위치입니다')
        box_w, box_h = BODY_W / cols - 4, PHOTO_H.get(size, 55)
        order = []
        for r in range(prow):
            row = items[r * cols:(r + 1) * cols]
            order += [('pic', row[c] if c < len(row) else None) for c in range(cols)]
            if caption:
                order += [('cap', row[c] if c < len(row) else None) for c in range(cols)]
        for i, (kind, it) in enumerate(order):
            _try(self._align, True)
            if it:
                if kind == 'pic':
                    w, hh = photo_fit(it[0], box_w, box_h)
                    if not h.InsertPicture(it[0], True, 1, False, False, 0, w, hh):
                        self._insert('(그림을 넣지 못함)')
                    _try(h.HAction.Run, 'Cancel')
                elif it[1]:
                    _try(self._char, '맑은 고딕', 10, False)
                    self._insert(it[1])
            if i < len(order) - 1:
                h.HAction.Run('TableRightCell')
        _try(lambda: (self._in_table_block(True), h.HAction.Run('TableVAlignCenter'), h.HAction.Run('Cancel')))
        _try(self.table_border, PHOTO_LINE.get(line, '공문식'), True)
        _try(h.HAction.Run, 'Cancel')
        self._leave()
        return n

    # ----- 머리말 -----
    def header_edit(self):
        """머리말 편집으로 들어가기 (없으면 만들기)"""
        h = self.ok()
        p = h.HParameterSet.HHeaderFooter
        h.HAction.GetDefault('HeaderFooter', p.HSet)
        for k, v in (('Type', 0), ('HeaderFooterCtrlType', 0), ('ApplyPageType', 0), ('HeaderFooterStyle', 0)):
            _try(setattr, p, k, v)
            _try(p.HSet.SetItem, k, v)
        if not h.HAction.Execute('HeaderFooter', p.HSet):
            raise RuntimeError('머리말을 열지 못했습니다')

    def _header_clear(self):
        h = self.hwp
        for a in ('MoveListBegin', 'MoveSelListEnd', 'Delete'):
            _try(h.HAction.Run, a)

    def header_exit(self):
        h = self.ok()
        _try(h.HAction.Run, 'Cancel')
        _try(h.HAction.Run, 'CloseEx')

    def header_text(self, text, box=False):
        """머리말 오른쪽에 한 줄 (box면 네모 칸)"""
        h = self.ok()
        self.header_edit()
        self._header_clear()
        if box:
            self._header_table([[text]])
        else:
            ps = h.HParameterSet.HParaShape
            h.HAction.GetDefault('ParagraphShape', ps.HSet)
            ps.AlignType = 2   # 오른쪽
            h.HAction.Execute('ParagraphShape', ps.HSet)
            _try(self._char, '맑은 고딕', 11, True)
            self._insert(text)
        self.header_exit()

    def _header_table(self, rows, merge_first=False):
        h = self.hwp
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        ps.AlignType = 2
        h.HAction.Execute('ParagraphShape', ps.HSet)
        nr, nc = len(rows), max(len(r) for r in rows)
        p = h.HParameterSet.HTableCreation
        h.HAction.GetDefault('TableCreate', p.HSet)
        p.Rows, p.Cols = nr, nc
        p.WidthType = 0   # 내용에 맞춤
        p.HeightType = 0
        _try(setattr, p.TableProperties, 'TreatAsChar', 1)
        if not h.HAction.Execute('TableCreate', p.HSet):
            raise RuntimeError('머리말에 표를 만들지 못했습니다')
        cells = [c for r in rows for c in (r + [''] * (nc - len(r)))]
        for i, c in enumerate(cells):
            _try(self._char, '맑은 고딕', 10, False)
            if c:
                self._insert(c)
            if i < len(cells) - 1:
                h.HAction.Run('TableRightCell')
        _try(self.table_border, '격자', True)
        _try(lambda: (self._in_table_block(True), h.HAction.Run('TableVAlignCenter'), h.HAction.Run('Cancel')))
        if merge_first and nr > 1:
            for _ in range(nr - 1):
                h.HAction.Run('TableUpperCell')
            h.HAction.Run('TableColBegin')
            _try(h.HAction.Run, 'TableCellBlock')
            for _ in range(nr - 1):
                _try(h.HAction.Run, 'TableCellBlockExtend')
                _try(h.HAction.Run, 'TableLowerCell')
            _try(h.HAction.Run, 'TableMergeCell')
            _try(h.HAction.Run, 'Cancel')
        _try(self.cell_align, 'center', True)
        _try(h.HAction.Run, 'Cancel')
        self._leave()

    def header_table(self, rows, merge_first=False):
        self.ok()
        self.header_edit()
        self._header_clear()
        self._header_table(rows, merge_first)
        self.header_exit()

    def header_remove(self):
        self.ok()
        self.header_edit()
        self._header_clear()
        self.header_exit()

    def header_margin(self, top, head):
        """위쪽 여백·머리말 길이(mm)만 바꾸기"""
        h = self.ok()
        sd = h.HParameterSet.HSecDef
        h.HAction.GetDefault('PageSetup', sd.HSet)
        sd.PageDef.TopMargin = h.MiliToHwpUnit(top)
        sd.PageDef.HeaderLen = h.MiliToHwpUnit(head)
        _try(sd.HSet.SetItem, 'ApplyClass', 24)
        _try(sd.HSet.SetItem, 'ApplyTo', 3)
        if not h.HAction.Execute('PageSetup', sd.HSet):
            raise RuntimeError('여백을 바꾸지 못했습니다')


    # ----- 자간 사냥: 마지막 줄에 몇 글자만 넘어간 문단을 찾아 자간을 줄여 한 줄 당기기 -----
    def _ki(self):
        try:
            k = self.hwp.KeyIndicator()
            return int(k[3]), int(k[5])
        except Exception:
            return None

    def _para_lines(self):
        """지금 문단의 (줄 수, 마지막 줄 글자 수). 쪽을 넘는 문단은 None"""
        h = self.hwp
        h.HAction.Run('MoveParaBegin')
        a = self._ki()
        h.HAction.Run('MoveParaEnd')
        b = self._ki()
        if not a or not b or a[0] != b[0]:
            return None
        end = h.GetPos()[2]
        h.HAction.Run('MoveLineBegin')
        tail = end - h.GetPos()[2]
        return b[1] - a[1] + 1, tail

    def _sel_body(self):
        """지금 문단에서 글머리·이름표(□ ○ - ① 사업비 :) 뒤부터 끝까지 고르기 → 글머리 자간은 그대로 (줄 맞춤 유지)"""
        h = self.hwp
        h.HAction.Run('MoveParaBegin')
        lid, pi = h.GetPos()[0], h.GetPos()[1]
        h.HAction.Run('MoveSelParaEnd')
        t = (self.selected_text() or '').split('\n')[0].rstrip('\r')
        h.HAction.Run('Cancel')
        n = len(polish_prefix(t, True)) if t else 0
        if n >= len(t):
            n = 0
        h.SetPos(lid, pi, n)
        h.HAction.Run('MoveSelParaEnd')

    def _para_space(self, sp):
        h = self.hwp
        self._sel_body()
        self._cs(**{'Spacing' + k: sp for k in ('Hangul', 'Latin', 'Hanja', 'Japanese', 'Other', 'Symbol', 'User')})
        h.HAction.Run('Cancel')

    def _para_cur_space(self):
        h = self.hwp
        self._sel_body()
        cs = h.HParameterSet.HCharShape
        h.HAction.GetDefault('CharShape', cs.HSet)
        h.HAction.Run('Cancel')
        try:
            return int(cs.SpacingHangul)
        except Exception:
            return 0

    def tail_hunt(self, tail_max=5, limit=-10, whole=None):
        """넘어간 줄을 자간을 1%씩 줄여(최대 limit%) 한 줄 당김. 글머리·이름표는 자간을 건드리지 않음.
        tail_max: 마지막 줄이 이 글자 이하인 문단만 (99 이상 = 영주시 업무서식: 줄어들 수 있으면 모두 한 줄로)
        블록이 있으면 그 안의 문단만, 없으면 문서 본문 전체 (표 뒤 문단도). 돌려줌: (고친 문단, 못 고친 문단, 살펴본 문단)"""
        h = self.ok()
        rng = None
        if whole is not True and (self.selected_text() or '').strip():
            try:
                r = h.GetSelectedPos()
                if r[0] and r[1] == r[4]:
                    rng = (r[1], min(r[2], r[5]), max(r[2], r[5]))
            except Exception:
                rng = None
        h.HAction.Run('Cancel')
        lid, p0, p1 = (rng[0], rng[1], rng[2]) if rng else (0, 0, 10 ** 6)
        fixed = failed = seen = 0
        anyt = tail_max >= 99
        for pi in range(p0, min(p1 + 1, p0 + 20000)):
            if not h.SetPos(lid, pi, 0):
                break
            q = h.GetPos()
            if q[0] != lid or q[1] != pi:
                break
            info = self._para_lines()
            if info and info[0] >= 2 and 0 < info[1] and (anyt or info[1] <= tail_max):
                seen += 1
                n0, cur = info[0], self._para_cur_space()
                ok = False
                sp = cur
                while sp > limit:
                    sp -= 1
                    self._para_space(sp)
                    i2 = self._para_lines()
                    if i2 and i2[0] < n0:
                        ok = True
                        break
                if ok:
                    fixed += 1
                else:
                    self._para_space(cur)
                    failed += 1
        return fixed, failed, seen


    def _page(self):
        try:
            return int(self.hwp.KeyIndicator()[3])
        except Exception:
            return None

    def _page_of(self, lid, pi, end=False):
        h = self.hwp
        if not h.SetPos(lid, pi, 0):
            return None
        if end:
            h.HAction.Run('MoveParaEnd')
        return self._page()

    def fit_page(self):
        """드래그한 부분(없으면 지금 쪽 + 다음 쪽)을 한 쪽에 들어가게: 줄간격 → 글자 크기 → 자간 순으로 조금씩 줄임.
        안 들어가면 원래대로 되돌림. 돌려줌: (성공, 한 일 목록, 시작 쪽)"""
        h = self.ok()
        sel = self._sel_paras()
        h.HAction.Run('Cancel')
        if sel:
            lid, p0, p1 = sel
        else:
            lid, cur = h.GetPos()[0], h.GetPos()[1]
            P = self._page()
            if P is None:
                raise RuntimeError('쪽 번호를 읽지 못했습니다. 한 쪽에 넣을 부분을 드래그하고 눌러 주세요.')
            p0 = cur
            while p0 > 0 and self._page_of(lid, p0 - 1, True) == P:
                p0 -= 1
            p1 = cur
            for _ in range(400):
                pg = self._page_of(lid, p1 + 1)
                q = h.GetPos()
                if pg is None or q[0] != lid or q[1] != p1 + 1 or pg > P + 1:
                    break
                p1 += 1
        P0 = self._page_of(lid, p0)

        def fits():
            return self._page_of(lid, p1, True) == P0

        def sel_all():
            h.SetPos(lid, p1, 0)
            h.HAction.Run('MoveParaEnd')
            e = h.GetPos()[2]
            if lid == 0:
                h.SelectText(p0, 0, p1, e)
            else:
                h.SetPos(lid, p0, 0)
                h.HAction.Run('MoveListBegin')
                h.HAction.Run('MoveSelListEnd')

        if fits():
            return True, [], P0
        plan = [('ParagraphShapeDecreaseLineSpacing', '줄간격 −10%')] * 3 + \
               [('CharShapeHeightDecrease', '글자 −1pt'), ('ParagraphShapeDecreaseLineSpacing', '줄간격 −10%'),
                ('CharShapeSpacingDecrease', '자간 −1%'), ('CharShapeSpacingDecrease', '자간 −1%'),
                ('CharShapeHeightDecrease', '글자 −1pt')]
        done, n = [], 0
        for act, label in plan:
            sel_all()
            if h.HAction.Run(act):
                n += 1
                done.append(label)
            h.HAction.Run('Cancel')
            if fits():
                return True, done, P0
        for _ in range(n):
            h.HAction.Run('Undo')
        return False, done, P0

    # ----- 표정리 All In One: 엑셀에서 붙여 온 표를 공문식으로 한 번에 -----
    def _body_w(self):
        h = self.hwp
        try:
            sd = h.HParameterSet.HSecDef
            h.HAction.GetDefault('PageSetup', sd.HSet)
            d = sd.PageDef
            w = int(d.PaperWidth) - int(d.LeftMargin) - int(d.RightMargin) - int(d.GutterLen)
            if w > h.MiliToHwpUnit(50):
                return w
        except Exception:
            pass
        return h.MiliToHwpUnit(BODY_W)

    def table_aio(self, face='맑은 고딕'):
        """커서가 있는 표: 칸 글 앞뒤·겹친 공백 정리, 배경·글자색·형광 지움, 맑은 고딕·가운데·세로 가운데,
        공문식 테두리 + 첫 줄 하늘색·진하게, 표 너비를 본문 폭에 맞춤. 돌려줌: (줄, 칸, 고친 칸)"""
        h = self.ok()
        self._in_table_block(True)
        cells = self.block_cells()
        nrow = len(cells)
        ncol = max((len(r) for r in cells), default=0)
        if not nrow or not ncol:
            raise RuntimeError('커서를 표 안에 두고 눌러 주세요.')
        fixed = 0
        for row in cells:
            for lid, t in row:
                c = '\n'.join(x for x in (re.sub(r'[ \t\u00a0\u3000]+', ' ', y).strip() for y in t.split('\n')) if x)
                if c != t:
                    h.SetPos(lid, 0, 0)
                    h.HAction.Run('MoveListBegin')
                    h.HAction.Run('MoveSelListEnd')
                    h.HAction.Run('Delete')
                    if c:
                        self._insert(c.replace('\n', '\r\n'))
                    fixed += 1
        first = cells[0][0][0]
        h.SetPos(first, 0, 0)
        self._in_table_block(True)
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        self._set(p.FillAttr, 'type', h.BrushType('NullBrush'))
        self._set(p.FillAttr, 'WindowsBrush', 0)
        h.HAction.Execute('CellBorderFill', p.HSet)
        cs = h.HParameterSet.HCharShape
        h.HAction.GetDefault('CharShape', cs.HSet)
        for k in ('Hangul', 'Latin', 'Hanja', 'Japanese', 'Other', 'Symbol', 'User'):
            _try(setattr, cs, 'FaceName' + k, face)
            _try(setattr, cs, 'FontType' + k, 1)
            _try(setattr, cs, 'Spacing' + k, 0)
            _try(setattr, cs, 'Ratio' + k, 100)
        for k, v in (('Bold', 0), ('Italic', 0), ('UnderlineType', 0), ('StrikeOutType', 0),
                     ('TextColor', 0), ('ShadeColor', 0xFFFFFFFF)):
            _try(setattr, cs, k, v)
        h.HAction.Execute('CharShape', cs.HSet)
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        for k, v in (('AlignType', 3), ('Indentation', 0), ('LeftMargin', 0), ('RightMargin', 0),
                     ('PrevSpacing', 0), ('NextSpacing', 0)):
            _try(setattr, ps, k, v)
        h.HAction.Execute('ParagraphShape', ps.HSet)
        h.HAction.Run('TableVAlignCenter')
        h.HAction.Run('Cancel')
        h.SetPos(first, 0, 0)
        _try(self.table_border, '공문식', True)
        h.SetPos(first, 0, 0)
        _try(self._head_row, ncol, True)
        if all(len(r) == ncol for r in cells):
            h.SetPos(first, 0, 0)
            try:
                self._in_table_block(True)
                self._cell_w(self._body_w() // ncol - h.MiliToHwpUnit(0.5))
            except Exception:
                pass
            h.HAction.Run('Cancel')
        h.SetPos(first, 0, 0)
        return nrow, ncol, fixed


    # ----- 칸 배치 표 (빈 조직도·회의실 배치도) -----
    def _first_cell(self, nrows):
        h = self.hwp
        for _ in range(nrows):
            h.HAction.Run('TableUpperCell')
        h.HAction.Run('TableColBegin')

    def layout_table(self, rows, size=9):
        """rows: [[(글, 모양, 칸수)]] (줄마다 칸수 합이 같아야 함). 선 없는 표에 상자만 그려 배치도 만들기"""
        h = self.ok()
        nr, nc = len(rows), sum(w for *_, w in rows[0])
        p = h.HParameterSet.HTableCreation
        h.HAction.GetDefault('TableCreate', p.HSet)
        p.Rows, p.Cols = nr, nc
        p.WidthType = 2
        p.HeightType = 0
        _try(setattr, p.TableProperties, 'TreatAsChar', 1)
        if not h.HAction.Execute('TableCreate', p.HSet):
            raise RuntimeError('표를 만들 수 없는 위치입니다 (빈 줄에서 눌러 주세요)')
        _try(self.table_border, '없음', True)
        # 글자 작게·가운데
        _try(lambda: (self._in_table_block(True), self._cs(Height=size * 100), h.HAction.Run('Cancel')))
        _try(self.cell_align, 'center', True)
        _try(lambda: (self._in_table_block(True), h.HAction.Run('TableVAlignCenter'), h.HAction.Run('Cancel')))
        h.HAction.Run('Cancel')
        # 합치기: 줄마다 오른쪽 묶음부터
        for r, row in enumerate(rows):
            starts, c = [], 0
            for t, st, w in row:
                if w > 1:
                    starts.append((c, w))
                c += w
            for c, w in reversed(starts):
                self._first_cell(nr)
                for _ in range(r):
                    h.HAction.Run('TableLowerCell')
                h.HAction.Run('TableColBegin')
                for _ in range(c):
                    h.HAction.Run('TableRightCell')
                h.HAction.Run('TableCellBlock')
                h.HAction.Run('TableCellBlockExtend')
                for _ in range(w - 1):
                    h.HAction.Run('TableRightCell')
                _try(h.HAction.Run, 'TableMergeCell')
                h.HAction.Run('Cancel')
        # 글·상자
        self._first_cell(nr)
        cells = [x for row in rows for x in row]
        for i, (t, st, w) in enumerate(cells):
            if st in LAYOUT_STYLE:
                _try(lambda: self._cell(**LAYOUT_STYLE[st]))
            if t:
                self._insert(t.replace('\n', '\r\n'))
                if st == 'top':
                    h.HAction.Run('MoveListBegin')
                    h.HAction.Run('MoveSelListEnd')
                    _try(lambda: self._cs(Bold=1))
                    h.HAction.Run('Cancel')
            if i < len(cells) - 1:
                h.HAction.Run('TableRightCell')
        self._leave()


    # ----- 조직도 그리기 판 (투명 격자표에 칸 합치기·선·색) -----
    def grid_table(self, cols=14, rows=12):
        """커서 자리에 선 없는(투명) 격자표: 칸을 드래그해 합치고 선을 그어 조직도를 그림"""
        h = self.ok()
        p = h.HParameterSet.HTableCreation
        h.HAction.GetDefault('TableCreate', p.HSet)
        p.Rows, p.Cols, p.WidthType, p.HeightType = rows, cols, 2, 0
        _try(setattr, p.TableProperties, 'TreatAsChar', 1)
        if not h.HAction.Execute('TableCreate', p.HSet):
            raise RuntimeError('표를 만들 수 없는 위치입니다')
        h.HAction.Run('TableCellBlock')
        h.HAction.Run('TableCellBlockExtend')
        h.HAction.Run('TableCellBlockExtend')
        b = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', b.HSet)
        for k in ('Top', 'Bottom', 'Left', 'Right', 'Horz', 'Vert'):
            self._line(b, k, 0)
        h.HAction.Execute('CellBorderFill', b.HSet)
        _try(lambda: self._char('맑은 고딕', 9, False))
        _try(lambda: self._align_center_block())
        h.HAction.Run('Cancel')

    def _align_center_block(self):
        h = self.hwp
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        ps.AlignType = 3  # 가운데
        h.HAction.Execute('ParagraphShape', ps.HSet)

    def side_lines(self, sides, width=0.5, kind='Solid'):
        """드래그한 칸 묶음의 바깥 쪽 sides('TBLR' 중 글자)에 선 긋기. kind='None'이면 지우기"""
        h = self.ok()
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        names = {'T': 'Top', 'B': 'Bottom', 'L': 'Left', 'R': 'Right', 'H': 'Horz', 'V': 'Vert'}
        for ch in sides:
            n = names[ch]
            for t, wd, c in (('BorderType' + n, 'BorderWidth' + n, 'BorderColor' + n),
                             ('Type' + n, 'Width' + n, 'Color' + n)):
                self._set(p, t, h.HwpLineType(kind))
                if kind != 'None':
                    self._set(p, wd, h.HwpLineWidth('%smm' % width))
                    self._set(p, c, h.RGBColor(0, 0, 0))
        ok = h.HAction.Execute('CellBorderFill', p.HSet)
        h.HAction.Run('Cancel')
        if not ok:
            raise RuntimeError('표 안에서 칸을 드래그한 뒤 눌러 주세요.')

    def block_fill(self, rgb):
        """드래그한 칸(없으면 지금 칸) 배경색. rgb=None 이면 배경 지우기"""
        h = self.ok()
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        f = p.FillAttr
        if rgb:
            self._set(f, 'type', h.BrushType('NullBrush|WinBrush'))
            self._set(f, 'WinBrushFaceColor', h.RGBColor(*rgb))
            self._set(f, 'WinBrushHatchColor', h.RGBColor(153, 153, 153))
            self._set(f, 'WinBrushFaceStyle', h.HatchStyle('None'))
            self._set(f, 'WindowsBrush', 1)
        else:
            self._set(f, 'type', h.BrushType('NullBrush'))
            self._set(f, 'WindowsBrush', 0)
        ok = h.HAction.Execute('CellBorderFill', p.HSet)
        h.HAction.Run('Cancel')
        if not ok:
            raise RuntimeError('표 안에서 칸을 드래그한 뒤 눌러 주세요.')

    def org_level(self, kind):
        """드래그한 칸을 합쳐 직급 상자로: 장관·차관·실·국·과 (색·굵기·가운데)"""
        h = self.ok()
        fill, fg, bold = ORG_LEVEL[kind]
        _try(lambda: h.HAction.Run('TableMergeCell'))
        h.HAction.Run('TableCellBlock')
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        for k in ('Top', 'Bottom', 'Left', 'Right'):
            self._line(p, k, 0.4)
        f = p.FillAttr
        if fill:
            self._set(f, 'type', h.BrushType('NullBrush|WinBrush'))
            self._set(f, 'WinBrushFaceColor', h.RGBColor(*fill))
            self._set(f, 'WinBrushHatchColor', h.RGBColor(153, 153, 153))
            self._set(f, 'WinBrushFaceStyle', h.HatchStyle('None'))
            self._set(f, 'WindowsBrush', 1)
        else:
            self._set(f, 'type', h.BrushType('NullBrush'))
            self._set(f, 'WindowsBrush', 0)
        h.HAction.Execute('CellBorderFill', p.HSet)
        _try(lambda: self._cs(Bold=1 if bold else 0, TextColor=h.RGBColor(*fg)))
        _try(lambda: self._align_center_block())
        _try(lambda: self.cell_valign('center'))
        h.HAction.Run('Cancel')

    def unit_line(self, text='(단위: 원)'):
        """표 위 빈 줄에 오른쪽 정렬 단위 글 (예: (단위: 원))"""
        h = self.ok()
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        ps.AlignType = 2  # 오른쪽
        ps.Indentation = 0
        h.HAction.Execute('ParagraphShape', ps.HSet)
        _try(lambda: self._char('맑은 고딕', 10, False))
        self._insert(text)

    # ----- 문서 취합: 부서 파일을 새 문서 하나로 (지금 문서 쪽 설정·여백 기준) -----
    def insert_file(self, path):
        h = self.ok()
        p = h.HParameterSet.HInsertFile
        h.HAction.GetDefault('InsertFile', p.HSet)
        p.FileName = path
        _try(setattr, p, 'KeepSection', 0)   # 부서 파일의 용지·여백은 버리고 취합 문서 것으로
        _try(setattr, p, 'KeepCharshape', 1)
        _try(setattr, p, 'KeepParashape', 1)
        _try(setattr, p, 'KeepStyle', 0)
        if not h.HAction.Execute('InsertFile', p.HSet):
            raise RuntimeError('파일을 넣지 못했습니다: %s' % os.path.basename(path))

    def merge_docs(self, items, title='', head=True, page_break=True, roman=True):
        """items: [(파일 경로, 부서명)] → 새 문서에 차례로. 돌려줌: (넣은 수, [못 넣은 파일])"""
        h = self.ok()
        self.new_doc()
        h = self.hwp
        if title:
            _try(lambda: self.title_box(title, False, True))
            h.HAction.Run('MoveDocEnd')
        done, bad = 0, []
        nums = 'ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ'
        for i, (path, dept) in enumerate(items):
            h.HAction.Run('MoveDocEnd')
            if done and page_break:
                h.HAction.Run('BreakPage')
            if head:
                n = (nums[i] if roman and i < len(nums) else str(i + 1)) + '. '
                _try(lambda: self._char('HY헤드라인M', 15, False))
                self._insert(n + dept)
                h.HAction.Run('BreakPara')
                _try(lambda: self._char('휴먼명조', 15, False))
            try:
                self.insert_file(path)
                done += 1
            except Exception:
                bad.append(os.path.basename(path))
        h.HAction.Run('MoveDocBegin')
        return done, bad

    def unify_spacing(self):
        """문서 전체 자간 0%, 장평 100% (부서마다 다르게 줄여 둔 글자 간격 되돌리기)"""
        h = self.ok()
        h.HAction.Run('SelectAll')
        cs = h.HParameterSet.HCharShape
        h.HAction.GetDefault('CharShape', cs.HSet)
        for k in ('Hangul', 'Latin', 'Hanja', 'Japanese', 'Other', 'Symbol', 'User'):
            _try(setattr, cs, 'Spacing' + k, 0)
            _try(setattr, cs, 'Ratio' + k, 100)
        h.HAction.Execute('CharShape', cs.HSet)
        h.HAction.Run('Cancel')
        h.HAction.Run('MoveDocBegin')

    # ----- 서식 점검: 문서 본문 문단마다 글자모양·문단모양·스타일·쪽모양을 세어 서로 다른 것 찾기 -----
    def inspect_formats(self, limit=3000):
        """돌려줌: {항목: {값: [문단 수, 처음 나온 쪽]}} (본문만, 빈 문단 제외)"""
        h = self.ok()
        h.HAction.Run('Cancel')
        h.HAction.Run('MoveDocBegin')
        lid = h.GetPos()[0]
        out = {}
        mm = lambda v: round(int(v) / 283.465)

        def add(k, v, pg):
            d = out.setdefault(k, {})
            if v in d:
                d[v][0] += 1
            else:
                d[v] = [1, pg]
        for _ in range(limit):
            p = h.GetPos()
            if p[0] != lid:
                break
            h.HAction.Run('MoveParaEnd')
            empty = h.GetPos()[2] == 0
            h.HAction.Run('MoveParaBegin')
            if not empty:
                k = self._ki()
                pg = k[0] if k else 0
                try:
                    cs = h.HParameterSet.HCharShape
                    h.HAction.GetDefault('CharShape', cs.HSet)
                    add('글꼴', str(cs.FaceNameHangul), pg)
                    add('글자 크기', '%gpt' % (int(cs.Height) / 100), pg)
                    add('자간', '%d%%' % int(cs.SpacingHangul), pg)
                    add('장평', '%d%%' % int(cs.RatioHangul), pg)
                except Exception:
                    pass
                try:
                    ps = h.HParameterSet.HParaShape
                    h.HAction.GetDefault('ParagraphShape', ps.HSet)
                    add('줄 간격', '%d%%' % int(ps.LineSpacing) if int(getattr(ps, 'LineSpacingType', 0)) == 0 else '%s(고정)' % ps.LineSpacing, pg)
                    add('문단 위·아래 간격', '%g/%gpt' % (int(ps.PrevSpacing) / 200, int(ps.NextSpacing) / 200), pg)
                    add('정렬', {0: '양쪽', 1: '왼쪽', 2: '오른쪽', 3: '가운데', 4: '배분', 5: '나눔'}.get(int(ps.AlignType), str(ps.AlignType)), pg)
                except Exception:
                    pass
                try:
                    st = h.HParameterSet.HStyle
                    h.HAction.GetDefault('Style', st.HSet)
                    add('스타일', (['바탕글', '본문', '개요 1', '개요 2', '개요 3', '개요 4', '개요 5', '개요 6', '개요 7'] + [''] * 99)[int(st.Apply)] or '%d번' % int(st.Apply), pg)
                except Exception:
                    pass
                try:
                    sd = h.HParameterSet.HSecDef
                    h.HAction.GetDefault('PageSetup', sd.HSet)
                    d = sd.PageDef
                    add('여백(위·아래·왼·오른 mm)', '%d·%d·%d·%d' % (mm(d.TopMargin), mm(d.BottomMargin), mm(d.LeftMargin), mm(d.RightMargin)), pg)
                    add('용지', '%d×%dmm%s' % (mm(d.PaperWidth), mm(d.PaperHeight), ' 가로' if int(getattr(d, 'Landscape', 0)) else ''), pg)
                except Exception:
                    pass
            before = h.GetPos()[1]
            h.HAction.Run('MoveNextParaBegin')
            q = h.GetPos()
            if q[0] != lid or q[1] <= before:
                break
        h.HAction.Run('MoveDocBegin')
        return out

    def line_spacing_all(self, pct=160):
        """문서 본문 전체 줄 간격을 pct% 로 (표 안은 그대로 두려면 표 밖에서만 쓰세요)"""
        h = self.ok()
        h.HAction.Run('SelectAll')
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        _try(setattr, ps, 'LineSpacingType', 0)
        ps.LineSpacing = pct
        h.HAction.Execute('ParagraphShape', ps.HSet)
        h.HAction.Run('Cancel')
        h.HAction.Run('MoveDocBegin')

    # ----- 문단 다듬기: 정렬·어절·내어쓰기(항목 자동 맞춤)·줄간격을 문서 본문 문단마다 -----
    def fix_typos(self, pairs=None):
        """문서 전체에서 자주 틀리는 말 바꾸기 (한글 '모두 바꾸기'). 돌려줌: 바꾼 낱말 종류 수"""
        h = self.ok()
        n = 0
        for old, new in pairs or TYPO_PAIRS:
            h.HAction.Run('Cancel')
            h.HAction.Run('MoveDocBegin')
            fr = h.HParameterSet.HFindReplace
            h.HAction.GetDefault('AllReplace', fr.HSet)
            fr.FindString = old
            fr.ReplaceString = new
            for k, v in (('IgnoreMessage', 1), ('Direction', 0), ('FindRegExp', 0), ('MatchCase', 0), ('WholeWordOnly', 0), ('ReplaceMode', 1)):
                _try(setattr, fr, k, v)
            try:
                if h.HAction.Execute('AllReplace', fr.HSet):
                    n += 1
            except Exception:
                pass
        h.HAction.Run('MoveDocBegin')
        return n

    def _body_paras(self, limit=20000):
        """본문 문단: [(문단 번호, 글, 인쇄 쪽 번호)]"""
        h = self.ok()
        h.HAction.Run('Cancel')
        out = []
        for pi in range(limit):
            if not h.SetPos(0, pi, 0):
                break
            q = h.GetPos()
            if q[0] != 0 or q[1] != pi:
                break
            k = self._ki()
            h.HAction.Run('MoveSelParaEnd')
            t = (self.selected_text() or '').split('\n')[0]
            h.HAction.Run('Cancel')
            out.append((pi, t, k[0] if k else 0))
        return out

    def _find_page(self, title, after_para):
        """표·글상자 안까지 찾기(한글 찾기 기능): 목차 뒤에서 제목이 있는 쪽"""
        h = self.ok()
        t = toc_norm(title)
        lab = _TOC_LAB.match(t)
        words = sorted(re.findall(r'[0-9A-Za-z가-힣]{2,}', re.sub(r'^[\s\u3000]*\S[\s\u3000]+', '', title)), key=len, reverse=True)
        if lab:
            words = [lab.group(0)]
        if not words:
            return None
        best, page = 0, None
        h.HAction.Run('Cancel')
        h.SetPos(0, after_para + 1, 0)
        for _ in range(30):
            fr = h.HParameterSet.HFindReplace
            h.HAction.GetDefault('ForwardFind', fr.HSet)
            fr.FindString = words[0]
            for k, v in (('IgnoreMessage', 1), ('Direction', 0), ('FindRegExp', 0), ('MatchCase', 0)):
                _try(setattr, fr, k, v)
            if not h.HAction.Execute('ForwardFind', fr.HSet):
                break
            pos = h.GetPos()
            if pos[0] == 0 and pos[1] <= after_para:
                break  # 처음으로 돌아옴
            k = self._ki()
            h.HAction.Run('Cancel')
            h.HAction.Run('MoveParaBegin')
            h.HAction.Run('MoveSelParaEnd')
            n = toc_norm((self.selected_text() or '').split('\n')[0])
            h.HAction.Run('Cancel')
            h.SetPos(*pos)
            sc = 2 if n and (t in n or n in t) else toc_score(t, n)
            if sc >= 2:
                return k[0] if k else None
            if sc > best:
                best, page = sc, (k[0] if k else None)
        return page

    def toc_pages(self, add_missing=True):
        """목차(제목 …… 쪽) 줄의 쪽 번호를 실제 제목이 있는 쪽으로 고침. add_missing: 목차에 없는 새 제목도 넣기.
        돌려줌: (고친 수, 목차 줄 수, [(제목, 옛 쪽, 새 쪽 또는 None)])"""
        h = self.ok()
        P = self._body_paras()
        toc = [(i, m.group(1), m.group(2) or '') for i, t, _ in P for m in [_TOC_LINE.match(t.rstrip('\r'))] if m and toc_norm(m.group(1))]
        if not toc:
            raise RuntimeError('목차 줄(제목 …… 쪽 번호)을 찾지 못했습니다. 제목과 쪽 번호 사이에 점선(탭) 또는 …… 이 있어야 합니다.')
        last = toc[-1][0]
        hit = {}
        found = toc_find([(i, t) for i, t, _ in toc], [(i, t, pg) for i, t, pg in P if i > last], hit)
        for i, t, _ in toc:
            if found[i] is None and not re.match(r'^[\s\u3000]*[Ⅰ-Ⅻ]', t):
                found[i] = _try_val(self._find_page, t, last)
        # 소제목 다시 (찾기로 채워진 뒤)
        keys = [i for i, _, _ in toc]
        for k, i in enumerate(keys):
            if found[i] is None:
                found[i] = next((found[x] for x in keys[k + 1:] if found[x] is not None), None) \
                    if re.match(r'^[\s\u3000]*[Ⅰ-Ⅻ]', dict((a, b) for a, b, _ in toc)[i]) else None
        n = 0
        rep = []
        for i, t, old in toc:
            new = found[i]
            rep.append((t.strip(), old, new))
            if new is None or str(new) == old:
                continue
            h.HAction.Run('Cancel')
            h.SetPos(0, i, 0)
            h.HAction.Run('MoveParaEnd')
            if old:
                for _ in range(len(old)):
                    h.HAction.Run('MoveSelLeft')
                if (self.selected_text() or '').strip() != old:
                    h.HAction.Run('Cancel')
                    continue
                h.HAction.Run('Delete')
            self._insert(str(new))
            n += 1
        # 본문에 새로 넣은 제목이 목차에 없으면: 바로 위 제목의 목차 줄을 복사해 그 아래에 넣고 글·쪽만 바꿈
        add = _try_val(toc_missing, toc, P, last, hit, self._para_sig) if add_missing else None
        added = 0
        if add:
            titles = dict((i, t) for i, t, _ in toc)
            olds = dict((i, o) for i, _, o in toc)
            # 같은 목차 줄 아래 여러 개면 본문 순서대로 보이게: 아래(뒤) 것부터 넣음 (목차 줄 번호가 안 밀림)
            for anchor, title, pg, _j in sorted(add, key=lambda x: (x[0], x[3]), reverse=True):
                num = found.get(anchor)
                num = str(num) if num is not None else olds[anchor]
                if _try_val(self._toc_clone, anchor, titles[anchor].strip(), num, title, pg):
                    added += 1
                    rep.append((title, '＋', pg))
        n += added
        h.HAction.Run('Cancel')
        h.SetPos(0, toc[0][0], 0)
        return n, len(toc), rep

    def para_gaps(self, gaps, kill_blank=True, level_of=None):
        """문단 간격 맞추기: 글머리 종류마다 문단 위 간격을 같게(gaps={단계: pt}), 띄우려고 넣은 빈 줄(1~2줄)은 지우고
        그만큼 다음 문단 위 간격으로. 드래그하면 그 부분만, 아니면 본문 전체. 돌려줌: (간격 맞춘 문단, 지운 빈 줄)"""
        h = self.ok()
        sel = self._sel_paras()
        h.HAction.Run('Cancel')
        lid, p0, p1 = sel if sel else (0, 0, 20000)
        info = []  # (문단 번호, 글, 비었나)
        for pi in range(p0, p1 + 1):
            if not h.SetPos(lid, pi, 0) or tuple(h.GetPos()[:2]) != (lid, pi):
                break
            h.HAction.Run('MoveSelParaEnd')
            t = (self.selected_text() or '').split('\n')[0].rstrip('\r')
            h.HAction.Run('Cancel')
            h.HAction.Run('MoveParaEnd')
            info.append((pi, t, not t.strip() and h.GetPos()[2] == 0))  # 그림·표가 든 문단은 빈 줄 아님
        lv = {}
        for k, (pi, t, empty) in enumerate(info):
            if empty:
                continue
            v = level_of(t) if level_of else None
            if v is None and t.lstrip()[:1] in '\uf09f\uf0a7•∙▪':
                v = 3  # 기호 글꼴의 • 줄
            lead = len(t) - len(t.lstrip(' \u3000'))
            if v is None and lead <= 1 and len(t.strip()) <= 60:  # □ 가 그림인 제목: 바로 다음 글이 ○ 줄이면 □ 단계로
                nx = next((x for x in info[k + 1:] if not x[2]), None)
                if nx and level_of and level_of(nx[1]) == 2 and not t.strip().endswith(('.', '다')):
                    v = 1
            lv[pi] = v
        ops = []  # 아래에서 위로: (문단, pt, 지울 빈 줄 목록)
        k = 0
        while k < len(info):
            pi, t, empty = info[k]
            if empty:
                k += 1
                continue
            j = k - 1
            blanks = []
            while j >= 0 and info[j][2]:
                blanks.append(info[j][0])
                j -= 1
            prev_text = j >= 0
            v = lv.get(pi)
            pt = gaps.get(v) if v is not None else None
            rm = []
            if kill_blank and blanks and len(blanks) <= 2 and prev_text and (v is not None or lv.get(info[j][0]) is not None):
                rm = blanks
                pt = max(pt or 0, gaps.get('blank', 8) * len(blanks))
            if pt is not None and k > 0:
                ops.append((pi, pt, rm))
            k += 1
        fixed = removed = 0
        for pi, pt, rm in reversed(ops):
            h.SetPos(lid, pi, 0)
            try:
                ps = h.HParameterSet.HParaShape
                h.HAction.GetDefault('ParagraphShape', ps.HSet)
                if int(ps.PrevSpacing) != int(pt * 100):
                    ps.PrevSpacing = int(pt * 100)
                    h.HAction.Execute('ParagraphShape', ps.HSet)
                    fixed += 1
            except Exception:
                pass
            for b in sorted(rm, reverse=True):  # 빈 줄: 그 앞 문단 끝에서 Delete → 빈 줄만 사라지고 앞 문단 모양 유지
                if h.SetPos(lid, b - 1, 0):
                    h.HAction.Run('MoveParaEnd')
                    h.HAction.Run('Delete')
                    removed += 1
        h.HAction.Run('Cancel')
        return fixed, removed

    def _para_sig(self, pi):
        """문단 모양 표시: (왼쪽 여백, 들여쓰기, 정렬, 끝 글자 크기·굵기·색·글꼴)"""
        h = self.hwp
        if not h.SetPos(0, pi, 0):
            return None
        out = []
        try:
            ps = h.HParameterSet.HParaShape
            h.HAction.GetDefault('ParagraphShape', ps.HSet)
            out += [ps.LeftMargin, ps.Indentation, ps.AlignType]
        except Exception:
            pass
        h.HAction.Run('MoveParaEnd')
        try:
            cs = h.HParameterSet.HCharShape
            h.HAction.GetDefault('CharShape', cs.HSet)
            out += [cs.Height, cs.Bold, cs.TextColor, cs.FaceNameHangul]
        except Exception:
            pass
        return tuple(out) or None

    def _toc_clone(self, anchor, old_title, num, title, pg):
        """목차 줄(anchor)을 복사해 바로 아래에 붙이고, 제목·쪽 번호만 바꿈"""
        h = self.hwp
        h.HAction.Run('Cancel')
        h.SetPos(0, anchor, 0)
        h.HAction.Run('MoveParaBegin')
        h.HAction.Run('MoveSelParaEnd')
        if not h.HAction.Run('Copy'):
            return False
        h.HAction.Run('Cancel')
        h.HAction.Run('MoveParaEnd')
        h.HAction.Run('BreakPara')
        if not h.HAction.Run('Paste'):
            h.HAction.Run('Undo')
            return False
        h.HAction.Run('MoveParaEnd')
        if num:
            for _ in range(len(num)):
                h.HAction.Run('MoveSelLeft')
            if (self.selected_text() or '').strip() == num:
                h.HAction.Run('Delete')
            else:
                h.HAction.Run('Cancel')
                h.HAction.Run('MoveParaEnd')
        self._insert(str(pg))
        # 쪽 번호 앞 → 점선 탭·빈칸 건너 → 제목 끝
        h.HAction.Run('MoveParaEnd')
        for _ in range(len(str(pg))):
            h.HAction.Run('MoveLeft')
        for _ in range(6):
            h.HAction.Run('MoveSelLeft')
            t = self.selected_text() or ''
            h.HAction.Run('Cancel')  # 커서는 왼쪽(옮긴 쪽)에 남음
            if t.strip():
                h.HAction.Run('MoveRight')
                break
        for _ in range(len(old_title)):
            h.HAction.Run('MoveSelLeft')
        if (self.selected_text() or '').strip() == old_title:
            h.HAction.Run('Delete')
            self._insert(title)
        else:
            h.HAction.Run('Cancel')
        return True

    # ----- 문서 검사: 오타·띄어쓰기·표기·자간 (열린 문서 본문, 또는 선택한 문단) -----
    def doc_check(self, limit=20000):
        """돌려줌: [dict(lid, para, page, cat, msg, idx, len, fix, orig, text)]"""
        import checker
        h = self.ok()
        sel = self._sel_paras()
        h.HAction.Run('Cancel')
        lid, p1, p2 = sel if sel else (0, 0, limit)
        out = []
        for pi in range(p1, p2 + 1):
            if not h.SetPos(lid, pi, 0) or tuple(h.GetPos()[:2]) != (lid, pi):
                break
            k = self._ki()
            h.HAction.Run('MoveSelParaEnd')
            t = (self.selected_text() or '').split('\n')[0]
            h.HAction.Run('Cancel')
            if not t.strip():
                continue
            pg = k[0] if k else 0
            for cat, msg, i, n, fix in checker.check(t):
                out.append(dict(lid=lid, para=pi, page=pg, cat=cat, msg=msg, idx=i, len=n, fix=fix, orig=t[i:i + n], text=t))
            try:
                h.SetPos(lid, pi, 0)
                cs = h.HParameterSet.HCharShape
                h.HAction.GetDefault('CharShape', cs.HSet)
                sp = int(cs.SpacingHangul)
                if sp <= -15 or sp >= 15:
                    out.append(dict(lid=lid, para=pi, page=pg, cat='자간', msg='자간이 너무 %s (%d%%)' % ('좁습니다' if sp < 0 else '넓습니다', sp),
                                    idx=0, len=0, fix=None, orig='', text=t))
            except Exception:
                pass
        h.SetPos(lid, p1, 0)
        return out, ('선택한 문단' if sel else '문서 전체')

    def _select_item(self, it):
        """검사 항목 글자를 선택 (표·그림이 앞에 있으면 위치가 8칸씩 밀리는 것까지 맞춰 봄)"""
        h = self.ok()
        for shift in (0, 8, 16, 24, 32):
            h.HAction.Run('Cancel')
            a = it['idx'] + shift
            try:
                h.SelectText(it['para'], a, it['para'], a + it['len'])
            except Exception:
                h.SetPos(it['lid'], it['para'], a)
                for _ in range(it['len']):
                    h.HAction.Run('MoveSelRight')
            if not it['len'] or (self.selected_text() or '') == it['orig']:
                return True
        h.HAction.Run('Cancel')
        h.SetPos(it['lid'], it['para'], it['idx'])
        return False

    def go_item(self, it):
        h = self.ok()
        h.HAction.Run('Cancel')
        h.SetPos(it['lid'], it['para'], 0)
        if it['len']:
            self._select_item(it)

    def fix_items(self, items):
        """고칠 말이 있는 항목 고치기 (같은 문단은 뒤에서부터). 고친 수"""
        h = self.ok()
        n = 0
        by = {}
        for it in items:
            if it.get('fix') is not None and it['len']:
                by.setdefault((it['lid'], it['para']), []).append(it)
        for key, its in by.items():
            last = 10 ** 9
            h.HAction.Run('Cancel')
            h.SetPos(key[0], key[1], 0)
            for it in sorted(its, key=lambda x: -x['idx']):
                if it['idx'] + it['len'] > last:
                    continue
                if not self._select_item(it):
                    continue
                h.HAction.Run('Delete')
                self._insert(it['fix'])
                last = it['idx']
                it['done'] = True
                n += 1
        h.HAction.Run('Cancel')
        return n

    def _sel_paras(self):
        """선택한 범위: (list, 첫 문단, 끝 문단). 선택이 없으면 None"""
        h = self.hwp
        try:
            s = h.CreateSet('ListParaPos')
            e = h.CreateSet('ListParaPos')
            if h.GetSelectedPosBySet(s, e):
                a, b = (int(s.Item('List')), int(s.Item('Para'))), (int(e.Item('List')), int(e.Item('Para')))
                if a[0] == b[0]:
                    return a[0], min(a[1], b[1]), max(a[1], b[1])
        except Exception:
            pass
        try:
            r = h.GetSelectedPos()
            if r and r[0] and int(r[1]) == int(r[4]):
                return int(r[1]), min(int(r[2]), int(r[5])), max(int(r[2]), int(r[5]))
        except Exception:
            pass
        return None

    def polish_paras(self, align='JUSTIFY', word='KEEP', hang='auto', lh=0, limit=5000):
        """align: JUSTIFY|LEFT|'' / word: KEEP|BREAK|'' / hang: auto|auto0|none|숫자(pt)|'' / lh: 0=그대로.
        글을 선택해 두면 선택한 문단만(표 칸 안도 됨), 아니면 문서 본문 전체.
        돌려줌: (다듬은 문단 수, 내어쓰기 맞춘 수, 범위 설명)"""
        h = self.ok()
        sel = self._sel_paras()
        h.HAction.Run('Cancel')
        if sel:
            lid, p1, p2 = sel
            where = '선택한 %d문단' % (p2 - p1 + 1)
        else:
            lid, p1, p2 = 0, 0, limit
            where = '문서 전체'
        n = nh = 0
        auto = hang in ('auto', 'auto0')
        ex = {}
        if auto:  # 이 문서가 이미 쓰는 내어쓰기 값: 같은 글머리·같은 크기끼리 가장 많이 쓴 값
            for pi in range(p1, p2 + 1):
                if not h.SetPos(lid, pi, 0) or tuple(h.GetPos()[:2]) != (lid, pi):
                    break
                h.HAction.Run('MoveSelParaEnd')
                t = (self.selected_text() or '').split('\n')[0]
                h.HAction.Run('Cancel')
                h.SetPos(lid, pi, 0)
                pre = polish_prefix(t, True)
                if not pre:
                    continue
                pre = re.sub(r'[가-힣A-Za-z0-9]', '가', pre)
                try:
                    ps = h.HParameterSet.HParaShape
                    h.HAction.GetDefault('ParagraphShape', ps.HSet)
                    cs = h.HParameterSet.HCharShape
                    h.HAction.GetDefault('CharShape', cs.HSet)
                    c = int(ps.Indentation)
                    if c < 0:
                        d = ex.setdefault((pre, int(cs.Height)), {})
                        d[c] = d.get(c, 0) + 1
                except Exception:
                    pass
        for pi in range(p1, p2 + 1):
            if not h.SetPos(lid, pi, 0):
                break
            q = h.GetPos()
            if q[0] != lid or q[1] != pi:
                break
            h.HAction.Run('MoveSelParaEnd')
            text = (self.selected_text() or '').split('\n')[0]
            h.HAction.Run('Cancel')
            h.SetPos(lid, pi, 0)
            if not text.strip():
                continue
            pre = polish_prefix(text, hang in ('auto', 'auto0'))
            try:
                ps = h.HParameterSet.HParaShape
                h.HAction.GetDefault('ParagraphShape', ps.HSet)
                if lh:
                    _try(setattr, ps, 'LineSpacingType', 0)
                    ps.LineSpacing = int(lh)
                cur = int(ps.Indentation)
                a = self._ki()
                h.HAction.Run('MoveParaEnd')
                b = self._ki()
                h.SetPos(lid, pi, 0)
                one = bool(a and b and a == b)  # 한 줄짜리: 줄바꿈이 없어 정렬·어절·내어쓰기가 보이지 않으니 그대로
                if one and hang == 'auto0':
                    pre = ''
                if align and not one and int(ps.AlignType) in (0, 1, 4):
                    ps.AlignType = 0 if align == 'JUSTIFY' else 1
                if word and not one:
                    _try(setattr, ps, 'BreakNonLatinWord', 0 if word == 'KEEP' else 1)
                if hang == 'none':
                    if cur < 0:
                        ps.Indentation = 0
                elif hang and pre and not (hang == 'auto0' and cur < 0):
                    if auto:
                        cs = h.HParameterSet.HCharShape
                        h.HAction.GetDefault('CharShape', cs.HSet)
                        d = ex.get((re.sub(r'[가-힣A-Za-z0-9]', '가', pre), int(cs.Height)))
                        if d:
                            v = max(d.items(), key=lambda kv: kv[1])[0]
                        else:
                            size = int(cs.Height) / 100.0
                            w = polish_width(self.measure, pre, str(cs.FaceNameHangul), size, int(cs.Bold))
                            w = w * int(getattr(cs, 'RatioHangul', 100) or 100) / 100.0 + len(pre) * size * int(getattr(cs, 'SpacingHangul', 0) or 0) / 100.0
                            v = -int(round(w * 100))
                    else:
                        v = -int(round(float(hang) * 100))
                    if abs(v - cur) > 20:
                        ps.Indentation = v
                        nh += 1
                h.HAction.Execute('ParagraphShape', ps.HSet)
                n += 1
            except Exception:
                pass
        if not sel:
            h.HAction.Run('MoveDocBegin')
        return n, nh, where

for _k, _v in list(vars(_More).items()):
    if callable(_v):
        setattr(Hwp, _k, _v)
