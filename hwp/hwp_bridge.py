# -*- coding: utf-8 -*-
"""열려 있는 한글(HWP) 창과 연결해 선택한 글을 읽고 바꿉니다. 윈도우 + 한컴오피스 한글 필요."""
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


class HwpError(Exception):
    pass


class Hwp:
    def __init__(self):
        self.hwp = None

    # ---------- 연결 ----------
    def connect(self):
        """실행 중인 한글을 찾아 연결. 없으면 HwpError."""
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
        raise HwpError('열려 있는 한글 문서를 찾지 못했습니다. 한글을 먼저 켜 주세요.')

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

    def _para(self, hang_em, size):
        h = self.hwp
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        ps.Indentation = -int(hang_em * size * 100)  # 음수 = 내어쓰기
        h.HAction.Execute('ParagraphShape', ps.HSet)

    def replace(self, text, levels=None, had_block=True):
        """선택한 블록을 text로 바꿉니다. levels: 줄마다 글머리 단계(None이면 서식 그대로)."""
        h = self.ok()
        trailing = text.endswith('\n')
        lines = text.rstrip('\n').split('\n')
        if had_block:
            h.HAction.Run('Delete')
        for i, line in enumerate(lines):
            lv = levels[i] if levels else None
            if lv in STYLE:
                face, size, bold, hang = STYLE[lv]
                try:
                    self._para(hang, size)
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

    def _cell(self, fill=None, top=0.12, bottom=0.12, left=0.12, right=0.12):
        """현재 칸의 테두리(mm, 0이면 없음)와 배경색"""
        h = self.hwp
        h.HAction.Run('TableCellBlock')
        p = h.HParameterSet.HCellBorderFill
        h.HAction.GetDefault('CellBorderFill', p.HSet)
        for side, w in (('Top', top), ('Bottom', bottom), ('Left', left), ('Right', right)):
            self._set(p, 'BorderType' + side, h.HwpLineType('Solid' if w else 'None'))
            if w:
                self._set(p, 'BorderWidth' + side, h.HwpLineWidth('%smm' % w))
                self._set(p, 'BorderColor' + side, h.RGBColor(0, 0, 0))
        if fill:
            f = p.FillAttr
            self._set(f, 'type', h.BrushType('NullBrush|WinBrush'))
            self._set(f, 'WinBrushFaceColor', h.RGBColor(*fill))
            self._set(f, 'WinBrushHatchColor', h.RGBColor(153, 153, 153))
            self._set(f, 'WinBrushFaceStyle', h.HatchStyle('None'))
            self._set(f, 'WindowsBrush', 1)
        h.HAction.Execute('CellBorderFill', p.HSet)
        h.HAction.Run('Cancel')

    def _align(self, center):
        h = self.hwp
        ps = h.HParameterSet.HParaShape
        h.HAction.GetDefault('ParagraphShape', ps.HSet)
        ps.AlignType = 3 if center else 1  # 3 가운데, 1 왼쪽
        ps.Indentation = 0
        h.HAction.Execute('ParagraphShape', ps.HSet)

    def _leave(self):
        """표 밖(표 바로 뒤)으로 나옵니다."""
        self.hwp.HAction.Run('CloseEx')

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

    def ref_box(self, text, label='참고', had_block=True, trailing=False):
        """참고 머리: [참고] 작은 테두리 칸 + 굵은 제목"""
        self.ok()
        self._start(had_block)
        try:
            self._table(1, [8 + 5 * len(label)])
            _try(lambda: self._cell(top=0.4, bottom=0.4, left=0.4, right=0.4))
            _try(self._align, True)
            _try(self._char, '맑은 고딕', 14, True)
            self._insert(label)
            self._leave()
            _try(self._char, '맑은 고딕', 15, True)
            self._insert('  ' + text)
        except Exception:
            _try(self._char, '맑은 고딕', 15, True)
            self._insert('[%s] %s' % (label, text))
        if trailing:
            self.hwp.HAction.Run('BreakPara')


for _k, _v in list(vars(_Boxes).items()):
    if callable(_v):
        setattr(Hwp, _k, _v)
