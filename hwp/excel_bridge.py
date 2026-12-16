"""엑셀 직접 조작 (Windows + 설치된 Microsoft Excel, COM).

열려 있는 엑셀의 '선택한 범위'에 서식·정리·계산을 한다.
엑셀은 프로그램이 바꾼 내용을 Ctrl+Z 로 되돌릴 수 없으므로,
값을 바꾸는 기능은 바로 앞 상태를 한 번 기억해 두었다가 '엑셀 되돌리기'로 돌린다.
"""
import datetime
import os
import re

import transforms as T

CENTER = -4108
NONE = -4142
UP = -4162
THIN, MEDIUM = 2, -4138
EDGES = {'left': 7, 'top': 8, 'bottom': 9, 'right': 10, 'iv': 11, 'ih': 12}
FONT = '맑은 고딕'


class XlError(Exception):
    pass


def bgr(rgb):
    r, g, b = rgb
    return r + g * 256 + b * 65536


def grid2(v):
    """Range.Value 를 항상 2차원 리스트로"""
    if not isinstance(v, tuple):
        return [[v]]
    return [list(r) for r in v]


class Xl:
    def __init__(self):
        self.app = None
        self.last = None  # (시트, 주소, 수식 2차원) 한 단계 되돌리기용

    # ---------- 연결 ----------
    def connect(self, start=True):
        import pythoncom
        import win32com.client as wc
        try:
            pythoncom.CoInitialize()
        except Exception:
            pass
        try:
            self.app = wc.GetActiveObject('Excel.Application')
        except Exception:
            if not start:
                raise XlError('열려 있는 엑셀이 없습니다.')
            try:
                self.app = wc.Dispatch('Excel.Application')
            except Exception:
                raise XlError('엑셀을 찾지 못했습니다. 이 PC에 Microsoft Excel 이 설치되어 있어야 합니다.')
        self.app.Visible = True
        if self.app.Workbooks.Count == 0:
            self.app.Workbooks.Add()
        return self.app

    def sel(self):
        if self.app is None:
            self.connect()
        try:
            s = self.app.Selection
            s.Address  # 셀 범위인지 확인
        except Exception:
            self.app = None
            self.connect()
            s = self.app.Selection
        try:
            s.Cells
        except Exception:
            raise XlError('엑셀에서 셀 범위를 먼저 선택해 주세요. (그림·도형이 선택되어 있습니다)')
        return s

    def remember(self, rng):
        self.last = (rng.Worksheet, rng.Address, rng.Formula)

    def undo(self):
        if not self.last:
            raise XlError('되돌릴 엑셀 작업이 없습니다. (서식·줄 삭제·취합은 되돌릴 수 없습니다)')
        ws, addr, f = self.last
        ws.Range(addr).Formula = f
        self.last = None
        return addr

    # ---------- 서식 ----------
    def _font(self, r, size=11, bold=None, italic=None, color=None):
        r.Font.Name = FONT
        r.Font.Size = size
        if bold is not None:
            r.Font.Bold = bold
        if italic is not None:
            r.Font.Italic = italic
        if color is not None:
            r.Font.Color = bgr(color)
        r.HorizontalAlignment = CENTER
        r.VerticalAlignment = CENTER

    def title(self):
        r = self.sel()
        self.app.DisplayAlerts = False
        try:
            r.Merge()
        finally:
            self.app.DisplayAlerts = True
        self._font(r, 20, bold=True)

    def header(self, rgb=(255, 230, 153)):
        r = self.sel()
        self._font(r, 11, bold=True)
        r.Interior.Color = bgr(rgb)

    def plain(self):
        self._font(self.sel(), 11, bold=False, italic=False, color=(0, 0, 0))

    def italic(self):
        self._font(self.sel(), 11, italic=True)

    def sky(self):
        self._font(self.sel(), 11, color=(0, 112, 192))

    def autofit(self):
        r = self.sel()
        r.Columns.AutoFit()
        r.Rows.AutoFit()

    def fill(self, rgb):
        r = self.sel()
        if rgb is None:
            r.Interior.Pattern = NONE
        else:
            r.Interior.Color = bgr(rgb)

    def border(self, kind):
        r = self.sel()
        b = r.Borders
        for i in EDGES.values():
            b(i).LineStyle = NONE
        if kind == '없음':
            return

        def line(k, w=THIN):
            try:
                e = b(EDGES[k])
                e.LineStyle = 1
                e.Weight = w
                e.Color = 0
            except Exception:
                pass  # 한 칸만 선택하면 안쪽 선이 없음
        if kind == '격자':
            for k in EDGES:
                line(k)
        elif kind == '바깥 굵게':
            for k in ('iv', 'ih'):
                line(k)
            for k in ('left', 'top', 'bottom', 'right'):
                line(k, MEDIUM)
        elif kind == '공문식':  # 위아래 굵게, 양옆 없음, 안쪽 가는 선
            line('top', MEDIUM)
            line('bottom', MEDIUM)
            line('iv')
            line('ih')
        elif kind == '가로선만':
            line('top')
            line('bottom')
            line('ih')

    # ---------- 정리·계산 ----------
    def delete_blank_rows(self, col):
        """선택 범위에서 col번째 칸(선택 기준)이 빈 줄을 통째로 지운다."""
        r = self.sel()
        v = grid2(r.Value)
        if col < 1 or col > len(v[0]):
            raise XlError('선택한 범위는 %d칸입니다. 1~%d 사이로 적어 주세요.' % (len(v[0]), len(v[0])))
        gone = 0
        for i in range(len(v) - 1, -1, -1):
            c = v[i][col - 1]
            if c is None or (isinstance(c, str) and not c.strip()):
                r.Rows(i + 1).EntireRow.Delete(UP)
                gone += 1
        self.last = None
        return gone

    def dates(self):
        """여러 모양의 날짜를 진짜 날짜(yyyy-mm-dd)로"""
        r = self.sel()
        v = grid2(r.Value)
        self.remember(r)
        n = 0
        for i, row in enumerate(v):
            for j, c in enumerate(row):
                d = to_date(c)
                if d is None:
                    continue
                cell = r.Cells(i + 1, j + 1)
                cell.NumberFormat = 'yyyy-mm-dd'
                cell.Value = d
                n += 1
        return n

    def count(self):
        r = self.sel()
        c = {}
        for row in grid2(r.Value):
            for x in row:
                if x is None or (isinstance(x, str) and not x.strip()):
                    continue
                k = fmt_cell(x)
                c[k] = c.get(k, 0) + 1
        return sorted(c.items(), key=lambda x: -x[1])

    def rank_sort(self):
        """선택한 줄들을 첫 칸(없으면 줄 전체)의 직위 순서대로"""
        r = self.sel()
        f = grid2(r.Formula)
        v = grid2(r.Value)
        if len(v) < 2:
            raise XlError('정렬할 줄을 2줄 이상 선택해 주세요.')
        self.remember(r)
        order = rank_order([' '.join(fmt_cell(x) for x in row if x is not None) for row in v])
        r.Formula = tuple(tuple(f[i]) for i in order)
        return len(v)

    def calc_right(self):
        """'5,000원×10명×2회' 같은 산출근거 칸의 결과를 바로 오른쪽 칸에"""
        r = self.sel()
        ws = r.Worksheet
        nr, nc = r.Rows.Count, r.Columns.Count
        right = ws.Range(ws.Cells(r.Row, r.Column + 1), ws.Cells(r.Row + nr - 1, r.Column + nc))
        out = grid2(right.Value)
        self.remember(right)
        n = 0
        for i, row in enumerate(grid2(r.Value)):
            for j, c in enumerate(row):
                val = calc_text(c)
                if val is not None:
                    out[i][j] = val
                    n += 1
        if n:
            right.Value = tuple(tuple(x) for x in out)
            right.NumberFormat = '#,##0.##'
        else:
            self.last = None
        return n

    def gather(self, paths, start_row=2, with_name=True):
        """여러 파일의 첫 시트를 start_row 줄부터 모아 새 통합문서에"""
        if self.app is None:
            self.connect()
        rows, head = [], None
        alerts = self.app.DisplayAlerts
        self.app.DisplayAlerts = False
        try:
            for p in paths:
                wb = self.app.Workbooks.Open(os.path.abspath(p), 0, True)
                try:
                    used = wb.Worksheets(1).UsedRange
                    v = grid2(used.Value)
                    top = used.Row
                    skip = max(0, start_row - top)
                    if head is None and start_row > 1 and 0 <= start_row - 1 - top < len(v):
                        head = v[start_row - 1 - top]
                    name = os.path.splitext(os.path.basename(p))[0]
                    for row in v[skip:]:
                        if all(x is None or (isinstance(x, str) and not x.strip()) for x in row):
                            continue
                        rows.append(([name] if with_name else []) + list(row))
                finally:
                    wb.Close(False)
        finally:
            self.app.DisplayAlerts = alerts
        if not rows:
            raise XlError('모을 자료가 없습니다. 시작 줄 번호를 확인해 주세요.')
        if head is not None:
            rows.insert(0, (['파일'] if with_name else []) + list(head))
        w = max(len(x) for x in rows)
        rows = [list(x) + [None] * (w - len(x)) for x in rows]
        wb = self.app.Workbooks.Add()
        ws = wb.Worksheets(1)
        ws.Range(ws.Cells(1, 1), ws.Cells(len(rows), w)).Value = tuple(tuple(x) for x in rows)
        if head is not None:
            h = ws.Range(ws.Cells(1, 1), ws.Cells(1, w))
            self._font(h, 11, bold=True)
            h.Interior.Color = bgr((255, 230, 153))
        ws.Columns.AutoFit()
        self.app.Visible = True
        wb.Activate()
        self.last = None
        return len(rows) - (head is not None), len(paths)


# ---------- 엑셀 없이도 시험할 수 있는 순수 함수 ----------
def fmt_cell(x):
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    if hasattr(x, 'strftime'):
        return x.strftime('%Y-%m-%d')
    return str(x).strip()


SHORT_DATE = re.compile(r"^\s*'?(\d{2})\s*[.\-/]\s*(\d{1,2})\s*[.\-/]\s*(\d{1,2})\.?\s*(?:\([월화수목금토일]\))?\s*$")


def to_date(c):
    """날짜로 볼 수 있으면 datetime, 아니면 None (이미 날짜인 칸도 서식만 맞추도록 돌려줌)"""
    if c is None:
        return None
    if hasattr(c, 'year') and hasattr(c, 'month'):
        return datetime.datetime(c.year, c.month, c.day)
    if isinstance(c, (int, float)):
        s = '%d' % c if float(c).is_integer() else ''
        if not re.fullmatch(r'(19|20)\d{6}', s):
            return None
        c = s
    s = str(c).strip()
    m = T.DATE_RE.fullmatch(s) or T.DATE_RE.fullmatch(s.rstrip('.'))
    if m:
        y, a, b, cc, d = m.groups()
        x = T.mk_date(y, a or cc, b or d)
        return datetime.datetime(x.year, x.month, x.day) if x else None
    m = SHORT_DATE.match(s)
    if m:
        x = T.mk_date('20' + m.group(1), m.group(2), m.group(3))
        return datetime.datetime(x.year, x.month, x.day) if x else None
    return None


def rank_order(lines):
    """직제순 정렬 순서(원래 줄 번호 목록)"""
    def key(i):
        l = lines[i]
        best = min([k for k, w in enumerate(T.RANK_ORDER) if w in l] or [999])
        g = re.search(r'(\d)\s*급', l)
        if best == 999 and g:
            best = 500 + int(g.group(1))
        return (best, i)
    return sorted(range(len(lines)), key=key)


def calc_text(c):
    if not isinstance(c, str):
        return None
    m = T.CALC_RE.search(c)
    if not m or not re.search('[×xX*✕÷/+＋]', m.group(0)):
        return None
    r = T._calc(m.group(0))
    if r is None:
        return None
    return int(r) if float(r).is_integer() else round(r, 2)
