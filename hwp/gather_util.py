"""문서 취합 도우미: 명단(취합 순서)과 파일 이름 짝짓기, 제출 현황 엑셀 만들기 (표준 라이브러리만)"""
import os
import re
import zipfile
from xml.sax.saxutils import escape

_DW = re.compile(r'[(\[【（]\s*([가-힣0-9·]{2,12}(?:과|실|팀|소|센터|관|국|단|동|읍|면|원|회|청|처|부))\s*[)\]】）]')


def dept_from_name(p):
    """파일 이름에서 부서명: 업무계획(관광진흥과).hwpx → 관광진흥과"""
    b = os.path.basename(p)
    m = _DW.search(b)
    if m:
        return m.group(1)
    n = os.path.splitext(b)[0]
    n = re.sub(r'^\d+[._\-\s]*', '', n)
    n = re.sub(r'\s*\(.*?\)\s*', ' ', re.sub(r'[_\-]+', ' ', n)).strip()
    return n[:20] or b


def norm(t):
    t = re.sub(r'\.[A-Za-z0-9]+$', '', t)
    return re.sub(r'[\s_\-·.()（）\[\]【】]', '', t).lower()


def parse_list(text):
    """한 줄에 하나 (앞 번호 '1.' 는 뺌, 같은 이름은 한 번만)"""
    out = []
    for x in (text or '').splitlines():
        x = re.sub(r'^\s*\d+[.)]\s*', '', x).strip()
        if x and x not in out:
            out.append(x)
    return out


def match(names, fname):
    """파일 이름에 든 명단 이름 중 가장 긴 것의 번호 (세무1과 ↔ 세무과 구분), 없으면 -1"""
    f = norm(fname)
    best, bl = -1, 0
    for i, n in enumerate(names):
        k = norm(n)
        if k and k in f and len(k) > bl:
            best, bl = i, len(k)
    return best


def status(names, files):
    """→ ([(이름, [제출 파일])], 명단에 없는 파일들)"""
    rows = [(n, []) for n in names]
    extra = []
    for p in files:
        b = os.path.basename(p)
        i = match(names, b)
        if i >= 0:
            rows[i][1].append(b)
        else:
            extra.append(b)
    return rows, extra


def sort_items(items, names):
    """items: [(경로, 부서명)] → 명단 순서로 (명단에 없는 것은 맨 뒤, 원래 순서 유지). 짝지은 부서명은 명단 이름으로"""
    keyed = []
    for k, (p, d) in enumerate(items):
        i = match(names, os.path.basename(p) + ' ' + d)
        keyed.append((i if i >= 0 else 10 ** 6, k, (p, names[i] if i >= 0 else d)))
    keyed.sort(key=lambda x: (x[0], x[1]))
    return [x[2] for x in keyed], sum(1 for x in keyed if x[0] == 10 ** 6)


def write_xlsx(path, rows, marks=()):
    """rows: 글 2차원 목록 (첫 줄 = 제목줄), marks: 둘째 줄부터 1(초록 O)·2(빨강 X)·0"""
    def col(j):
        return chr(65 + j)
    body = []
    for i, r in enumerate(rows):
        cells = []
        for j, v in enumerate(r):
            mk = marks[i - 1] if 0 < i <= len(marks) else 0
            st = 1 if i == 0 else (2 if j == 1 and mk == 1 else 3 if j == 1 and mk == 2 else 0)
            cells.append('<c r="%s%d" t="inlineStr"%s><is><t>%s</t></is></c>' % (col(j), i + 1, ' s="%d"' % st if st else '', escape(str(v))))
        body.append('<row r="%d">%s</row>' % (i + 1, ''.join(cells)))
    X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    R = 'http://schemas.openxmlformats.org/package/2006/relationships'
    font = '<font>%s<sz val="11"/>%s<name val="맑은 고딕"/></font>'
    files = {
        '[Content_Types].xml': X + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
        '_rels/.rels': X + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' % R,
        'xl/workbook.xml': X + '<workbook xmlns="%s" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="취합현황" sheetId="1" r:id="rId1"/></sheets></workbook>' % M,
        'xl/_rels/workbook.xml.rels': X + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' % R,
        'xl/worksheets/sheet1.xml': X + '<worksheet xmlns="%s"><cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="10" customWidth="1"/>'
        '<col min="3" max="3" width="44" customWidth="1"/></cols><sheetData>%s</sheetData></worksheet>' % (M, ''.join(body)),
        'xl/styles.xml': X + '<styleSheet xmlns="%s"><fonts count="4">%s%s%s%s</fonts>' % (
            M, font % ('', ''), font % ('<b/>', ''), font % ('<b/>', '<color rgb="FF1D6F42"/>'), font % ('<b/>', '<color rgb="FFC0392B"/>'))
        + '<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDDE7F0"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE6F4EA"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFDECEA"/></patternFill></fill></fills>'
        '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4"><xf/>'
        '<xf fontId="1" fillId="2" applyFont="1" applyFill="1"><alignment horizontal="center"/></xf>'
        '<xf fontId="2" fillId="3" applyFont="1" applyFill="1"><alignment horizontal="center"/></xf>'
        '<xf fontId="3" fillId="4" applyFont="1" applyFill="1"><alignment horizontal="center"/></xf></cellXfs></styleSheet>',
    }
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, t in files.items():
            z.writestr(n, t.encode('utf-8'))
    return path


def status_rows(rows, extra=()):
    """제출 현황 → 엑셀 줄과 색 표시"""
    out = [['취합순서', '제출여부', '제출파일']]
    marks = []
    for n, fs in rows:
        out.append([n, 'O' if fs else 'X', ', '.join(fs) or '-'])
        marks.append(1 if fs else 2)
    miss = [n for n, fs in rows if not fs]
    out += [[], ['제출', str(len(rows) - len(miss)), ''], ['미제출', str(len(miss)), ', '.join(miss)]]
    if extra:
        out.append(['명단에 없는 파일', str(len(extra)), ', '.join(extra)])
    return out, marks


IMG_EXT = ('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.tif', '.tiff', '.webp')


def merge_pdf(paths, out):
    """PDF·사진 파일을 순서대로 PDF 하나로 (사진은 A4 한 쪽에 맞춤). → (쪽 수, 못 넣은 파일들)"""
    import io
    from pypdf import PdfReader, PdfWriter
    wr = PdfWriter()
    n, bad = 0, []
    for p in paths:
        ext = os.path.splitext(p)[1].lower()
        try:
            if ext == '.pdf':
                rd = PdfReader(p)
                if rd.is_encrypted:
                    rd.decrypt('')
                for pg in rd.pages:
                    wr.add_page(pg)
                    n += 1
            elif ext in IMG_EXT:
                from PIL import Image
                im = Image.open(p)
                im = im.convert('RGB')
                land = im.width > im.height
                W, H = (1754, 1240) if land else (1240, 1754)  # A4 150dpi
                m = 60
                k = min((W - 2 * m) / im.width, (H - 2 * m) / im.height, 2.0)
                im2 = im.resize((max(1, int(im.width * k)), max(1, int(im.height * k))))
                pg = Image.new('RGB', (W, H), 'white')
                pg.paste(im2, ((W - im2.width) // 2, (H - im2.height) // 2))
                b = io.BytesIO()
                pg.save(b, 'PDF', resolution=150)
                b.seek(0)
                for x in PdfReader(b).pages:
                    wr.add_page(x)
                    n += 1
            else:
                bad.append(os.path.basename(p))
        except Exception:
            bad.append(os.path.basename(p) + (' (암호)' if ext == '.pdf' else ''))
    if not n:
        raise RuntimeError('합칠 PDF·사진이 없습니다')
    with open(out, 'wb') as f:
        wr.write(f)
    return n, bad


def order_paths(paths, names, mode='list'):
    """취합 순서로 파일 정렬: mode list(명단)·gana(가나다)·pick(고른 순)"""
    items = [(p, dept_from_name(p)) for p in paths]
    if mode == 'gana':
        items.sort(key=lambda x: x[1])
    elif mode == 'list' and names:
        items, _ = sort_items(items, names)
    return [p for p, _ in items]
