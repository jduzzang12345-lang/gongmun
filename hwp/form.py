"""기관 양식(hwpx)에 맞춰 새 문서 만들기.

양식 파일 하나(예: 시청 보고서 한 장)를 등록하면, 그 파일 안의
- 맨 위 부서 칸, 제목 표
- □ ○ - ※ 줄 각각의 글꼴·크기·줄간격·글머리 기호(❍, ․ 등)
를 '본보기'로 삼아, 새로 쓴 글을 같은 모양의 .hwpx 로 만든다.
둘째 줄은 글머리 뒤 첫 글자(또는 '일    시 :' 같은 항목 이름 뒤)에 맞춰 내어쓴다.
"""
import html
import io
import re
import zipfile

LEVELS = {1: '□■', 2: '❍○●◦ㅇ', 3: '․·‧∙-–', 4: '※*'}
USER_BUL = re.compile(r'^(\s*)(□|■|❍|○|●|◦|ㅇ|․|·|‧|∙|-|–|※|\*)\s*')
LABEL = re.compile(r'^([^:：\s][^:：]{0,12}?)\s*[:：]\s+')


class FormError(Exception):
    pass


# ---------- XML 도우미 ----------
def tops(body):
    """본문의 맨 바깥 문단(hp:p) 목록 (표 안 문단은 그 문단 안에 포함)"""
    depth, out, start = 0, [], None
    for m in re.finditer(r'<(/?)hp:p\b[^>]*?(/?)>', body):
        if m.group(1) == '':
            if m.group(2) == '/':
                if depth == 0:
                    out.append(body[m.start():m.end()])
                continue
            if depth == 0:
                start = m.start()
            depth += 1
        else:
            depth -= 1
            if depth == 0:
                out.append(body[start:m.end()])
    return out


def text_of(p):
    ts = re.findall(r'<hp:t>(.*?)</hp:t>', p, re.S)
    return html.unescape(''.join(re.sub(r'<[^>]+>', '', t) for t in ts))


def runs_of(p):
    """[(charPr, 글자)] — 표가 없는 문단용"""
    out = []
    for m in re.finditer(r'<hp:run charPrIDRef="(\d+)"\s*(/>|>(.*?)</hp:run>)', p, re.S):
        body = m.group(3) or ''
        t = ''.join(re.sub(r'<[^>]+>', '', x) for x in re.findall(r'<hp:t>(.*?)</hp:t>', body, re.S))
        out.append((m.group(1), html.unescape(t)))
    return out


def esc(s):
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def attr(tag, name):
    m = re.search(r'\b%s="([^"]*)"' % name, tag)
    return m.group(1) if m else None


def em_width(s):
    """한글 기본 글꼴 기준 폭(글자 수): 공백·영문·숫자·기호 반 칸, 한글·특수기호 한 칸"""
    return sum(0.5 if (c.isascii() or c in ' ․·‧∙–') else 1.0 for c in s)


class Form:
    def __init__(self, data):
        try:
            self.zin = zipfile.ZipFile(io.BytesIO(data))
            self.sec = self.zin.read('Contents/section0.xml').decode('utf-8')
            self.head = self.zin.read('Contents/header.xml').decode('utf-8')
        except (zipfile.BadZipFile, KeyError):
            raise FormError('한글 양식 파일(.hwpx)이 아닙니다. .hwp 는 한글에서 HWPX로 저장한 뒤 등록하세요.')
        a = self.sec.index('>', self.sec.index('<hs:sec')) + 1
        b = self.sec.rindex('</hs:sec>')
        self.pre, self.post = self.sec[:a], self.sec[b:]
        self.P = tops(self.sec[a:b])
        self.heights = {k: int(v) for k, v in re.findall(r'<hh:charPr id="(\d+)" height="(\d+)"', self.head)}
        self._analyse()

    # ---------- 양식 읽기 ----------
    def _level(self, t):
        t = t.lstrip(' 　 ')
        for lv, chars in LEVELS.items():
            if t[:1] and t[0] in chars:
                return lv
        return 0

    def _analyse(self):
        P = self.P
        first_l1 = next((i for i, p in enumerate(P) if '<hp:tbl' not in p and self._level(text_of(p)) == 1), None)
        if first_l1 is None:
            raise FormError('양식에서 □ 로 시작하는 줄을 찾지 못했습니다. □ ○ 가 들어 있는 보고서 한 장을 등록해 주세요.')
        # 제목·부서 칸 (첫 □ 앞의 표들: 마지막 것이 제목, 그 앞이 부서 칸)
        tbls = [i for i in range(first_l1) if '<hp:tbl' in P[i]]
        self.title_i = tbls[-1] if tbls else None
        self.dept_i = tbls[0] if len(tbls) > 1 else None
        if self.title_i is None:  # 표 없는 제목: 첫 □ 앞 마지막 글줄
            cand = [i for i in range(first_l1) if text_of(P[i]).strip()]
            self.title_i = cand[-1] if cand else None
        self.keep = (self.title_i if self.title_i is not None else first_l1 - 1) + 1
        # 단계별 본보기 줄 (글자 조각이 가장 적은 줄)
        self.proto = {}
        for p in P:
            if '<hp:tbl' in p:
                continue
            lv = self._level(text_of(p))
            if lv and (lv not in self.proto or len(runs_of(p)) < len(runs_of(self.proto[lv]))):
                self.proto[lv] = p
        if 2 not in self.proto:
            self.proto[2] = self.proto[1]
        if 3 not in self.proto:
            self.proto[3] = self.proto[2]
        self.l4_borrowed = 4 not in self.proto
        if self.l4_borrowed:
            self.proto[4] = self.proto[3]
        self.blank = next((p for p in P[first_l1:] if '<hp:tbl' not in p and not text_of(p).strip()),
                          next((p for p in P[:first_l1] if '<hp:tbl' not in p and not text_of(p).strip()), None))
        self.info = {lv: self._proto_info(lv) for lv in self.proto}

    def _proto_info(self, lv):
        p = self.proto[lv]
        tag = re.match(r'<hp:p\b[^>]*>', p).group(0)
        rs = [r for r in runs_of(p)]
        full = ''.join(t for _, t in rs)
        lead = full[:len(full) - len(full.lstrip(' 　 '))]
        rest = full[len(lead):]
        bullet = rest[:1]
        pos, bc, tc = 0, None, None
        k_b = len(lead)
        after = len(lead) + 1 + (len(rest[1:]) - len(rest[1:].lstrip()))
        for c, t in rs:
            if t:
                if bc is None and pos <= k_b < pos + len(t):
                    bc = c
                if tc is None and pos <= after < pos + len(t):
                    tc = c
                pos += len(t)
        bc = bc or (rs[0][0] if rs else '0')
        tc = tc or bc
        if tc != bc and self.heights.get(tc) == self.heights.get(bc) and self._spacing(tc) != 0 == self._spacing(bc):
            tc = bc  # 한 줄 맞추려고 자간을 줄여 둔 글자 모양은 피함
        return {'para': attr(tag, 'paraPrIDRef'), 'style': attr(tag, 'styleIDRef') or '0', 'lead': lead,
                'bullet': bullet, 'bc': bc, 'tc': tc, 'size': self.heights.get(tc, 1500) / 100.0}

    def _spacing(self, c):
        m = re.search(r'<hh:charPr id="%s"[^>]*>.*?<hh:spacing hangul="(-?\d+)"' % c, self.head, re.S)
        return int(m.group(1)) if m else 0

    def profile(self):
        """서식째 복사·미리보기에 쓸 요약 (글꼴·크기·기호)"""
        faces = dict(re.findall(r'<hh:font id="(\d+)" face="([^"]+)"',
                                re.search(r'<hh:fontface lang="HANGUL"[^>]*>(.*?)</hh:fontface>', self.head, re.S).group(1)))

        def face(c):
            m = re.search(r'<hh:charPr id="%s"[^>]*>.*?</hh:charPr>' % c, self.head, re.S)
            f = re.search(r'<hh:fontRef hangul="(\d+)"', m.group(0)) if m else None
            return faces.get(f.group(1), '') if f else ''
        def bold(c):
            m = re.search(r'<hh:charPr id="%s"[^>]*>.*?</hh:charPr>' % c, self.head, re.S)
            return bool(m and '<hh:bold' in m.group(0))

        def lsp(pid):
            m = re.search(r'<hh:paraPr id="%s"[^>]*>.*?<hh:lineSpacing type="PERCENT" value="(\d+)"' % pid, self.head, re.S)
            return int(m.group(1)) if m else 160
        return {lv: {'bullet': i['bullet'], 'lead': len(i['lead']), 'face': face(i['tc']), 'size': i['size'],
                     'bold': bold(i['tc']), 'lh': lsp(i['para'])}
                for lv, i in self.info.items()}

    # ---------- 새 문단 모양 (내어쓰기) ----------
    def _para_with_intent(self, base, intent):
        key = (base, intent)
        if key in self._pcache:
            return self._pcache[key]
        m = re.search(r'<hh:paraPr id="%s"[^>]*>.*?</hh:paraPr>' % base, self.head, re.S)
        if not m:
            return base
        x = m.group(0)
        vals = [int(v) for v in re.findall(r'<hc:intent value="(-?\d+)"', x)]
        # 한글은 같은 값을 두 단위로 적어 둠 (case: 그대로, default: 두 배인 경우가 많음)
        ratio = (vals[1] / vals[0]) if len(vals) > 1 and vals[0] else 2.0
        n = [0]

        def rep(mm):
            n[0] += 1
            v = intent if n[0] == 1 else int(round(intent * ratio))
            return '<hc:intent value="%d"' % v
        nid = str(self._next_para)
        self._next_para += 1
        x = re.sub(r'<hc:intent value="-?\d+"', rep, x)
        x = re.sub(r'^<hh:paraPr id="\d+"', '<hh:paraPr id="%s"' % nid, x)
        self._new_paras.append(x)
        self._pcache[key] = nid
        return nid

    # ---------- 만들기 ----------
    def _p(self, para, style, runs):
        r = ''.join('<hp:run charPrIDRef="%s"><hp:t>%s</hp:t></hp:run>' % (c, esc(t)) if t else
                    '<hp:run charPrIDRef="%s"/>' % c for c, t in runs)
        return '<hp:p id="0" paraPrIDRef="%s" styleIDRef="%s" pageBreak="0" columnBreak="0" merged="0">%s</hp:p>' % (
            para, style, r)

    def _line(self, lv, body):
        i = self.info[lv]
        bullet = i['bullet']
        lead = i['lead']
        if lv == 4 and self.l4_borrowed:
            bullet, lead = '※', i['lead'] + ' '
        pre = lead + bullet + ' '
        m = LABEL.match(body)
        if m and len(re.sub(r'\s', '', m.group(1))) <= 6:
            pre_w = pre + m.group(0)
        else:
            pre_w = pre
        intent = -int(round(em_width(pre_w) * i['size'] * 100))
        para = self._para_with_intent(i['para'], intent)
        if i['bc'] == i['tc']:
            runs = [(i['tc'], pre + body)]
        else:
            runs = [(i['bc'], lead + bullet), (i['tc'], ' ' + body)]
        return self._p(para, i['style'], runs)

    def _plain(self, body):
        i = self.info[2]
        para = self._para_with_intent(i['para'], 0)
        return self._p(para, i['style'], [(i['tc'], body)])

    def _blank(self):
        if self.blank:
            tag = re.match(r'<hp:p\b[^>]*>', self.blank).group(0)
            rs = runs_of(self.blank)
            return self._p(attr(tag, 'paraPrIDRef'), attr(tag, 'styleIDRef') or '0', [(rs[0][0] if rs else self.info[2]['tc'], '')])
        return self._plain('')

    def _set_table_text(self, p, text):
        """한 칸짜리 표 문단의 글을 text 로 (글자 모양은 칸 안에서 가장 큰 것)"""
        inner = re.findall(r'<hp:p\b[^>]*>.*?</hp:p>', p[p.index('<hp:subList'):], re.S)
        texted = [q for q in inner if re.search(r'<hp:t>[^<]', q)]
        if not texted:
            return p
        q0 = texted[0]
        rs = runs_of(q0)
        big = max((c for c, t in rs if t.strip()), key=lambda c: self.heights.get(c, 0), default=rs[0][0])
        ctrls = ''.join(re.findall(r'<hp:run charPrIDRef="\d+"><hp:ctrl>.*?</hp:ctrl></hp:run>', q0, re.S))
        tag = re.match(r'<hp:p\b[^>]*>', q0).group(0)
        newq = '%s%s<hp:run charPrIDRef="%s"><hp:t>%s</hp:t></hp:run></hp:p>' % (tag, ctrls, big, esc(text))
        p = p.replace(q0, newq, 1)
        for q in texted[1:]:
            p = p.replace(q, '', 1)
        return p

    def build(self, text, title=None, dept=None):
        """편집 칸 글(□ ○ - ※, [제목], [보고자]) → 새 hwpx 바이트"""
        self._pcache, self._new_paras = {}, []
        self._next_para = int(re.search(r'<hh:paraProperties itemCnt="(\d+)"', self.head).group(1))
        lines = text.replace('\r', '').split('\n')
        body = []
        for l in lines:
            t = l.strip()
            m = re.match(r'^\[제목\]\s*(.*)', t)
            if m:
                title = title or m.group(1)
                continue
            m = re.match(r'^\[보고자\]\s*(.*)', t)
            if m:
                dept = dept or ' '.join(x.strip() for x in re.split(r'[|,]', m.group(1)) if x.strip())
                continue
            body.append(l)
        while body and not body[0].strip():
            body.pop(0)
        if not title and body and not USER_BUL.match(body[0]) and not re.match(r'^\s*\[', body[0]):
            title = body.pop(0).strip()
        while body and not body[-1].strip():
            body.pop()

        out = []
        for l in body:
            t = l.replace('\t', '  ').rstrip()
            if not t.strip():
                out.append(self._blank())
                continue
            t2 = re.sub(r'^\s*\[(글상자|참고\s*\d*)\]\s*', '', t)
            m = USER_BUL.match(t2)
            if m:
                lv = self._level(m.group(2))
                out.append(self._line(lv, t2[m.end():].strip()))
            elif re.match(r'^\s*[Ⅰ-Ⅻ]\.', t2):
                i = self.info[1]
                out.append(self._p(i['para'], i['style'], [(i['tc'], t2.strip())]))
            else:
                out.append(self._plain(t2.strip()))

        keep = list(self.P[:self.keep])
        if title and self.title_i is not None:
            p = keep[self.title_i]
            if '<hp:tbl' in p:
                keep[self.title_i] = self._set_table_text(p, title)
            else:
                rs = runs_of(p)
                tag = re.match(r'<hp:p\b[^>]*>', p).group(0)
                keep[self.title_i] = self._p(attr(tag, 'paraPrIDRef'), attr(tag, 'styleIDRef') or '0',
                                             [(rs[0][0] if rs else '0', title)])
        if dept and self.dept_i is not None:
            keep[self.dept_i] = self._set_table_text(keep[self.dept_i], ' ' + dept)
        sec = self.pre + ''.join(keep) + ''.join(out) + self.post
        head = self.head
        if self._new_paras:
            head = head.replace('</hh:paraProperties>', ''.join(self._new_paras) + '</hh:paraProperties>', 1)
            head = re.sub(r'<hh:paraProperties itemCnt="\d+"', '<hh:paraProperties itemCnt="%d"' % self._next_para, head, 1)
        prv = '\n'.join(([title] if title else []) + [l for l in body])
        return self._write(sec, head, prv)

    def _write(self, sec, head, prv):
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w') as z:
            for info in self.zin.infolist():
                n = info.filename
                if n == 'Contents/section0.xml':
                    data = sec.encode('utf-8')
                elif n == 'Contents/header.xml':
                    data = head.encode('utf-8')
                elif n == 'Preview/PrvText.txt':
                    data = prv[:1000].replace('\n', '\r\n').encode('utf-8')
                elif n == 'settings.xml':
                    data = re.sub(rb'pos="\d+"', b'pos="0"', self.zin.read(n), 1)
                else:
                    data = self.zin.read(n)
                zi = zipfile.ZipInfo(n, date_time=info.date_time)
                zi.external_attr = info.external_attr
                zi.compress_type = zipfile.ZIP_STORED if n == 'mimetype' else zipfile.ZIP_DEFLATED
                z.writestr(zi, data)
        return buf.getvalue()
