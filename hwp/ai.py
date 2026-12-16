# -*- coding: utf-8 -*-
"""AI(Claude) 연결 — 한글 팔레트용.

두 가지 길:
  1) API 키가 있으면: Claude API를 바로 불러 결과를 한글에 넣는다.
  2) 키가 없으면: 요청문을 클립보드에 복사하고 claude.ai 를 연다.
     사용자가 받은 답을 복사해 오면 '붙여넣은 답 적용'으로 넣는다.
"""
import re
from urllib.parse import quote

MODEL = 'claude-opus-5-5'

BASE = ('너는 한국 공공기관(지방자치단체)의 숙련된 주무관이야. 지어낸 숫자·날짜·사실을 넣지 말고, '
        '모르는 값은 "○○"로 비워 둬. 설명이나 인사말 없이 결과 글만 답해.\n\n')

# 이름: (버튼 글씨, 도움말, 프롬프트 만들기, 결과를 개조식(md)으로 바꿀지)
JOBS = {
    '개조식으로': ('문장을 □ ○ - 개조식으로',
              lambda t, q='': BASE + '아래 글을 보고서 개조식으로 바꿔 줘. 마크다운으로: 큰 항목 "## ", 세부 "- ", '
              '더 세부는 두 칸 들여 "  - ", 참고는 "> ". 문장 끝은 ~함, ~임, ~예정 처럼 짧게.\n\n[글]\n' + t, True),
    '문장 다듬기': ('기호·줄은 그대로, 어미를 ~함·~임으로 짧게',
               lambda t, q='': BASE + '아래 공문·보고서 글을 다듬어 줘. 줄 구성과 맨 앞 기호(□ ○ - ※ ❍ 1. 가. 등)와 '
               '들여쓰기는 그대로 두고, 각 줄의 문장만 개조식 어미(~함, ~임, ~예정)로 짧고 명확하게 고쳐 줘. '
               '내용은 더하거나 빼지 마.\n\n[글]\n' + t, False),
    '맞춤법': ('맞춤법·띄어쓰기·공문서 표기만 바로잡기',
            lambda t, q='': BASE + '아래 글의 맞춤법, 띄어쓰기, 공문서 표기(날짜 2026. 1. 15.(목), 시간 14:00, '
            '금액 숫자+원)만 바로잡아 줘. 줄 구성·기호·들여쓰기·표현은 바꾸지 마.\n\n[글]\n' + t, False),
    '요약': ('핵심만 3~5줄 개조식으로',
           lambda t, q='': BASE + '아래 글의 핵심을 보고서 개조식 3~5줄로 요약해 줘. 마크다운 "- " 목록으로만.\n\n[글]\n' + t, True),
    '직접 요청': ('적은 요청대로 고치기',
              lambda t, q='': BASE + '요청: ' + q + '\n결과가 보고서 형식이면 마크다운(## 큰 항목, - 세부, > 참고)으로, '
              '아니면 줄 구성과 기호를 살려 답해.\n\n[글]\n' + t, None),
}


def draft_prompt(kind, title, memo, secs):
    return (BASE + '아래 메모로 "%s" %s 초안을 써 줘.\n\n[형식]\n'
            '- 마크다운으로: 맨 위 "# 제목", 큰 항목은 "## ", 세부는 "- ", 더 세부는 두 칸 들여 "  - ", 참고는 "> "\n'
            '- 목차: %s\n- 문장은 개조식(~함, ~임, ~예정)으로 짧게, 한 항목은 1~2줄\n'
            '- 날짜는 2026. 1. 15.(목), 금액은 숫자와 "원"\n- 분량: A4 1쪽\n\n[메모]\n%s'
            % (title or '(제목)', kind, secs, memo or '(메모 없음)'))


def clean(text):
    """코드 울타리(```)와 끝 공백 걷기."""
    t = re.sub(r'^```[a-z]*\n?|\n?```\s*$', '', text.strip())
    return t.rstrip()


def wants_md(job, text):
    flag = JOBS[job][2] if job in JOBS else True
    if flag is None:
        return bool(re.search(r'^\s*(#{1,6}\s|[-*]\s|>\s)', text, re.M))
    return flag


# 무료로 쓰는 AI 사이트: 이름 → (질문을 주소에 넣는 함수 또는 None, 기본 주소)
SITES = {
    'ChatGPT (무료)': (lambda p: 'https://chatgpt.com/?q=' + quote(p), 'https://chatgpt.com/'),
    'Gemini (무료)': (None, 'https://gemini.google.com/app'),
    'Claude 사이트': (None, 'https://claude.ai/new'),
}


def site_url(site, prompt, limit=8000):
    make, base = SITES.get(site, SITES['ChatGPT (무료)'])
    if make:
        u = make(prompt)
        if len(u) <= limit:   # 주소가 너무 길면 브라우저가 자르므로 기본 주소 + 붙여넣기
            return u, True
    return base, False


class AIError(Exception):
    pass


def ask(key, prompt, on_text=None, stop=None):
    """Claude에게 묻고 답 전체를 돌려준다. on_text(지금까지 글), stop: threading.Event."""
    try:
        import anthropic
    except ImportError:
        raise AIError('AI 부품(anthropic)이 없습니다. 새 버전 GongmunHwp.exe 를 받아 주세요.')
    client = anthropic.Anthropic(api_key=key, max_retries=2, timeout=300.0)
    out = []
    try:
        with client.beta.messages.stream(
                model=MODEL,
                max_tokens=16000,
                output_config={'effort': 'low'},
                betas=['server-side-fallback-2026-07-01'],
                fallbacks='default',
                messages=[{'role': 'user', 'content': prompt}]) as s:
            for piece in s.text_stream:
                out.append(piece)
                if on_text:
                    on_text(''.join(out))
                if stop is not None and stop.is_set():
                    raise AIError('멈췄습니다.')
            msg = s.get_final_message()
    except anthropic.AuthenticationError:
        raise AIError('API 키가 맞지 않습니다. [키 설정]에서 다시 넣어 주세요.')
    except anthropic.PermissionDeniedError:
        raise AIError('이 API 키로는 쓸 수 없습니다 (권한 없음).')
    except anthropic.RateLimitError:
        raise AIError('사용량 한도에 걸렸습니다. 잠시 뒤 다시 해 보세요. (크레딧이 남았는지도 확인)')
    except anthropic.BadRequestError as e:
        m = str(getattr(e, 'message', e))
        if 'credit' in m.lower():
            raise AIError('API 크레딧이 부족합니다. Claude Console(platform.claude.com)에서 충전해 주세요.')
        raise AIError('요청이 거절되었습니다: %s' % m[:120])
    except anthropic.APIStatusError as e:
        raise AIError('AI 서버 오류(%s). 잠시 뒤 다시 해 보세요.' % e.status_code)
    except anthropic.APIConnectionError:
        raise AIError('인터넷에 연결할 수 없습니다. (기관망에서 막혔을 수 있습니다)')
    if msg.stop_reason == 'refusal':
        raise AIError('AI가 이 요청에는 답하지 않았습니다. 내용을 바꿔 보세요.')
    text = clean(''.join(b.text for b in msg.content if getattr(b, 'type', '') == 'text') or ''.join(out))
    if not text:
        raise AIError('AI 답이 비어 있습니다.')
    return text
