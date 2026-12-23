# -*- coding: utf-8 -*-
"""공문 도우미 (한글용) - 한글 위에 떠 있는 작업 팔레트.
한글에서 글을 드래그(블록)한 뒤 버튼을 누르면 그 자리에서 바뀝니다.
블록이 없으면 커서가 있는 문단 전체에 적용됩니다."""
import json
import re
import os
import sys
import threading
import queue
import time
import webbrowser
import tkinter as tk
from tkinter import ttk, simpledialog, filedialog, messagebox

import transforms as T
import hwp_bridge
from hwp_bridge import Hwp, HwpError, BORDERS, PAPER, STYLE as _HSTYLE
import shrink as S
import form as FM
from excel_bridge import Xl, XlError
import ai as AI
import cells as C
import gather_util
from compact import Compact

GREEN = '#00463c'
HEAD = '#eaf6ef'   # 밝은 머리 줄
SOFT = '#dff1e6'   # 밝은 강조 단추
LIME = '#e6f5c8'
CORAL = '#ff6f59'
INK = '#1d2b28'
FONT = ('맑은 고딕', 9)
FONT_B = ('맑은 고딕', 9, 'bold')
FONT_BIG = ('맑은 고딕', 13, 'bold')

WEB = 'https://jduzzang12345-lang.github.io/gongmun/'
CONF = os.path.join(os.environ.get('APPDATA', os.path.expanduser('~')), 'GongmunHwp', 'config.json')

SHRINK = {'보통 (긴 변 1600픽셀)': (1600, 80), '많이 (긴 변 1200픽셀)': (1200, 70), '조금 (긴 변 2400픽셀)': (2400, 85)}
FILLS = [('하늘', (219, 229, 241)), ('파랑', (197, 217, 241)), ('회색', (229, 229, 229)), ('연회색', (242, 242, 242)),
         ('연두', (230, 245, 200)), ('노랑', (255, 242, 204)), ('살구', (251, 229, 214)), ('분홍', (252, 228, 228)),
         ('연보라', (232, 224, 245)), ('흰색', (255, 255, 255))]
SHORTCUTS = [
    ('한글', [('Alt+C', '모양 복사'), ('Alt+L', '글자 모양'), ('Alt+T', '문단 모양'), ('Ctrl+Shift+L / C / R', '왼쪽 / 가운데 / 오른쪽 정렬'),
             ('Alt+Shift+N / W', '자간 좁게 / 넓게'), ('Alt+Shift+J / K', '장평 좁게 / 넓게'),
             ('Alt+Shift+A / Z', '줄 간격 좁게 / 넓게'), ('Alt+Shift+E / R', '글자 크게 / 작게'),
             ('Ctrl+B / I / U', '진하게 / 기울임 / 밑줄'), ('Ctrl+Enter', '쪽 나누기 (표 안: 줄 추가)'),
             ('Ctrl+N, T', '표 만들기'), ('Ctrl+N, I', '그림 넣기'), ('Ctrl+F / Ctrl+H', '찾기 / 찾아 바꾸기'),
             ('Alt+G', '쪽 찾아가기'), ('F7', '편집 용지'), ('F9', '한자 바꾸기'), ('Ctrl+F10', '문자표')]),
    ('표 안 (F5로 칸 고른 뒤)', [('M / S', '칸 합치기 / 나누기'), ('W / H', '너비 / 높이 같게'), ('L / C', '테두리 / 배경'),
                          ('Ctrl+방향키', '칸 크기 조절'), ('Shift+방향키', '칸 범위 늘리기'), ('Alt+Insert / Alt+Delete', '줄·칸 추가 / 지우기')]),
    ('엑셀', [('Ctrl+1', '셀 서식'), ('Alt+Enter', '셀 안 줄바꿈'), ('F4', '반복 / 절대참조'), ('Ctrl+;', '오늘 날짜'),
            ('Ctrl+PageUp / Down', '앞 / 뒤 시트'), ('F12', '다른 이름으로 저장')]),
    ('윈도우', [('윈도우+E', '탐색기'), ('윈도우+D', '바탕화면'), ('윈도우+Shift+S', '화면 캡처'), ('윈도우+V', '클립보드 기록'),
              ('윈도우+L', '화면 잠금'), ('윈도우+← / →', '창 왼쪽 / 오른쪽 반')]),
]

PRESETS = {
    '진행표': [['시간', '내용', '담당', '비고'], ["14:00~14:10(10')", '개회 및 국민의례', '사회자', ''],
             ["14:10~14:20(10')", '인사 말씀', '기관장', ''], ["14:20~15:00(40')", '주제 발표', '발표자', ''],
             ["15:00~15:30(30')", '질의응답 및 폐회', '사회자', '']],
    '일정표': [['추진 과제', '1월', '2월', '3월', '4월', '5월', '6월'], ['계획 수립', '●', '●', '', '', '', ''],
             ['의견 수렴', '', '●', '●', '', '', ''], ['시범 운영', '', '', '●', '●', '●', ''], ['결과 보고', '', '', '', '', '●', '●']],
    '순서도': [['계획 수립', '▶', '의견 수렴', '▶', '시범 운영', '▶', '결과 보고'], ['1월', '', '2~3월', '', '4~5월', '', '6월']],
    '행사계획표': [['구분', '내용'], ['행사명', ''], ['일시', ''], ['장소', ''], ['참석 대상', ''], ['주요 내용', ''], ['소요 예산', '']],
    '보고자 칸': [['보고자', '과장', '팀장', '담당'], ['성명', '', '', ''], ['연락처', '', '', '']],
}

BOXN = ('제목', '글상자', '참고', '붙임 상자')
MARKS = [('노랑', (255, 242, 0)), ('주황', (255, 192, 128)), ('연두', (180, 240, 120)), ('하늘', (150, 220, 255)),
         ('분홍', (255, 170, 210))]

SPECIAL = list('ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ□■○●◎◇◆△▲▽▼☆★※＊·ㆍ‥…▶▸▷→←↑↓↔⇒⇔☞☎✓☑▣「」『』《》〈〉【】①②③④⑤⑥⑦⑧⑨⑩㉮㉯㉰㉱㈜℃㎡m²㎞㎏㎎㎖±×÷≤≥≠∼￦%‰')

# 단축키 (한글 창에서도 동작): Ctrl+Alt+키
HOTKEYS = [('1', '□'), ('2', '○'), ('3', '-'), ('4', '※'), ('5', '*'), ('T', '제목'), ('B', '글상자'),
           ('R', '참고'), ('E', '끝.'), ('D', '공문 날짜'), ('M', '금액 한글화'), ('A', 'AI → 개조식'), ('Q', '선택 정리')]

HELP = {
    '사진 표': '사진 여러 장을 한 줄에 1~4장씩 표로 (크기 소·중·대, 선 위아래 진하게·점선·투명, 설명 = 파일 이름 괄호 안 글)',
    '사진 2장': '지난 설정으로 한 줄에 2장 (설명 칸 포함)',
    '사진 3장': '지난 설정으로 한 줄에 3장 (설명 칸 포함)',
    '머리말 한 줄': '머리말 오른쪽에 네모 칸: 부서 / 직위 이름(전화)',
    '머리말 날짜': '머리말 오른쪽에: 12. 17. 부서 직위 이름',
    '머리말 붙임': '머리말 오른쪽에 <붙임 1>',
    '머리말 날짜 2줄': '머리말에 날짜 | 국장(전화) / 과장(전화) 표',
    '머리말 2줄': '머리말에 보고자 2줄 표',
    '머리말 3줄': '머리말에 보고자 3줄 표',
    '보고자 줄': '머리말에 들어갈 사람·전화 고치기 (한 번 적으면 저장)',
    '머리말 여백': '위쪽 여백 / 머리말 길이(mm)를 한 번에',
    '머리말 지우기': '머리말 내용 지우기',
    '머리말 탈출': '머리말 편집에서 본문으로',
    '증감 문장 정수': '30명 > 40명 → 30명→40명으로 33% 증가(10명 ↑) · %는 %p',
    '증감 문장 소수': '68.7kg > 73.1kg → 68.7kg→73.1kg으로 6.4% 증가(4.4kg ↑)',
    '엑셀 창': '엑셀 버튼판을 따로 띄웁니다 (엑셀 옆에 두고 쓰기). 엑셀이 없으면 새로 엽니다',
    '엑셀 항목': '맑은 고딕 11 진하게 + 가운데 + 노란 배경 (표 머리줄)',
    '엑셀 예시': '맑은 고딕 11 기울임 하늘색 (예시 글자)',
    '엑셀 글꼴': '맑은 고딕 11로',
    '엑셀 글자 크기': '맑은 고딕 + 그 크기로 (진하게·파랑은 버튼대로)',
    '엑셀 값만 붙임': '복사해 둔 칸을 값만 붙여넣기 (수식·서식 빼고)',
    '엑셀 서식 붙임': '복사해 둔 칸의 서식만 붙여넣기',
    '엑셀 랜덤': '선택한 줄들을 무작위로 섞기 (추첨 순서 등)',
    '엑셀 인쇄범위': '선택 범위를 인쇄 범위로, 가로 1쪽에 맞춤',
    '엑셀 기본화면': '페이지 나누기 미리보기 → 기본 화면, 100%, 눈금선 보이기',
    '엑셀 보호 해제': '숨긴 시트·행·열 보이기 + 암호 없는 시트 보호 풀기',
    '엑셀 아래 개수': '열마다 아래 칸에 비어 있지 않은 칸 개수 수식',
    '날짜 넣기': '오늘 날짜를 여러 모양으로 (2026. 12. 17.(목), 2026-12-17, 이번 주 월~금 …)',
    '엑셀 개수 새 시트': '선택 범위의 값(O, X, o …)마다 몇 개인지 새 시트에 표로',
    '엑셀 1열 순서': '1열에 원하는 순서(직제·시도 순), 2열부터 섞인 자료를 함께 선택 → 2열 값이 1열 순서대로 정렬',
    '엑셀 순번': '선택한 첫 열에 1, 2, 3 … (되돌리기 가능)',
    '엑셀 공백': '칸 안의 앞뒤 공백·겹친 공백 정리',
    '엑셀 숫자만': '칸에서 숫자만 남기기 (010-1234 → 0101234)',
    '엑셀 천원': '숫자를 1,000으로 나눠 천원 단위로 (되돌리기 가능)',
    '엑셀 백만원': '숫자를 1,000,000으로 나눠 백만원 단위로',
    '엑셀 만나이': '생년월일(날짜) 칸을 고르면 오른쪽 칸에 오늘 기준 만 나이',
    '엑셀 텍스트': '앞의 0이 안 사라지게 보이는 대로 입력 (텍스트 형식)',
    'G서식 변신': 'ChatGPT 답(제목: 네모: 동그라미: 바: 표: 시간계획표: 목적: …)을 복사해 두고, 한글에서 넣을 곳을 누른 뒤 이 버튼 → 공문 서식으로',
    'AI 주의사항': '개인정보·비공개 내용은 AI에 넣지 않기 등',
    '사업 제목 20개': '드래그한 사업 내용으로 ChatGPT에 사업명 20개를 부탁하는 요청문',
    '어투 변환': '드래그한 글을 공문 어투로 바꿔 달라는 ChatGPT 요청문',
    'G서식 요청': '아무 글이나 제목:/네모:/동그라미: 서식으로 다시 짜 달라는 ChatGPT 요청문 → 답을 G서식 변신',
    '날짜 계산기': '며칠 뒤·며칠 전(근무일만도), 두 날짜 사이 일수. 2026·2027 공휴일 포함, 고쳐 쓸 수 있음',
    '회신문': '받은 공문 글을 드래그 → 문서 끝에 "1. 관련: 기관 문서번호(날짜) 「제목」 2. 위 호와 관련하여…" 회신문 뼈대',
    '공문 순화': '드래그한 글의 금번→이번, 익일→다음 날, 송부→보냄, 개최코자→개최하고자 등을 쉬운 말로',
    '메일 머지': '같은 틀에 {이름} {부서} 자리만 명단(엑셀 복사)대로 바꿔 여러 장',
    '메모장': '자주 쓰는 문구를 적어 두는 메모 (자동 저장, 커서 자리에 넣기)',
    'ChatGPT 프롬프트': '[입력내용] + 서식 요청문 창 열기',
    '제목': '선택한 줄을 테두리·배경이 있는 제목 상자(표)로',
    '붙임 상자': '남색 [붙임] 칸 + 위아래 선 제목 (빈 줄에서 누르면 "제목" 자리표시로)',
    '표지': '파란 줄 사이 큰 제목 + 날짜 + 맨 아래 로고(등록한 로고, 없으면 기관·부서 이름). 다음 쪽부터 본문. 제목을 드래그하고 누르면 그 글로',
    '진행표': '행사 진행표(시간·내용·담당·비고)를 커서 자리에',
    '일정표': '월별 추진 일정표(●)를 커서 자리에',
    '순서도': '계획 수립 ▶ 의견 수렴 ▶ … 추진 절차 표를 커서 자리에',
    '행사계획표': '행사명·일시·장소·대상·내용·예산 표를 커서 자리에',
    '보고자 칸': '보고자·과장·팀장·담당 결재 칸 표를 커서 자리에',
    '조직도': '들여쓴 조직 목록을 드래그하고 누르면 조직도 표로 (맨 위 남색, 부서 하늘색, 팀은 아래로)',
    '조직도 예시': '커서 자리에 조직 목록 예시를 넣기 (드래그해서 [조직도]로 연습)',
    '양식': '빈 줄에 커서를 두고 누르면 제목·Ⅰ 소제목·□ ○·표가 갖춰진 문서 뼈대가 한 번에',
    '소제목 넣기': '남색 번호 칸 + 소제목 + □ 줄 (번호는 누를 때마다 Ⅰ Ⅱ Ⅲ…)',
    '글꼴': '드래그한 글(없으면 지금 문단)을 이 글꼴·크기로',
    '로고 넣기': '등록한 기관 로고 그림을 커서 자리에 (처음 한 번은 그림 파일을 고릅니다)',
    '로고 바꾸기': '로고 그림 파일을 다시 고르기',
    '키워드 서식 넣기': '"네모: 내용" "참고: 제목" "소제목: 개요" "표: 칸 : 칸" 줄들을 □○- · 참고 · 번호 상자 · 표로 한 번에',
    '키워드 예제': '커서 자리에 키워드 예제 줄을 넣기 (드래그해서 [키워드 서식 넣기]로 연습)',
    '자간 −1': '글자 사이를 1% 좁게 (줄이 한 글자 넘칠 때)',
    '자간 +1': '글자 사이를 1% 넓게',
    '자간 0': '자간을 0으로 되돌리기',
    '표정리 All In One': '커서가 있는 표를 한 번에: 이상한 공백·배경색·형광 지움 → 맑은 고딕·가운데·진한 첫 줄(하늘색) → 공문식 테두리 → 너비를 본문 폭에 맞춤',
    '자간 사냥': '한 줄 맞춤(영주시 업무서식): 두 줄로 넘어간 문단을 자간을 1%씩 줄여(한도까지) 한 줄로. 한도까지 줄여도 길면 두 줄로 두고 둘째 줄을 글자 시작에 맞춤. 글머리(□ ○ -)는 자간 그대로. [사냥 설정]에서 꼬리 글자만 당기기로 바꿀 수 있음',
    '문단 간격 맞추기': '□ ○ - ※ 종류마다 문단 위 간격을 같게, 띄우려고 넣은 빈 줄은 지우고 간격으로. 줄 간격(문단 안)과 문단 간격(문단 사이)을 구분해 깔끔하게',
    '한 쪽에 맞추기': '다음 쪽으로 조금 넘친 내용을 한 쪽에 들어가게. 줄간격 → 글자 크기 → 자간 순으로 조금씩 줄이다가 들어가면 멈춤. 드래그하면 그 부분만, 안 하면 지금 쪽 + 다음 쪽. 너무 많이 넘치면 원래대로 되돌림',
    '사냥 설정': '자간 사냥 기준: 몇 글자 이하 꼬리줄을, 자간 몇 %까지 줄여 당길지',
    '어절 정리 해제': '[어절 정리]를 풀기: 글자 단위 줄바꿈 + 자간 0',
    '반으로 가르기': '지금 칸을 세로로 두 칸으로 나누기',
    '합치고 진하게': '드래그한 칸들을 합치고 바깥 테두리를 진하게 (조직도 상자)',
    '글상자': '선택한 줄을 위아래 굵은 선 회색 상자(표)로. 여러 줄은 한 상자에',
    '참고': '남색 [참고] 칸 + 위아래 선 제목 (빈 줄에서 누르면 "제목" 자리표시로)',
    '단축키': '한글·엑셀·윈도우 단축키와 이 프로그램 단축키를 한눈에 (한글 문서로 뽑기 가능)',
    '보고자': '오른쪽 정렬로 "작성일 + 부서·이름" 한 줄 넣기 (처음에 한 번 입력)',
    '서식 맞추기': '선택한 줄의 □ ○ - ※ 에 맞춰 글꼴·크기·내어쓰기 다시 적용',
    '끝.': '선택한 글 끝에 두 칸 띄우고 "끝."',
    '블록 합계': '선택한 숫자의 합계·평균, 합계는 클립보드로',
    '오늘': '커서 위치에 오늘 날짜', '차주': '다음 주 월~금', '차차주': '다다음 주 월~금', '다음 월간': '다음 달 1일~말일',
    '특수문자': '자주 쓰는 특수문자 표', '새 표': '커서 위치에 공문식 표 (머리행 색칠)',
    '글 → 표': '탭·쉼표·두 칸 띄어쓰기·| 로 나뉜 글을 공문식 표로 (첫 줄은 머리행)',
    '양식 등록': '평소 쓰는 보고서 한 장(.hwpx)을 등록하면 그 부서 칸·제목 표·□ ○ 글꼴·줄간격을 본뜹니다',
    '선택한 글 → 양식 문서': '한글에서 고른 글(첫 줄=제목, □ ○ - ※)을 등록한 양식 모양의 새 문서로 만들어 엽니다',
    '용량 줄이기': '문서 속 사진을 줄여 "_용량축소" 새 파일로 저장 (원본은 그대로)',
    '지금 문서 줄이기': '지금 한글 문서를 사본으로 저장하고 사진을 줄여서 엽니다 (원본은 그대로)',
    '제목(병합)': '선택 범위를 합치고 맑은 고딕 20pt·굵게·가운데',
    '머리행': '맑은 고딕 11pt·굵게·가운데·노란 배경', '기본 글자': '맑은 고딕 11pt·가운데·보통 글자',
    '기울임': '맑은 고딕 11pt·가운데·기울임', '하늘색 글자': '맑은 고딕 11pt·가운데·하늘색 글자',
    '열 너비 맞춤': '내용에 맞춰 칸 너비·줄 높이 자동',
    '날짜 정리': '20260105, 2026.1.5, 26.1.5 같은 날짜를 진짜 날짜(2026-01-05)로',
    '개수 세기': '선택 범위의 값마다 개수 (O 12개, X 3개 …), 결과는 클립보드로',
    '엑셀 직제순': '선택한 줄을 직위 순서(부시장→과장→팀장→주무관, n급)로',
    '산출근거 → 오른쪽': '"5,000원×10명×2회" 칸의 계산 결과를 바로 오른쪽 칸에',
    '빈 줄 지우기': '선택 범위에서 n번째 칸이 빈 줄을 통째로 지웁니다 (되돌리기 안 됨)',
    '파일 취합': '여러 엑셀 파일의 첫 시트를 n번째 줄부터 새 통합문서 하나로',
    '엑셀 되돌리기': '바로 앞 날짜 정리·정렬·산출근거를 되돌립니다 (한 번만)',
    '작은 괄호': '글자들 → (글자들), 글자 크기 2pt 작게',
    '굵은 괄호': '강조내용 → (강조내용), 진하게',
    '노랑 강조': '연노랑 배경 + 진하게',
    '서식 지우기': '진하게·기울임·밑줄·취소선·색·배경을 모두 없애 기본 글자로',
    '어절 정리': '줄 끝에서 낱말이 잘리지 않게(어절 단위) + 글 자간 -10% (글머리·항목명은 그대로라 줄이 안 어긋남). 블록이 없으면 지금 문단',
    '여기서 내어쓰기': '커서 위치에서 내어쓰기 (한글 Shift+Tab 과 같음)',
    '윗첨자 *': '커서 자리에 윗첨자 * 넣기 (주석 표시)',
    '앞에 붙이기': '선택한 칸마다 앞에 같은 글을 붙입니다 (예: 7 → 7월…)',
    '뒤에 붙이기': '선택한 칸마다 뒤에 같은 글을 붙입니다 (예: 명, 원)',
    '칸 안 바꾸기': '선택한 칸 안에서만 글을 찾아 바꿉니다',
    '캡션 넣기': '커서가 있는 표에 캡션(표 번호·제목 자리)을 답니다',
    '서식 점검': '문서 전체 문단의 글꼴·크기·자간·장평·줄 간격·스타일·여백을 세어 서로 다른 것을 알려 줍니다',
    '문서 검사': '열린 문서의 오타·띄어쓰기·날짜·시각·숫자 표기·괄호 짝·자간을 찾아 목록으로. 두 번 누르면 그 자리로, 한 번에 고치기도 됩니다',
    '목차 쪽 번호': '목차(제목 …… 쪽) 줄마다 그 제목이 실제로 있는 쪽을 찾아 쪽 번호를 고칩니다. 본문에 새로 넣은 제목(목차 제목과 같은 모양)이 목차에 없으면 바로 위 목차 줄을 복사해 넣고 쪽 번호까지. 문서를 고친 뒤 마지막에 누르세요',
    '문단 다듬기': '문서 본문 문단마다 정렬·어절(단어 안 잘리게)·내어쓰기(□ ○ - 뒤 첫 글자에 맞춤)·줄 간격을 한 번에 맞춥니다',
    '여백 기준': '여백 기준 하나를 골라 문서 전체(모든 구역)를 그 여백으로 맞춥니다',
    '문서 취합': '부서에서 받은 한글 파일 여러 개를 새 문서 하나로 합칩니다 (용지·여백 통일, 부서 소제목, 새 쪽, 자간 정리). 저장한 명단(직제순·팀별) 순서로 정렬하고, [제출 현황 체크]로 안 낸 부서를 O·X 표와 엑셀로 확인합니다.',
    '조직도 그리기': '투명 격자표에 칸을 드래그해 합치고 선·다리·색을 입혀 복잡한 조직도를 직접 그립니다',
    '단위 넣기': '표 위 빈 줄에 (단위: 원) 같은 글을 오른쪽 정렬로 넣습니다',
    '가로 비율': '숫자 칸마다 같은 줄 합계 대비 비율을 아래에 (31.1%) 처럼 넣습니다',
    '세로 비율': '숫자 칸마다 같은 열 합계 대비 비율을 아래에 넣습니다',
    '표 증감': '[2023 | 2024 | 증감] 세 칸을 ↘ 드래그 → 맨 끝 칸에 증감 계산',
    '순번 채우기': '표에서 ↘ 드래그: 왼쪽 위 칸 숫자부터 1씩 늘려 채우기',
    '칸 콤마': '표에서 ↘ 드래그: 숫자에 세 자리 콤마 10000 → 10,000',
    '합계 ↓': '드래그 없이: 합계 넣을 빈 칸(또는 숫자 칸)에 커서만 두고 누르면 그 열 숫자 합. 빈 칸이 없으면 줄을 하나 늘려서',
    '역합계 ↑': '표에서 ↘ 드래그: 맨 윗줄(합계 줄)에 아래 칸들의 합계',
    '다중비율': '[구분 | 값 | 비율] ↘ 드래그: 맨 끝 칸에 각 값의 비율(%)',
    '표 자동 계산': '드래그 필요 없음. 표 안 아무 칸에 커서만 두고 누르면 금액 = 단가 × 수량(개수), 합계·계·소계 줄 = 위 숫자 더하기를 한 번에',
    '곱': '[단가 | 개수 | 금액] ↘ 드래그: 금액 칸 = 단가 × 개수. 드래그 없이 금액 칸에 커서만 두고 눌러도 그 열 전체를 계산',
    '콤마 빼기': '10,000 → 10000',
    '평균 ↓': '맨 아래 줄에 위 칸들의 평균',
    '←합': '줄마다 맨 앞 칸(합계)에 뒤 칸들의 합',
    '합→': '드래그 없이: 합계 넣을 빈 칸(또는 숫자 칸)에 커서만 두고 누르면 그 줄 숫자 합. 빈 칸이 없으면 칸을 하나 늘려서',
    '÷천': '숫자를 1,000으로 나누기 (원 → 천원)',
    '×천': '숫자에 1,000 곱하기 (천원 → 원)',
    '값(비율%)': '15 → 15(30%): 선택한 숫자 합계 대비 비율을 괄호로',
    '괄호 빼기': '15(30%) → 15: 괄호와 그 안 글 지우기',
    '공백 빼기': '칸 안의 띄어쓰기를 모두 지우기',
    '상단': '칸 안 글을 위로 붙이기',
    '중단': '칸 안 글을 세로 가운데로',
    '하단': '칸 안 글을 아래로 붙이기',
    '한줄': '두 줄로 넘어간 칸 글을 자간·장평을 줄여 한 줄로',
    '한줄 취소': '자간 0·장평 100 으로 되돌리기',
    '가이드 문서 만들기': '보고서 양식·소제목·ChatGPT 초안·표지·보고자 머리말 쪽으로',
    '가이드 글머리': '□ ○ - 글머리·제목·괄호·글꼴·자간·형광·특수문자 쪽으로',
    '가이드 글 다듬기': '줄 정리·공문 순화·번호·정렬·AI 다듬기 쪽으로',
    '가이드 숫자': '금액 한글·콤마·증감 문장·공문 날짜·날짜 계산기 쪽으로',
    '가이드 표': '표정리 All In One·테두리·칸 계산·표 양식·엑셀 버튼판 쪽으로',
    '가이드 검사': '자간 사냥·사진 표·용량 줄이기·기관 양식·용지 여백 쪽으로',
    '가이드 업무': '날짜 계산기·회신문·메일 머지·메모장·조직도 쪽으로',
    '빈 조직도': '층(한 단의 상자 수)을 정하고 2단~8단을 누르면 빈 조직도 상자가 만들어집니다 (한 줄에 4단까지)',
    '회의실 배치도': '참석 명단 표 안에 커서를 두고 누르면 U자 회의실 배치도 (첫 사람은 아래 가운데, 나머지는 왼쪽·오른쪽 번갈아)',
    '참석자 명단 양식': '연번·소속·직위·성명·비고 명단 표를 커서 자리에',
    '문서 검사': '웹 공문 도우미를 엽니다 → [검사·파일] → [문서 검사]에 한글·PDF 파일을 넣으면 오타·띄어쓰기·자간·줄 간격을 짚어 줍니다',
    '실습 예제': '새 한글 문서에 버튼 연습용 표와 글을 만들어 줍니다',
    '금액 비율': '450,000천원 드래그 → 기 5·도 3·군 2 넣고 분배 → 450,000천원(기 225,000, 도 135,000, 군 90,000)',
    'AI 개조식으로': '선택한 글을 Claude가 □ ○ - 개조식으로 바꿉니다',
    'AI 문장 다듬기': '기호·줄은 그대로 두고 끝맺음을 ~함·~임으로 짧게',
    'AI 맞춤법': '맞춤법·띄어쓰기·공문서 날짜·금액 표기만 바로잡기',
    'AI 요약': '선택한 글의 핵심을 3~5줄 개조식으로',
    'AI 직접 요청': '위 칸에 적은 요청대로 선택한 글을 고칩니다',
    'AI 초안': '선택한 메모(또는 빈 메모)로 Claude가 초안을 써서 커서 자리에 넣습니다',
    'AI 키': 'Claude API 키를 넣으면 버튼 하나로 바로 고쳐 넣습니다. 키는 이 PC에 암호화해 둡니다',
    'AI 복사': '키 없이: 요청문을 복사하고 claude.ai 를 엽니다. 받은 답을 복사해 오면 [복사한 답 넣기]',
    'AI 붙이기': 'claude.ai 등에서 복사해 온 답(마크다운)을 □ ○ 개조식으로 바꿔 선택 자리에 넣습니다',
    '초안 뼈대': '문서 종류별 목차(□ ○)를 넣기. 글을 선택하고 누르면 그 글이 "주요 내용" 아래로',
}


VERSION = '2026.12.23-c'


def _try_call(f, *a):
    try:
        return f(*a)
    except Exception:
        return None


def load_conf():
    try:
        with open(CONF, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}


def save_conf(c):
    try:
        os.makedirs(os.path.dirname(CONF), exist_ok=True)
        with open(CONF, 'w', encoding='utf-8') as f:
            json.dump(c, f, ensure_ascii=False)
    except Exception:
        pass


class App:
    def __init__(self, root):
        self.root = root
        self.hwp = Hwp()
        self.conf = load_conf()
        self._sticky = 0
        root.title('공문 도우미 ' + VERSION)
        root.attributes('-topmost', True)
        self.FILLS, self.SPECIAL = FILLS, SPECIAL
        root.configure(bg='white')
        root.protocol('WM_DELETE_WINDOW', self.quit)

        st = ttk.Style()
        try:
            st.theme_use('clam')
        except tk.TclError:
            pass
        st.configure('TNotebook', background='white', borderwidth=0)
        st.configure('TNotebook.Tab', font=FONT_B, padding=(12, 4))
        st.map('TNotebook.Tab', background=[('selected', LIME)])

        # ----- 머리 -----
        top = tk.Frame(root, bg=HEAD)
        top.pack(fill='x')
        tk.Label(top, text='공문 도우미', bg=HEAD, fg=GREEN, font=('맑은 고딕', 11, 'bold')).pack(side='left', padx=6, pady=4)
        tk.Label(top, text=VERSION[5:], bg=HEAD, fg='#5d7a70', font=('맑은 고딕', 7)).pack(side='left')
        self.modeb = tk.Label(top, text='', bg='white', fg=GREEN, font=FONT_B, cursor='hand2', padx=4, highlightthickness=1, highlightbackground='#b9dcc8')
        self.modeb.pack(side='right', padx=(2, 4))
        self.modeb.bind('<Button-1>', lambda e: self.set_mode('detail' if self.mode == 'compact' else 'compact'))
        self.pin = tk.BooleanVar(value=True)
        tk.Checkbutton(top, text='맨위', variable=self.pin, bg=HEAD, fg=GREEN, selectcolor='white',
                       activebackground=HEAD, font=FONT,
                       command=lambda: root.attributes('-topmost', self.pin.get())).pack(side='right')
        self.conn = tk.Label(top, text='● 연결', bg=HEAD, fg='#c0392b', font=FONT_B, cursor='hand2')
        self.conn.pack(side='right', padx=4)
        self.conn.bind('<Button-1>', lambda e: self.connect())

        # ----- 빠른 줄 (자세히 화면) -----
        self.detail_f = tk.Frame(root, bg='white')
        q = tk.Frame(self.detail_f, bg='white')
        q.pack(fill='x', padx=6, pady=(6, 2))
        for i, (t, cmd, strong) in enumerate([
                ('↶ 되돌리기', lambda: self.do_act('Undo', '되돌렸습니다'), False),
                ('↷ 다시', lambda: self.do_act('Redo', '다시 실행했습니다'), False),
                ('선택 정리', lambda: self.run('선택 정리'), True),
                ('표 밖으로', lambda: self.do_act('CloseEx', '밖으로 나왔습니다'), False)]):
            self.btn(q, t, cmd, strong, help_key=t).grid(row=0, column=i, sticky='nsew', padx=1)
            q.columnconfigure(i, weight=1)

        # ----- 아래 알림 (먼저 자리 잡기) -----
        bot = tk.Frame(root, bg='white')
        bot.pack(fill='x', side='bottom')
        self.hk_on = tk.BooleanVar(value=self.conf.get('hotkeys', True))
        hk = self.hk_row = tk.Frame(bot, bg='white')
        hk.pack(fill='x', side='bottom')
        tk.Checkbutton(hk, text='단축키 Ctrl+Alt+숫자·글자', variable=self.hk_on, bg='white', font=FONT,
                       command=self.hotkey_toggle).pack(side='left', padx=4)
        tk.Button(hk, text='목록 보기', font=FONT, relief='flat', bg='white', fg=GREEN, cursor='hand2',
                  command=self.hotkey_help).pack(side='left')
        self.msg = tk.Label(bot, text='한글에서 글을 드래그한 뒤 버튼을 누르세요.\n블록이 없으면 커서가 있는 줄에 적용됩니다.',
                            bg=LIME, fg=INK, font=FONT, justify='left', anchor='w', wraplength=290, padx=8, pady=5)
        self.msg.pack(fill='x', side='bottom')
        root.bind('<Configure>', self._wrap)

        nb = ttk.Notebook(self.detail_f)
        nb.pack(fill='both', expand=True, padx=6, pady=4)
        self.tab_doc(nb)
        self.tab_table(nb)
        self.tab_work(nb)
        self.tab_excel(nb)
        self.tab_ai(nb)
        self.hwp.measure = self._measure
        self.form_bullets = None
        self._form_style()
        self.xl = Xl()
        self.cp = Compact(self, root)
        self.mode = None
        self.set_mode(self.conf.get('mode', 'compact'), first=True)

        root.after(300, lambda: self.connect(quiet=True))
        self.hk_thread = None
        self.hk_tid = None
        if self.hk_on.get():
            self.hotkeys_start()

    def _measure(self, face, size, bold, text):
        """이 PC에 깔린 실제 글꼴로 글자 폭을 잰다 (pt). 글꼴이 없으면 None"""
        from tkinter import font as tkfont
        if face not in tkfont.families(self.root):
            return None
        f = tkfont.Font(root=self.root, family=face, size=-100, weight='bold' if bold else 'normal')
        px = f.measure(text.replace('\t', ' '))
        return px / 100.0 * size

    def _wrap(self, e=None):
        try:
            self.msg.configure(wraplength=max(200, self.root.winfo_width() - 24))
        except tk.TclError:
            pass

    # ---------- 만들기 도우미 ----------
    def btn(self, parent, text, cmd, strong=False, bg=None, fg=None, help_key=None):
        b = tk.Button(parent, text=text, command=cmd, font=FONT_B if strong else FONT,
                      bg=bg or (SOFT if strong else 'white'), fg=fg or (GREEN if strong else INK),
                      activebackground=LIME, relief='solid', bd=1, padx=2, pady=3, cursor='hand2')
        key = help_key or text
        d = self.desc(key)
        if d:
            b.bind('<Enter>', lambda e: self.say('%s: %s' % (text, d), hover=True))
        return b

    def section(self, parent, title):
        f = tk.Frame(parent, bg='white')
        f.pack(fill='x', pady=(6, 0))
        if title:
            tk.Label(f, text=title, bg='white', fg=GREEN, font=FONT_B, anchor='w').pack(fill='x')
        g = tk.Frame(f, bg='white')
        g.pack(fill='x')
        return g

    def grid(self, g, items, cols, strong=()):
        for i, it in enumerate(items):
            name, label = it if isinstance(it, tuple) else (it, it)
            self.btn(g, label, lambda n=name: self.run(n), name in strong, help_key=name).grid(
                row=i // cols, column=i % cols, sticky='nsew', padx=1, pady=1)
        for c in range(cols):
            g.columnconfigure(c, weight=1)

    def scroll_tab(self, nb, title):
        """내용이 길면 위아래로 굴려 볼 수 있는 탭"""
        outer = tk.Frame(nb, bg='white')
        nb.add(outer, text=title)
        cv = tk.Canvas(outer, bg='white', highlightthickness=0)
        sb = ttk.Scrollbar(outer, orient='vertical', command=cv.yview)
        f = tk.Frame(cv, bg='white', padx=4)
        win = cv.create_window(0, 0, window=f, anchor='nw')
        cv.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        cv.pack(side='left', fill='both', expand=True)

        def fit(e=None):
            cv.configure(scrollregion=cv.bbox('all'))
            cv.itemconfigure(win, width=cv.winfo_width())
        f.bind('<Configure>', fit)
        cv.bind('<Configure>', fit)

        if not hasattr(self, '_scrolls'):
            self._scrolls = []

            def wheel(e):
                w = self.root.winfo_containing(e.x_root, e.y_root)
                for c, inner in self._scrolls:
                    p = w
                    while p is not None and p is not c:
                        p = p.master
                    if p is c and inner.winfo_reqheight() > c.winfo_height():
                        d = -1 if (getattr(e, 'num', 0) == 4 or e.delta > 0) else 1
                        c.yview_scroll(d * 2, 'units')
                        return
            for ev in ('<MouseWheel>', '<Button-4>', '<Button-5>'):
                self.root.bind_all(ev, wheel, add='+')
        self._scrolls.append((cv, f))
        return f

    # ---------- 탭: 문서 ----------
    def tab_doc(self, nb):
        f = self.scroll_tab(nb, '문서')

        g = self.section(f, '머리·상자')
        self.grid(g, ['제목', 'Ⅰ 소제목', '보고자', '글상자', '참고', '붙임', '끝.', '서식 맞추기'], 4,
                  strong={'제목', '글상자'})

        g = self.section(f, '글머리 (단계별 글꼴·내어쓰기 자동)')
        for i, b in enumerate(['□', '○', '-', '*', '※']):
            tk.Button(g, text=b, command=lambda n=b: self.run(n), font=('맑은 고딕', 13, 'bold'),
                      bg='white', fg=INK, activebackground=LIME, activeforeground=INK,
                      relief='solid', bd=1, cursor='hand2').grid(row=0, column=i, sticky='nsew', padx=1, pady=1)
            g.columnconfigure(i, weight=1)
        g2 = tk.Frame(g, bg='white')
        g2.grid(row=1, column=0, columnspan=5, sticky='nsew')
        self.grid(g2, ['글머리 지우기', ('( ) 괄호', '( )'), ('「 」', '「 」'), ('『 』', '『 』'), '개조식 어미'], 5)

        g = self.section(f, '날짜·숫자')
        self.grid(g, ['오늘', '차주', '차차주', ('다음 월간', '다음 달'),
                      '공문 날짜', '금액 한글화', '블록 합계', '만나이'], 4, strong={'공문 날짜', '금액 한글화'})
        self.btn(g, '금액 비율 분배 (국·도·시 …)', self.split_win, help_key='금액 비율').grid(
            row=2, column=0, columnspan=4, sticky='nsew', padx=1, pady=1)

        g = self.section(f, '강조 (드래그한 글)')
        for i, (t, cmd) in enumerate([('작은 괄호', lambda: self.emph('small')), ('굵은 괄호', lambda: self.emph('bold')),
                                      ('노랑 강조', lambda: self.emph('mark')), ('서식 지우기', lambda: self.hw('plain_chars', '기본 글자로 바꿨습니다')),
                                      ('어절 정리', lambda: self.hw('keep_words', '낱말이 줄 끝에서 안 잘리게 정리했습니다 (자간 -10%)')),
                                      ('여기서 내어쓰기', lambda: self.do_act('ParagraphShapeIndentAtCaret', '여기서 내어쓰기를 했습니다')),
                                      ('윗첨자 *', lambda: self.hw('star_super', '윗첨자 * 를 넣었습니다'))]):
            self.btn(g, t, cmd, bg='#fff2a8' if t == '노랑 강조' else None).grid(row=i // 4, column=i % 4, sticky='nsew', padx=1, pady=1)
        for c in range(4):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '형광 (드래그한 글)')
        for i, (n, rgb) in enumerate(MARKS + [('지우기', None)]):
            tk.Button(g, text=n, bg='#%02x%02x%02x' % rgb if rgb else 'white', fg=INK, font=FONT, relief='solid', bd=1,
                      cursor='hand2', command=lambda r=rgb, n=n: self.mark(r, n)).grid(
                row=0, column=i, sticky='nsew', padx=1, pady=1)
            g.columnconfigure(i, weight=1)

        g = self.section(f, '자간 (드래그한 글, 없으면 지금 문단)')
        for i, (t, cmd) in enumerate([('자간 −1', lambda: self.space(-1)), ('자간 +1', lambda: self.space(1)),
                                      ('자간 0', lambda: self.space(None)),
                                      ('어절 정리 해제', lambda: self.hw('unkeep_words', '어절 정리를 풀었습니다 (자간 0)'))]):
            self.btn(g, t, cmd, help_key=t).grid(row=0, column=i, sticky='nsew', padx=1, pady=1)
            g.columnconfigure(i, weight=1)
        self.btn(g, '자간 사냥 (꼬리 줄 당기기)', lambda: self.hunt(), True, help_key='자간 사냥').grid(row=1, column=0, columnspan=3, sticky='nsew', padx=1, pady=1)
        self.btn(g, '사냥 설정', self.hunt_opt, help_key='사냥 설정').grid(row=1, column=3, sticky='nsew', padx=1, pady=1)
        self.btn(g, '📄 한 쪽에 맞추기 (넘친 줄 당기기)', self.fit_page, True, help_key='한 쪽에 맞추기').grid(row=2, column=0, columnspan=4, sticky='nsew', padx=1, pady=1)

        self.btn(g, '↕ 문단 간격 맞추기 (빈 줄 → 간격)', self.gap_win, True, help_key='문단 간격 맞추기').grid(row=3, column=0, columnspan=4, sticky='nsew', padx=1, pady=1)

        g = self.section(f, '바꾸기')
        self.grid(g, ['AI → 개조식', '공문 → AI', '엔터 정리', '여백 정리'], 2, strong={'AI → 개조식'})

        g = self.section(f, '줄마다 (드래그한 줄)')
        self.grid(g, ['맨앞 어절 빼기', '맨뒤 어절 빼기', '무작위 정렬'], 3)

        g = self.section(f, '키워드 서식 ("네모: 내용" 처럼 적고 드래그)')
        self.btn(g, '키워드 서식 넣기', self.kw_apply, True).grid(row=0, column=0, sticky='nsew', padx=1, pady=1)
        self.btn(g, '설명·예제 넣기', self.kw_example, help_key='키워드 예제').grid(row=0, column=1, sticky='nsew', padx=1, pady=1)
        for c in range(2):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '순번·정렬·기타')
        for col, (label, names) in enumerate([
                ('순번 ▾', ['1.', '가.', '1)', '가)', '(1)', '(가)', '①']),
                ('정렬 ▾', ['오름차순', '내림차순', '짧은 차순', '중복 줄 제거', '빈 줄 없애기', '콤마 넣기', '콤마 빼기'])]):
            mb = tk.Menubutton(g, text=label, font=FONT, bg='white', relief='solid', bd=1, cursor='hand2')
            m = tk.Menu(mb, tearoff=0, font=FONT)
            for n in names:
                m.add_command(label='%s   %s' % (n, T.TOOLS[n][1]), command=lambda n=n: self.run(n))
            mb['menu'] = m
            mb.grid(row=0, column=col, sticky='nsew', padx=1, pady=1)
        self.btn(g, '특수문자', self.special, help_key='특수문자').grid(row=0, column=2, sticky='nsew', padx=1, pady=1)
        for c in range(3):
            g.columnconfigure(c, weight=1)

    # ---------- 탭: 표·용지 ----------
    def tab_table(self, nb):
        f = self.scroll_tab(nb, '표·용지')

        g = self.section(f, '새 표')
        self.rows = tk.IntVar(value=4)
        self.cols = tk.IntVar(value=4)
        tk.Spinbox(g, from_=1, to=50, width=3, textvariable=self.rows, font=FONT).grid(row=0, column=0)
        tk.Label(g, text='줄 ×', bg='white', font=FONT).grid(row=0, column=1)
        tk.Spinbox(g, from_=1, to=20, width=3, textvariable=self.cols, font=FONT).grid(row=0, column=2)
        tk.Label(g, text='칸', bg='white', font=FONT).grid(row=0, column=3)
        self.btn(g, '공문식 표 넣기', self.new_table, True, help_key='새 표').grid(row=0, column=4, sticky='nsew', padx=4)
        g.columnconfigure(4, weight=1)

        g = self.section(f, '테두리')
        self.whole = tk.BooleanVar(value=True)
        tk.Checkbutton(g, text='표 전체 (끄면 선택한 칸만)', variable=self.whole, bg='white',
                       font=FONT).grid(row=0, column=0, columnspan=4, sticky='w')
        for i, k in enumerate(BORDERS):
            self.btn(g, k, lambda k=k: self.tbl('table_border', k, '테두리: ' + k, self.whole.get())).grid(
                row=1 + i // 4, column=i % 4, sticky='nsew', padx=1, pady=1)
        for c in range(4):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '표정리 All In One (커서를 표 안에)')
        self.btn(g, '표정리 All In One — 엑셀에서 붙인 표를 공문식으로', self.table_aio, True, help_key='표정리 All In One').grid(row=0, column=0, sticky='nsew', padx=1, pady=1)
        g.columnconfigure(0, weight=1)

        g = self.section(f, '칸 배경색 (선택한 칸, 없으면 지금 칸)')
        for i, (n, rgb) in enumerate(FILLS + [('없음', None)]):
            hexc = '#%02x%02x%02x' % rgb if rgb else 'white'
            tk.Button(g, text=n, bg=hexc, fg=INK, font=FONT, relief='solid', bd=1, cursor='hand2',
                      command=lambda r=rgb, n=n: self.tbl('cell_fill', r, '배경색: ' + n, False)).grid(
                row=i // 5, column=i % 5, sticky='nsew', padx=1, pady=1)
        for c in range(5):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '칸 글자 (선택한 칸, 없으면 지금 칸)')
        for i, (t, fn, arg) in enumerate([('왼쪽', 'cell_align', 'left'), ('가운데', 'cell_align', 'center'),
                                          ('오른쪽', 'cell_align', 'right'), ('굵게', 'cell_font', True),
                                          ('보통', 'cell_font', False)]):
            self.btn(g, t, lambda fn=fn, arg=arg, t=t: self.tbl(fn, arg, '칸 글자: ' + t, False)).grid(
                row=0, column=i, sticky='nsew', padx=1, pady=1)
            g.columnconfigure(i, weight=1)

        g0 = self.section(f, '표 자동 계산 (가장 쉬움)')
        self.btn(g0, '🧮 표 자동 계산 — 표 안 아무 칸에 커서만 두고 누르기', self.auto_calc, True,
                 help_key='표 자동 계산').pack(fill='x', padx=1, pady=1)
        g = self.section(f, '칸 계산 (표에서 ↘ 방향으로 드래그)')
        order = ['순번 채우기', '칸 콤마', '콤마 빼기', '곱', '합계 ↓', '역합계 ↑', '←합', '합→',
                 '평균 ↓', '÷천', '×천', '다중비율', '값(비율%)', '괄호 빼기', '공백 빼기']
        for i, n in enumerate(order):
            self.btn(g, n, lambda n=n: self.cell_op(n), n in ('곱', '합계 ↓'), help_key=n).grid(
                row=i // 4, column=i % 4, sticky='nsew', padx=1, pady=1)
        mb = tk.Menubutton(g, text='표 증감 ▾', font=FONT_B, bg='white', relief='solid', bd=1, cursor='hand2')
        m = tk.Menu(mb, tearoff=0, font=FONT)
        for n, d in C.DELTA_MODES.items():
            m.add_command(label='%s   %s' % (n, d), command=lambda n=n: self.cell_op('표 증감', n))
        mb['menu'] = m
        mb.grid(row=3, column=3, sticky='nsew', padx=1, pady=1)
        mb.bind('<Enter>', lambda e: self.say('표 증감: ' + HELP['표 증감'], hover=True))
        for c in range(4):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '칸 글 (선택한 칸)')
        for i, (n, cmd) in enumerate([
                ('앞에 붙이기', lambda: self.cell_op('앞에 붙이기')), ('뒤에 붙이기', lambda: self.cell_op('뒤에 붙이기')),
                ('칸 안 바꾸기', lambda: self.cell_op('칸 안 바꾸기')), ('캡션 넣기', lambda: self.hw('caption', '캡션을 넣었습니다. 캡션 글을 고쳐 쓰세요.')),
                ('상단', lambda: self.tbl('cell_valign', 'top', '세로 정렬: 위', False)),
                ('중단', lambda: self.tbl('cell_valign', 'center', '세로 정렬: 가운데', False)),
                ('하단', lambda: self.tbl('cell_valign', 'bottom', '세로 정렬: 아래', False)),
                ('한줄', lambda: self.one_line(False)), ('한줄 취소', lambda: self.one_line(True))]):
            self.btn(g, n, cmd, help_key=n).grid(row=i // 4, column=i % 4, sticky='nsew', padx=1, pady=1)
        for c in range(4):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '테두리 박스 (선택한 칸 묶음 바깥)')
        for i, (n, rgb, w) in enumerate([('검정', (0, 0, 0), 0.4), ('파랑', (0, 51, 204), 0.4), ('빨강', (204, 0, 0), 0.4),
                                         ('검정 굵게', (0, 0, 0), 0.7)]):
            self.btn(g, n, lambda rgb=rgb, w=w, n=n: self.box(rgb, w, n), fg='#%02x%02x%02x' % rgb).grid(
                row=0, column=i, sticky='nsew', padx=1, pady=1)
            g.columnconfigure(i, weight=1)

        g = self.section(f, '줄·칸')
        acts = [('위에 줄', 'TableInsertUpperRow'), ('아래 줄', 'TableInsertLowerRow'),
                ('왼쪽 칸', 'TableInsertLeftColumn'), ('오른쪽 칸', 'TableInsertRightColumn'),
                ('줄 지우기', 'TableDeleteRow'), ('칸 지우기', 'TableDeleteColumn'),
                ('칸 합치기', 'TableMergeCell'), ('칸 나누기', 'TableSplitCell'),
                ('너비 같게', 'TableDistributeCellWidth'), ('높이 같게', 'TableDistributeCellHeight')]
        for i, (t, a) in enumerate(acts):
            self.btn(g, t, lambda a=a, t=t: self.do_act(a, t + ' 했습니다', table=True)).grid(
                row=i // 4, column=i % 4, sticky='nsew', padx=1, pady=1)
        for j, (t, fn, done) in enumerate([('반으로 가르기', 'split_cells', '칸을 세로로 반 갈랐습니다'),
                                           ('합치고 진하게', 'merge_box', '칸을 합치고 바깥 테두리를 진하게 했습니다')]):
            i = len(acts) + j
            self.btn(g, t, lambda fn=fn, done=done: self.hw(fn, done), help_key=t).grid(
                row=i // 4, column=i % 4, sticky='nsew', padx=1, pady=1)
        for c in range(4):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '용지 여백 (문서 전체)')
        self.paper = tk.StringVar(value=list(PAPER)[0])
        ttk.Combobox(g, textvariable=self.paper, values=list(PAPER), state='readonly', font=FONT).grid(
            row=0, column=0, sticky='nsew', padx=1)
        self.btn(g, '적용', self.paper_apply, True, help_key='용지').grid(row=0, column=1, sticky='nsew', padx=1)
        g.columnconfigure(0, weight=1)

    # ---------- 탭: 업무 ----------
    def tab_work(self, nb):
        f = tk.Frame(nb, bg='white', padx=4)
        nb.add(f, text='업무')

        g = self.section(f, '문서 취합·서식 점검 (새 기능)')
        for i, (t, fn, k) in enumerate([('부서 문서 취합', self.gather_window, '문서 취합'), ('서식 점검', lambda: self.inspect_win(), '서식 점검'),
                                        ('여백 기준 맞추기', self.margin_win, '여백 기준'), ('조직도 그리기 판', self.org_draw_win, '조직도 그리기'),
                                        ('단위 넣기 (단위: 원)', self.unit_line, '단위 넣기'), ('문단 다듬기 (내어쓰기 자동)', self.polish_win, '문단 다듬기'), ('목차 쪽 번호 맞추기', self.toc_pages, '목차 쪽 번호'), ('문서 검사 (오타·띄어쓰기)', self.check_win, '문서 검사')]):
            self.btn(g, t, fn, i == 0, help_key=k).grid(row=i // 2, column=i % 2, sticky='nsew', padx=1, pady=1)
        for c in range(2):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '초안 뼈대 (커서 자리에 □ ○ 목차)')
        for i, k in enumerate(list(T.DOCS) + ['협조 공문']):
            self.btn(g, k, lambda k=k: self.draft(k), i == 0, help_key='초안 뼈대').grid(
                row=i // 3, column=i % 3, sticky='nsew', padx=1, pady=1)
        for c in range(3):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '선택한 글로')
        self.grid(g, ['글 → 표', '직제순 정렬', '퍼센트 분석', '블록 합계'], 2, strong={'글 → 표'})

        g = self.section(f, '계산·분석 (선택한 글에)')
        self.grid(g, ['증감 분석', '산출근거', '음수 → △', '증감 ▲▼', 'PDF 정리', '개수 세기'], 2,
                  strong={'증감 분석', '산출근거'})
        mb = tk.Menubutton(g, text='날짜 형식 바꾸기 ▾', font=FONT, bg='white', relief='solid', bd=1, cursor='hand2')
        m = tk.Menu(mb, tearoff=0, font=FONT)
        for n in ['공문 날짜', '날짜 2026-01-01', '날짜 2026.01.01.', '날짜 2026. 01. 01.', '날짜 요일 빼기', '날짜 2026/01/01',
                  '날짜 2026-01-01(목)', '날짜 2026. 1. 1.(목)', "날짜 '26. 1. 1.", '날짜 2026년 1월 1일', '날짜 2026년 1월 1일 목요일']:
            m.add_command(label='%s   %s' % (n, T.TOOLS[n][1]), command=lambda n=n: self.run(n))
        mb['menu'] = m
        mb.grid(row=3, column=0, columnspan=2, sticky='nsew', padx=1, pady=1)

        g = self.section(f, '파일 용량 줄이기 (사진 줄이기)')
        self.shq = tk.StringVar(value=list(SHRINK)[0])
        ttk.Combobox(g, textvariable=self.shq, values=list(SHRINK), state='readonly', font=FONT).grid(
            row=0, column=0, columnspan=2, sticky='nsew', padx=1, pady=1)
        self.btn(g, '지금 문서 줄이기', self.shrink_current, True).grid(row=1, column=0, sticky='nsew', padx=1, pady=1)
        self.btn(g, '파일 골라 줄이기', self.shrink_pick, help_key='용량 줄이기').grid(row=1, column=1, sticky='nsew', padx=1, pady=1)
        for c in range(2):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '기관 양식 (등록한 hwpx 모양으로 새 문서)')
        self.btn(g, '양식 등록', self.form_register).grid(row=0, column=0, sticky='nsew', padx=1, pady=1)
        self.btn(g, '선택한 글 → 양식 문서', self.form_make, True).grid(row=0, column=1, sticky='nsew', padx=1, pady=1)
        g.columnconfigure(0, weight=1)
        g.columnconfigure(1, weight=2)

        g = self.section(f, '')
        self.btn(g, '실습 예제 문서 만들기 (버튼 연습용)', self.practice, True, help_key='실습 예제').grid(
            row=1, column=0, sticky='nsew', pady=2)
        self.btn(g, '웹 공문 도우미 열기 (그래프·사진 표·명찰·조직도)', lambda: webbrowser.open(WEB), help_key='웹').grid(
            row=0, column=0, sticky='nsew', pady=2)
        g.columnconfigure(0, weight=1)

    # ---------- 금액 비율 분배 ----------
    def split_win(self):
        if getattr(self, '_split', None) is not None and self._split.winfo_exists():
            self._split.lift()
            return
        w = self._split = tk.Toplevel(self.root)
        w.title('금액 비율')
        w.attributes('-topmost', True)
        w.configure(bg='white', padx=8, pady=6)
        w.resizable(False, False)
        rows = self.conf.get('split', [['국', '0'], ['도', '0'], ['시', '0'], ['군', '0'], ['', '0']])
        tk.Label(w, text='재원', bg='white', font=FONT_B).grid(row=0, column=0)
        tk.Label(w, text='비율', bg='white', font=FONT_B).grid(row=0, column=1)
        self._sv = []
        for i, (n, r) in enumerate(rows):
            nv, rv = tk.StringVar(value=n), tk.StringVar(value=r)
            tk.Entry(w, textvariable=nv, width=6, justify='center', font=FONT_B, bg='#e6e9ff', relief='flat').grid(
                row=i + 1, column=0, padx=2, pady=2, ipady=3)
            e = tk.Entry(w, textvariable=rv, width=6, justify='center', font=FONT_B, bg='#e6e9ff', relief='flat')
            e.grid(row=i + 1, column=1, padx=2, pady=2, ipady=3)
            e.bind('<FocusIn>', lambda ev: ev.widget.select_range(0, 'end'))
            e.bind('<Return>', lambda ev: self.split_apply())
            self._sv.append((nv, rv))
        self.btn(w, '금액 비율 분배', self.split_apply, True).grid(row=len(rows) + 1, column=0, columnspan=2, sticky='nsew', pady=(6, 0))
        tk.Label(w, text='금액을 드래그하고 누르세요\n0 은 빠집니다', bg='white', fg='#777', font=FONT).grid(
            row=len(rows) + 2, column=0, columnspan=2)

    def split_apply(self):
        rows = [[n.get().strip(), r.get().strip() or '0'] for n, r in self._sv]
        self.conf['split'] = rows
        save_conf(self.conf)
        ratios = []
        for n, r in rows:
            try:
                v = float(r)
            except ValueError:
                return self.say('비율에는 숫자만 넣어 주세요: %s' % r, True)
            if n and v > 0:
                ratios.append((n, v))
        if not ratios:
            return self.say('재원 비율을 하나 이상 넣어 주세요 (예: 도 3, 시 7)', True)

        def f():
            h = self.hwp
            text = h.selected_text()
            had = bool(text.strip())
            if not had:
                h.select_paragraph()
                text = h.selected_text()
            body = text.rstrip('\n')
            res = T.split_amount(body, ratios)
            if res == body:
                return self.say('금액(숫자)을 찾지 못했습니다. 금액을 드래그해 주세요.', True)
            h.replace(res + text[len(body):], levels=None, had_block=True)
            self.say('금액을 %s 비율로 나눴습니다\n되돌리려면 ↶' % ' : '.join('%s %g' % r for r in ratios))
        self.guard(f)

    # ---------- 강조·칸 내용 ----------
    def hw(self, fn, done):
        def f():
            getattr(self.hwp, fn)()
            self.say(done + '\n되돌리려면 ↶')
        self.guard(f)

    PRACTICE = [
        ('1. 곱하기·합계', '※ 제일 쉬운 방법: 표 안 아무 칸이나 클릭 → [🧮 표 자동 계산] 한 번. 금액과 합계가 한꺼번에 채워집니다',
         [['순번', '물품명', '단가', '개수', '금액'], ['1', 'A시약', '35000', '10', ''], ['2', 'B시약', '43000', '20', ''],
          ['3', 'C시약', '63000', '20', ''], ['합계', '', '', '', '']]),
        ('2. 왼쪽 방향 합계', '※ 아래 줄 네 칸을 드래그 → [←합]',
         [['합계', 'A항목', 'B항목', 'C항목'], ['', '10000', '20000', '30000']]),
        ('3. 증감 분석', '※ 2023·2024·증감 칸을 ↘ 드래그 → [표 증감 ▾] → B-A △ 또는 △%',
         [['구분', '2023', '2024', '증감'], ['사과', '1200', '1350', ''], ['배', '900', '810', ''], ['복숭아', '450', '450', '']]),
        ('4. 순번·콤마·비율', '※ 순번 칸 드래그 → [순번 채우기] / 금액 칸 드래그 → [칸 콤마] → [값(비율%)]',
         [['순번', '지역', '금액'], ['1', '영주', '1500000'], ['', '봉화', '500000'], ['', '예천', '1000000']]),
        ('5. 세로 정렬·한줄', '※ 칸을 고르고 [상단]·[중단]·[하단], 긴 칸은 [한줄]',
         [['상단', '중단', '하단', '한줄'], ['내용', '내용', '내용', '1234567891011121314151617181920']]),
    ]
    TEXT_PRACTICE = [
        '6. 글 강조 연습 (글을 드래그하고 문서 탭 버튼)',
        '국민건강증진법 제9조 금연을 위한 조치에 따라 해당 장소를 금연구역으로 지정함',
        '→ "금연구역" 드래그 → [노랑 강조] / "제9조" 드래그 → [작은 괄호] / 전체 드래그 → [□]',
        '귀하의 무궁한 발전을 기원합니다',
        '→ 드래그 → [『 』] 또는 [굵은 괄호] / [서식 지우기] 로 되돌리기',
    ]

    def practice(self):
        def f():
            h = self.hwp
            h.new_doc()
            h.title_box('공문 도우미 실습 예제', False, True)
            h.act('MoveDocEnd')
            plain = lambda: hwp_bridge._try(h._char, '휴먼명조', 15, False)
            for head, tip, rows in self.PRACTICE:
                plain()
                h.insert_at_cursor(head)
                h.act('BreakPara')
                h.insert_at_cursor(tip)
                h.act('BreakPara')
                h.text_to_table(rows, False)
                h.act('MoveDocEnd')
                h.act('BreakPara')
            plain()
            for line in self.TEXT_PRACTICE:
                h.insert_at_cursor(line)
                h.act('BreakPara')
            h.act('MoveDocBegin')
            self.say('실습 예제 문서를 만들었습니다. ※ 줄 설명대로 표를 드래그하고 버튼을 눌러 보세요.')
        self.guard(f)

    def one_line(self, undo):
        def f():
            n = self.hwp.one_line(undo)
            self.say(('한줄 취소: %d칸 자간·장평을 되돌렸습니다' if undo else '한줄: %d칸을 한 줄로 맞췄습니다 (자간·장평 줄임)') % n
                     + '\n되돌리려면 ↶')
        self.guard(f)

    def box(self, rgb, w, n):
        def f():
            self.hwp.box_border(rgb, w)
            self.say('선택한 칸 묶음 바깥을 %s 테두리로 했습니다' % n)
        self.guard(f)

    def emph(self, kind):
        done = {'small': '괄호 + 글자 2pt 작게', 'bold': '괄호 + 진하게', 'mark': '연노랑 강조'}[kind]

        def f():
            self.hwp.wrap_style(kind)
            self.say(done + ' 적용했습니다\n되돌리려면 ↶')
        self.guard(f)

    def mark(self, rgb, n):
        def f():
            self.hwp.highlight(rgb)
            self.say(('형광 %s 칠했습니다' % n if rgb else '형광을 지웠습니다') + '\n되돌리려면 ↶')
        self.guard(f)

    def space(self, d):
        def f():
            v = self.hwp.spacing(d)
            self.say('자간 %d%% 로 했습니다\n되돌리려면 ↶' % v)
        self.guard(f)

    def table_aio(self):
        def f():
            r, c, n = self.hwp.table_aio()
            self.say('표정리 All In One: %d줄×%d칸 표를 공문식으로 정리했습니다%s\n(공백·색 지움, 맑은 고딕·가운데, 첫 줄 하늘색, 너비 본문에 맞춤)\n되돌리려면 ↶'
                     % (r, c, ' (공백 고친 칸 %d)' % n if n else ''))
        self.guard(f)

    def hunt(self, whole=None):
        c = self.conf.get('hunt', {})
        tmax, lim = int(c.get('tail', 99)), int(c.get('limit', -10))

        def f():
            ok, bad, seen = self.hwp.tail_hunt(tmax, lim, whole)
            yj = tmax >= 99
            if not seen:
                return self.say(('두 줄로 넘어간 문단이 없습니다 👍' if yj else '%d글자 이하로 넘어간 줄이 없습니다 👍' % tmax))
            m = '자간 사냥%s: %d문단을 한 줄로 당겼습니다 (글머리 자간은 그대로)' % (' (한 줄 맞춤)' if yj else '', ok)
            if bad:
                m += '\n%d문단은 자간 %d%%까지 줄여도 길어서 두 줄로 두었습니다' % (bad, lim)
                if yj:
                    r = _try_call(self.hwp.polish_paras, '', '', 'auto0', 0)
                    if r and r[1]:
                        m += ' → 둘째 줄을 글자 시작에 맞춰 내어쓰기 %d문단' % r[1]
            self.say(m + '\n되돌리려면 ↶')
        self.guard(f)

    def fit_page(self):
        def f():
            ok, done, pg = self.hwp.fit_page()
            if ok and not done:
                return self.say('이미 한 쪽(%s쪽)에 다 들어가 있습니다 👍' % pg)
            if ok:
                return self.say('한 쪽에 맞췄습니다 (%s쪽): %s\n되돌리려면 ↶ 를 여러 번' % (pg, ' → '.join(done)))
            self.say('줄간격·글자·자간을 꽤 줄여도 한 쪽에 안 들어가서 원래대로 되돌렸습니다.\n'
                     '내용을 조금 줄이거나, 한 쪽에 넣을 부분만 드래그하고 다시 눌러 보세요.', True)
        self.guard(f)

    def gap_win(self):
        c = self.conf.get('gaps', {})
        w = self._win('문단 간격 맞추기')
        tk.Label(w, text='글머리 종류마다 문단 위 간격을 같게 맞춥니다. (단위 pt, 드래그하면 그 부분만, 아니면 본문 전체)\n'
                         '줄 간격 = 문단 안 줄 사이 / 문단 간격 = 문단과 문단 사이', bg='white', fg=INK, font=FONT, justify='left').pack(anchor='w', padx=6, pady=4)
        fr = tk.Frame(w, bg='white')
        fr.pack(fill='x', padx=6)
        vs = {}
        for r, (k, lab, d) in enumerate([('0', 'Ⅰ 큰 제목 앞', 15), ('1', '□ 앞', 10), ('2', '○ 앞', 4), ('3', '- 앞', 0), ('4', '※ 앞', 0), ('blank', '빈 줄 1줄 대신', 8)]):
            tk.Label(fr, text=lab, bg='white', font=FONT).grid(row=r, column=0, sticky='w')
            vs[k] = tk.IntVar(value=int(c.get(k, d)))
            tk.Spinbox(fr, from_=0, to=40, width=4, textvariable=vs[k], font=FONT).grid(row=r, column=1, padx=4, pady=1)
            tk.Label(fr, text='pt', bg='white', font=FONT).grid(row=r, column=2, sticky='w')
        kb = tk.BooleanVar(value=c.get('kill', True))
        tk.Checkbutton(w, text='띄우려고 넣은 빈 줄(1~2줄)은 지우고 문단 간격으로 (표지처럼 빈 줄이 3줄 이상 이어진 곳은 그대로)',
                       variable=kb, bg='white', font=FONT, wraplength=300, justify='left').pack(anchor='w', padx=6, pady=4)

        def go():
            try:
                g = {k: int(v.get()) for k, v in vs.items()}
            except Exception:
                return self.say('간격은 숫자로 넣어 주세요', True)
            self.conf['gaps'] = dict({k: v for k, v in g.items()}, kill=kb.get())
            save_conf(self.conf)
            gaps = {int(k) if k.isdigit() else k: v for k, v in g.items()}

            def f():
                n, rm = self.hwp.para_gaps(gaps, kb.get(), T.level_of)
                self.say('문단 간격 맞추기: %d문단 간격을 맞추고 빈 줄 %d개를 간격으로 바꿨습니다.\n되돌리려면 Ctrl+Z 여러 번' % (n, rm))
            self.guard(f)
        self.btn(w, '맞추기', go, True).pack(fill='x', padx=6, pady=6)

    def hunt_opt(self):
        from tkinter import simpledialog
        c = self.conf.setdefault('hunt', {})
        yj = messagebox.askyesnocancel('자간 사냥 방식', '예 = 한 줄 맞춤 (영주시 업무서식)\n  한 줄에 다 들어가게 자간을 줄이고, 한도까지 줄여도 길면 두 줄 + 내어쓰기\n\n'
                                       '아니요 = 꼬리 글자만 당기기\n  마지막 줄이 몇 글자 이하일 때만', parent=self.root)
        if yj is None:
            return
        if yj:
            t = 99
        else:
            t = simpledialog.askinteger('자간 사냥', '마지막 줄이 몇 글자 이하면 당길까요? (1~15)', initialvalue=min(15, c.get('tail', 5)), minvalue=1, maxvalue=15, parent=self.root)
            if t is None:
                return
        l = simpledialog.askinteger('자간 사냥', '자간을 얼마까지 줄여도 될까요? (%, -1 ~ -20)', initialvalue=c.get('limit', -10), minvalue=-20, maxvalue=-1, parent=self.root)
        if l is None:
            return
        c.update(tail=t, limit=l)
        save_conf(self.conf)
        self.say(('자간 사냥: 한 줄 맞춤 (영주시 업무서식) — 자간 %d%%까지 줄여 한 줄로, 안 되면 두 줄 + 내어쓰기' % l) if t >= 99 else
                 ('자간 사냥: %d글자 이하 줄을 자간 %d%%까지 줄여 당깁니다' % (t, l)))

    def kw_apply(self):
        def f():
            h = self.hwp
            text = h.selected_text()
            if not text.strip():
                return self.say('"네모: 내용" 처럼 적은 줄들을 드래그해 주세요.\n' + T.KW_HELP, True)
            blocks = T.kw_blocks(text.rstrip('\n'))
            if not any(k != 'lines' for k, _ in blocks) and T.kw_text(text.rstrip('\n')) == text.rstrip('\n'):
                return self.say('키워드가 없습니다.\n' + T.KW_HELP, True)
            h.kw_apply(blocks, self.formify, T.level_of)
            self.say('키워드 서식 %d덩이를 넣었습니다\n되돌리려면 ↶' % len(blocks))
        self.guard(f)

    KW_EXAMPLE = ('네모: 큰 내용\n동그라미: 중간 내용\n바: 작은 내용\n당구장: 참고할 점\n'
                  '참고: 참고할 내용 제목\n상단박스: 시민을 위해서 일하기 위해 최선을 다하겠습니다.\n'
                  '소제목: 개  요\n소제목: 세부사항\n로마소제목: 추진 계획\n'
                  '표: 순번 : 이름 : 주소 : 비고\n표: 1 : 홍길동 : 영주시 : \n')

    def kw_example(self):
        def f():
            self.hwp.insert_at_cursor(self.KW_EXAMPLE)
            self.say('예제를 넣었습니다. 이 줄들을 드래그하고 [키워드 서식 넣기]를 누르세요.\n' + T.KW_HELP)
        self.guard(f)

    def cell_op(self, name, mode=None):
        arg = None
        if name in ('앞에 붙이기', '뒤에 붙이기'):
            arg = simpledialog.askstring(name, '칸마다 %s 붙일 글을 적어 주세요' % ('앞에' if name == '앞에 붙이기' else '뒤에'), parent=self.root)
            if not arg:
                return
        elif name == '칸 안 바꾸기':
            old = simpledialog.askstring(name, '찾을 글', parent=self.root)
            if not old:
                return
            new = simpledialog.askstring(name, '"%s" 을(를) 무엇으로 바꿀까요? (비우면 지웁니다)' % old, parent=self.root)
            if new is None:
                return
            arg = (old, new)

        native = {'합→': 'TableFormulaSumHor', '합계 ↓': 'TableFormulaSumVer', '평균 ↓': 'TableFormulaAvgVer', '곱': 'TableFormulaProHor'}

        def f():
            h = self.hwp
            # 칸을 드래그해 두었으면: 먼저 한글에 들어 있는 블록 계산식(표 → 계산식)으로 — 한글 버전과 상관없이 가장 확실
            if name in native and _try_call(h.has_cell_block):
                try:
                    if h.ok().HAction.Run(native[name]):
                        return self.say('%s: 한글 계산식으로 계산했습니다 (드래그한 끝 빈 칸에 결과).\n숫자를 고치면 결과도 따라 바뀝니다. 되돌리려면 ↶' % name)
                except Exception:
                    pass
            try:
                cells = h.block_cells()
            except Exception:
                if name in ('합→', '합계 ↓'):
                    try:
                        return self.quick_sum(name)
                    except Exception:
                        pass
                if name == '곱':
                    try:
                        return self.quick_mul()
                    except Exception:
                        pass
                if name in native:  # 칸을 못 읽으면 한글에 들어 있는 블록 계산식(가로/세로 합계·평균)으로
                    try:
                        if h.ok().HAction.Run(native[name]):
                            return self.say('%s: 한글 계산식으로 넣었습니다. 결과가 안 보이면 빈 칸까지 같이 드래그하세요.\n되돌리려면 ↶' % name)
                    except Exception:
                        pass
                raise
            M = [[t for _, t in row] for row in cells]
            if name in ('합→', '합계 ↓') and len(M) == 1 and len(M[0]) == 1:
                return self.quick_sum(name)
            if name == '곱' and (len(M) == 1 and len(M[0]) == 1 or max(len(r) for r in M) < 3):
                return self.quick_mul()
            if name in ('합→', '합계 ↓'):  # 빈 칸 없이 숫자만 드래그했으면 바로 오른쪽/아래 칸에
                full = all(C.val(r[-1]) is not None for r in M) if name == '합→' else \
                    (len(M) > 1 and all(C.val(c) is not None or not c.strip() for c in M[-1]) and any(C.val(c) is not None for c in M[-1]))
                if full:
                    if name == '합→':
                        vals = [C.num(sum(C.val(c) for c in r if C.val(c) is not None), C.decs(*r)) for r in M]
                        n = h.write_beside(cells, vals, 'right')
                    else:
                        w = max(len(r) for r in M)
                        vals = []
                        for j in range(w):
                            col = [r[j] for r in M if j < len(r)]
                            vs = [C.val(c) for c in col if C.val(c) is not None]
                            vals.append(C.num(sum(vs), C.decs(*col)) if vs else None)
                        n = h.write_beside(cells, vals, 'down')
                    if n:
                        return self.say('%s: 드래그한 칸 바로 %s 칸 %d곳에 합계를 넣었습니다.\n되돌리려면 ↶' % (name, '오른쪽' if name == '합→' else '아래', n))
                    if len(cells) == 1 if name == '합→' else len(cells[0]) == 1:
                        h.ok().SetPos(cells[0][0][0], 0, 0)
                        return self.quick_sum(name)
                    return self.say('%s: 합계를 넣을 %s 칸이 없습니다. 빈 칸까지 같이 드래그하거나 표에 칸을 늘려 주세요.' % (name, '오른쪽' if name == '합→' else '아래'), True)
            if name == '표 증감':
                if max(len(r) for r in M) < 3:
                    raise RuntimeError('[이전 | 이후 | 증감] 세 칸 이상을 ↘ 드래그해 주세요.')
                N = C.delta(M, mode)
            elif name == '앞에 붙이기':
                N = C.prepend(M, arg)
            elif name == '뒤에 붙이기':
                N = C.append(M, arg)
            elif name == '칸 안 바꾸기':
                N = C.swap(M, *arg)
            else:
                N = C.OPS[name][0](M)
            n = h.write_cells(cells, N)
            if not n and name == '곱':
                try:
                    return self.quick_mul()
                except Exception:
                    pass
            if not n:
                return self.say('바뀐 칸이 없습니다. 읽은 칸: %d줄 × %d칸 [%s]\n%s' % (
                    len(M), max(len(r) for r in M), ' | '.join(c or '빈칸' for c in M[0][:6]),
                    C.OPS[name][1] if name in C.OPS else '숫자가 있는 칸을 ↘ 로 드래그했는지 확인하세요.'), True)
            self.say('%s: %d칸을 고쳤습니다. (%d줄 × %d칸 선택)\n되돌리려면 ↶ 를 여러 번' % (
                name + (' ' + mode if mode else ''), n, len(M), max(len(r) for r in M)))
        self.guard(f)

    def auto_calc(self):
        """드래그 없이 표 전체: 단가×수량 → 금액, 합계 줄 → 위 숫자 더하기"""
        def f():
            G = self.hwp.table_grid()
            T = [[t.strip() for _, t in r] for r in G]
            plan = C.auto_plan(T)
            if not plan:
                return self.say('표 자동 계산: 계산할 곳을 찾지 못했습니다.\n· 금액 = 단가 × 수량(개수): 첫 줄에 "단가", "수량"이나 "개수", "금액" 제목이 있어야 합니다\n· 합계: 맨 앞 칸이 "합계"·"계"·"소계"인 줄', True)
            n = 0
            for (i, j), v in plan:
                if T[i][j] != v:
                    self.hwp.write_at(G[i][j][0], v)
                    n += 1
            self.say('표 자동 계산: %d칸을 채웠습니다.%s\n되돌리려면 ↶ 를 여러 번' % (
                n, '' if n else ' (이미 맞게 계산되어 있습니다)'))
        self.guard(f)

    def quick_mul(self):
        """드래그 없이 [곱]: 금액 칸(빈 칸)에 커서를 두고 누르면, 그 열의 줄마다 바로 왼쪽 두 숫자(단가×개수)를 곱해 넣음"""
        h = self.hwp
        col, k = h.line_cells('col')
        n, out = 0, []
        for lid, t in col:
            h.ok().SetPos(lid, 0, 0)
            row, j = h.line_cells('row')
            if j < 2:
                continue
            a, b = C.val(row[j - 2][1]), C.val(row[j - 1][1])
            if a is None or b is None or (t.strip() and C.val(t) is None):
                continue
            v = C.num(a * b, C.decs(row[j - 2][1], row[j - 1][1]))
            if t.strip() and C.val(t) == a * b:
                continue
            h.write_at(lid, v)
            n += 1
            out.append(v)
        h.ok().SetPos(col[k][0], 0, 0)
        if not n:
            return self.say('곱: 이 열에서 왼쪽 두 칸이 숫자인 줄을 찾지 못했습니다.\n금액 칸(빈 칸)에 커서를 두고 누르거나, [단가 | 개수 | 금액]을 ↘ 드래그하세요.', True)
        self.say('곱: %d줄에 왼쪽 두 칸(단가×개수)을 곱해 넣었습니다 (%s)\n합계는 맨 아래 빈 칸에 커서를 두고 [합계 ↓]\n되돌리려면 ↶' % (n, ', '.join(out[:4]) + (' …' if n > 4 else '')))

    def quick_sum(self, name):
        """드래그 없이: 커서 칸이 비었으면 그 왼쪽(위) 숫자 합을 그 칸에,
        숫자 칸이면 그 줄(열)의 다음 빈 칸에 합계. 빈 칸이 없으면 칸(줄)을 하나 늘려서."""
        h = self.hwp
        axis = 'row' if name == '합→' else 'col'
        L, k = h.line_cells(axis)
        texts = [t for _, t in L]
        if not texts[k].strip():
            j = k
        else:
            j = next((i for i in range(k + 1, len(texts)) if not texts[i].strip()), None)
        src = texts[:j] if j is not None else texts
        vs = [C.val(t) for t in src]
        nums = [v for v in vs if v is not None]
        if not nums:
            return self.say('%s: 이 %s에서 더할 숫자를 찾지 못했습니다. (읽은 칸: %s)' % (
                name, '줄' if axis == 'row' else '열', ' | '.join(t or '빈칸' for t in texts[:8])), True)
        v = C.num(sum(nums), C.decs(*[t for t in src if C.val(t) is not None]))
        added = j is None
        target = h.add_line_after(L[-1][0], axis) if added else L[j][0]
        h.write_at(target, v)
        self.say('%s: 숫자 %d개를 더해 %s에 %s 을(를) 넣었습니다.%s\n되돌리려면 ↶' % (
            name, len(nums), '새로 만든 칸' if added else ('지금 칸' if j == k else '%s 빈 칸' % ('오른쪽' if axis == 'row' else '아래')), v,
            ' (빈 칸이 없어 %s을 하나 늘렸습니다)' % ('칸' if axis == 'row' else '줄') if added else ''))

    # ---------- AI ----------
    def tab_ai(self, nb):
        f = tk.Frame(nb, bg='white', padx=4)
        nb.add(f, text='AI')
        self._ai_stop = None
        self._ai_last = None

        g = self.section(f, '선택한 글을 AI로 (ChatGPT·Claude)')
        for i, k in enumerate(['개조식으로', '문장 다듬기', '맞춤법', '요약']):
            self.btn(g, k, lambda k=k: self.ai_job(k), i == 0, help_key='AI ' + k).grid(
                row=i // 2, column=i % 2, sticky='nsew', padx=1, pady=1)
        self.ai_q = tk.StringVar()
        e = tk.Entry(g, textvariable=self.ai_q, font=FONT, relief='solid', bd=1)
        e.grid(row=2, column=0, sticky='nsew', padx=1, pady=1, ipady=3)
        e.bind('<Return>', lambda ev: self.ai_job('직접 요청'))
        self.btn(g, '직접 요청', lambda: self.ai_job('직접 요청'), help_key='AI 직접 요청').grid(
            row=2, column=1, sticky='nsew', padx=1, pady=1)
        tk.Label(g, text='예: 더 공손하게 / 표로 정리 / 300자로 줄여', bg='white', fg='#777', font=FONT,
                 anchor='w').grid(row=3, column=0, columnspan=2, sticky='w')
        for c in range(2):
            g.columnconfigure(c, weight=1)

        g = self.section(f, 'AI 초안 (선택한 메모로, 커서 자리에)')
        self.ai_kind = tk.StringVar(value=list(T.DOCS)[0])
        ttk.Combobox(g, textvariable=self.ai_kind, values=list(T.DOCS), state='readonly', font=FONT).grid(
            row=0, column=0, sticky='nsew', padx=1, pady=1)
        self.btn(g, 'AI 초안 쓰기', self.ai_draft, True, help_key='AI 초안').grid(row=0, column=1, sticky='nsew', padx=1, pady=1)
        for c in range(2):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '연결')
        self.ai_state = tk.Label(g, bg='white', font=FONT, anchor='w', justify='left', wraplength=270)
        self.ai_state.grid(row=0, column=0, columnspan=2, sticky='w')
        self.btn(g, 'API 키 설정', self.ai_key_set, help_key='AI 키').grid(row=1, column=0, sticky='nsew', padx=1, pady=1)
        self.ai_stopb = self.btn(g, '■ 멈춤', self.ai_stop)
        self.ai_stopb.grid(row=1, column=1, sticky='nsew', padx=1, pady=1)
        self.ai_site = tk.StringVar(value=self.conf.get('ai_site', list(AI.SITES)[0]))
        cb = ttk.Combobox(g, textvariable=self.ai_site, values=list(AI.SITES), state='readonly', font=FONT)
        cb.grid(row=2, column=0, sticky='nsew', padx=1, pady=1)
        cb.bind('<<ComboboxSelected>>', lambda e: (self.conf.update(ai_site=self.ai_site.get()), save_conf(self.conf), self._ai_show()))
        self.btn(g, '요청문 복사+열기', self.ai_copy_last, help_key='AI 복사').grid(
            row=2, column=1, sticky='nsew', padx=1, pady=1)
        self.btn(g, '복사한 AI 답 넣기', self.ai_paste, True, help_key='AI 붙이기').grid(
            row=3, column=0, columnspan=2, sticky='nsew', padx=1, pady=1)
        for c in range(2):
            g.columnconfigure(c, weight=1)
        self._ai_show()

    def _ai_key(self):
        v = self.conf.get('ai_key', '')
        if not v:
            return ''
        if v.startswith('dp:'):
            try:
                import win32crypt, base64
                return win32crypt.CryptUnprotectData(base64.b64decode(v[3:]), None, None, None, 0)[1].decode()
            except Exception:
                return ''
        return v

    def _ai_show(self):
        if self._ai_key():
            self.ai_state.configure(text='● API 키로 바로 연결 (비용은 키 계정에서)', fg=GREEN)
        else:
            self.ai_state.configure(text='○ 무료 모드 — 버튼을 누르면 요청문을 복사하고 %s 를 엽니다.\n답을 복사해 와서 [복사한 AI 답 넣기]' % self.ai_site.get().split(' ')[0], fg='#a05a00')

    def ai_key_set(self):
        k = simpledialog.askstring('Claude API 키', 'Claude Console(platform.claude.com)에서 만든 API 키를 붙여넣으세요.\n'
                                   '(sk-ant- 로 시작) · 비우고 확인하면 키를 지웁니다.', parent=self.root, show='•')
        if k is None:
            return
        k = k.strip()
        if not k:
            self.conf.pop('ai_key', None)
        else:
            try:
                import win32crypt, base64
                self.conf['ai_key'] = 'dp:' + base64.b64encode(
                    win32crypt.CryptProtectData(k.encode(), 'GongmunHwp', None, None, None, 0)).decode()
            except Exception:
                self.conf['ai_key'] = k
        save_conf(self.conf)
        self._ai_show()
        self.say('API 키를 %s.' % ('저장했습니다 (이 PC에 암호화)' if k else '지웠습니다'))

    def _ai_grab(self):
        """선택한 글(없으면 커서 줄)을 잡는다. (글, 끝 줄바꿈)"""
        h = self.hwp
        text = h.selected_text()
        if not text.strip():
            h.select_paragraph()
            text = h.selected_text()
        body = text.rstrip('\n')
        return body, text[len(body):]

    def _ai_put(self, ans, tail, as_md, had_block=True):
        if as_md:
            ans = T.md(ans)
        res = self.formify(ans)
        levels = [T.level_of(l) for l in res.split('\n')] if as_md else None
        self.hwp.replace(res + (tail or ''), levels=levels, had_block=had_block)

    def _ai_go(self, prompt, done):
        """키가 있으면 바로 묻고 done(답)을, 없으면 요청문 복사 + claude.ai."""
        self._ai_last = prompt
        key = self._ai_key()
        if not key:
            return self.ai_copy_last()
        if self._ai_stop is not None:
            return self.say('AI가 아직 쓰는 중입니다. 기다리거나 ■ 멈춤을 누르세요.', True)
        stop = self._ai_stop = threading.Event()
        self.say('AI가 생각하는 중… (한글에서 다른 곳을 누르지 마세요)')
        state = {'n': 0}
        q = queue.Queue()
        post = q.put  # 작업 스레드 → 화면 스레드 (tkinter는 화면 스레드에서만)

        def pump():
            try:
                while True:
                    fn = q.get_nowait()
                    fn()
            except queue.Empty:
                pass
            if self._ai_stop is stop:
                self.root.after(100, pump)
        self.root.after(100, pump)

        def tick(t):
            state['n'] += 1
            if state['n'] % 8 == 1:
                tail = t[-90:].replace('\n', ' ')
                post(lambda: self.say('AI가 쓰는 중… %d자\n…%s' % (len(t), tail)))

        def work():
            try:
                ans = AI.ask(key, prompt, tick, stop)
                post(lambda: self._ai_end(lambda: done(ans)))
            except AI.AIError as e:
                msg = str(e)
                post(lambda: self._ai_end(lambda: self.say(msg, msg != '멈췄습니다.')))
            except Exception as e:
                msg = 'AI 처리 실패: %s' % e
                post(lambda: self._ai_end(lambda: self.say(msg, True)))
        threading.Thread(target=work, daemon=True).start()

    def _ai_end(self, f):
        self._ai_stop = None
        self.guard(f)

    def ai_stop(self):
        if self._ai_stop is not None:
            self._ai_stop.set()
            self.say('멈추는 중…')

    def ai_job(self, job):
        q = self.ai_q.get().strip()
        if job == '직접 요청' and not q:
            return self.say('위 칸에 요청할 내용을 적어 주세요.', True)

        def f():
            body, tail = self._ai_grab()
            if not body.strip():
                return self.say('고칠 글이 없습니다. 한글에서 글을 드래그해 주세요.', True)
            prompt = AI.JOBS[job][1](body, q)

            def done(ans):
                self._ai_put(ans, tail, AI.wants_md(job, ans))
                self.say('AI %s 결과를 넣었습니다. 숫자·날짜를 확인하세요.\n마음에 안 들면 ↶ 되돌리기' % job)
            self._ai_go(prompt, done)
        self.guard(f)

    def ai_draft(self):
        kind = self.ai_kind.get()

        def f():
            memo = self.hwp.selected_text().strip()
            had = bool(memo)
            title = simpledialog.askstring('AI 초안', '문서 제목을 적어 주세요 (예: 2026년 업무 자동화 교육 계획)',
                                           parent=self.root)
            if title is None:
                return
            secs = ', '.join(s.split('|')[0] for s in T.DOCS[kind])
            prompt = AI.draft_prompt(kind, title.strip(), memo, secs)

            def done(ans):
                self._ai_put(ans, '\n', True, had_block=had)
                self.say('AI 초안을 넣었습니다. ○○ 자리와 숫자·날짜를 꼭 확인하세요.\n되돌리려면 ↶')
            self._ai_go(prompt, done)
        self.guard(f)

    def ai_copy_last(self):
        p = self._ai_last
        if not p:
            def f():
                body, _ = self._ai_grab()
                if not body.strip():
                    raise RuntimeError('먼저 한글에서 글을 드래그하고 위 버튼(개조식으로 등)을 누르세요.')
                self._ai_last = AI.JOBS['개조식으로'][1](body)
            self.guard(f)
            p = self._ai_last
            if not p:
                return
        self.root.clipboard_clear()
        self.root.clipboard_append(p)
        site = self.ai_site.get()
        url, filled = AI.site_url(site, p)
        webbrowser.open(url)
        name = site.split(' ')[0]
        if filled:
            self.say('%s 에 요청을 넣어 열었습니다.\n① 답이 나오면 복사 ② 한글에서 넣을 곳 선택 ③ [복사한 AI 답 넣기]' % name)
        else:
            self.say('요청문을 복사하고 %s 를 열었습니다.\n① Ctrl+V 로 보내기 ② 답을 복사 ③ 한글에서 넣을 곳 선택 ④ [복사한 AI 답 넣기]' % name)

    def ai_paste(self):
        def f():
            try:
                ans = AI.clean(self.root.clipboard_get())
            except tk.TclError:
                ans = ''
            if not ans:
                return self.say('클립보드가 비어 있습니다. AI 답을 먼저 복사하세요.', True)
            had = bool(self.hwp.selected_text().strip())
            self._ai_put(ans, '\n' if not had else '', AI.wants_md('직접 요청', ans), had_block=had)
            self.say('AI 답을 개조식으로 넣었습니다. 되돌리려면 ↶')
        self.guard(f)

    # ---------- 기관 양식 ----------
    def _form_path(self):
        return os.path.join(os.path.dirname(CONF), 'form.hwpx')

    def _form_style(self):
        """등록한 기관 양식이 있으면 글머리 버튼·초안 뼈대도 그 글꼴·기호·줄간격으로"""
        self.hwp.style_over, self.hwp.line_pct, self.form_bullets = None, 160, None
        self.hwp.lead_sp = dict(Hwp.lead_sp)
        try:
            if not os.path.exists(self._form_path()):
                return
            with open(self._form_path(), 'rb') as fh:
                pr = FM.Form(fh.read()).profile()
            base = dict(_HSTYLE)
            for lv in (1, 2, 3, 4):
                if lv in pr and pr[lv]['face'] and not (lv == 4 and pr[4]['bullet'] == pr[3]['bullet']):
                    base[lv] = (pr[lv]['face'], pr[lv]['size'], pr[lv]['bold'], base[lv][3])
            self.hwp.style_over = base
            self.hwp.line_pct = pr[2].get('lh', 160)
            self.form_bullets = {2: (pr[2]['bullet'], pr[2]['lead']), 3: (pr[3]['bullet'], pr[3]['lead'])}
            self.hwp.lead_sp = None
        except Exception:
            pass

    def formify(self, text):
        """○ → 양식의 ❍, - → ․ (앞 칸 띄움도 양식대로)"""
        if not self.form_bullets:
            return text
        out = []
        for l in text.split('\n'):
            m = re.match(r'^\s*(○|●|◦|ㅇ|❍)\s+', l)
            n = re.match(r'^\s*(-|–|·|․)\s+', l)
            if m:
                b, k = self.form_bullets[2]
                l = ' ' * k + b + ' ' + l[m.end():]
            elif n:
                b, k = self.form_bullets[3]
                l = ' ' * k + b + ' ' + l[n.end():]
            out.append(l)
        return '\n'.join(out)

    def form_register(self):
        p = filedialog.askopenfilename(parent=self.root, title='우리 기관 보고서 양식(.hwpx) 고르기',
                                       filetypes=[('한글 문서', '*.hwpx *.hwp'), ('모든 파일', '*.*')])
        if not p:
            return
        if p.lower().endswith('.hwp'):
            return self.say('.hwp 는 한글에서 [다른 이름으로 저장 → HWPX]로 저장한 뒤 그 파일을 고르세요.', True)
        try:
            with open(p, 'rb') as fh:
                data = fh.read()
            fm = FM.Form(data)
            os.makedirs(os.path.dirname(CONF), exist_ok=True)
            with open(self._form_path(), 'wb') as fh:
                fh.write(data)
            self.conf['form_name'] = os.path.basename(p)
            save_conf(self.conf)
            self._form_style()
            pr = fm.profile()
            self.say('양식을 등록했습니다: %s\n□ %s %gpt · %s %s %gpt · %s %s'
                     % (os.path.basename(p), pr[1]['face'], pr[1]['size'], pr[2]['bullet'], pr[2]['face'], pr[2]['size'],
                        pr[3]['bullet'], '(제목 표 있음)' if fm.title_i is not None else ''))
        except FM.FormError as e:
            self.say(str(e), True)
        except Exception as e:
            self.say('양식을 읽지 못했습니다: %s' % e, True)

    def form_make(self):
        def f():
            if not os.path.exists(self._form_path()):
                return self.say('먼저 [양식 등록]으로 우리 기관 보고서 한 장(.hwpx)을 등록하세요.', True)
            text = self.hwp.selected_text()
            if not text.strip():
                return self.say('한글에서 제목과 □ ○ 글을 드래그한 뒤 누르세요.\n(첫 줄이 제목이 됩니다)', True)
            with open(self._form_path(), 'rb') as fh:
                fm = FM.Form(fh.read())
            data = fm.build(text)
            first = next((l.strip() for l in text.split('\n') if l.strip()), '문서')
            name = re.sub(r'^\[제목\]\s*', '', first)
            name = re.sub(r'[\\/:*?"<>|]', '_', name)[:60] or '문서'
            folder = os.path.join(os.path.expanduser('~'), 'Documents', '공문도우미')
            os.makedirs(folder, exist_ok=True)
            path = os.path.join(folder, name + '.hwpx')
            n = 2
            while os.path.exists(path):
                path = os.path.join(folder, '%s(%d).hwpx' % (name, n))
                n += 1
            with open(path, 'wb') as fh:
                fh.write(data)
            com = self.hwp.ok()
            try:
                com.HAction.Run('FileNew')
            except Exception:
                pass
            com.Open(path, 'HWPX', 'forceopen:true')
            self.say('양식 문서를 만들어 열었습니다: %s\n(내 문서\\공문도우미 폴더)' % os.path.basename(path))
        try:
            self.guard(f)
        except FM.FormError as e:
            self.say(str(e), True)

    # ---------- 용량 줄이기 ----------
    def _shrink_opts(self):
        return SHRINK.get(self.shq.get(), (1600, 80))

    def shrink_current(self):
        def f():
            com = self.hwp.ok()
            path = com.Path
            if not path:
                return self.say('먼저 문서를 한 번 저장해 주세요. (저장된 파일만 줄일 수 있습니다)', True)
            if not messagebox.askokcancel('지금 문서 줄이기',
                                          '지금 문서를 사본으로 저장한 뒤 사진을 줄여서 엽니다.\n'
                                          '원본 파일은 그대로 남습니다.\n\n'
                                          '한글이 "파일 접근 허용"을 물으면 허용을 눌러 주세요.', parent=self.root):
                return
            base = os.path.splitext(path)[0]
            tmp = base + '_변환중.hwpx'
            if not com.SaveAs(tmp, 'HWPX', ''):
                return self.say('HWPX 사본으로 저장하지 못했습니다.', True)
            mx, q = self._shrink_opts()
            dest, a, b, n = S.shrink_file(tmp, mx, q, dest=base + '_용량축소.hwpx')
            com.Open(dest, 'HWPX', 'forceopen:true')
            try:
                os.remove(tmp)
            except OSError:
                pass
            self.say('%s → %s (사진 %d개 줄임)\n지금 열린 문서: %s' % (S.human(a), S.human(b), n, os.path.basename(dest)))
        self.guard(self._shrink_wrap(f))

    def shrink_pick(self):
        def f():
            ps = filedialog.askopenfilenames(parent=self.root, title='줄일 파일 고르기',
                                             filetypes=[('문서·사진', '*.hwpx *.docx *.pptx *.xlsx *.jpg *.jpeg *.png'),
                                                        ('한글 문서', '*.hwp *.hwpx'), ('모든 파일', '*.*')])
            if not ps:
                return
            mx, q = self._shrink_opts()
            out = []
            for p in ps:
                try:
                    dest, a, b, n = S.shrink_file(p, mx, q)
                    out.append('%s: %s → %s' % (os.path.basename(p), S.human(a), S.human(b)))
                except S.ShrinkError as e:
                    out.append('%s: %s' % (os.path.basename(p), e))
            self.say('\n'.join(out[:6]) + ('\n… 외 %d개' % (len(out) - 6) if len(out) > 6 else '') +
                     '\n(같은 폴더에 "_용량축소" 이름으로 저장)')
        self.guard(self._shrink_wrap(f))

    def _shrink_wrap(self, f):
        def g():
            try:
                f()
            except S.ShrinkError as e:
                self.say(str(e), True)
        return g

    # ---------- 탭: 엑셀 ----------
    def tab_excel(self, nb):
        f = tk.Frame(nb, bg='white', padx=4)
        nb.add(f, text='엑셀')
        tk.Label(f, text='엑셀에서 칸을 선택한 뒤 누르세요. 엑셀은 Ctrl+Z가 안 되니 복사본에서 작업하세요.',
                 bg='#fff4d6', fg=INK, font=FONT, justify='left', wraplength=280, padx=4, pady=3).pack(fill='x', pady=(6, 0))

        g = self.section(f, '선택한 칸 서식')
        for i, (t, fn) in enumerate([('제목(병합)', 'title'), ('머리행', 'header'), ('기본 글자', 'plain'),
                                     ('기울임', 'italic'), ('하늘색 글자', 'sky'), ('열 너비 맞춤', 'autofit')]):
            self.btn(g, t, lambda fn=fn, t=t: self.xrun(lambda: getattr(self.xl, fn)(), t), i < 2).grid(
                row=i // 3, column=i % 3, sticky='nsew', padx=1, pady=1)
        for c in range(3):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '배경색')
        for i, (n, rgb) in enumerate(FILLS + [('없음', None)]):
            hexc = '#%02x%02x%02x' % rgb if rgb else 'white'
            tk.Button(g, text=n, bg=hexc, fg=INK, font=FONT, relief='solid', bd=1, cursor='hand2',
                      command=lambda r=rgb, n=n: self.xrun(lambda: self.xl.fill(r), '배경색 ' + n)).grid(
                row=i // 5, column=i % 5, sticky='nsew', padx=1, pady=1)
        for c in range(5):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '테두리')
        for i, k in enumerate(['격자', '바깥 굵게', '공문식', '가로선만', '없음']):
            self.btn(g, k, lambda k=k: self.xrun(lambda: self.xl.border(k), '테두리 ' + k)).grid(
                row=0, column=i, sticky='nsew', padx=1, pady=1)
            g.columnconfigure(i, weight=1)

        g = self.section(f, '정리·계산')
        for i, (t, fn) in enumerate([('날짜 정리', self.x_dates), ('개수 세기', self.x_count),
                                     ('엑셀 직제순', self.x_rank), ('산출근거 → 오른쪽', self.x_calc)]):
            self.btn(g, t, fn).grid(row=i // 2, column=i % 2, sticky='nsew', padx=1, pady=1)
        r = tk.Frame(g, bg='white')
        r.grid(row=2, column=0, columnspan=2, sticky='ew', pady=1)
        self.xcol = tk.IntVar(value=2)
        tk.Spinbox(r, from_=1, to=50, width=3, textvariable=self.xcol, font=FONT).pack(side='left')
        tk.Label(r, text='번째 칸이 비면', bg='white', font=FONT).pack(side='left')
        self.btn(r, '빈 줄 지우기', self.x_blank).pack(side='left', fill='x', expand=True, padx=2)
        for c in range(2):
            g.columnconfigure(c, weight=1)

        g = self.section(f, '여러 파일 취합')
        self.xstart = tk.IntVar(value=2)
        tk.Spinbox(g, from_=1, to=100, width=3, textvariable=self.xstart, font=FONT).grid(row=0, column=0)
        tk.Label(g, text='번째 줄부터', bg='white', font=FONT).grid(row=0, column=1, sticky='w')
        self.xname = tk.BooleanVar(value=True)
        tk.Checkbutton(g, text='파일 이름 칸', variable=self.xname, bg='white', font=FONT).grid(row=0, column=2, sticky='w')
        self.btn(g, '파일 골라 취합', self.x_gather, True, help_key='파일 취합').grid(
            row=1, column=0, columnspan=3, sticky='nsew', padx=1, pady=1)
        g.columnconfigure(2, weight=1)

        g = self.section(f, '')
        self.btn(g, '↶ 엑셀 되돌리기 (날짜·정렬·산출근거)', lambda: self.xrun(lambda: '엑셀: 되돌렸습니다 (%s)' % self.xl.undo(), None)).grid(
            row=0, column=0, sticky='nsew', padx=1)
        g.columnconfigure(0, weight=1)

    def xrun(self, fn, done):
        try:
            res = fn()
            if done:
                self.say('엑셀: %s 적용했습니다.' % done)
            elif isinstance(res, str):
                self.say(res)
        except XlError as e:
            self.say(str(e), True)
        except Exception as e:
            self.say('엑셀에서 처리하지 못했습니다: %s\n(엑셀에서 칸을 선택했는지, 셀 편집 중이 아닌지 확인해 주세요)' % e, True)

    def x_dates(self):
        self.xrun(lambda: '엑셀: 날짜 %d칸을 yyyy-mm-dd 로 바꿨습니다.' % self.xl.dates(), None)

    def x_rank(self):
        self.xrun(lambda: '엑셀: %d줄을 직제순으로 정렬했습니다.' % self.xl.rank_sort(), None)

    def x_calc(self):
        self.xrun(lambda: '엑셀: 산출근거 %d칸을 계산해 오른쪽 칸에 넣었습니다.' % self.xl.calc_right(), None)

    def x_count(self):
        def f():
            c = self.xl.count()
            if not c:
                return '선택한 칸이 비어 있습니다.'
            txt = ', '.join('%s %d개' % kv for kv in c[:20]) + (' 외 %d종' % (len(c) - 20) if len(c) > 20 else '')
            self.root.clipboard_clear()
            self.root.clipboard_append('\n'.join('%s\t%d' % kv for kv in c))
            return '개수: %s (총 %d개)\n(값·개수 표를 클립보드에 복사했습니다)' % (txt, sum(n for _, n in c))
        self.xrun(f, None)

    def x_blank(self):
        k = self.xcol.get()
        if not messagebox.askokcancel('빈 줄 지우기', '선택 범위에서 %d번째 칸이 빈 줄을 통째로 지웁니다.\n'
                                      '엑셀 되돌리기로 돌릴 수 없습니다. 계속할까요?' % k, parent=self.root):
            return
        self.xrun(lambda: '엑셀: 빈 줄 %d개를 지웠습니다.' % self.xl.delete_blank_rows(k), None)

    def x_blank_n(self, k):
        if not messagebox.askokcancel('빈 줄 지우기', '선택 범위에서 %d번째 열이 빈 줄을 통째로 지웁니다.\n'
                                      '되돌릴 수 없으니 복사본에서 하세요. 계속할까요?' % k, parent=self.root):
            return
        self.xrun(lambda: '엑셀: %d번째 열이 빈 줄 %d개를 지웠습니다.' % (k, self.xl.delete_blank_rows(k)), None)

    def x_blank_ask(self):
        k = simpledialog.askinteger('빈 줄 지우기', '몇 번째 열이 비었으면 그 줄을 지울까요?', initialvalue=2,
                                    minvalue=1, maxvalue=100, parent=self.root)
        if k:
            self.x_blank_n(k)

    def x_unlock(self):
        def f():
            ok, bad = self.xl.unlock_all()
            return '엑셀: 숨긴 시트·행·열을 모두 보이게 하고 시트 보호 %d개를 풀었습니다.%s' % (
                ok, ' (암호가 걸린 %d개는 못 풂)' % bad if bad else '')
        self.xrun(f, None)

    def x_gather(self):
        ps = filedialog.askopenfilenames(parent=self.root, title='취합할 엑셀 파일들 고르기',
                                         filetypes=[('엑셀', '*.xlsx *.xls *.xlsm *.csv'), ('모든 파일', '*.*')])
        if not ps:
            return
        self.say('취합하는 중입니다… (%d개 파일)' % len(ps))
        self.root.update_idletasks()
        self.xrun(lambda: '엑셀: 파일 %d개에서 %d줄을 새 통합문서로 모았습니다.' % tuple(
            reversed(self.xl.gather(ps, self.xstart.get(), self.xname.get()))), None)

    def draft(self, kind):
        def f():
            h = self.hwp
            memo = h.selected_text()
            had = bool(memo.strip())
            res = self.formify(T.skeleton(kind, memo if had else ''))
            levels = [T.level_of(l) for l in res.split('\n')]
            h.replace(res + '\n', levels=levels, had_block=had)
            self.say('%s 뼈대를 넣었습니다. ○ 뒤를 채우세요.' % kind)
        self.guard(f)

    # ---------- 알림 ----------
    def desc(self, n):
        if n in HELP:
            return HELP[n]
        if n in T.TOOLS:
            return T.TOOLS[n][1]
        return ''

    def say(self, text, warn=False, hover=False):
        if hover and self._sticky > 0:  # 결과 메시지는 마우스가 지나가도 잠깐 유지
            self._sticky -= 1
            return
        if not hover:
            self._sticky = 3
        self.msg.configure(text=text, bg='#ffe1db' if warn else LIME)

    def connect(self, quiet=False):
        try:
            self.hwp.connect()
            self.conn.configure(fg='#9be37a')
            if not quiet:
                self.say('한글과 연결했습니다.')
        except HwpError as e:
            self.conn.configure(fg='#ff9a8a')
            if not quiet:
                self.say(str(e), True)
        except Exception as e:
            self.conn.configure(fg='#ff9a8a')
            self.say('연결 실패: %s' % e, True)

    def guard(self, f):
        try:
            f()
            self.conn.configure(fg='#9be37a')
        except HwpError as e:
            self.conn.configure(fg='#ff9a8a')
            self.say(str(e), True)
        except Exception as e:
            self.say('처리하지 못했습니다: %s' % e, True)

    # ---------- 표·용지·기타 ----------
    def do_act(self, name, done, table=False):
        def f():
            try:
                self.hwp.act(name)
            except RuntimeError:
                raise RuntimeError('커서를 표 안에 두고 눌러 주세요.' if table else '지금은 할 수 없습니다.')
            self.say(done)
        self.guard(f)

    def tbl(self, fn, arg, done, whole):
        def f():
            getattr(self.hwp, fn)(arg, whole=whole)
            self.say(done + '\n되돌리려면 ↶')
        self.guard(f)

    def new_table(self):
        def f():
            self.hwp.new_table(max(1, int(self.rows.get())), max(1, int(self.cols.get())))
            self.say('표를 넣었습니다. 칸을 채운 뒤 "표 밖으로"를 누르세요.')
        self.guard(f)

    def paper_apply(self):
        k = self.paper.get()

        def f():
            self.hwp.page_setup(*PAPER[k])
            self.say('용지 여백: ' + k)
        self.guard(f)

    def special(self):
        w = tk.Toplevel(self.root)
        w.title('특수문자')
        w.attributes('-topmost', True)
        w.configure(bg='white')
        tk.Label(w, text='누르면 한글 커서 자리에 들어갑니다', bg='white', font=FONT).grid(row=0, column=0, columnspan=10)
        for i, ch in enumerate(SPECIAL):
            tk.Button(w, text=ch, width=3, font=('맑은 고딕', 11), bg='white', relief='solid', bd=1,
                      command=lambda c=ch: self.guard(lambda: (self.hwp.insert_at_cursor(c), self.say('넣었습니다: ' + c)))
                      ).grid(row=1 + i // 10, column=i % 10, padx=1, pady=1)

    # ---------- 단축키 (윈도우 전역) ----------
    def hotkey_help(self):
        self.say('Ctrl+Alt + ' + ' · '.join('%s %s' % (k, n) for k, n in HOTKEYS))

    def hotkey_toggle(self):
        self.conf['hotkeys'] = self.hk_on.get()
        save_conf(self.conf)
        if self.hk_on.get():
            self.hotkeys_start()
        else:
            self.hotkeys_stop()

    def hotkeys_start(self):
        if sys.platform != 'win32' or (self.hk_thread and self.hk_thread.is_alive()):
            return
        self.hk_thread = threading.Thread(target=self._hk_loop, daemon=True)
        self.hk_thread.start()

    def hotkeys_stop(self):
        if self.hk_tid:
            import ctypes
            ctypes.windll.user32.PostThreadMessageW(self.hk_tid, 0x0012, 0, 0)  # WM_QUIT

    def _hk_loop(self):
        import ctypes
        from ctypes import wintypes
        u = ctypes.windll.user32
        self.hk_tid = ctypes.windll.kernel32.GetCurrentThreadId()
        MOD = 0x0002 | 0x0001 | 0x4000  # Ctrl + Alt + 누르고 있을 때 반복 안 함
        failed = []
        for i, (k, n) in enumerate(HOTKEYS):
            if not u.RegisterHotKey(None, 100 + i, MOD, ord(k)):
                failed.append(k)
        if failed:
            self.root.after(0, lambda: self.say('다른 프로그램이 쓰고 있어 빠진 단축키: Ctrl+Alt+' + ', '.join(failed), True))
        msg = wintypes.MSG()
        while u.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            if msg.message == 0x0312:  # WM_HOTKEY
                i = msg.wParam - 100
                if 0 <= i < len(HOTKEYS):
                    self.root.after(0, lambda n=HOTKEYS[i][1]: self.run(n))
        for i in range(len(HOTKEYS)):
            u.UnregisterHotKey(None, 100 + i)
        self.hk_tid = None

    def set_mode(self, mode, first=False):
        """compact: 좁은 버튼판(기본) / detail: 설명이 붙은 자세한 화면"""
        r = self.root
        if self.mode:
            self.conf['geo_c' if self.mode == 'compact' else 'geo'] = r.geometry()
        self.mode = mode
        self.conf['mode'] = mode
        if mode == 'compact':
            self.detail_f.pack_forget()
            self.hk_row.pack_forget()
            self.cp.frame.pack(fill='both', expand=True)
            self.modeb.configure(text='자세히')
            r.minsize(220, 420)
            g = self.conf.get('geo_c')
            if not g:
                sw, sh = r.winfo_screenwidth(), r.winfo_screenheight()
                h = min(690, sh - 100)
                g = '250x%d+%d+%d' % (h, max(0, sw - 262), 60)
            r.geometry(g)
        else:
            self.cp.frame.pack_forget()
            self.hk_row.pack(fill='x', side='bottom')
            self.detail_f.pack(fill='both', expand=True)
            self.modeb.configure(text='간단')
            r.minsize(290, 460)
            r.geometry(self.conf.get('geo', '320x730'))
        if not first:
            save_conf(self.conf)
            self.say('간단 버튼판으로 바꿨습니다. 버튼에 마우스를 올리면 설명이 나옵니다.' if mode == 'compact'
                     else '자세한 화면입니다. 위의 [간단]을 누르면 버튼판으로 돌아갑니다.')

    def logo(self):
        path = self.conf.get('logo')
        if not path or not os.path.exists(path):
            return self.logo_change(insert=True)
        self.guard(lambda: (self.hwp.insert_picture(path), self.say('로고를 넣었습니다. 크기는 그림 모서리를 끌어 맞추세요.')))

    def logo_change(self, insert=False):
        path = filedialog.askopenfilename(parent=self.root, title='기관 로고 그림 고르기',
                                          filetypes=[('그림', '*.png *.jpg *.jpeg *.gif *.bmp'), ('모든 파일', '*.*')])
        if not path:
            return
        self.conf['logo'] = path
        save_conf(self.conf)
        if insert:
            return self.logo()
        self.say('로고를 바꿨습니다: ' + os.path.basename(path) + '\n[로고]를 누르면 커서 자리에 들어갑니다.')

    def box_put(self, name, ls, had, trailing):
        h = self.hwp
        if name == '제목':
            h.title_box(' '.join(ls), had, trailing)
        elif name == '글상자':
            h.text_box(ls, had, trailing)
        else:
            h.ref_box(' '.join(ls), '붙임' if name == '붙임 상자' else '참고', had, trailing)
        self.say('%s 서식을 넣었습니다. %s되돌리려면 ↶' % (name, '' if had else '"제목"을 고쳐 쓰세요. '))

    def shortcuts(self):
        own = [('Ctrl+Alt+' + k, n) for k, n in HOTKEYS]
        groups = [('공문 도우미 (켜 두면 한글에서 바로)', own)] + SHORTCUTS
        w = tk.Toplevel(self.root)
        w.title('단축키 모음')
        w.attributes('-topmost', True)
        w.configure(bg='white')
        tk.Label(w, text='단축키 모음', bg=HEAD, fg=GREEN, font=FONT_BIG, pady=4).pack(fill='x')
        body = tk.Frame(w, bg='white', padx=8, pady=6)
        body.pack(fill='both', expand=True)
        for gi, (title, items) in enumerate(groups):
            col = tk.Frame(body, bg='white')
            col.grid(row=0 if gi < 3 else 1, column=gi % 3, sticky='nw', padx=6, pady=4)
            tk.Label(col, text='<%s>' % title, bg='white', fg=GREEN, font=FONT_B, anchor='w').pack(fill='x')
            for k, n in items:
                tk.Label(col, text='%s : %s' % (k, n), bg='white', fg=INK, font=FONT, anchor='w').pack(fill='x')
        tk.Label(w, text='※ 한글 버전에 따라 조금 다를 수 있습니다', bg='white', fg='#777', font=FONT).pack()

        def to_doc():
            lines = ['단축키 모음', '']
            for title, items in groups:
                lines.append('□ ' + title)
                lines += [' ○ %s : %s' % (k, n) for k, n in items]
                lines.append('')

            def f():
                self.hwp.new_doc()
                self.hwp.insert_at_cursor('\r\n'.join(lines))
                self.say('새 문서에 단축키 모음을 넣었습니다. 인쇄해서 붙여 두세요.')
            self.guard(f)
        self.btn(w, '한글 새 문서로 뽑기 (인쇄용)', to_doc, True).pack(fill='x', padx=8, pady=6)

    def org(self):
        def f():
            h = self.hwp
            t = h.selected_text()
            if not t.strip():
                return self.say('조직 목록을 드래그해 주세요. 예:\n○○시청\n  기획조정실\n    기획팀\n  행정지원과\n    총무팀\n(아래 단계는 두 칸 들여쓰기) · [조직도 예시]로 연습', True)
            res = T.org_parse(t)
            if not res:
                return self.say('조직을 읽지 못했습니다.', True)
            top, cols = res
            h.org_table(T.org_rows(top, cols), True)
            self.say('조직도 표를 만들었습니다 (부서 %d개). 칸 글은 한글에서 고치세요.\n되돌리려면 ↶' % len(cols))
        self.guard(f)

    def org_blank(self, n, layers):
        def f():
            self.hwp.layout_table(T.org_blank_layout(n, layers))
            self.say('빈 조직도 %d단 %d층을 만들었습니다. 상자에 부서·팀 이름을 적으세요.\n되돌리려면 ↶' % (n, layers))
        self.guard(f)

    def org_blank_win(self):
        w = self._win('빈 조직도 (N단 × 층)')
        tk.Label(w, text='층 = 한 단에 쌓을 상자 수 (부서 + 팀)', bg='white', fg=INK, font=FONT).pack(anchor='w', padx=6, pady=(4, 0))
        lv = tk.IntVar(value=self.conf.get('org_layers', 3))
        r = tk.Frame(w, bg='white')
        r.pack(fill='x', padx=6)
        tk.Label(r, text='층', bg='#9ee6f2', fg=INK, font=FONT_BIG, width=3).pack(side='left')
        tk.Spinbox(r, from_=1, to=6, textvariable=lv, width=3, font=FONT_BIG).pack(side='left', padx=4)
        g = tk.Frame(w, bg='white')
        g.pack(fill='x', padx=6, pady=6)
        for i, n in enumerate(range(2, 9)):
            def go(n=n):
                self.conf['org_layers'] = lv.get()
                save_conf(self.conf)
                w.destroy()
                self.org_blank(n, lv.get())
            self.btn(g, '%d단' % n, go, i == 5).grid(row=i // 4, column=i % 4, sticky='nsew', padx=1, pady=1)
        for c in range(4):
            g.columnconfigure(c, weight=1)
        tk.Label(w, text='한 줄에 4단까지, 남는 단은 다음 줄 가운데에 놓습니다.', bg='white', fg='#5d7a70', font=FONT).pack(padx=6, pady=(0, 6))

    ORG_COLORS = [('살구', (252, 228, 214)), ('분홍', (251, 226, 236)), ('연두', (226, 239, 218)), ('민트', (204, 236, 224)),
                  ('하늘', (222, 235, 247)), ('연노랑', (255, 242, 204)), ('남색', (31, 56, 100)), ('파랑', (46, 117, 182)),
                  ('회색', (217, 217, 217)), ('흰색', None)]

    def org_draw_win(self):
        """조직도 그리기 판: 투명 격자표 → 칸 드래그 → 합치기·선·다리·색"""
        w = self._win('조직도 그리기 판')
        tk.Label(w, text='① 격자표 넣기 → ② 칸을 드래그 → ③ 버튼\n(빨간 점선은 화면에만 보이고 인쇄되지 않습니다)',
                 bg='white', fg=INK, font=FONT, justify='left').pack(anchor='w', padx=6, pady=(4, 2))

        def sec(title):
            tk.Label(w, text=title, bg='white', fg='#00463c', font=FONT_B).pack(anchor='w', padx=6, pady=(4, 0))
            g = tk.Frame(w, bg='white')
            g.pack(fill='x', padx=6)
            return g

        def put(g, items, cols=4):
            for i, (t, fn) in enumerate(items):
                self.btn(g, t, fn).grid(row=i // cols, column=i % cols, sticky='nsew', padx=1, pady=1)
            for c in range(cols):
                g.columnconfigure(c, weight=1)

        def call(fn, msg, *a):
            def f():
                getattr(self.hwp, fn)(*a)
                self.say(msg + '\n되돌리려면 ↶')
            return lambda: self.guard(f)

        put(sec('① 투명 격자표 (가로 칸 수)'), [('%d칸' % n, call('grid_table', '%d칸 투명 격자표를 넣었습니다. 칸을 드래그해 합치세요.' % n, n, 12))
                                          for n in (14, 19, 22, 24)])
        put(sec('② 상자 (칸 드래그 → 합치고 테두리)'), [('합치고\n진하게', call('merge_box', '칸을 합치고 바깥 테두리를 진하게 했습니다'))] +
            [(k, call('org_level', '%s 상자로 만들었습니다' % k, k)) for k in ('장관', '차관', '실', '국', '과')] +
            [('합치기\n풀기', call('act', '칸 나누기 창을 열었습니다', 'TableSplitCell'))], cols=4)
        lines = [('위', 'T'), ('아래', 'B'), ('왼쪽', 'L'), ('오른쪽', 'R'), ('가운데\n세로', 'V'), ('가운데\n가로', 'H'),
                 ('┌┐ 다리', 'TLR'), ('└┘ 다리', 'BLR'), ('[ 모양', 'TBL'), ('] 모양', 'TBR')]
        put(sec('③ 선 긋기 (드래그한 칸 묶음 바깥쪽)'), [(t, call('side_lines', '%s 선을 그었습니다' % t.replace('\n', ' '), k)) for t, k in lines] +
            [('선\n지우기', call('side_lines', '선을 지웠습니다', 'TBLRHV', 0.12, 'None'))], cols=4)
        put(sec('④ 칸 배경색'), [(n, call('block_fill', '배경색: ' + n, c)) for n, c in self.ORG_COLORS], cols=5)
        tk.Label(w, text='다리: 위 상자 가운데에서 아래 상자들 가운데까지 한 줄을 드래그 → [┌┐ 다리]',
                 bg='white', fg='#5d7a70', font=FONT, wraplength=330, justify='left').pack(anchor='w', padx=6, pady=(4, 6))

    def gather_window(self):
        """문서 취합: 부서에서 받은 한글 파일을 새 문서 하나로 (용지·여백은 하나로, 부서마다 소제목·쪽 나누기)"""
        w = self._win('문서 취합 (부서 파일 → 한 문서)')
        items = []
        tk.Label(w, text='① [파일 추가]로 부서 파일을 고르고 (여러 개 한 번에)\n② 순서·부서명 확인 (부서명은 두 번 클릭해 고치기)\n③ [새 문서로 합치기]',
                 bg='white', fg=INK, font=FONT, justify='left').pack(anchor='w', padx=6, pady=(4, 2))
        lb = tk.Listbox(w, height=6, font=FONT, relief='solid', bd=1, activestyle='none')
        lb.pack(fill='both', expand=True, padx=6)

        def show(sel=None):
            lb.delete(0, 'end')
            for i, (p, d) in enumerate(items):
                lb.insert('end', '%d. %s   (%s)' % (i + 1, d, os.path.basename(p)))
            if sel is not None and items:
                lb.selection_set(max(0, min(sel, len(items) - 1)))

        dept_of = gather_util.dept_from_name

        def add():
            ps = filedialog.askopenfilenames(parent=w, title='부서 파일 고르기',
                                             filetypes=[('한글 문서', '*.hwp *.hwpx'), ('모든 파일', '*.*')])
            for p in ps:
                items.append((os.path.normpath(p), dept_of(p)))
            show(len(items) - 1)

        def cur():
            s = lb.curselection()
            return s[0] if s else None

        def move(d):
            i = cur()
            if i is None or not 0 <= i + d < len(items):
                return
            items[i], items[i + d] = items[i + d], items[i]
            show(i + d)

        def drop():
            i = cur()
            if i is not None:
                items.pop(i)
                show(i)

        def rename(_=None):
            i = cur()
            if i is None:
                return
            t = simpledialog.askstring('부서명', '소제목에 쓸 부서명', initialvalue=items[i][1], parent=w)
            if t:
                items[i] = (items[i][0], t.strip())
                show(i)
        lb.bind('<Double-Button-1>', rename)
        g = tk.Frame(w, bg='white')
        g.pack(fill='x', padx=6, pady=2)
        for i, (t, fn) in enumerate([('파일 추가', add), ('▲ 위로', lambda: move(-1)), ('▼ 아래로', lambda: move(1)),
                                     ('부서명 고치기', rename), ('빼기', drop)]):
            self.btn(g, t, fn, i == 0).grid(row=0, column=i, sticky='nsew', padx=1)
            g.columnconfigure(i, weight=1)
        c = self.conf.setdefault('gather', {})
        # ── 취합 순서 · 제출 현황 ──
        of = tk.LabelFrame(w, text=' 취합 순서 · 제출 현황 (명단 순서로 정렬, 안 낸 부서 확인) ', bg='white', fg=INK, font=FONT)
        of.pack(fill='x', padx=6, pady=(4, 0))
        lists = c.setdefault('lists', {})
        pr = tk.Frame(of, bg='white')
        pr.pack(fill='x', padx=4, pady=2)
        tk.Label(pr, text='저장한 명단', bg='white', fg=INK, font=FONT).pack(side='left')
        pv = tk.StringVar(value=c.get('list_name', next(iter(lists), '')))
        pcb = ttk.Combobox(pr, textvariable=pv, values=list(lists), font=FONT, width=14)
        pcb.pack(side='left', padx=4)
        ot = tk.Text(of, height=5, font=FONT, relief='solid', bd=1, wrap='none')
        ot.pack(fill='x', padx=4)
        ot.insert('1.0', c.get('list_text', ''))
        tk.Label(of, text='한 줄에 한 부서 (예: 직제순). 파일 이름에 부서명이 있으면 알아봅니다. 예: 업무계획(관광진흥과).hwpx',
                 bg='white', fg='#5d7a70', font=FONT, wraplength=330, justify='left').pack(anchor='w', padx=4)

        def names():
            return gather_util.parse_list(ot.get('1.0', 'end'))

        def keep():
            c['list_text'] = ot.get('1.0', 'end').strip()
            c['list_name'] = pv.get().strip()
            save_conf(self.conf)

        def p_load():
            k = pv.get().strip()
            if k not in lists:
                return self.say('저장한 명단이 없습니다. 명단을 적고 [저장]을 누르세요.', True)
            ot.delete('1.0', 'end')
            ot.insert('1.0', lists[k])
            keep()
            self.say("'%s' 명단을 불러왔습니다." % k)

        def p_save():
            t = ot.get('1.0', 'end').strip()
            if not t:
                return self.say('명단을 먼저 적어 주세요 (한 줄에 한 부서).', True)
            k = pv.get().strip() or simpledialog.askstring('명단 이름', '이름 (예: 직제순, 팀별 취합)', initialvalue='직제순', parent=w)
            if not k:
                return
            lists[k.strip()] = t
            pv.set(k.strip())
            pcb['values'] = list(lists)
            keep()
            self.say("'%s'(으)로 저장했습니다. 다음부터 [불러오기]만 누르면 됩니다." % k.strip())

        def p_del():
            k = pv.get().strip()
            if k in lists and messagebox.askyesno('명단 삭제', "'%s' 명단을 지울까요?" % k, parent=w):
                lists.pop(k)
                pcb['values'] = list(lists)
                pv.set(next(iter(lists), ''))
                keep()

        def o_sort():
            if not items:
                return self.say('먼저 [파일 추가]로 부서 파일을 고르세요.', True)
            ns = names()
            if not ns:
                return self.say('명단을 먼저 적거나 [불러오기] 하세요.', True)
            items[:], un = gather_util.sort_items(items, ns)
            keep()
            show(0)
            self.say('명단 순서로 정렬했습니다.' + (' (명단에 없는 파일 %d개는 맨 뒤)' % un if un else ''))

        def o_gana():
            items.sort(key=lambda x: x[1])
            show(0)

        def o_check():
            ns = names()
            if not ns:
                return self.say('명단을 먼저 적거나 [불러오기] 하세요.', True)
            files = [p for p, _ in items]
            base = os.path.dirname(files[0]) if files else ''
            if not files:
                base = filedialog.askdirectory(parent=w, title='부서 파일이 모인 폴더 고르기')
                if not base:
                    return
                files = [os.path.join(base, f) for f in sorted(os.listdir(base)) if os.path.isfile(os.path.join(base, f))
                         and not f.startswith(('~$', '.')) and not f.startswith('취합현황')]
            keep()
            self.status_win(ns, files, base)

        def pick_files(title, types):
            ps = filedialog.askopenfilenames(parent=w, title=title, filetypes=types + [('모든 파일', '*.*')])
            if not ps:
                return None
            keep()
            return gather_util.order_paths([os.path.normpath(p) for p in ps], names(), 'list' if names() else 'pick')

        def m_pdf():
            ps = pick_files('PDF·사진 파일 고르기 (여러 개)', [('PDF·사진', '*.pdf *.jpg *.jpeg *.png *.gif *.bmp *.tif *.tiff *.webp')])
            if not ps:
                return
            out = filedialog.asksaveasfilename(parent=w, title='합친 PDF 저장', initialdir=os.path.dirname(ps[0]),
                                               initialfile='취합(%s).pdf' % time.strftime('%Y%m%d_%H%M'),
                                               defaultextension='.pdf', filetypes=[('PDF', '*.pdf')])
            if not out:
                return
            try:
                n, bad = gather_util.merge_pdf(ps, out)
            except Exception as e:
                return self.say('PDF로 합치지 못했습니다: %s' % e, True)
            self.say('PDF·사진 %d개 → PDF %d쪽으로 합쳤습니다 (명단 순서).%s' % (len(ps) - len(bad), n, ('\n못 넣은 파일: ' + ', '.join(bad)) if bad else ''), bool(bad))
            _try_call(os.startfile, out)

        def m_xl():
            ps = pick_files('엑셀 파일 고르기 (여러 개)', [('엑셀', '*.xlsx *.xls *.xlsm *.csv')])
            if not ps:
                return
            self.say('엑셀을 합치는 중입니다… (%d개 파일, 명단 순서)' % len(ps))
            self.root.update_idletasks()
            self.xrun(lambda: '엑셀: 파일 %d개에서 %d줄을 새 통합문서로 모았습니다 (명단 순서).' % tuple(
                reversed(self.xl.gather(ps, self.xstart.get(), self.xname.get()))), None)

        br = tk.Frame(of, bg='white')
        br.pack(fill='x', padx=4, pady=(2, 4))
        for i, (t, fn, k) in enumerate([('불러오기', p_load, 0), ('저장', p_save, 0), ('삭제', p_del, 0),
                                         ('명단 순서로 정렬', o_sort, 1), ('가나다순', o_gana, 0), ('제출 현황 체크', o_check, 1),
                                         ('엑셀 하나로', m_xl, 0), ('PDF·사진 하나로', m_pdf, 0)]):
            self.btn(br, t, fn, bool(k)).grid(row=i // 3, column=i % 3, sticky='nsew', padx=1, pady=1)
            br.columnconfigure(i % 3, weight=1)
        tv = tk.StringVar(value=c.get('title', ''))
        r = tk.Frame(w, bg='white')
        r.pack(fill='x', padx=6, pady=(4, 0))
        tk.Label(r, text='취합 제목', bg='white', fg=INK, font=FONT).pack(side='left')
        tk.Entry(r, textvariable=tv, font=FONT, relief='solid', bd=1).pack(side='left', fill='x', expand=True, padx=4)
        opts = [('head', '부서마다 소제목 (Ⅰ. 부서명)', 1), ('page', '부서마다 새 쪽에서 시작 (빡빡하지 않게)', 1),
                ('unify', '자간·장평 기본으로 되돌리기 (부서마다 다르게 줄인 간격)', 0), ('hunt', '마지막에 자간 사냥 (꼬리 줄 당기기)', 1)]
        mr = tk.Frame(w, bg='white')
        mr.pack(fill='x', padx=6, pady=(4, 0))
        tk.Label(mr, text='여백 기준', bg='white', fg=INK, font=FONT).pack(side='left')
        mkeys, mv = self.margin_pick(w)
        mv.set(c.get('margin', mkeys[0]))
        ttk.Combobox(mr, textvariable=mv, values=mkeys + ['바꾸지 않음'], state='readonly', font=FONT).pack(side='left', fill='x', expand=True, padx=4)
        opts += [('line', '본문 줄 간격 160%로 맞추기', 0), ('check', '다 합친 뒤 서식 점검 (글자·문단·스타일·쪽모양)', 1)]
        vs = {}
        for k, t, d in opts:
            vs[k] = tk.IntVar(value=c.get(k, d))
            tk.Checkbutton(w, text=t, variable=vs[k], bg='white', fg=INK, font=FONT, anchor='w').pack(fill='x', padx=6)

        def go():
            if not items:
                return self.say('먼저 [파일 추가]로 부서 파일을 고르세요.', True)
            o = {k: v.get() for k, v in vs.items()}
            mk = mv.get()
            mvals = None if mk == '바꾸지 않음' else self.margin_values(mk)
            if mk != '바꾸지 않음' and not mvals:
                return
            c.update(o, title=tv.get().strip(), margin=mk)
            save_conf(self.conf)
            its = list(items)

            def f():
                h = self.hwp
                n, bad = h.merge_docs(its, c['title'], bool(o['head']), bool(o['page']))
                msg = '문서 취합: %d개 파일을 새 문서 하나로 합쳤습니다.' % n
                if mvals:
                    _try_call(h.page_setup, *mvals)
                    msg += '\n여백: 위%g 아래%g 왼%g 오른%g mm (문서 전체)' % tuple(mvals[:4])
                if o.get('line'):
                    _try_call(h.line_spacing_all, 160)
                    msg += '\n줄 간격 160%로 맞췄습니다.'
                if o['unify']:
                    _try_call(h.unify_spacing)
                    msg += '\n자간·장평을 기본으로 되돌렸습니다.'
                if o['hunt']:
                    try:
                        cc = self.conf.get('hunt', {})
                        ok, _, _ = h.tail_hunt(int(cc.get('tail', 99)), int(cc.get('limit', -10)), True)
                        msg += '\n자간 사냥: %d문단 꼬리 줄을 당겼습니다.' % ok
                    except Exception:
                        pass
                if bad:
                    msg += '\n못 넣은 파일: ' + ', '.join(bad)
                self.say(msg + '\n다음: [문서 검사]로 오타·띄어쓰기를 확인하고 저장하세요.', bool(bad))
                if o.get('check'):
                    rep = _try_call(h.inspect_formats)
                    if rep:
                        self.inspect_win(rep)
            self.guard(f)
        self.btn(w, '새 문서로 합치기', go, True).pack(fill='x', padx=6, pady=6)
        tk.Label(w, text='※ 원본 파일은 바뀌지 않습니다. 용지·여백은 새 문서 기준으로 맞춰집니다.\n※ 표·사진은 그대로 들어옵니다.',
                 bg='white', fg='#5d7a70', font=FONT, justify='left').pack(anchor='w', padx=6, pady=(0, 6))

    def status_win(self, names, files, base=''):
        """제출 현황: 명단 ↔ 파일 이름 → O·X 표, 엑셀 저장, 미제출 복사"""
        rows, extra = gather_util.status(names, files)
        miss = [n for n, fs in rows if not fs]
        w = self._win('제출 현황 (취합 순서 ↔ 받은 파일)')
        tk.Label(w, text='제출 %d · 미제출 %d%s' % (len(rows) - len(miss), len(miss), ('  →  ' + ', '.join(miss)) if miss else ''),
                 bg='white', fg='#c0392b' if miss else '#1d6f42', font=(FONT[0], FONT[1] + 1, 'bold'), wraplength=360, justify='left').pack(anchor='w', padx=6, pady=4)
        tr = ttk.Treeview(w, columns=('n', 'd', 'o', 'f'), show='headings', height=min(16, max(4, len(rows))))
        for k, t, wd in (('n', '순서', 40), ('d', '명단', 110), ('o', '제출', 50), ('f', '제출 파일', 220)):
            tr.heading(k, text=t)
            tr.column(k, width=wd, anchor='center' if k in 'no' else 'w')
        tr.tag_configure('x', background='#fdecea', foreground='#c0392b')
        tr.tag_configure('o', background='#e6f4ea')
        for i, (n, fs) in enumerate(rows):
            tr.insert('', 'end', values=(i + 1, n, 'O' if fs else 'X', ', '.join(fs) or '-'), tags=('o' if fs else 'x',))
        tr.pack(fill='both', expand=True, padx=6)
        if extra:
            tk.Label(w, text='명단에 없는 파일: ' + ', '.join(extra), bg='white', fg='#5d7a70', font=FONT,
                     wraplength=360, justify='left').pack(anchor='w', padx=6, pady=2)

        def to_xlsx():
            stamp = time.strftime('%Y%m%d_%H%M')
            p = filedialog.asksaveasfilename(parent=w, title='제출 현황 엑셀 저장', initialdir=base or None,
                                             initialfile='취합현황(%s).xlsx' % stamp, defaultextension='.xlsx',
                                             filetypes=[('엑셀', '*.xlsx')])
            if not p:
                return
            out, marks = gather_util.status_rows(rows, extra)
            try:
                gather_util.write_xlsx(p, out, marks)
            except Exception as e:
                return self.say('저장하지 못했습니다: %s' % e, True)
            self.say('제출 현황을 저장했습니다: %s' % p)
            _try_call(os.startfile, p)

        def copy_miss():
            w.clipboard_clear()
            w.clipboard_append('[미제출 부서] %s (%d곳)' % (', '.join(miss), len(miss)))
            self.say('미제출 부서를 복사했습니다. 메신저에 붙여넣으세요.')
        g = tk.Frame(w, bg='white')
        g.pack(fill='x', padx=6, pady=6)
        self.btn(g, '엑셀로 저장', to_xlsx, True).grid(row=0, column=0, sticky='nsew', padx=1)
        self.btn(g, '미제출 부서 복사', copy_miss).grid(row=0, column=1, sticky='nsew', padx=1)
        g.columnconfigure(0, weight=1)
        g.columnconfigure(1, weight=1)

    FMT_ORDER = ['용지', '여백(위·아래·왼·오른 mm)', '스타일', '글꼴', '글자 크기', '자간', '장평', '줄 간격', '문단 위·아래 간격', '정렬']

    def format_text(self, rep):
        lines = []
        for k in self.FMT_ORDER:
            d = rep.get(k)
            if not d:
                continue
            items = sorted(d.items(), key=lambda x: -x[1][0])
            mark = '✔' if len(items) == 1 else '⚠ %d가지' % len(items)
            lines.append('[%s] %s' % (k, mark))
            for v, (n, pg) in items[:8]:
                lines.append('   %s : %d문단%s' % (v, n, (' (처음 %d쪽)' % pg) if pg and len(items) > 1 else ''))
        if not lines:
            return '본문 문단을 읽지 못했습니다.'
        tips = ['', '※ ⚠ 가 붙은 항목이 부서마다 다르게 쓴 서식입니다. 적은 쪽(처음 나온 쪽)을 찾아 고치세요.',
                '※ 제목·소제목·표는 본문과 크기·글꼴이 다른 게 정상입니다.',
                '※ 여백이 여러 가지면 [여백 기준 맞추기], 자간이 여러 가지면 [자간0]·[자간 사냥]을 쓰세요.']
        return '\n'.join(lines + tips)

    def inspect_win(self, rep=None):
        def f():
            r = rep if rep is not None else self.hwp.inspect_formats()
            w = self._win('서식 점검 (글자·문단·스타일·쪽모양)')
            t = self._text(w, self.format_text(r), 22)
            t.pack(fill='both', expand=True, padx=6, pady=4)
            g = tk.Frame(w, bg='white')
            g.pack(fill='x', padx=6, pady=(0, 6))
            self.btn(g, '여백 기준 맞추기', self.margin_win, True).pack(side='left', fill='x', expand=True, padx=1)
            self.btn(g, '결과 복사', lambda: (self.root.clipboard_clear(), self.root.clipboard_append(t.get('1.0', 'end')), self.say('복사했습니다'))).pack(side='left', fill='x', expand=True, padx=1)
            self.say('서식 점검을 마쳤습니다. ⚠ 표시가 서로 다른 서식입니다.')
        self.guard(f)

    def margin_pick(self, parent):
        """여백 기준 고르기 → (위, 아래, 왼, 오른, 머리말, 꼬리말) mm 또는 None"""
        keys = list(PAPER) + ['직접 입력…']
        v = tk.StringVar(value=self.conf.get('margin_key', keys[0]))
        return keys, v

    def margin_values(self, key):
        if key in PAPER:
            return PAPER[key]
        t = simpledialog.askstring('여백 직접 입력', '위 아래 왼쪽 오른쪽 머리말 꼬리말 (mm, 띄어 쓰기)',
                                   initialvalue=self.conf.get('margin_custom', '20 10 20 20 10 10'), parent=self.root)
        if not t:
            return None
        try:
            v = [float(x) for x in t.replace(',', ' ').split()]
            if len(v) == 4:
                v += [10, 10]
            assert len(v) == 6
        except Exception:
            self.say('숫자 6개(또는 4개)를 띄어 써 주세요. 예: 20 10 20 20 10 10', True)
            return None
        self.conf['margin_custom'] = t
        save_conf(self.conf)
        return tuple(v)

    def margin_win(self):
        w = self._win('여백 기준 맞추기 (문서 전체)')
        keys, v = self.margin_pick(w)
        tk.Label(w, text='하나의 기준을 고르면 문서 전체(모든 구역)를 그 여백으로 맞춥니다.', bg='white', fg=INK, font=FONT).pack(anchor='w', padx=6, pady=4)
        ttk.Combobox(w, textvariable=v, values=keys, state='readonly', font=FONT).pack(fill='x', padx=6)

        def go():
            vals = self.margin_values(v.get())
            if not vals:
                return
            self.conf['margin_key'] = v.get()
            save_conf(self.conf)

            def f():
                self.hwp.page_setup(*vals)
                self.say('여백을 위%g 아래%g 왼%g 오른%g mm 로 맞췄습니다 (문서 전체)' % vals[:4])
            self.guard(f)
            w.destroy()
        self.btn(w, '맞추기', go, True).pack(fill='x', padx=6, pady=6)

    def check_win(self):
        def f():
            items, where = self.hwp.doc_check()
            w = self._win('문서 검사 (오타·띄어쓰기·표기·자간) — %s' % where)
            cnt = {}
            for it in items:
                cnt[it['cat']] = cnt.get(it['cat'], 0) + 1
            top = tk.Label(w, text=('%d건: ' % len(items) + ' · '.join('%s %d' % kv for kv in cnt.items())) if items else '찾은 것이 없습니다 👍',
                           bg='white', fg=INK, font=FONT, anchor='w')
            top.pack(fill='x', padx=6, pady=(6, 2))
            fr = tk.Frame(w, bg='white')
            fr.pack(fill='both', expand=True, padx=6)
            tv = ttk.Treeview(fr, columns=('pg', 'cat', 'msg', 'fix'), show='headings', height=16)
            for c, t, wd in (('pg', '쪽', 40), ('cat', '종류', 70), ('msg', '내용 (두 번 누르면 그 자리로)', 360), ('fix', '고칠 말', 120)):
                tv.heading(c, text=t)
                tv.column(c, width=wd, anchor='w' if c in ('msg', 'fix') else 'center')
            sb = ttk.Scrollbar(fr, orient='vertical', command=tv.yview)
            tv.configure(yscrollcommand=sb.set)
            tv.pack(side='left', fill='both', expand=True)
            sb.pack(side='right', fill='y')

            def snip(it):
                t, i = it['text'], it['idx']
                return '%s … %s' % (it['msg'], t[max(0, i - 6):i + it['len'] + 6].strip())

            def fill():
                tv.delete(*tv.get_children())
                for k, it in enumerate(items):
                    tv.insert('', 'end', iid=str(k), values=(it['page'], it['cat'], snip(it),
                                                            '✔ 고침' if it.get('done') else ('' if it['fix'] is None else '(빈칸 한 칸으로)' if it['fix'].strip() == '' else it['fix'])))
            fill()

            def chosen():
                return [items[int(i)] for i in tv.selection()]

            def go(e=None):
                c = chosen()
                if c:
                    self.guard(lambda: self.hwp.go_item(c[0]))
            tv.bind('<Double-1>', go)

            def fix(sel):
                def g():
                    todo = [it for it in (chosen() if sel else items) if not it.get('done')]
                    n = self.hwp.fix_items(todo)
                    fill()
                    self.say('%d곳을 고쳤습니다. 되돌리려면 Ctrl+Z (여러 번)' % n)
                self.guard(g)
            b = tk.Frame(w, bg='white')
            b.pack(fill='x', padx=6, pady=6)
            self.btn(b, '그 자리로 가기', go).pack(side='left', fill='x', expand=True, padx=1)
            self.btn(b, '고른 것 고치기', lambda: fix(True)).pack(side='left', fill='x', expand=True, padx=1)
            self.btn(b, '고칠 말 있는 것 모두 고치기', lambda: fix(False), True).pack(side='left', fill='x', expand=True, padx=1)
            self.btn(b, '다시 검사', lambda: (w.destroy(), self.check_win())).pack(side='left', fill='x', expand=True, padx=1)
            tk.Label(w, text='글을 드래그해 두고 열면 그 문단만 검사합니다. 표 안 글은 검사하지 않습니다(웹 문서 검사는 표 안까지).',
                     bg='white', fg='#666', font=FONT).pack(anchor='w', padx=6, pady=(0, 6))
            self.say('문서 검사: %d건 찾았습니다.' % len(items))
        self.guard(f)

    def toc_pages(self):
        def f():
            n, total, rep = self.hwp.toc_pages()
            miss = [t for t, o, x in rep if x is None]
            w = self._win('목차 쪽 번호 맞추기')
            lines = [('＋  %s → %s쪽  (목차에 새로 넣음)' % (t, x)) if o == '＋' else
                     '%s  %s → %s%s' % ('✔' if x is not None and str(x) == o else ('✎' if x is not None else '?'), t, o or '(없음)', x if x is not None else '못 찾음',
                                     '' if x is None or str(x) == o else ('  (넣음)' if not o else '  (고침)')) for t, o, x in rep]
            nadd = sum(1 for _, o, _x in rep if o == '＋')
            self._text(w, '\n'.join(lines), 20).pack(fill='both', expand=True, padx=6, pady=4)
            self.say('목차 %d줄 중 %d줄의 쪽 번호를 넣거나 고쳤습니다.%s%s 되돌리려면 Ctrl+Z' % (
                total, n - nadd, (' 본문에 새로 넣은 제목 %d개를 목차에 넣었습니다(＋).' % nadd) if nadd else '',
                ' 못 찾은 제목 %d개(?)는 본문 제목과 글자가 다른지 확인하세요.' % len(miss) if miss else ''))
        self.guard(f)

    def polish_win(self):
        w = self._win('문단 다듬기 (문서 본문 전체)')
        tk.Label(w, text='글을 드래그해 두면 그 문단만, 아니면 문서 본문 전체를 맞춥니다.\n(전체일 때 표 안 글은 그대로 · 가운데/오른쪽 정렬 제목은 정렬 유지 · 잘못되면 Ctrl+Z)',
                 bg='white', fg=INK, font=FONT, justify='left').pack(anchor='w', padx=6, pady=4)
        c = self.conf
        opts = [('문단 정렬', 'pl_align', [('그대로 (사람이 정한 정렬 유지)', ''), ('양쪽 정렬', 'JUSTIFY'), ('왼쪽 정렬', 'LEFT')]),
                ('어절 정리', 'pl_word', [('어절 유지 (단어 안 잘리게)', 'KEEP'), ('글자 단위 줄바꿈', 'BREAK'), ('그대로', '')]),
                ('내어쓰기', 'pl_hang', [('안 된 곳만 맞춤 (잘 된 곳은 그대로)', 'auto0'), ('전체 다시 맞춤 (문서 기준으로 통일)', 'auto'), ('12pt', '12'), ('20pt', '20'), ('안 함 (없애기)', 'none'), ('그대로', '')]),
                ('줄 간격', 'pl_lh', [('그대로', '0'), ('130%', '130'), ('145%', '145'), ('160%', '160'), ('180%', '180')])]
        vs = {}
        for lab, key, items in opts:
            r = tk.Frame(w, bg='white')
            r.pack(fill='x', padx=6, pady=2)
            tk.Label(r, text=lab, width=8, anchor='w', bg='white', fg=INK, font=FONT).pack(side='left')
            names = [n for n, _ in items]
            cur = c.get(key, items[0][1]) if key not in ('pl_hang', 'pl_align') or c.get('pl_hang_v') == 3 else items[0][1]
            v = tk.StringVar(value=next((n for n, x in items if x == cur), names[0]))
            ttk.Combobox(r, textvariable=v, values=names, state='readonly', font=FONT, width=28).pack(side='left', fill='x', expand=True)
            vs[key] = (v, dict(items))

        fx = tk.IntVar(value=c.get('pl_fix', 1))
        tk.Checkbutton(w, text='오타 고치기 (되요→돼요, 몇일→며칠, 추진코자→추진하고자 등, 문서 전체)', variable=fx, bg='white', fg=INK, font=FONT,
                       activebackground='white').pack(anchor='w', padx=6)

        def go():
            val = {k: m[v.get()] for k, (v, m) in vs.items()}
            c['pl_fix'] = fx.get()
            c.update(val)
            c['pl_hang_v'] = 3
            save_conf(c)

            def f():
                n, nh, where = self.hwp.polish_paras(val['pl_align'], val['pl_word'], val['pl_hang'], int(val['pl_lh'] or 0))
                tf = self.hwp.fix_typos() if fx.get() else 0
                self.say('%s: 문단 %d개를 다듬었습니다 (내어쓰기 맞춤 %d개).%s 마음에 안 들면 Ctrl+Z' % (
                    where, n, nh, ' 오타 바꾸기 %d번 실행.' % tf if fx.get() else ''))
            self.guard(f)
            w.destroy()
        self.btn(w, '다듬기', go, True).pack(fill='x', padx=6, pady=6)
        tk.Label(w, text='항목 자동 맞춤: □ ○ - ※ 1. 가. ① 뒤 첫 글자 자리를 이 PC의 실제 글꼴로 재서\n둘째 줄을 맞춥니다. "○ 일 시 : …"처럼 짧은 항목명이 있으면 : 뒤에 맞춥니다.',
                 bg='white', fg='#666', font=FONT, justify='left').pack(anchor='w', padx=6, pady=(0, 6))

    def unit_line(self):
        t = simpledialog.askstring('단위 넣기', '표 위 빈 줄에 커서를 두고 단위를 적으세요', initialvalue=self.conf.get('unit', '(단위: 원)'), parent=self.root)
        if not t:
            return
        self.conf['unit'] = t
        save_conf(self.conf)

        def f():
            self.hwp.unit_line(t)
            self.say('"%s" 를 오른쪽 정렬로 넣었습니다' % t)
        self.guard(f)

    def seat_plan(self, name=False):
        def f():
            h = self.hwp
            try:
                cells = h.block_cells()
            except Exception:
                return self.say('참석 명단 표 안에 커서를 두고 누르세요.\n(명단이 없으면 [참석자 명단] 양식을 먼저 넣고 채우세요)', True)
            table = [[t for _, t in row] for row in cells]
            ppl = T.seat_people(table)
            if len(ppl) < 2:
                return self.say('명단에서 두 사람 이상을 읽지 못했습니다. 소속·직위 칸이 있는 표인지 확인하세요.', True)
            h.HAction.Run('Cancel')
            h._leave()
            h.HAction.Run('BreakPara')
            h.layout_table(T.seat_layout(ppl, name), 8)
            self.say('회의실 배치도를 명단 표 아래에 만들었습니다 (%d명). 첫 사람이 아래 가운데(주재)입니다.\n자리를 바꾸려면 상자 글을 고치세요.' % len(ppl))
        self.guard(f)

    ORG_EXAMPLE = '○○시청\n  기획조정실\n    기획팀\n    예산팀\n  행정지원과\n    총무팀\n    인사팀\n  정보화담당관\n    정보기획팀\n'

    def org_example(self):
        self.guard(lambda: (self.hwp.insert_at_cursor(self.ORG_EXAMPLE),
                            self.say('예시를 넣었습니다. 이 줄들을 드래그하고 [조직도]를 누르세요.')))

    # ---------- 편리: ChatGPT 요청문 · G서식 변신 · 날짜 계산 · 회신문 · 메일 머지 · 메모 ----------
    def _win(self, title, size=None):
        w = tk.Toplevel(self.root)
        w.title(title)
        w.attributes('-topmost', True)
        w.configure(bg='white')
        if size:
            w.geometry(size)
        tk.Label(w, text=title, bg=HEAD, fg=GREEN, font=FONT_B, pady=3).pack(fill='x')
        return w

    def _text(self, w, value='', h=12):
        t = tk.Text(w, height=h, wrap='word', font=FONT, relief='solid', bd=1, undo=True)
        t.insert('1.0', value)
        t.pack(fill='both', expand=True, padx=6, pady=4)
        return t

    def _clip(self, s):
        self.root.clipboard_clear()
        self.root.clipboard_append(s)

    def _sel_safe(self):
        try:
            return (self.hwp.selected_text() or '').strip()
        except Exception:
            return ''

    def gpt_window(self, name):
        """범피스식: [입력내용] + 서식 요청문 → ChatGPT → 답 복사 → G서식 변신"""
        memo = self._sel_safe()
        w = self._win('ChatGPT 요청문 — ' + name, '520x600')
        tk.Label(w, text='① [입력내용] 아래에 무엇을·언제·어디서·누가를 적기  ② 복사 + ChatGPT 열기\n'
                         '③ ChatGPT 답을 복사  ④ 한글에서 넣을 곳 클릭 → [받은 답 넣기 (G서식 변신)]',
                 bg='#fff4d6', fg=INK, font=FONT, justify='left', anchor='w').pack(fill='x', padx=6, pady=(4, 0))
        tk.Label(w, text='주의: 개인정보·비공개 내용은 넣지 마세요 (외부 AI로 보내집니다)',
                 bg='white', fg='#c0392b', font=FONT_B, anchor='w').pack(fill='x', padx=6)
        t = self._text(w, T.gpt_prompt(name, memo), 16)
        if not memo:
            i = t.search('(여기에', '1.0', 'end')
            if i:
                t.tag_add('sel', i, '%s lineend' % i)
                t.mark_set('insert', i)
        t.focus_set()
        bar = tk.Frame(w, bg='white')
        bar.pack(fill='x', padx=6, pady=4)

        def go():
            p = t.get('1.0', 'end').strip()
            self._clip(p)
            url, filled = AI.site_url('ChatGPT (무료)', p)
            webbrowser.open(url)
            self.say('ChatGPT를 열었습니다.%s\n답이 나오면 복사 → 한글에서 넣을 곳 클릭 → [받은 답 넣기]'
                     % ('' if filled else ' Ctrl+V 로 붙여 보내세요.'))

        def copy():
            self._clip(t.get('1.0', 'end').strip())
            self.say('요청문을 복사했습니다. ChatGPT·Gemini 등에 Ctrl+V')
        self.btn(bar, '복사 + ChatGPT 열기', go, True).pack(side='left', fill='x', expand=True)
        self.btn(bar, '복사만', copy).pack(side='left', padx=4)
        bar2 = tk.Frame(w, bg='white')
        bar2.pack(fill='x', padx=6, pady=(0, 6))
        self.btn(bar2, '받은 답 넣기 (G서식 변신)', self.gpt_paste, True).pack(side='left', fill='x', expand=True)
        if name in T.GPT_PLANS or name in T.TEMPLATES:
            self.btn(bar2, 'AI 없이 뼈대만', lambda: self.plan(name)).pack(side='left', padx=4)

    def gpt_paste(self):
        def f():
            try:
                ans = self.root.clipboard_get()
            except tk.TclError:
                ans = ''
            ans = T.gpt_answer(ans)
            if not ans:
                return self.say('클립보드가 비어 있습니다. ChatGPT 답을 먼저 복사하세요.', True)
            had = bool(self._sel_safe())
            blocks = T.kw_blocks(ans, True)
            self.hwp.kw_apply(blocks, self.formify, T.level_of, had_block=had)
            self.sec_n = sum(1 for k, _ in blocks if k == 'roman')
            self.say('ChatGPT 답을 공문 서식으로 넣었습니다 (%d덩이). 숫자·날짜를 꼭 확인하세요.\n되돌리려면 ↶' % len(blocks))
        self.guard(f)

    def plan(self, name):
        def f():
            had = bool(self._sel_safe())
            blocks = T.kw_blocks(T.GPT_PLANS.get(name) or T.TEMPLATES[name])
            self.hwp.kw_apply(blocks, self.formify, T.level_of, had_block=had)
            self.sec_n = sum(1 for k, _ in blocks if k == 'roman')
            self.say('%s 뼈대를 넣었습니다. 0000과 빈칸을 채우세요.\n되돌리려면 ↶' % name)
        self.guard(f)

    def gpt_warn(self):
        messagebox.showinfo('AI 쓸 때 주의사항', '1. 주민등록번호·전화번호·주소 등 개인정보는 넣지 마세요.\n'
                            '2. 비공개·대외비 문서, 내부 결재 내용은 넣지 마세요.\n'
                            '3. AI 답의 숫자·날짜·법령·기관명은 반드시 다시 확인하세요.\n'
                            '4. 기관에서 정한 생성형 AI 활용 지침이 있으면 따르세요.', parent=self.root)

    def purify(self):
        self.run('공문 순화')

    def _holidays(self):
        return T.holiday_set(self.conf.get('holidays') or T.HOLIDAYS)

    def date_calc(self):
        import datetime as _d
        w = self._win('날짜 계산기', '360x430')
        g = tk.Frame(w, bg='white', padx=8, pady=6)
        g.pack(fill='both', expand=True)
        today = T.dstr(_d.date.today())
        v1, vn, v2 = tk.StringVar(value=today), tk.StringVar(value='7'), tk.StringVar()
        work = tk.BooleanVar(value=False)
        out = tk.StringVar(value='')
        tk.Label(g, text='기준일', bg='white', font=FONT).grid(row=0, column=0, sticky='w')
        tk.Entry(g, textvariable=v1, font=FONT, width=20).grid(row=0, column=1, columnspan=2, sticky='ew', pady=2)
        tk.Label(g, text='며칠', bg='white', font=FONT).grid(row=1, column=0, sticky='w')
        tk.Entry(g, textvariable=vn, font=FONT, width=6).grid(row=1, column=1, sticky='w', pady=2)
        tk.Checkbutton(g, text='근무일만 (토·일·공휴일 빼고)', variable=work, bg='white', font=FONT).grid(
            row=2, column=0, columnspan=3, sticky='w')

        def base():
            d = T.parse_date(v1.get())
            if not d:
                out.set('기준일을 2026. 12. 17. 처럼 적어 주세요')
            return d

        def shift(sign):
            d = base()
            if not d:
                return
            try:
                n = int(vn.get().strip() or 0)
            except ValueError:
                return out.set('며칠 칸에 숫자를 적어 주세요')
            r = T.add_days(d, sign * n, work.get(), self._holidays())
            out.set('%s %s %d%s → %s' % (T.dstr(d), '+' if sign > 0 else '-', n, '근무일' if work.get() else '일', T.dstr(r)))
            res[0] = T.dstr(r)

        def between():
            a, b = base(), T.parse_date(v2.get())
            if not (a and b):
                return out.set('두 날짜를 모두 적어 주세요')
            n, wk = T.days_between(a, b, self._holidays())
            out.set('%s ~ %s\n%d일 차이 (시작일 빼고) · 근무일 %d일\n양 끝 포함 %d일' % (T.dstr(a), T.dstr(b), n, wk, n + 1))
            res[0] = '%s ~ %s (%d일)' % (T.dstr(a), T.dstr(b), n + 1)
        res = ['']
        self.btn(g, '+ 며칠 뒤', lambda: shift(1), True).grid(row=3, column=0, columnspan=2, sticky='ew', pady=2)
        self.btn(g, '- 며칠 전', lambda: shift(-1)).grid(row=3, column=2, sticky='ew', pady=2, padx=(4, 0))
        tk.Label(g, text='끝날', bg='white', font=FONT).grid(row=4, column=0, sticky='w', pady=(8, 0))
        tk.Entry(g, textvariable=v2, font=FONT, width=20).grid(row=4, column=1, columnspan=2, sticky='ew', pady=(8, 2))
        self.btn(g, '두 날짜 사이 일수', between).grid(row=5, column=0, columnspan=3, sticky='ew', pady=2)
        tk.Label(g, textvariable=out, bg='#eef6ea', fg=INK, font=FONT_B, justify='left', anchor='w',
                 wraplength=320, height=4).grid(row=6, column=0, columnspan=3, sticky='ew', pady=6)

        def put():
            if res[0]:
                self.guard(lambda: (self.hwp.insert_at_cursor(res[0]), self.say('넣었습니다: ' + res[0])))
        self.btn(g, '결과를 커서 자리에 넣기', put, True).grid(row=7, column=0, columnspan=3, sticky='ew')
        self.btn(g, '공휴일 목록 고치기', self.holiday_edit).grid(row=8, column=0, columnspan=3, sticky='ew', pady=4)
        tk.Label(g, text='※ 법정 기한은 관계 법령의 셈법(초일 불산입 등)을 확인하세요', bg='white', fg='#777',
                 font=FONT, wraplength=320, justify='left').grid(row=9, column=0, columnspan=3, sticky='w')
        g.columnconfigure(1, weight=1)

    def holiday_edit(self):
        w = self._win('공휴일 목록 (대체공휴일 포함)', '380x360')
        tk.Label(w, text='2026-01-01 처럼 적습니다. 임시공휴일이 생기면 더해 주세요.', bg='white', font=FONT).pack()
        t = self._text(w, self.conf.get('holidays') or T.HOLIDAYS, 10)

        def save():
            self.conf['holidays'] = t.get('1.0', 'end').strip()
            save_conf(self.conf)
            self.say('공휴일 %d개를 저장했습니다.' % len(self._holidays()))
            w.destroy()

        def reset():
            t.delete('1.0', 'end')
            t.insert('1.0', T.HOLIDAYS)
        bar = tk.Frame(w, bg='white')
        bar.pack(fill='x', padx=6, pady=4)
        self.btn(bar, '저장', save, True).pack(side='left', fill='x', expand=True)
        self.btn(bar, '기본값', reset).pack(side='left', padx=4)

    def reply(self):
        def f():
            h = self.hwp
            t = self._sel_safe()
            if not t:
                return self.say('받은 공문의 글(문서번호·날짜·제목 부분)을 드래그하고 누르세요.\n'
                                '그 아래에 회신문 뼈대를 넣습니다.', True)
            res = T.reply_letter(t)
            _ok = h.ok()
            hwp_bridge._try(_ok.HAction.Run, 'Cancel')
            hwp_bridge._try(_ok.HAction.Run, 'MoveDocEnd')
            h.insert_at_cursor('\r\n')
            h.kw_apply(T.kw_blocks(res), self.formify, T.level_of, had_block=False)
            self.say('문서 끝에 회신문 뼈대를 넣었습니다. ○○○ 자리를 채우세요.\n관련 번호·날짜·제목이 맞는지 꼭 확인!')
        self.guard(f)

    def merge_window(self):
        w = self._win('간편 메일 머지 (같은 틀에 이름만 바꿔 여러 장)', '540x560')
        tk.Label(w, text='① 틀: 바꿀 자리를 {이름} {부서} 처럼 중괄호로', bg='white', fg=GREEN, font=FONT_B,
                 anchor='w').pack(fill='x', padx=6)
        t1 = self._text(w, self._sel_safe() or '{부서} {이름} 님께\n\n2027년 업무 협의회에 초대합니다.\n일시: {일시}\n', 7)
        tk.Label(w, text='② 명단: 엑셀에서 첫 줄(제목줄)째 복사해 붙여넣기', bg='white', fg=GREEN, font=FONT_B,
                 anchor='w').pack(fill='x', padx=6)
        t2 = self._text(w, '부서\t이름\t일시\n관광진흥과\t홍길동\t1. 5.(화) 14:00\n총무과\t김철수\t1. 5.(화) 14:00', 7)
        brk = tk.BooleanVar(value=True)
        tk.Checkbutton(w, text='한 사람마다 쪽 나누기', variable=brk, bg='white', font=FONT).pack(anchor='w', padx=6)

        def make():
            outs = T.mail_merge(t1.get('1.0', 'end').rstrip('\n'), t2.get('1.0', 'end'))
            if not outs:
                return self.say('명단은 제목줄 + 한 줄 이상이 필요합니다.', True)

            def f():
                h = self.hwp
                for i, s in enumerate(outs):
                    if i:
                        if brk.get():
                            hwp_bridge._try(h.ok().HAction.Run, 'BreakPage')
                        else:
                            h.insert_at_cursor('\r\n\r\n')
                    h.insert_at_cursor(s.replace('\n', '\r\n'))
                self.say('%d장을 만들었습니다. 되돌리려면 ↶' % len(outs))
            self.guard(f)
        self.btn(w, '③ 한글에 만들기 (커서 자리부터)', make, True).pack(fill='x', padx=6, pady=6)

    def memo(self):
        w = self._win('메모장 (자동 저장)', '360x420')
        t = self._text(w, self.conf.get('memo', ''), 14)

        def keep(_=None):
            self.conf['memo'] = t.get('1.0', 'end').rstrip('\n')
            save_conf(self.conf)
        t.bind('<KeyRelease>', keep)
        w.protocol('WM_DELETE_WINDOW', lambda: (keep(), w.destroy()))
        bar = tk.Frame(w, bg='white')
        bar.pack(fill='x', padx=6, pady=4)

        def grab():
            s = self._sel_safe()
            if s:
                t.insert('end', ('\n' if t.get('1.0', 'end').strip() else '') + s)
                keep()

        def put():
            s = t.get('sel.first', 'sel.last') if t.tag_ranges('sel') else t.get('1.0', 'end').rstrip('\n')
            if s:
                self.guard(lambda: (self.hwp.insert_at_cursor(s.replace('\n', '\r\n')), self.say('메모를 넣었습니다')))
        self.btn(bar, '한글 선택 글 → 메모', grab).pack(side='left', fill='x', expand=True)
        self.btn(bar, '메모 → 커서 자리', put, True).pack(side='left', fill='x', expand=True, padx=(4, 0))

    # ---------- 사진 표 ----------
    def _photo_opt(self):
        o = {'cols': 2, 'cap': True, 'line': '위아래 진하게', 'size': '중'}
        o.update(self.conf.get('photo') or {})
        return o

    def photo_make(self, **kw):
        o = self._photo_opt()
        o.update(kw)
        ps = filedialog.askopenfilenames(parent=self.root, title='사진 고르기 (여러 장)',
                                         filetypes=[('그림', '*.png *.jpg *.jpeg *.gif *.bmp'), ('모든 파일', '*.*')])
        if not ps:
            return
        items = [(p, T.photo_caption(p)) for p in ps]

        def f():
            had = bool(self._sel_safe())
            n = self.hwp.photo_table(items, int(o['cols']), bool(o['cap']), o['line'], o['size'], had)
            self.say('사진 %d장 표를 만들었습니다 (%d단·%s·%s).%s\n되돌리려면 ↶' % (
                n, int(o['cols']), o['line'], o['size'], ' 설명은 파일 이름 괄호 안 글' if o['cap'] else ''))
        self.guard(f)

    def photo_window(self):
        o = self._photo_opt()
        w = self._win('사진 표 만들기', '330x330')
        g = tk.Frame(w, bg='white', padx=8, pady=6)
        g.pack(fill='both', expand=True)
        cols, cap = tk.IntVar(value=o['cols']), tk.BooleanVar(value=o['cap'])
        line, size = tk.StringVar(value=o['line']), tk.StringVar(value=o['size'])
        tk.Label(g, text='한 줄에', bg='white', font=FONT).grid(row=0, column=0, sticky='w')
        for i, n in enumerate((1, 2, 3, 4)):
            tk.Radiobutton(g, text='%d장' % n, value=n, variable=cols, bg='white', font=FONT).grid(row=0, column=1 + i)
        tk.Label(g, text='크기', bg='white', font=FONT).grid(row=1, column=0, sticky='w')
        for i, n in enumerate(('소', '중', '대')):
            tk.Radiobutton(g, text=n, value=n, variable=size, bg='white', font=FONT).grid(row=1, column=1 + i)
        tk.Label(g, text='선', bg='white', font=FONT).grid(row=2, column=0, sticky='w')
        ttk.Combobox(g, textvariable=line, values=list(hwp_bridge.PHOTO_LINE), state='readonly', width=14).grid(
            row=2, column=1, columnspan=4, sticky='w', pady=3)
        tk.Checkbutton(g, text='설명 칸 (파일 이름의 괄호 안 글이 들어감)', variable=cap, bg='white', font=FONT).grid(
            row=3, column=0, columnspan=5, sticky='w')
        tk.Label(g, text='예) 1번사진(교육 현장).jpg → "교육 현장"\n괄호가 없으면 파일 이름이 들어갑니다.',
                 bg='white', fg='#777', font=FONT, justify='left').grid(row=4, column=0, columnspan=5, sticky='w', pady=4)

        def go():
            self.conf['photo'] = {'cols': cols.get(), 'cap': cap.get(), 'line': line.get(), 'size': size.get()}
            save_conf(self.conf)
            w.destroy()
            self.photo_make()
        self.btn(g, '① 한글에서 넣을 곳 클릭 → ② 사진 고르기', go, True).grid(row=5, column=0, columnspan=5, sticky='ew', pady=6)

    # ---------- 머리말 보고자 ----------
    def _rpt_lines(self):
        ls = self.conf.get('rpt_lines')
        if ls:
            return ls
        who = (self.conf.get('who') or '○○과 ○○○').split()
        dept, name = (who[0], ' '.join(who[1:]) or '○○○') if len(who) > 1 else (who[0], '○○○')
        return ['%s장  ○○○(000-000-0000)' % dept,
                '%s 주무관  %s(000-000-0000)' % (dept, name), '%s 담당  ○○○(000-000-0000)' % dept]

    def rpt_edit(self):
        w = self._win('보고자 줄 (머리말에 들어갈 사람)', '420x300')
        tk.Label(w, text='한 줄에 한 사람: "부서 직위  이름(전화)" — 두 칸 띄우면 칸이 나뉩니다\n위에서부터 1·2·3줄을 씁니다',
                 bg='white', font=FONT, justify='left').pack(anchor='w', padx=6)
        t = self._text(w, '\n'.join(self._rpt_lines()), 6)

        def save():
            self.conf['rpt_lines'] = [l for l in t.get('1.0', 'end').split('\n') if l.strip()]
            save_conf(self.conf)
            self.say('보고자 줄 %d개를 저장했습니다.' % len(self.conf['rpt_lines']))
            w.destroy()
        self.btn(w, '저장', save, True).pack(fill='x', padx=6, pady=6)

    def hdr(self, kind):
        import datetime as _d
        ls = self._rpt_lines()
        cells = lambda l: [c for c in re.split(r'\t|\s{2,}', l.strip()) if c] or ['']
        d = _d.date.today()
        ds = '%d. %d. %d.(%s)' % (d.year, d.month, d.day, '월화수목금토일'[d.weekday()])

        def f():
            h = self.hwp
            if kind == 'line':
                h.header_text(' / '.join(cells(ls[min(1, len(ls) - 1)])), box=True)
            elif kind == 'date':
                h.header_text('%d. %d. %s' % (d.month, d.day, ' '.join(cells(ls[min(1, len(ls) - 1)]))))
            elif kind == 'att':
                n = simpledialog.askstring('붙임 번호', '몇 번 붙임인가요? (예: 1)', initialvalue='1', parent=self.root)
                if n is None:
                    return
                h.header_text('<붙임 %s>' % n.strip() if n.strip() else '<붙임>')
            elif kind == 'date2':
                h.header_table([[ds] + cells(ls[0]), [''] + cells(ls[min(1, len(ls) - 1)])], merge_first=True)
            else:
                k = 2 if kind == 'two' else 3
                h.header_table([cells(l) for l in (ls * 3)[:k]])
            self.say('머리말에 보고자를 넣었습니다. 사람·전화는 [보고자 줄 고치기]에서.\n머리말이 안 보이면 [쪽 윤곽] 보기로 확인하세요.')
        self.guard(f)

    def hmargin(self, top, head):
        self.guard(lambda: (self.hwp.header_margin(top, head),
                            self.say('위쪽 여백 %smm · 머리말 %smm 로 바꿨습니다.' % (top, head))))

    def hremove(self):
        if messagebox.askokcancel('머리말 지우기', '이 구역의 머리말 내용을 지웁니다. 계속할까요?', parent=self.root):
            self.guard(lambda: (self.hwp.header_remove(), self.say('머리말을 지웠습니다. 되돌리려면 ↶')))

    def hexit(self):
        self.guard(lambda: (self.hwp.header_exit(), self.say('본문으로 나왔습니다.')))

    def template(self, name):
        def f():
            h = self.hwp
            had = bool((h.selected_text() or '').strip())
            blocks = T.kw_blocks(T.TEMPLATES[name])
            h.kw_apply(blocks, self.formify, T.level_of, had_block=had)
            self.sec_n = sum(1 for k, _ in blocks if k == 'roman')
            self.say('%s 양식을 넣었습니다. 0000과 빈 □ ○ 뒤를 채우세요.\n되돌리려면 ↶' % name)
        self.guard(f)

    def add_section(self, name):
        def f():
            self.sec_n = getattr(self, 'sec_n', 0) + 1
            num = T.ROM[min(self.sec_n - 1, 11)]
            h = self.hwp
            h.ref_box(name, num, False, True, dark=True)
            res = self.formify('□ ')
            h.replace(res + '\n', levels=[T.level_of(res)], had_block=False)
            self.say('%s. %s 를 넣었습니다 (번호는 누를 때마다 Ⅰ Ⅱ Ⅲ…, 양식을 넣으면 이어서)' % (num, name))
        self.guard(f)

    def sec_reset(self):
        self.sec_n = 0
        self.say('소제목 번호를 Ⅰ부터 다시 셉니다.')

    def font(self, label, face, size, bold):
        def f():
            self.hwp.font_preset(face, size, bold)
            self.say('글자를 %s %dpt%s 로 했습니다\n되돌리려면 ↶' % (face, size, ' 진하게' if bold else ''))
        self.guard(f)

    def preset(self, name):
        def f():
            self.hwp.text_to_table(PRESETS[name], had_block=False)
            self.say('%s 표를 넣었습니다. 칸 글을 고쳐 쓰세요.\n되돌리려면 ↶' % name)
        self.guard(f)

    def cover(self):
        def f():
            h = self.hwp
            t = (h.selected_text() or '').strip()
            title = ' '.join(T.clean(l) for l in t.split('\n') if l.strip()) or '제목'
            dept = self.conf.get('cover_org') or ((self.conf.get('who') or '').split() or ['기관 이름'])[0]
            logo = self.conf.get('logo')
            h.cover(title, dept, had_block=bool(t), logo=logo if logo and os.path.exists(logo) else None)
            self.say('표지를 넣었습니다 (다음 쪽부터 본문). %s되돌리려면 ↶' % ('"제목"을 고쳐 쓰세요. ' if title == '제목' else ''))
        self.guard(f)

    def put_char(self, c):
        self.guard(lambda: (self.hwp.insert_at_cursor(c), self.say('넣었습니다: ' + c)))

    def open_web(self):
        webbrowser.open(WEB)

    def quit(self):
        self.conf['geo_c' if self.mode == 'compact' else 'geo'] = self.root.geometry()
        save_conf(self.conf)
        self.hotkeys_stop()
        self.root.destroy()

    # ---------- 글 바꾸기 ----------
    def run(self, name):
        self.guard(lambda: self._run(name))

    def _run(self, name):
        h = self.hwp
        if name in T.INSERTS:
            s = T.INSERTS[name]()
            h.insert_at_cursor(s)
            return self.say('넣었습니다: ' + s)
        if name == '보고자':
            who = self.conf.get('who')
            if not who:
                who = simpledialog.askstring('보고자', '부서와 이름을 적어 주세요 (예: 총무과 홍길동)', parent=self.root)
                if not who:
                    return
                self.conf['who'] = who
                save_conf(self.conf)
            h.insert_right('%s  %s' % (T.today_str(), who))
            return self.say('보고자 줄을 넣었습니다: %s' % who)

        text = h.selected_text()
        had = bool(text.strip())
        if not had:
            h.select_paragraph()
            text = h.selected_text()
            if not text.strip():
                if name in BOXN:  # 빈 줄이면 '제목' 자리표시로 바로 넣기
                    h.ok().HAction.Run('Cancel')
                    return self.box_put(name, ['제목'], False, False)
                return self.say('바꿀 글이 없습니다. 한글에서 글을 드래그해 주세요.', True)

        if name == '글 → 표':
            rows = T.table_rows(text)
            if not rows:
                return self.say('표로 만들 글이 없습니다.', True)
            h.text_to_table(rows, True)
            return self.say('%d줄 × %d칸 표로 만들었습니다. 되돌리려면 ↶' % (len(rows), len(rows[0])))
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
        if name in BOXN:
            ls = [T.clean(l) for l in body.split('\n') if l.strip()]
            if not ls:
                return self.say('바꿀 글이 없습니다.', True)
            return self.box_put(name, ls, True, bool(tail))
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
        if lv is not None:
            res = self.formify(res)
            levels = [T.level_of(l) for l in res.split('\n')]
        h.replace(res + tail, levels=levels, had_block=True)
        self.say('적용했습니다: %s\n되돌리려면 ↶' % name)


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
