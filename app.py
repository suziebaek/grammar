import streamlit as st
import random
from pathlib import Path
import google.generativeai as genai
from openai import OpenAI, AzureOpenAI
import pandas as pd
import re
import time
import io
from docx import Document # 🚀 [추가] 워드 다운로드를 위한 라이브러리 (pip install python-docx 필요)
from docx.shared import Pt  # 🚀 [추가] 폰트 크기(Pt) 조절을 위한 모듈
# 🛠️ [정리] validator.py의 validate_question_llm / validate_batch_llm는 실제로는
#    어디서도 호출되지 않는 구버전 코드였습니다 (실제 검수는 아래에 정의된
#    validate_batch_json이 담당). 혼동을 막기 위해 import를 제거했습니다.
#    validator.py 자체는 하위 호환을 위해 남겨두되 상단에 사용 중단 안내를 추가했습니다.
from datetime import datetime
from prompts import build_generation_prompt as build_prompt_h
from prompts_e import build_generation_prompt_e
from prompts import build_retry_prompt
from prompts_common import T_SCORES  # 🚀 [v6] 792개 실측 유형계수
from flag_checker import verify_all_questions, _extract_meta_scores  # 🚀 [v6-9] 실제 난이도 계산용  # 🚀 [추가] META 산수/플래그를 코드로 재검증
from sorter import get_sorted_q_nums  # 🚀 [추가] 외부 정렬 모듈 불러오기
from excel_exporter import create_excel_document


# 🚀 팝업창(모달)을 띄우기 위한 스트림릿 데코레이터 함수 추가
@st.dialog("⚠️ 필수 설정 누락")
def show_validator_warning():
    st.warning("LLM 검증기 작동 여부가 선택되지 않았습니다.\n\n버튼 옆의 메뉴를 **'❌ 검증기 끄기'** 또는 **'✅ 검증기 켜기'**로 변경한 후 다시 생성해 주세요.")
    
    if st.button("확인", type="primary", use_container_width=True):
        st.rerun()
        
# 🚀 [v6-10] 화면/다운로드 표시 설정 (필요하면 True로 바꾸면 다시 보임)
SHOW_RESULT_PREVIEW = False    # 생성 결과를 화면에 문항별로 표시
SHOW_EXTRA_DOWNLOADS = False   # txt·엑셀원고 다운로드 버튼 표시

from doc_formatter import build_exam_docx  # 🚀 [v6-10] 출판 형식 Word 출력

# 🚀 [v6-12] 생각 과정이 항상 켜진 모델: temperature 지정 불가, 출력 한도에 생각 분량 포함
REASONING_MODELS = {"anthropic/claude-sonnet-5.5"}

# 🚀 [402 대응] OpenRouter는 요청마다 '최대 출력 토큰'만큼 금액을 미리 잡아 동시 진행 예산(in-flight budget)에서 뺌.
#    생각 깊이별로 출력 한도를 나눠 미리 잡는 금액을 줄임 (low 12000 / medium 16000 / high 20000)
REASONING_MAX_TOKENS = {"low": 12000, "medium": 16000, "high": 20000}

def gen_call_kwargs(model, temperature, max_tokens, effort="low"):
    if model in REASONING_MODELS:
        return {"max_tokens": max(max_tokens, REASONING_MAX_TOKENS.get(effort, 20000)),
                "extra_body": {"reasoning": {"effort": effort}}}
    return {"temperature": temperature, "max_tokens": max_tokens}

TOPIC_LIST = [
    # 🚀 [v6-10] 중학교 교과서 수준의 일상 소재로 교체 (전문 소재: 우주 탐사, 심해 생물, 인공지능, 종교 등 제외)
    "학교 생활", "동아리 활동", "친구와 우정", "가족 행사", "생일 파티", "주말 계획",
    "방학 여행", "캠핑", "반려동물", "동물원 견학", "공원 산책", "운동 경기",
    "체육 대회", "요리와 음식", "학교 급식", "장보기", "도서관", "독서",
    "영화 관람", "음악 공연", "박물관 견학", "봉사 활동", "이웃", "날씨와 계절",
    "건강한 생활 습관", "용돈 관리", "취미 활동", "학교 축제", "과학 수업", "교통 안전",
]

# 🚀 2. [v6 신규] 문제유형(T)을 먼저 고려한 A/B/C 조합 역산
# 난도 측정 로직 v6: 최종점수 = T(유형계수, 실측) + (A+B+C - 3.5) * 조정계수(잠정 1)
# 레벨별 목표점수는 792개 실측 분포(최저 -8.6 ~ 최고 +5.5, 중앙값 0.59)를 참고한 근사 중심값이다.
# 🚀 [챕터 연결] 개념 챕터 이름 → 기출 DB '대분류'에서 찾을 키워드
CHAPTER_KEYWORDS = {
    "동사의 종류": ["목적격보어", "사역", "지각동사", "4형식", "문장 구조", "자동사"],
    "문장의 형식": ["목적격보어", "사역", "지각동사", "4형식", "문장 구조", "자동사"],
    "시제": ["시제", "동사변화"],
    "조동사": ["조동사"],  # 🚀 [27봄] 가정법 제외: 26겨울·27봄 교재 모두 조동사 챕터에 가정법 없음
    "수동태": ["수동태"],
    "태": ["수동태"],
    "to 부정사/동명사": ["to부정사", "동명사"],
    "명사/관사": ["관사", "수량형용사"],
    "대명사 / 일치": ["대명사", "수일치"],
    "형용사/부사/비교": ["비교", "형용사", "부사", "최상급"],
    "접속사": ["접속사", "간접의문문", "조건문", "조건절", "병렬"],
    "관계사": ["관계사", "관계부사"],
    # 🚀 [26겨울 교재 반영] 새로 생긴 챕터
    "분사/분사구문": ["분사"],
    "관계대명사": ["관계사", "관계부사"],
    "가정법/특수구문": ["가정법", "조건문", "조건절", "강조", "도치", "병렬"],
    "명사절/부사절": ["접속사", "간접의문문", "조건문", "조건절"],
    "가정법": ["가정법", "조건문", "조건절"],
    "특수구문": ["강조", "도치", "병렬"],
}

def matches_chapter(q, chapter):
    keywords = CHAPTER_KEYWORDS.get(chapter, [chapter])
    return any(kw in q["u"] for kw in keywords)

LEVEL_TARGET_SCORE = {"하": -3.0, "중": 0.5, "상": 4.0}

def max_a_from_point_text(point_text):
    """선택한 개념 DB 내용으로 A(규칙 개수)의 상한을 구한다 (v7 3장 기준).
    ☆(예외 규칙) 2개 이상 → 3, 1개 → 2, ☆ 없고 규칙 2개 이상 → 1, 규칙 1개 → 0"""
    text = point_text or ""
    n_star = text.count("[특수/예외 용법]")
    n_rules = text.count("■ [")
    if n_star >= 2:
        return 3
    if n_star == 1:
        return 2
    return 1 if n_rules >= 2 else 0


def pick_combo_for_qtype(qtype, level, easy_pool, mid_pool, hard_pool, max_a=3, used=None):
    """등급은 A+B+C 구간(풀)이 정하고, T는 같은 구간 안에서 조합을 고르는 데만 쓴다 (v7 2장).
    목표 합계 = (목표 점수 − T) + 3.5. qtype의 T가 높으면(예: 개수 고르기) 구간 아래쪽,
    T가 낮으면(예: 영작/우리말 전환) 구간 위쪽 합계가 배정된다.

    🚀 [v7] 같은 합계의 조합이 여러 개면 예전에는 항상 목록 첫 번째(A가 가장 작은 조합)가
    뽑혀 A≈0, H 상은 항상 (1,3,3)으로 고정되던 문제를 수정:
      - 선택한 개념에서 실제로 가능한 A 상한(max_a)을 넘는 조합은 제외
      - 동점 조합 중 이번 세트에서 덜 쓰인 조합을 무작위로 선택(used 카운터)"""
    t_score = T_SCORES.get(qtype, 0.0)  # 표본 부족/미등록 유형은 평균(0.0)으로 취급
    target = LEVEL_TARGET_SCORE[level]
    needed_sum = (target - t_score) + 3.5
    needed_sum = max(0, min(9, needed_sum))

    # 풀 자체를 벗어나면 등급 의미가 흐려지므로, 풀 안에서만 찾는다.
    pool = {"하": easy_pool, "중": mid_pool, "상": hard_pool}[level]
    feasible = [c for c in pool if c[0] <= max_a]
    if not feasible:
        # 선택 개념으로는 이 등급 구간에 닿을 수 없음(예: 규칙 1개·☆ 없음인데 '상') →
        # 불가능한 A를 요구하지 않고, 가능한 조합 중 구간에 가장 가까운 것을 배정.
        # (실제 등급은 AI 보고값으로 다시 판정되어 검토 메모에 표시됨)
        floor = min(sum(c) for c in pool)
        cands = [(a, b, c) for a in range(max_a + 1) for b in range(4) for c in range(4)]
        top = max(sum(c) for c in cands if sum(c) <= floor) if any(sum(c) <= floor for c in cands) else floor
        feasible = [c for c in cands if sum(c) == top]
    # 프롬프트 플래그 규칙 4번 '조합 이상'(A=0·총점≥5 / A=3·총점≤4)에 걸리는 조합은 배정하지 않음
    normal = [c for c in feasible if not ((c[0] == 0 and sum(c) >= 5) or (c[0] == 3 and sum(c) <= 4))]
    feasible = normal or feasible

    best = min(abs(sum(c) - needed_sum) for c in feasible)
    ties = [c for c in feasible if abs(abs(sum(c) - needed_sum) - best) < 1e-9]
    if used is not None:
        least = min(used.get(c, 0) for c in ties)
        ties = [c for c in ties if used.get(c, 0) == least]
    comb = random.choice(ties)
    if used is not None:
        used[comb] = used.get(comb, 0) + 1
    return comb


# 🚀 [v6-9] 문항별 D(지문 형식) 배정: B(단서 위치)를 실제로 구현할 수 있는 지문 길이를 함께 지정
def assign_d(b, is_e_level):
    if is_e_level:
        return 2 if b >= 2 else (1 if b == 1 else 0)
    # H레벨: 완성형 지문(D=2) 금지. B가 2~3점일 때만 2~3문장 초단문 맥락(D=1) 허용
    return 1 if b >= 2 else 0

# 🚀 [v6-9] AI가 보고한 A+B+C로 실제 난이도 등급 계산 (배정 등급 구간과 동일 기준)
LEVEL_BANDS = {"H": ((0, 2, "하"), (3, 6, "중"), (7, 9, "상")),
               "E": ((0, 3, "하"), (4, 6, "중"), (7, 9, "상"))}
def actual_level_from_text(text, is_e_level):
    scores = _extract_meta_scores(text or "")
    if not scores:
        return None
    total = scores["a"] + scores["b"] + scores["c"]
    for lo, hi, label in LEVEL_BANDS["E" if is_e_level else "H"]:
        if lo <= total <= hi:
            return label
    return None


def get_difficulty_combs(is_e_level):
    ALL_COMBS = [(a, b, c) for a in (0, 1, 2, 3) for b in (0, 1, 2, 3) for c in (0, 1, 2, 3)]
    
    if is_e_level:
        # 🔵 E 레벨 (높은 레벨 / 심화)
        easy = [c for c in ALL_COMBS if sum(c) <= 3]       # 하: 0~3점
        mid  = [c for c in ALL_COMBS if 4 <= sum(c) <= 6]  # 중: 4~6점
        hard = [c for c in ALL_COMBS if 7 <= sum(c) <= 9]  # 상: 7~9점
    else:
        # 🟡 H 레벨 (낮은 레벨 / 기본 - 최대 7점까지만 허용)
        easy = [c for c in ALL_COMBS if sum(c) <= 2]       # 하: 0~2점
        mid  = [c for c in ALL_COMBS if 3 <= sum(c) <= 6]  # 중: 3~6점
        hard = [c for c in ALL_COMBS if sum(c) == 7]  # 상: 7점 (8, 9점 원천 차단)
        
    return easy, mid, hard



def add_paragraph_with_tags(doc_or_element, text):
    p = doc_or_element.add_paragraph()
    # <u>태그 단위로 텍스트 쪼개기
    parts = re.split(r'(<u>.*?</u>)', text)
    for part in parts:
        if part.startswith('<u>') and part.endswith('</u>'):
            run = p.add_run(part[3:-4]) # <u> </u> 떼어내고 알맹이만
            run.underline = True        # 워드 밑줄 속성 ON
        else:
            p.add_run(part)
            
# 🚀 [수정] 기존 create_word_document 함수 통째로 교체
def create_word_document(history_data, is_multiple=False):
    # 🚀 [v6-10] 출판 교재·공인 시험 형식으로 서식을 통일한 Word 문서
    level = "E" if globals().get("IS_E_LEVEL") else "H"
    return build_exam_docx(history_data, is_multiple=is_multiple, level=level)


def _create_word_document_legacy(history_data, is_multiple=False):
    doc = Document()
    
    # 🚀 [추가] 챕터(생성정보) 글자 크기를 10pt로 강제하는 헬퍼 함수
    def add_custom_heading(text):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.font.size = Pt(10) # 글자 크기 10
        run.bold = True
        
    # 🚀 [추가] 워드에 쓸 때 [발문], [보기/지문] 등 브라켓을 싹 지우는 함수
    def clean_and_add_text(text):
        clean_text = text.replace("[발문]\n", "").replace("[보기/지문]\n", "").replace("[정답]\n", "").replace("[해설]\n", "")
        add_paragraph_with_tags(doc, clean_text.strip())

    if not is_multiple:
        entry = history_data
        add_custom_heading(f"생성 정보: {entry['major']} > {entry['mid']} > {entry['minor']}")
        doc.add_paragraph(f"난이도: {entry['difficulty']}")
        
        prev_type = None
# 기존: add_paragraph_with_tags(doc, r['text'])

# 🚀 단일 세트 처리 부분 (수정 후)
        prev_type = None
        for r in entry["results"]:
            # 🚀 [수정] group_header가 있으면 그대로 쓰고, 없으면 옛날 양식으로 조립
            current_header = r.get('group_header', f"🟦 【{r['type']}】 유형")
            
            if current_header != prev_type:
                doc.add_heading(current_header, level=1) # 🚀 강제 조립 텍스트 대신 변수 통째로 삽입
                prev_type = current_header
                
            # UI용 text 대신 다운로드용 dl_text 삽입
            add_paragraph_with_tags(doc, r.get('dl_text', r['text']))


    else:
        doc.add_heading("전체 생성 문제 통합본", 0)
        for i, h in enumerate(history_data):
            add_custom_heading(f"[세트 {i+1}] {h['major']} > {h['mid']} > {h['minor']}")
            doc.add_paragraph(f"난이도: {h['difficulty']}")
            
            prev_type = None
# 🚀 다중 세트(전체) 처리 부분 (수정 후)
            prev_type = None
            for r in h["results"]:
                current_header = r.get('group_header', f"🟦 【{r['type']}】 유형")
                
                if current_header != prev_type:
                    doc.add_heading(current_header, level=2) # 🚀 여기는 level=2 유지
                    prev_type = current_header
                    
                # UI용 text 대신 다운로드용 dl_text 삽입
                add_paragraph_with_tags(doc, r.get('dl_text', r['text']))
                
    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()


# ── 🎯 전역 설정: 구글 시트 탭 주소 ─────────────────────────────
# [기출 DB] 학기와 무관하게 공통으로 사용
QUESTIONS_SHEET_URL = "https://docs.google.com/spreadsheets/d/1gSMH96-BB8sjs4FbNy8bb_KSnP8zOpBQPQ_6Q4ylZ90/edit?gid=2142463990#gid=2142463990"
E_QUESTIONS_SHEET_URL = "https://docs.google.com/spreadsheets/d/1gSMH96-BB8sjs4FbNy8bb_KSnP8zOpBQPQ_6Q4ylZ90/edit?gid=543727737#gid=543727737"

# 🚀 [학기 선택] 학기별 개념 DB(concept_hierarchy) 탭 주소
# 새 학기를 추가할 때는 이 사전에 한 줄 추가하면 됩니다. 기본 선택 학기는 DEFAULT_SEMESTER로 정합니다.
SEMESTER_CONCEPT_SHEETS = {
    "2026-가을": {
        "H": "https://docs.google.com/spreadsheets/d/1gSMH96-BB8sjs4FbNy8bb_KSnP8zOpBQPQ_6Q4ylZ90/edit?gid=2091792319#gid=2091792319",
        "E": "https://docs.google.com/spreadsheets/d/1gSMH96-BB8sjs4FbNy8bb_KSnP8zOpBQPQ_6Q4ylZ90/edit?gid=811386633#gid=811386633",
    },
    "2026-겨울": {
        "H": "https://docs.google.com/spreadsheets/d/1gSMH96-BB8sjs4FbNy8bb_KSnP8zOpBQPQ_6Q4ylZ90/edit?gid=145738329#gid=145738329",
        "E": "https://docs.google.com/spreadsheets/d/1gSMH96-BB8sjs4FbNy8bb_KSnP8zOpBQPQ_6Q4ylZ90/edit?gid=152808366#gid=152808366",
    },
    # 🚀 [27봄] H는 27봄 전용 탭(gid 759244373). E는 27봄 E 탭을 만들 때까지 26가을 E 탭 사용.
    #    ⚠️ 주소를 바꿀 때는 '?gid=' 뒤 숫자를 바꿔야 합니다(앱은 첫 번째 gid 숫자를 읽음).
    "2027-봄": {
        "H": "https://docs.google.com/spreadsheets/d/1gSMH96-BB8sjs4FbNy8bb_KSnP8zOpBQPQ_6Q4ylZ90/edit?gid=759244373#gid=759244373",
        "E": "https://docs.google.com/spreadsheets/d/1gSMH96-BB8sjs4FbNy8bb_KSnP8zOpBQPQ_6Q4ylZ90/edit?gid=811386633#gid=811386633",
    },
}
DEFAULT_SEMESTER = "2026-겨울"  # 🚀 기본 선택 학기 (학기가 바뀌면 이 값만 바꾸면 됨)

def _reset_chapter_selection():
    # 학기가 바뀌면 이전 학기의 챕터/Cell/소분류 선택값이 남지 않도록 초기화
    for k in ("major", "mid", "minor", "f_major"):
        st.session_state.pop(k, None)

# ── 페이지 설정 ───────────────────────────────────────────
st.set_page_config(
    page_title="영어 기출 문제 생성기",
    page_icon="📝",
    layout="wide",
)

BASE = Path(__file__).parent
# 선지 재정렬
def sort_options(passage_text, ans_text, exp_text):
    
    # 🚀 [핵심 수정] 지문 속에 "①~⑤" 기호가 섞여 있어도 무시하고,
    # 진짜 선지 1번부터 5번까지 차례대로 등장하는 '마지막 선지 블록'만 완벽하게 뜯어냅니다.
    match = re.search(r'(.*?)(①.*?②.*?③.*?④.*?⑤.*)', passage_text, re.DOTALL)
    if not match: 
        return passage_text, ans_text, exp_text
    
    passage, opts_raw = match.group(1), match.group(2)
    opts = re.split(r'([①-⑤])', opts_raw)[1:]
    
    passage, opts_raw = match.group(1), match.group(2)
    opts = re.split(r'([①-⑤])', opts_raw)[1:]
    
    if len(opts) != 10: return passage_text, ans_text, exp_text
    
    old_opt_dict = {opts[i]: opts[i+1].strip() for i in range(0, len(opts), 2)}
    ans_match = re.search(r'[①-⑤]', ans_text)
    old_ans = ans_match.group(0) if ans_match else None
    
    # 텍스트 길이를 기준으로 예전 번호(키)들을 정렬
    old_keys = list(old_opt_dict.keys())
    # 🚀 [수정됨] 띄어쓰기(" ")를 모두 제거한 '순수 글자 수'만을 기준으로 정렬!
    sorted_old_keys = sorted(old_keys, key=lambda k: len(old_opt_dict[k].replace(" ", "")))
    
    markers = ['①', '②', '③', '④', '⑤']
    old_to_new = {old_k: markers[i] for i, old_k in enumerate(sorted_old_keys)}
    
    # 1. 보기 텍스트 재구성
    new_opts_str = "\n"
    for i, old_k in enumerate(sorted_old_keys):
        new_opts_str += f"{markers[i]} {old_opt_dict[old_k]}\n"
        
    # 2. 정답 번호 재구성
    new_ans = old_to_new.get(old_ans, ans_text) if old_ans else ans_text
    
    # 3. 해설 내 번호 일괄 치환 (충돌 방지용 임시 태그 사용)
    new_exp_text = exp_text
    for old_k in old_keys:
        new_exp_text = new_exp_text.replace(old_k, f"__TEMP_{old_k}__")
    for old_k, new_k in old_to_new.items():
        new_exp_text = new_exp_text.replace(f"__TEMP_{old_k}__", new_k)
        
    return passage + new_opts_str.strip(), new_ans, new_exp_text

# 🚀 [수정됨] 모델 변수를 동적으로 받고 구글 네이티브 에러를 해결한 버전
VALIDATOR_SYSTEM_PROMPT = """당신은 엄격한 영어 문항 검수 위원입니다.
생성된 [문제 세트]가 아래 [체크리스트]를 만족하는지 검증하세요.

[체크리스트]
1. 난이도 조건: [난이도 산출 내역] 태그의 난이도 배정 조건이 실제 설계에 반영되었는가?
2. 정답 무결성: ①보기 개수와 정답 번호가 일치하는지, ②정답 번호와 해설에서 설명하는 내용이 정확히 일치하는지, ③실제 선지 내용과 해설의 내용이 일치하는지? ④오답 검증 시, 반드시 [역할 B]를 다시 읽고, 해당 오답이 제공된 데이터에 명시된 '대체 가능한 형태'나 '특수/예외 용법'에 해당하여 복수 정답이 될 여지가 없는지 엄격하게 검증할 것.
3. 물리적 모순 여부: '개수'를 묻는 문제인 경우, 선지(①~⑤)에 적힌 숫자의 최댓값이 [보기]에 제시된 문장(또는 단어)의 총개수를 초과하는지? (예: 문장은 3개인데 선지에 '4개', '5개'가 존재하면 즉시 F 처리할 것)
4. 맥락적 단서의 완전성: 시제, 수일치, 의미를 묻는 빈칸의 경우, 문장 내에 정답을 하나로 확정 지을 수 있는 명확한 단서(예: 시간 부사 등)가 존재하는지 비판적으로 검토할 것. 단서가 부족하여 다른 선지도 해석상 정답이 될 수 있는 논리적 틈이 있다면 즉시 F 처리할 것.

[출력 규칙 - 절대 엄수]
- 오직 유효한 JSON 형식으로만 출력. 마크다운이나 다른 설명 금지.
- 통과 = "P", 실패 = "F: [사유]"
- 예: {"1": "P", "2": "F: 보기 시각적 균형 위반"}"""


def validate_batch_json(full_text, point_text, client, is_google_native, target_model):
    val_user_prompt = f"""[역할 B: 핵심 출제 포인트 (Reference DB)]
{point_text}

[문제 세트]
{full_text}
"""
    try:
        if is_google_native:
            import google.generativeai as genai
            clean_model = target_model.replace("google/", "") if "google/" in target_model else target_model
            model = genai.GenerativeModel(clean_model, system_instruction=VALIDATOR_SYSTEM_PROMPT)
            response = model.generate_content(val_user_prompt)
            raw = response.text.strip()
        else:
            # 🚀 OpenRouter 400 에러의 주범인 'response_format' 강제 파라미터 삭제!
            response = client.chat.completions.create(
                model=target_model,
                messages=[
                    {"role": "system", "content": VALIDATOR_SYSTEM_PROMPT},
                    {"role": "user", "content": val_user_prompt},
                ],
                temperature=0.0
            )
            raw = response.choices[0].message.content.strip()
            
        import re
        import json
        json_match = re.search(r'\{.*\}', raw, re.DOTALL)
        
        if json_match:
            try:
                return json.loads(json_match.group(0))
            except json.JSONDecodeError as parse_e:
                st.error(f"⚠️ JSON 파싱 실패: {parse_e}\nAI가 뱉은 원본 텍스트:\n{raw}")
                return {}
        else:
            st.error(f"⚠️ 검증기 JSON 추출 실패 (AI가 양식을 어겼습니다). 원본 응답:\n{raw}")
            return {}
            
    except Exception as e:
        # API 통신 자체가 터졌을 때 화면에 빨간 글씨로 띄워줌
        st.error(f"⚠️ 검증 함수 API 통신 에러 발생: {e}")
        return {}
        


# 🚀 [진단] API 오류를 사람이 읽을 수 있게 풀어서 보여 줌 (특히 OpenRouter 402: 무엇이 막았는지)
def describe_api_error(e):
    status = getattr(e, "status_code", None)
    body = getattr(e, "body", None)
    meta = {}
    if isinstance(body, dict):
        err = body.get("error", body)
        if isinstance(err, dict):
            meta = err.get("metadata") or {}
    if status == 402:
        src = meta.get("limit_source", "") if isinstance(meta, dict) else ""
        why = {
            "openrouter_in_flight_budget": "동시 진행 예산 초과 — 같은 계정에서 동시에 돌고 있는 요청이 많음(다른 사람·이전 실행 포함). 2~3분 뒤 다시 시도하거나 크레딧을 충전하면 예산이 늘어남",
            "openrouter_credits": "계정 잔액이 이 요청(진행 중인 다른 요청 포함)을 감당하지 못함 — 같은 키를 동시에 쓰는 사람이 있는지 확인",
            "openrouter_key_limit": "이 API 키에 걸린 사용 한도가 다 참",
            "openrouter_workspace_budget": "조직(워크스페이스) 예산이 다 참 — 관리자에게 예산 확인 요청",
            "openrouter_guardrail_budget": "관리자가 건 가드레일 예산이 다 참 — 관리자에게 확인 요청",
        }.get(src, "원인 표시 없음")
        return f"OpenRouter 402 (크레딧·한도) · 막은 곳: {src or '알 수 없음'} → {why}\n원본: {body if body else e}"
    return str(e)

# 🚀 [402 대응] 동시 진행 예산 초과(in_flight_budget_exhausted)면 Retry-After만큼 기다렸다가 다시 시도
def _inflight_retry_after(e):
    body = getattr(e, "body", None)
    if getattr(e, "status_code", None) != 402 or not isinstance(body, dict):
        return None
    err = body.get("error", body)
    meta = err.get("metadata", {}) if isinstance(err, dict) else {}
    if not isinstance(meta, dict) or meta.get("limit_source") != "openrouter_in_flight_budget":
        return None
    try:
        return min(int((meta.get("headers") or {}).get("Retry-After", 60)), 180)
    except Exception:
        return 60

def create_with_inflight_retry(client, max_waits=2, **kwargs):
    for attempt in range(max_waits + 1):
        try:
            return client.chat.completions.create(**kwargs)
        except Exception as e:
            wait = _inflight_retry_after(e)
            if wait is None or attempt == max_waits:
                raise
            box = st.empty()
            for sec in range(wait, 0, -1):
                box.info(f"⏳ OpenRouter 동시 진행 예산이 잠시 꽉 찼습니다. {sec}초 뒤 자동으로 다시 시도합니다 ({attempt + 1}/{max_waits})")
                time.sleep(1)
            box.empty()

# ── 데이터 로드 함수 (구글 시트 전용) ────────────────────────────────────────


@st.cache_data(ttl=180)
def load_gsheets_dual_db(q_url, c_url):
    try:
        def convert_to_csv_url(url):
            sheet_id_match = re.search(r'/d/([a-zA-Z0-9-_]+)', url)
            gid_match = re.search(r'gid=([0-9]+)', url)
            if sheet_id_match:
                sheet_id = sheet_id_match.group(1)
                gid = gid_match.group(1) if gid_match else "0"
                # 캐시 무력화 파라미터 포함
                return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}&dummy={int(time.time())}"
            return url

        df_questions = pd.read_csv(convert_to_csv_url(q_url)).fillna('')
        df_concepts = pd.read_csv(convert_to_csv_url(c_url)).fillna('')
        
        # 열 이름 공백 제거
        df_questions.columns = [str(c).strip() for c in df_questions.columns]
        df_concepts.columns = [str(c).strip() for c in df_concepts.columns]
        # 🚀 SAFE DIAGNOSTIC PRINT 🚀
        st.session_state.db_columns = df_questions.columns.tolist()
        
        if '대분류' not in df_questions.columns:
            st.error("🚨 기출DB를 제대로 읽어오지 못했습니다. 구글 시트 공유 권한을 확인해 주세요.")
            return [], {}

        # 난이도 열 탐색
        diff_col = next((col for col in df_questions.columns if '난이도' in col), None)

        # 🚀 [v6] 난도 측정 로직 v6부터는 5단계(하/중하/중중/중상/상)를 쓰므로,
        # 예전처럼 "상"/"중"/"하" 글자가 포함돼 있는지만 보면 "중상"이 "상"으로,
        # "중하"·"중중"이 전부 "중"으로 잘못 뭉개진다. 정확한 5단계 값을 먼저
        # 그대로 매칭하고, 못 찾을 때만 기존 방식(부분 문자열)으로 대체한다.
        FIVE_TIERS = ("하", "중하", "중중", "중상", "상")
        # 기존 생성 로직(final_high/mid/low, HARD_POOL 등)은 3단계 기준이므로,
        # 참고 예시 검색 등 3단계가 필요한 곳에서 쓸 매핑도 같이 만들어둔다.
        TIER5_TO_TIER3 = {"하": "하", "중하": "하", "중중": "중", "중상": "상", "상": "상"}

        # 1. 'questions_db' 탭 파싱
        questions_pool = []
        for _, row in df_questions.iterrows():
            q_type = str(row.get('문제유형', '')).strip()
            if not q_type:
                continue

            q_diff5 = ""
            if diff_col:
                val = str(row.get(diff_col, '')).strip()
                if val in FIVE_TIERS:
                    q_diff5 = val
                elif "중상" in val: q_diff5 = "중상"
                elif "중하" in val: q_diff5 = "중하"
                elif "중" in val: q_diff5 = "중중"
                elif "상" in val: q_diff5 = "상"
                elif "하" in val: q_diff5 = "하"
            q_diff = TIER5_TO_TIER3.get(q_diff5, "")

            questions_pool.append({
                "u": str(row.get('대분류', '')).strip(),
                "s": str(row.get('소분류', '')).strip(),
                "t": q_type,
                "q": str(row.get('발문', '')).strip(),
                "c": str(row.get('보기', '')).strip(),
                "a": str(row.get('정답', '')).strip(),
                "e": str(row.get('해설', '')).strip(),
                "d": q_diff,     # 3단계(하/중/상) — 기존 생성 로직 호환용
                "d5": q_diff5,   # 🚀 [v6] 5단계 원본 라벨(하/중하/중중/중상/상) 보존
                "tag": str(row.get('태그', '')).strip() # 🚀 이 줄 추가
            })

        # 2. 'concept_hierarchy' 탭 파싱
        concepts_hierarchy = {}
        
        # 🚀 [추가] 병합된 셀(빈칸)을 채우기 위해 이전 줄의 값을 기억할 변수 생성
        last_major = ""
        last_mid = ""
        last_minor = ""  # 🚀 소분류 기억 장치 추가!        
        
        for _, row in df_concepts.iterrows():
            # 1. 엑셀에서 원본 값을 일단 그대로 가져옵니다.
            raw_major = str(row.get('챕터', row.get('대분류(챕터)', row.get('대분류', '')))).strip()
            raw_mid = str(row.get('Cell', row.get('중분류(Cell)', row.get('중분류', '')))).strip()
            raw_minor = str(row.get('소분류', row.get('소분류(카운팅 키)', ''))).strip()
            
            # 🚀 2. 가져온 값이 빈칸이 아니면 기억장치(last_major)를 새 이름으로 업데이트합니다.
            if raw_major:
                last_major = raw_major
            if raw_mid:
                last_mid = raw_mid
            if raw_minor:                 # 🚀 소분류 빈칸 채우기 로직 추가
                last_minor = raw_minor
                
            # 🚀 3. 최종 major와 mid에는 항상 '기억된 값'을 넣습니다. (병합 셀 완벽 해결!)
            major = last_major
            mid = last_mid
            minor = last_minor            # 🚀 빈칸이어도 이전 줄의 소분류 이름을 가져옴
            
            # 이제 major와 mid는 엑셀에서 병합되어 빈칸이더라도 이전 값을 가져오므로 통과합니다.
            if not major or not mid:
                continue
                
            if major not in concepts_hierarchy:
                concepts_hierarchy[major] = {}
            if mid not in concepts_hierarchy[major]:
                concepts_hierarchy[major][mid] = []
                
            # (이하 detail_rule 조립 및 point_text 생성 코드는 기존과 완벽히 동일하게 유지)
            detail_rule = str(row.get('세부규칙(조회 키)', '')).strip()
            
            assembled_point = f"■ [{minor}] {detail_rule}\n" 
            
            if str(row.get('출제포인트', '')).strip():
                assembled_point += f" - [출제포인트]: {str(row.get('출제포인트')).strip()}\n"
                
            if str(row.get('기본 규칙(정답 형태)', '')).strip():
                assembled_point += f" - [기본 규칙(정답 형태)]: {str(row.get('기본 규칙(정답 형태)')).strip()}\n"
                
            if str(row.get('☆(특수 or 예외 용법)', '')).strip():
                assembled_point += f" - [특수/예외 용법]: {str(row.get('☆(특수 or 예외 용법)')).strip()}\n"
                
            if str(row.get('인접 오류 형태', '')).strip():
                assembled_point += f" - [인접오류(매력적오답 타겟)]: {str(row.get('인접 오류 형태')).strip()}\n"
                
            if str(row.get('오류 설명', '')).strip():
                assembled_point += f" - [오류 사유/설명]: {str(row.get('오류 설명')).strip()}\n"
            
            concepts_hierarchy[major][mid].append({
                "minor": minor,
                "difficulty": str(row.get('난이도', '')).strip(),
                "point": assembled_point 
            })
            
        return questions_pool, concepts_hierarchy
    except Exception as e:
        st.error(f"🚨 데이터 로드 중 치명적 오류 발생: {e}")
        return [], {}

# ── 사이드바 ───────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### ⚙️ API 설정")
    raw_api_key = st.text_input(
        "🔑 통합 API Key 입력창", 
        type="password", 
        placeholder="OpenRouter, Google AI, Azure 키 입력"
    )
    
    selected_model = st.selectbox(
        "🤖 출제 인공지능 엔진 모델",
        # 🚀 [27봄] claude-sonnet-4.6 제외: 2027년 2월 17일 이후 종료 예정이라 27봄 학기 중 오류 가능
        options=["anthropic/claude-sonnet-5.5", "google/gemini-2.5-flash-lite"],
        help="생성에 사용할 모델 선택, 시험가동 시 gemini-2.5-flash-lite 선택. claude-sonnet-5.5는 생각 과정이 항상 켜진 최신 모델입니다."
    )
    # 🚀 [v6-12] 생각 과정이 항상 켜진 모델(Sonnet 5.5)은 사고 깊이(effort)로 비용·속도 조절
    reasoning_effort = "low"
    if selected_model in REASONING_MODELS:
        reasoning_effort = st.selectbox(
            "🧠 사고 깊이 (effort)", ["low", "medium", "high"], index=0,
            format_func=lambda e: {"low": "낮음 (권장 · 빠르고 저렴)", "medium": "보통", "high": "높음 (느리고 비쌈)"}[e],
            help="높을수록 더 깊이 생각하지만 생각한 분량만큼 출력 토큰 비용이 늘고 시간이 오래 걸립니다.")
    val_selected_model = st.selectbox("🔎 검수용 AI 모델", ["google/gemini-3.1-pro-preview", "google/gemini-2.5-flash-lite"], help="전체 문항을 1회 검증할 때 사용할 모델을 선택합니다, 시험가동 시 gemini-2.5-flash-lite 선택.")
    
    detected_platform = "대기 중..."
    if raw_api_key:
        if raw_api_key.startswith("sk-or-"):
            detected_platform = "🔗 OpenRouter 허브 모드"
        elif raw_api_key.startswith("AIzaSy"):
            detected_platform = "♊ Google AI Studio 모드"
        elif len(raw_api_key) == 32 or "azure" in raw_api_key.lower():
            detected_platform = "☁️ Microsoft Azure 모드"
        elif raw_api_key.startswith("sk-"):
            detected_platform = "🟢 OpenAI 직결 모드"
            
    if raw_api_key:
        st.caption(f"**활성화된 연결:** `{detected_platform}`")
# [여기서부터 복사하세요]
        if "Azure" in detected_platform:
            azure_endpoint = st.text_input("Azure Endpoint URL", placeholder="https://YOUR_RESOURCE.openai.azure.com/")
            
# ── 사이드바: 레벨 선택 UI (레버 스위치 & 배경색 동적 변경) ──
with st.sidebar:
    st.markdown("---")
    st.markdown("### 📚 학기(교재) 선택")
    SEMESTER = st.selectbox("학기", list(SEMESTER_CONCEPT_SHEETS.keys()), index=list(SEMESTER_CONCEPT_SHEETS.keys()).index(DEFAULT_SEMESTER), key="semester",
                            label_visibility="collapsed", on_change=_reset_chapter_selection)
    st.markdown("### 🎚️ 타겟 레벨 선택")
    
    # 1. 라디오 버튼 대신 '좌우로 움직이는 레버(Toggle)' 사용
    # 스위치가 꺼져있으면 False(H레벨), 켜져있으면 True(E레벨)
    IS_E_LEVEL = st.toggle("🟡 H 레벨 ↔ 🔵 E 레벨", value=False, help="스위치를 켜면 E레벨로 전환됩니다.")



    # 2. 선택된 레벨에 따른 사이드바 배경색 지정 (연노랑 / 연파랑)
    sidebar_bg_color = "#eef2ff" if IS_E_LEVEL else "#fffdf0" # E레벨: 연파랑, H레벨: 연노랑
    
    # 3. CSS 강제 주입을 통해 사이드바 배경색 실시간 변경 (부드러운 전환 효과 포함)
    st.markdown(f"""
        <style>
            [data-testid="stSidebar"] {{
                background-color: {sidebar_bg_color} !important;
                transition: background-color 0.4s ease-in-out;
            }}
        </style>
    """, unsafe_allow_html=True)

    
    EASY_COMBS, MID_COMBS, HARD_COMBS = get_difficulty_combs(IS_E_LEVEL)
# ── DEBUG PANEL ──
    with st.expander("🛠️ Developer Debug Panel", expanded=False):
        # 1. Cache Clear Button (Fixes stuck sheet data instantly)
        if st.button("🗑️ Clear GSheets Cache", use_container_width=True):
            st.cache_data.clear()
            st.rerun()
            
        # 2. Live Variables
        st.markdown("**Live State:**")
        st.write(f"Mode: {'E-Level' if IS_E_LEVEL else 'H-Level'}")
        st.write(f"Model: {selected_model}")
        
        # 3. API Response Output
        st.markdown("**Last API Raw Output:**")
        if "raw_api_log" in st.session_state:
            st.json(st.session_state.raw_api_log)
        else:
            st.caption("Awaiting first generation...")
            
        # 4. Filter Diagnostic Output
        st.markdown("**Last Filter Check:**")
        if "filter_log" in st.session_state:
            st.code(st.session_state.filter_log)
        
        # 5. DB Column Output (Updated)
        st.markdown("**Parsed DB Keys:**")
        if 'QUESTIONS' in locals() and QUESTIONS:
            st.write(list(QUESTIONS[0].keys()))
        else:
            st.write("Awaiting data load...")
            
        # 🚀 [진단] OpenRouter 잔액·키 한도·예산 확인 (입력한 키 기준)
        st.markdown("---")
        st.markdown("**💳 OpenRouter 잔액·한도 확인**")
        if st.button("잔액·한도 확인", use_container_width=True):
            _k = raw_api_key.strip() if raw_api_key else ""
            if not _k.startswith("sk-or-"):
                st.error("OpenRouter 키(sk-or-로 시작)를 위에 먼저 입력하세요.")
            else:
                import requests as _rq
                _h = {"Authorization": f"Bearer {_k}"}
                for _name, _url in (("계정 잔액 (/credits)", "https://openrouter.ai/api/v1/credits"),
                                    ("이 키의 한도·예산 (/key)", "https://openrouter.ai/api/v1/key")):
                    try:
                        _r = _rq.get(_url, headers=_h, timeout=15)
                        st.caption(f"{_name} · HTTP {_r.status_code}")
                        st.json(_r.json())
                    except Exception as _e:
                        st.error(f"{_name} 조회 실패: {_e}")
                st.caption("credits: total_credits − total_usage = 남은 잔액 / key: limit_remaining(키 한도), budgets·effective_budget(조직 예산)")

        # 6. Validator Standalone Test (단독 검수기)
        st.markdown("---")
        st.markdown("**🔎 검수 로직 단독 테스트**")
        st.caption("생성 비용을 아끼고 검수 프롬프트만 튜닝할 때 사용하세요.")
        test_q_text = st.text_area("검수할 문제 텍스트 (복붙)", height=150, placeholder="【문제 1】\n...")
        test_p_text = st.text_area("참조할 DB 규칙 (선택)", height=80, placeholder="[인접오류] ...")
        
        if st.button("단독 검수 실행 (Test Validator)", use_container_width=True):
            safe_api_key = raw_api_key.strip() if raw_api_key else ""
            if not safe_api_key:
                st.error("상단에 API 키를 먼저 입력하세요.")
            elif not test_q_text:
                st.warning("검수할 문제 텍스트를 입력하세요.")
            else:
                # 임시 클라이언트 셋업
                tmp_client = None
                tmp_is_google_native = False
                
                if safe_api_key.startswith("AIzaSy"):
                    genai.configure(api_key=safe_api_key)
                    tmp_is_google_native = True
                elif safe_api_key.startswith("sk-or-"):
                    tmp_client = OpenAI(base_url="https://openrouter.ai/api/v1", api_key=safe_api_key)
                else:
                    tmp_client = OpenAI(api_key=safe_api_key)
                    
                with st.spinner(f"{val_selected_model} 모델로 검수 중..."):
                    val_res = validate_batch_json(
                        full_text=test_q_text, 
                        point_text=test_p_text, 
                        client=tmp_client, 
                        is_google_native=tmp_is_google_native, 
                        target_model=val_selected_model
                    )
                    st.success("검수 완료!")
                    st.json(val_res) # 결과를 예쁜 JSON 형태로 출력
            
# ── 사전 DB 로드 (캐싱) ──
# (사이드바 블록이 끝난 후, 제일 먼저 데이터를 불러와야 합니다!)
# 🚀 [학기 선택] 선택한 학기의 개념 DB 탭 주소 적용
CONCEPTS_SHEET_URL = SEMESTER_CONCEPT_SHEETS[SEMESTER]["H"]
E_CONCEPTS_SHEET_URL = SEMESTER_CONCEPT_SHEETS[SEMESTER]["E"]
if "여기에_" in CONCEPTS_SHEET_URL or "여기에_" in E_CONCEPTS_SHEET_URL:
    st.warning(f"📚 {SEMESTER} 개념 DB 탭이 아직 연결되지 않았습니다. 다른 학기를 선택하거나, app.py 상단 SEMESTER_CONCEPT_SHEETS에 {SEMESTER} 탭 주소를 넣어 주세요.")
    st.stop()
H_QUESTIONS, H_CONCEPTS = load_gsheets_dual_db(QUESTIONS_SHEET_URL, CONCEPTS_SHEET_URL)
E_QUESTIONS, E_CONCEPTS = load_gsheets_dual_db(E_QUESTIONS_SHEET_URL, E_CONCEPTS_SHEET_URL)

# 🚀 [복구] 지워졌던 전역 변수 스위칭 로직 다시 추가
if IS_E_LEVEL:
    QUESTIONS = E_QUESTIONS
    CONCEPTS = E_CONCEPTS
    build_generation_prompt = build_generation_prompt_e
else:
    QUESTIONS = H_QUESTIONS
    CONCEPTS = H_CONCEPTS
    build_generation_prompt = build_prompt_h

# (이 아래로는 기존 코드 그대로 유지)
PRIMARY_TYPES = [
    "어법상 맞는 것", "어법상 옳은 것", "어법상 옳지 않은 것",
    "빈칸 채우기", "개수 고르기", "올바른 영작",
    "어법상 어색한 것", "어법상 바른 것", "바르게 짝지어진 것",
]
ALL_TYPES = sorted(set(q["t"] for q in QUESTIONS if q["t"]))
SORTED_TYPES = [t for t in PRIMARY_TYPES if t in ALL_TYPES] + \
               [t for t in ALL_TYPES if t not in PRIMARY_TYPES]


# ── CSS ──────────────────────────────────────────────────
st.markdown("""
<style>
  .main-header {
    background: linear-gradient(135deg, #1e3a5f 0%, #2d6a9f 100%);
    color: white; padding: 1.8rem 2.5rem; border-radius: 12px; margin-bottom: 1.5rem;
  }
  .main-header h1 { margin: 0; font-size: 1.8rem; }
  .main-header p  { margin: 0.3rem 0 0; opacity: 0.85; font-size: 0.95rem; }
  .section-card {
    background: #f8fafc; border: 1px solid #e2e8f0;
    border-radius: 10px; padding: 1.2rem 1.5rem; margin-bottom: 0.8rem;
  }
  .question-box {
    background: white; border-left: 4px solid #2d6a9f;
    border-radius: 8px; padding: 1.4rem; margin: 0.8rem 0;
    box-shadow: 0 2px 8px rgba(0,0,0,0.06);
  }
  .answer-box {
    background: #f0fdf4; border: 1px solid #86efac;
    border-radius: 8px; padding: 0.8rem 1.2rem; margin-top: 0.6rem;
  }
  .explanation-box {
    background: #fffbeb; border: 1px solid #fcd34d;
    border-radius: 8px; padding: 0.8rem 1.2rem; margin-top: 0.4rem;
  }
  .stat-box {
    background: white; border: 1px solid #e2e8f0;
    border-radius: 8px; padding: 0.8rem; text-align: center;
  }
  .stat-box .num   { font-size: 1.8rem; font-weight: 700; color: #2d6a9f; }
  .stat-box .label { font-size: 0.8rem; color: #64748b; }
  .diff-badge {
    display: inline-block; border-radius: 20px;
    padding: 0.15rem 0.7rem; font-size: 0.8rem; font-weight: 600; margin-left: 0.4rem;
  }
  .diff-하   { background:#dbeafe; color:#1e40af; }
  .diff-중   { background:#dcfce7; color:#166534; }
  .diff-중상 { background:#fef9c3; color:#854d0e; }
  .diff-상   { background:#fee2e2; color:#991b1b; }
  .batch-card {
    background: #f0f9ff; border: 1px solid #bae6fd;
    border-radius: 10px; padding: 1rem 1.5rem; margin-bottom: 0.6rem;
  }
  .stButton > button {
    background: linear-gradient(135deg, #1e3a5f, #2d6a9f);
    color: white; border: none; border-radius: 8px;
    padding: 0.55rem 1.5rem; font-size: 0.95rem; font-weight: 600;
  }
  .stButton > button:hover { opacity: 0.9; }
  }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="main-header">
  <h1>📝 영어 기출 문제 생성기 <span style='font-size:0.55em;'>(""" + SEMESTER + """ 교재)</span></h1>
  <p>강남구 중학교 기출 154문제 데이터 기반 · AI 응용 문제 자동 생성 (클라우드/로컬 하이브리드)</p>
</div>
""", unsafe_allow_html=True)

# ── 사이드바 통계 ──
with st.sidebar:
    st.markdown("---")
    st.markdown("### 📊 현재 로드된 DB 현황")
    c1, c2 = st.columns(2)
    with c1:
        st.markdown(f'<div class="stat-box"><div class="num">{len(QUESTIONS)}</div><div class="label">기출/참고 데이터</div></div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f'<div class="stat-box"><div class="num">{len(CONCEPTS)}</div><div class="label">챕터</div></div>', unsafe_allow_html=True)
    st.markdown("")
    st.markdown("**📚 문법 챕터**")
    for major in CONCEPTS:
        total = sum(len(v) for v in CONCEPTS[major].values())
        st.markdown(f"- {major} ({total}개 소개념)")

if "history" not in st.session_state:
    st.session_state.history = []
if "pending" not in st.session_state:
    st.session_state.pending = []

tab1, tab2, tab3 = st.tabs(["🤖 AI 문제 생성", "📚 기출 문제 탐색", "📋 생성 기록"])

# ════════════════════════════════════════════════════════
# TAB 1 : AI 문제 생성
# ════════════════════════════════════════════════════════
with tab1:
    col_left, col_right = st.columns([1, 1], gap="large")

    with col_left:
        st.markdown("### 📖 문법 개념 선택")
        st.markdown('<div class="section-card">', unsafe_allow_html=True)

        major_list = list(CONCEPTS.keys()) if CONCEPTS else ["데이터 없음"]
        def _reset_minor_and_mid():
            # 🚀 [버그 수정] 챕터가 바뀌면 이전 챕터의 Cell·소분류 선택이 남아 소분류가 빈칸이 되던 문제 방지
            for k in ("mid", "minor"):
                st.session_state.pop(k, None)
        def _reset_minor():
            st.session_state.pop("minor", None)
        selected_major = st.selectbox("① 챕터", major_list, key="major", on_change=_reset_minor_and_mid)

        mid_list = list(CONCEPTS[selected_major].keys()) if CONCEPTS and selected_major in CONCEPTS else ["데이터 없음"]
        selected_mid = st.selectbox("② Cell", mid_list, key="mid", on_change=_reset_minor)

        minor_items = CONCEPTS[selected_major][selected_mid] if CONCEPTS and selected_major in CONCEPTS and selected_mid in CONCEPTS[selected_major] else []
        
        # 🚀 [수정1] multiselect에 동일한 소분류 이름이 중복으로 뜨지 않도록 고유값(Unique)만 추출
        minor_options = list(dict.fromkeys([item["minor"] for item in minor_items if item["minor"]])) if minor_items else []
        
        if minor_options:
            selected_minors = st.multiselect("③ 소분류 (복수 선택 가능)", minor_options, default=minor_options, key="minor")
            
            if not selected_minors:
                selected_minor_label = "선택 안 됨"
                diff = ""
                point_text = ""
                st.warning("소분류를 1개 이상 선택하세요.")
            elif len(selected_minors) == 1:
                selected_minor_label = selected_minors[0]
                
                # 🚀 [핵심 수정] next()로 첫 줄만 가져오던 것을 폐기하고, 해당 소분류 이름을 가진 '모든 행'을 수집!
                selected_items = [x for x in minor_items if x["minor"] == selected_minor_label]
                
                diff = selected_items[0]["difficulty"] if selected_items else ""
                diff_class = f"diff-{diff}" if diff else ""
                
                # 🚀 수집된 모든 행의 세부규칙을 줄바꿈(\n\n)으로 완벽하게 이어 붙임
                point_text = "\n\n".join([x.get("point", "") for x in selected_items if x.get("point")])
                
                st.markdown(f'④ 개념의 난이도: <span class="diff-badge {diff_class}">{diff if diff else "미분류"}</span>', unsafe_allow_html=True)
                if point_text:
                    with st.expander("💡 출제 포인트 보기"):
                        st.markdown(point_text)
            else:
                selected_minor_label = ", ".join(selected_minors)
                diff = "복합"
                selected_items = [x for x in minor_items if x["minor"] in selected_minors]
                point_text = "\n\n".join([f"[{x['minor']}]\n{x.get('point', '')}" for x in selected_items if x.get("point")])
                
                st.markdown(f'④ 개념의 난이도: <span class="diff-badge diff-중상">복합 출제</span>', unsafe_allow_html=True)
                with st.expander("💡 복합 출제 포인트 보기"):
                    st.markdown(point_text)
        else:
            selected_minor_label = ""
            selected_minors = []
            diff = ""
            point_text = ""

        st.markdown('</div>', unsafe_allow_html=True)

        st.markdown("### ✏️ 추가 요청사항")
        extra = st.text_area(
            "추가 요청",
            placeholder="예) 난이도 상으로 함정 선지 포함\n예) 스포츠 주제로, 강남구 기출 스타일",
            height=100,
            label_visibility="collapsed",
        )

    with col_right:
        st.markdown("### 📋 문제 유형 & 개수")
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown("**문제 유형 선택 (복수 가능)**")

        safe_default = ["어법상 맞는 것"] if "어법상 맞는 것" in SORTED_TYPES else (SORTED_TYPES[:1] if SORTED_TYPES else None)

        # 🚀 [v6-11] A: 이 챕터 기출에서 많이 나온 유형 추천 (문제 생성·기출 탐색과 같은 챕터 연결 기준)
        from collections import Counter as _Counter
        _chapter_pool = [q for q in QUESTIONS if selected_major and matches_chapter(q, selected_major)]
        _type_counts = _Counter(q["t"] for q in _chapter_pool if q["t"])
        _ranked = [t for t, _ in _type_counts.most_common() if t in SORTED_TYPES]
        if _ranked:
            st.caption("💡 이 챕터 기출에서 많이 나온 유형: "
                       + " · ".join(f"{t} {_type_counts[t]}" for t in _ranked[:5]))
        else:
            st.caption("💡 이 챕터에 연결된 기출이 없어 추천할 유형이 없습니다. 아래 예시를 보고 골라 주세요.")
        _type_options = _ranked + [t for t in SORTED_TYPES if t not in _type_counts]
        _default_types = _ranked[:1] or safe_default

        selected_types = st.multiselect(
            "유형",
            _type_options,
            default=_default_types,
            key=f"types_{selected_major}",   # 챕터가 바뀌면 추천 유형으로 다시 시작
            format_func=lambda t: f"{t} (기출 {_type_counts[t]})" if _type_counts.get(t) else t,
            label_visibility="collapsed",
        )

        # 🚀 [v6-11] 이 챕터 기출에 없는 유형을 고르면 알림
        _missing = [t for t in (selected_types or []) if not _type_counts.get(t)]
        if _missing:
            st.warning("⚠️ 이 챕터 기출에는 없는 유형입니다: " + ", ".join(_missing)
                       + " — 아래 예시를 보고 이 Cell에 맞는 유형인지 확인해 주세요.")

        # 🚀 [v6-11] C: 선택한 유형의 기출 예시 (이 챕터 기출 우선, 없으면 다른 챕터 기출)
        if selected_types:
            with st.expander("👀 선택한 유형의 기출 예시 보기", expanded=False):
                for _t in selected_types:
                    _ex = [q for q in _chapter_pool if q["t"] == _t]
                    _src = "이 챕터 기출"
                    if not _ex:
                        _ex = [q for q in QUESTIONS if q["t"] == _t]
                        _src = "다른 챕터 기출 (이 챕터에는 이 유형 기출이 없음)"
                    if not _ex:
                        continue
                    _seen, _uniq = set(), []
                    for _q in sorted(_ex, key=lambda q: len(q.get("c", ""))):   # 짧은 예시부터
                        _sig = re.sub(r"[^A-Za-z]", "", str(_q.get("c", ""))).lower()[:40]   # 같은 기출(학교만 다름) 중복 제거
                        if _sig in _seen:
                            continue
                        _seen.add(_sig); _uniq.append(_q)
                        if len(_uniq) == 2:
                            break
                    _ex = _uniq
                    st.markdown(f"**▶ {_t}** · {_src}")
                    for _q in _ex:
                        st.markdown(f"**{_q['q']}**")
                        if _q.get("c"):
                            st.markdown(str(_q["c"])[:700].replace("\n", "  \n"), unsafe_allow_html=True)
                        st.caption(f"정답: {_q.get('a', '')} · 대분류: {_q.get('u', '')} · 난이도: {_q.get('d5') or _q.get('d', '')}")
                    st.markdown("---")

        # ────────────────────────────────────────────────────────
        st.markdown("---")
        st.markdown("**📊 난이도 배정**")
        # 🚀 [추가] 정렬 방식 선택 토글
        is_diff_sort = st.toggle("📈 난이도별 묶음 정렬 모드 (상 ➔ 중 ➔ 하)", value=False)
        
        st.caption("배정 방식 선택")
        t_col1, t_col2, t_col3 = st.columns([2.5, 1, 6.5])
        with t_col1: 
            st.markdown("<div style='text-align:right; margin-top:4px; font-weight:bold; color:#475569;'>🤖 자동</div>", unsafe_allow_html=True)
        with t_col2: 
            is_manual = st.toggle("모드", value=False, key="auto_mode", label_visibility="collapsed")
        with t_col3: 
            st.markdown("<div style='margin-top:4px; font-weight:bold; color:#475569;'>🛠️ 수동</div>", unsafe_allow_html=True)

        is_disabled = not is_manual

        st.caption("난이도 활성화")
        btn_col1, btn_col2, btn_col3 = st.columns(3)
        with btn_col1: enable_high = st.toggle("🔴 상", value=True, key="btn_high", disabled=is_disabled)
        with btn_col2: enable_mid = st.toggle("🔵 중", value=True, key="btn_mid", disabled=is_disabled)
        with btn_col3: enable_low = st.toggle("🟢 하", value=True, key="btn_low", disabled=is_disabled)

        # 🛠️ [버그 수정] 예전엔 이 토글들의 값을 어디서도 읽지 않아서, 꺼도 아무 효과가
        #    없었습니다(옆 숫자 입력값만 그대로 사용됨). 이제 꺼진 난이도는 문항 수를
        #    강제로 0으로 만들고, 숫자 입력도 함께 비활성화해서 혼동을 없앴습니다.
        st.caption("문항 수 할당")
        num_col1, num_col2, num_col3 = st.columns(3)
        with num_col1:
            val_high = st.number_input("상 (개)", min_value=0, max_value=20, value=3,
                                        key="num_high", disabled=is_disabled or not enable_high)
        with num_col2:
            val_mid = st.number_input("중 (개)", min_value=0, max_value=20, value=4,
                                       key="num_mid", disabled=is_disabled or not enable_mid)
        with num_col3:
            val_low = st.number_input("하 (개)", min_value=0, max_value=20, value=3,
                                       key="num_low", disabled=is_disabled or not enable_low)

        if not is_manual:
            final_high, final_mid, final_low = 3, 4, 3
            st.info("🤖 **[자동 모드]** 기본값(상3, 중4, 하3)으로 배정됩니다.")
        else:
            final_high = val_high if enable_high else 0
            final_mid = val_mid if enable_mid else 0
            final_low = val_low if enable_low else 0
            if not (enable_high and enable_mid and enable_low):
                st.caption("🔕 꺼진 난이도는 0개로 처리되어 생성에서 제외됩니다.")
            
        # 🚀 [수정] 변수명을 직관적으로 바꾸고 안내 문구를 '총합'의 의미로 변경
        total_num = final_high + final_mid + final_low
        
        if is_manual:
            st.success(f"✅ 선택한 유형에 **총 {total_num}개**의 문제가 골고루 배정됩니다.")
        # ────────────────────────────────────────────────────────

        st.markdown('</div>', unsafe_allow_html=True)

        ref_pool = [q for q in QUESTIONS if matches_chapter(q, selected_major) or selected_mid in q.get("s","")]
        if not ref_pool:
            ref_pool = QUESTIONS
        st.info(f"📎 참고 기출: {len(ref_pool)}문제 ('{selected_major}' 관련)")
            
# ── 생성 버튼 ─────────────────────────────────────────
    st.markdown("---")
    gen_col1, gen_col2, gen_col3 = st.columns([2.5, 1.5, 1])
    
    with gen_col1:
        generate_btn = st.button("🚀 문제 생성하기", use_container_width=True)
        
    with gen_col2:
        # 🚀 toggle 대신 3단계 selectbox 사용. 공간 절약을 위해 라벨(제목) 숨김 처리
        validator_status = st.selectbox(
            "검증기 상태", 
            ["🛡️ 검증기 선택 (필수)", "❌ 검증기 끄기", "✅ 검증기 켜기"],
            index=0,
            label_visibility="collapsed" 
        )
        # 선택값에 따라 뒤에서 쓸 use_validator 값을 True/False로 자동 세팅
        use_validator = True if "켜기" in validator_status else False
        
    with gen_col3:
        clear_btn = st.button("🗑️ 결과 초기화", use_container_width=True)

    if clear_btn:
        st.session_state.pending = []
        st.rerun()

# ── 생성 실행 ─────────────────────────────────────────
    if generate_btn:
        
        # 🚀 [추가] '선택 (필수)' 상태인 채로 버튼을 누르면 팝업 띄우고 즉시 정지
        if "선택" in validator_status:
            show_validator_warning()
            st.stop()
            
        total_num = final_high + final_mid + final_low
        safe_api_key = raw_api_key.strip() if raw_api_key else ""
        
        if total_num == 0:
            st.error("⚠️ 생성할 문제 개수가 0개입니다. 난이도별 문항 수를 1개 이상 배정해주세요.")
        elif not safe_api_key:
            st.error("⚠️ 사이드바에 통합 API Key를 입력해주세요.")
        elif not selected_types:
            st.error("⚠️ 문제 유형을 하나 이상 선택해주세요.")
        elif not point_text.strip():
            # 🚀 [버그 수정] 개념 DB(출제포인트·기본 규칙·인접오류) 없이 생성되던 문제 차단
            st.error("⚠️ 선택된 소분류가 없어 개념 DB 내용이 비어 있습니다. ③ 소분류를 1개 이상 선택한 뒤 다시 생성해 주세요.")
        else:
            # 🚀 [v6-13] 새 생성을 시작하면 이전 결과·다운로드 버튼을 먼저 지움
            #    (생성이 실패해도 이전 문서가 새 문서처럼 내려가지 않도록)
            st.session_state.pending = []
            batch_results = []
            progress = st.progress(0, text="생성 준비 중...")
            total = len(selected_types)
            
            # 🚀 [추가] 실시간 검수 로그를 저장할 독립 바구니 생성
            validation_debug_logs = []
            
            client = None
            is_google_native = False
            # 🛠️ [버그 수정] 예전엔 구글 네이티브 키일 때 사이드바에서 고른 모델과
            #    무관하게 "gemini-3.1-pro-preview"가 하드코딩되어 있었습니다.
            #    (도움말은 "시험가동 시 flash-lite 선택"이라고 안내하면서 실제로는
            #     무시하고 항상 비싼 pro-preview를 호출하던 버그.)
            #    이제 사이드바에서 고른 selected_model을 그대로 사용합니다.
            google_model_name = (
                selected_model.split("/", 1)[1] if selected_model.startswith("google/") else selected_model
            )

            if safe_api_key.startswith("sk-or-"):
                client = OpenAI(base_url="https://openrouter.ai/api/v1", api_key=safe_api_key)
            elif safe_api_key.startswith("AIzaSy"):
                genai.configure(api_key=safe_api_key)
                is_google_native = True
            elif len(safe_api_key) == 32 or "azure" in safe_api_key.lower():
                try:
                    client = AzureOpenAI(api_key=safe_api_key, api_version="2024-02-15-preview", azure_endpoint=azure_endpoint)
                except NameError:
                    st.error("Azure 연결을 위한 엔드포인트 URL을 입력해주세요.")
            else:
                client = OpenAI(api_key=safe_api_key)

            # 레벨별 난이도 배정 메커니즘
            EASY_POOL = EASY_COMBS
            MID_POOL = MID_COMBS
            HARD_POOL = HARD_COMBS

            # 🚀 [v6 반영] 난도 측정 로직 v6 — 유형(T)이 A+B+C보다 난이도에 더 큰 영향을 준다는
            # 792개 실측 결과(Bradley-Terry)를 반영. 이제 "타겟 레벨"만으로 A/B/C를 무작위로
            # 뽑지 않고, 실제로 배정될 문제유형(qtype)의 실측 유형계수(T_SCORES)를 먼저 보고
            # "레벨 목표점수 - T(qtype)"만큼만 A+B+C가 채우도록 역산한다.
            level_targets = []
            for _ in range(final_high): level_targets.append("상")
            for _ in range(final_mid):  level_targets.append("중")
            for _ in range(final_low):  level_targets.append("하")
            random.shuffle(level_targets)

            allocations = {t: [] for t in selected_types}
            max_a = max_a_from_point_text(point_text)  # 🚀 [v7] 선택 개념에서 가능한 A 상한
            used_combs = {}                            # 🚀 [v7] 같은 조합 반복 방지
            if max_a == 0 and "상" in level_targets:
                st.warning("선택한 소분류가 규칙 1개·☆ 없음이라 '상' 난이도를 만들기 어렵습니다. "
                           "가능한 가장 높은 조합으로 배정하며, 실제 등급은 '중'으로 나올 수 있습니다. "
                           "소분류를 더 선택하면 '상' 배정이 가능해집니다.")
            for i, lvl in enumerate(level_targets):
                qtype_for_this = selected_types[i % len(selected_types)]
                comb = pick_combo_for_qtype(qtype_for_this, lvl, EASY_POOL, MID_POOL, HARD_POOL,
                                            max_a=max_a, used=used_combs)
                allocations[qtype_for_this].append({"level": lvl, "comb": comb})

            random.shuffle(TOPIC_LIST)
            topic_index = 0
            
            global_q_num = 1 
            all_generated_dict = {}
            all_qtype_map = {} 
            all_diff_map = {} # 🚀 [추가] 각 문제의 난이도(상/중/하)를 기억할 바구니

            # ── 1. 통합 생성을 위한 1차 루프 ──
            for idx, qtype in enumerate(selected_types):
                type_diffs = allocations[qtype]
                if not type_diffs: continue 
                
                num_for_this_type = len(type_diffs)
                progress.progress((idx) / total, text=f"[{idx+1}/{total}] '{qtype}' 유형 {num_for_this_type}문제 생성 중...")

                type_matched = [q for q in QUESTIONS if q["t"] == qtype and "지문형" not in q.get("tag", "")]
                st.session_state.filter_log = f"Pool size for '{qtype}': {len(type_matched)} surviving questions."
                
                # 🚀 [챕터 연결] 같은 유형 + 같은 챕터 기출을 먼저 쓰고, 모자라면 같은 유형 기출로 채움
                both_matched = [q for q in type_matched if matches_chapter(q, selected_major)]
                unit_matched = [q for q in QUESTIONS if matches_chapter(q, selected_major) and "지문형" not in q.get("tag", "")]
                if len(type_matched) >= 3:
                    first = random.sample(both_matched, min(4, len(both_matched)))
                    others = [q for q in type_matched if q not in first]
                    ref_samples = first + random.sample(others, min(4 - len(first), len(others)))
                else:
                    qtype_pool = unit_matched if unit_matched else [q for q in QUESTIONS if "지문형" not in q.get("tag", "")]
                    ref_samples = random.sample(qtype_pool, min(4, len(qtype_pool)))
                ref_text = "\n\n".join([f"[기출 {i+1}]\n문제유형: {q['t']}\n발문: {q['q']}\n보기/지문: {q['c']}\n정답: {q['a']}" for i, q in enumerate(ref_samples)])

                integration_rule = ""
                if len(selected_minors) > 1:
                    integration_rule = f"12. [복합 출제 지시 (필수)]: 이번 세트는 여러 소분류 개념이 합쳐진 복합 테스트입니다. [역할 B]에 제시된 출제 포인트들을 반드시 골고루 활용하여 절대 특정 개념에만 편중되지 않도록 창작하세요.\n"
                
                q_assignments = ""
                for d_dict in type_diffs:
                    lvl = d_dict["level"]
                    a, b, c = d_dict["comb"]
                    topic = TOPIC_LIST[topic_index % len(TOPIC_LIST)]
                    topic_index += 1
                    
                    # 🚀 [추가] global_q_num 번호표에 해당하는 난이도를 저장해 둠
                    all_diff_map[global_q_num] = lvl
                    
                    d = assign_d(b, IS_E_LEVEL)
                    # 🚀 [v7] A≤1이면 예외 규칙(☆)을 쓰지 않는 문항이므로 C=3은 'Cell 내 혼동형'으로 명시
                    c_note = ""
                    if c == 3:
                        c_note = " | C3=Cell 내 혼동형(같은 Cell 다른 세부규칙)" if a <= 1 else " | C3=예외형(☆ 활용)"
                    q_assignments += f"【문제 {global_q_num}】 타겟 난이도: [{lvl}] (조건: A={a}점, B={b}점, C={c}점, D={d}점){c_note} | 강제 지문 소재: [{topic}]\n"
                    global_q_num += 1

                # 🚀 [변경] system/user 분리: 규칙·루브릭·출력형식(고정)은 system,
                # 기출예시·배정표·타겟개념(가변)은 user로 전달합니다.
                system_prompt, user_prompt = build_generation_prompt(
                    ref_text=ref_text, selected_major=selected_major, selected_mid=selected_mid,
                    selected_minor_label=selected_minor_label, point_text=point_text, qtype=qtype,
                    num_for_this_type=num_for_this_type, extra=extra, q_assignments=q_assignments,
                    integration_rule=integration_rule
                )

                try:
                    if is_google_native:
                        model = genai.GenerativeModel(
                            google_model_name,  # 🛠️ 하드코딩 제거: 사이드바 선택 모델 사용
                            system_instruction=system_prompt,
                            generation_config=genai.types.GenerationConfig(
                                thinking_config=genai.types.ThinkingConfig(thinking_level="medium")
                            )
                        )
                        response = model.generate_content(user_prompt)
                        st.session_state.raw_api_log = response.model_dump()
                        try:
                            result_text = response.candidates[0].content.parts[-1].text
                        except Exception:
                            result_text = response.text
                    else:
                        response = create_with_inflight_retry(
                            client,
                            model=selected_model,
                            messages=[
                                {"role": "system", "content": system_prompt},
                                {"role": "user", "content": user_prompt},
                            ],
                            **gen_call_kwargs(selected_model, 0.75, 9000, reasoning_effort)
                        )
                        result_text = response.choices[0].message.content

                    if result_text:
                        result_text = result_text.replace(r"\_", "_").replace("&nbsp;", " ").replace("*", "")
                    if result_text is None:
                        raise Exception("AI가 텍스트 대신 빈 값을 반환했습니다.")

                    raw_splits = re.split(r'(【문제 \d+】)', result_text)
                    for i in range(1, len(raw_splits), 2):
                        q_num = int(re.search(r'\d+', raw_splits[i]).group())
                        all_generated_dict[q_num] = raw_splits[i] + "\n" + raw_splits[i+1].strip()
                        all_qtype_map[q_num] = qtype
                
                except Exception as e:
                    st.error(f"{qtype} 유형 생성 중 에러 발생: {describe_api_error(e)}")

            # 🚀 [추가] 0. META 산수/플래그 코드 재검증 (LLM 자체 판단은 1차 참고용)
            if all_generated_dict:
                flag_results = verify_all_questions(all_generated_dict)
                for q_num, fr in flag_results.items():
                    if fr.mismatches:
                        validation_debug_logs.append(
                            f"⚠️ [코드 재검증] 문제 {q_num}번: LLM이 '특이사항 없음'이라 했지만 "
                            f"실제로는 {fr.mismatches} 플래그가 발생해야 합니다 (A={fr.a}, B={fr.b}, C={fr.c}, D={fr.d})."
                        )

            # ── 2. 통합 검증 및 부분 재생성 루프 (1회 통신으로 모든 에러 교정) ──
            if use_validator and all_generated_dict:
                progress.progress(1.0, text="🔎 전체 문항 대상 통합 검수 진행 중...")
                combined_text = "\n\n".join([all_generated_dict[k] for k in sorted(all_generated_dict.keys())])
                
                # 단 1회의 검증 API 호출
                val_results = validate_batch_json(combined_text, point_text, client, is_google_native, val_selected_model)
                validation_debug_logs.append(f"📋 [시스템] 검수 AI가 보낸 원본 결과표: {val_results}")
                
                # 🚀 [핵심 변경] 반려된 문항들을 한 바구니에 수집
                failed_items = []
                for q_num_str, status in val_results.items():
                    status_str = str(status).strip()
                    
                    if status_str.startswith("F") or "실패" in status_str:
                        try:
                            match = re.search(r'\d+', str(q_num_str))
                            if not match: continue
                            q_num = int(match.group())
                            
                            fail_reason = status_str.replace("F:", "").replace("실패:", "").strip()
                            original_text = all_generated_dict.get(q_num, "")
                            
                            if original_text:
                                failed_items.append({
                                    "q_num": q_num,
                                    "fail_reason": fail_reason,
                                    "original_text": original_text
                                })
                        except Exception:
                            pass
                    else:
                        validation_debug_logs.append(f"✅ [통과] 문제 {q_num_str}번 문항은 무결성 검수 결과 이상이 없습니다.")
                
                # 🚀 바구니에 담긴 실패 문항이 있다면 단 1회의 통합 재생성 콜(Call 3) 전송
                if failed_items:
                    q_nums_str = ", ".join([str(item["q_num"]) for item in failed_items])
                    validation_debug_logs.append(f"🔄 [통합 교정 시작] 문제 {q_nums_str}번 반려 확인 -> 1회 통합 재생성 요청")
                    progress.progress(1.0, text=f"⚠️ 문제 {q_nums_str} 통합 재생성 중...")
                    
                    # 수집된 대상을 기반으로 묶음 프롬프트 조립 (system/user 분리)
                    retry_system_prompt, retry_user_prompt = build_retry_prompt(failed_items, point_text)

                    try:
                        if is_google_native:
                            retry_model = genai.GenerativeModel(
                                google_model_name,  # 🛠️ 하드코딩 제거: 사이드바 선택 모델 사용
                                system_instruction=retry_system_prompt,
                            )
                            res = retry_model.generate_content(retry_user_prompt)
                            try:
                                retry_result_text = res.candidates[0].content.parts[-1].text.strip()
                            except Exception:
                                retry_result_text = res.text.strip()
                        else:
                            response = create_with_inflight_retry(
                                client,
                                model=selected_model,
                                messages=[
                                    {"role": "system", "content": retry_system_prompt},
                                    {"role": "user", "content": retry_user_prompt},
                                ],
                                **gen_call_kwargs(selected_model, 0.5, 9000, reasoning_effort)  # 오답 디테일을 정교하게 고치기 위해 온도를 살짝 낮춤(일반 모델)
                            )
                            retry_result_text = response.choices[0].message.content.strip()
                        
                        # 🚀 돌아온 통합 수정본 텍스트를 문제 번호 태그 기준으로 다시 분할하여 원본 바구니 덮어쓰기
                        retry_splits = re.split(r'(【문제 \d+】)', retry_result_text)
                        for i in range(1, len(retry_splits), 2):
                            num_match = re.search(r'\d+', retry_splits[i])
                            if not num_match: continue
                            rq_num = int(num_match.group())
                            
                            # 매칭되는 원본의 실패 사유 추출
                            f_reason = next((item["fail_reason"] for item in failed_items if item["q_num"] == rq_num), "검수 기준 미달")
                            fixed_content = retry_splits[i] + "\n" + retry_splits[i+1].strip()
                            
                            # 최종 결과 바구니 갱신
                            all_generated_dict[rq_num] = f"🚨 **[육안 검수 요망: 재생성 문항 (사유: {f_reason})]**\n\n" + fixed_content
                            validation_debug_logs.append(f"✨ [교정 완료] 문제 {rq_num}번 문항의 통합 재작성이 완료되어 반영되었습니다.")
                            
                    except Exception as e:
                        validation_debug_logs.append(f"🔺 [통합 재생성 실패] API 통신 또는 파싱 오류 발생: {e}")
                        st.error(f"⚠️ 문제 {q_nums_str}번 통합 재생성 중 예외 발생: {describe_api_error(e)}")

            # ── 3. 최종 후처리 및 UI 파싱 준비 ──
            progress.progress(1.0, text="✅ 최종 렌더링 준비 중...")
            current_idx = 1
            
           # 🚀 [추가] Sorter 모듈을 호출하여 정렬된 키 리스트를 받아옴!
            # 🚀 [v6-9] AI가 보고한 A·B·C로 실제 난이도를 계산(보고가 없으면 배정 난이도 사용)
            actual_diff_map = {}
            for _k, _txt in all_generated_dict.items():
                actual_diff_map[_k] = actual_level_from_text(_txt, IS_E_LEVEL) or all_diff_map[_k]
            sorted_keys = get_sorted_q_nums(
                q_keys=all_generated_dict.keys(),
                all_qtype_map=all_qtype_map,
                all_diff_map=actual_diff_map,
                is_diff_sort=is_diff_sort
            )
            
            for q_num in sorted_keys: # 🚀 sorted() 대신 정렬된 리스트 사용
                full_text = all_generated_dict[q_num]
                qtype = all_qtype_map[q_num] 
                qdiff = actual_diff_map[q_num]     # 🚀 [v6-9] 실제 난이도(엑셀·정렬 기준)
                assigned_diff = all_diff_map[q_num] # 배정 난이도(비교용)
                
                # 🚀 화면/워드 출력용 묶음 제목(Header) 동적 생성
                group_header = f"【{qdiff}】 난이도" if is_diff_sort else f"🟦 【{qtype}】 유형"
                
                # 🚀 [변경] 출력 형식이 [META: ...] 한 줄에서 [난이도 산출 내역]/[플래그 내역]
                # 두 줄로 통일됨에 따라 화면 노출 제거 패턴도 함께 갱신
                full_text = re.sub(r'\[난이도 산출 내역\]:.*?(?=\n|$)', '', full_text)
                full_text = re.sub(r'\[플래그 내역\]:.*?(?=\n|$)', '', full_text)
                full_text = re.sub(r'【문제 \d+】', f'【문제 {current_idx}】', full_text)
                # 🚨 [중요 복구] 여기서 문항 번호를 문자열로 저장하고, 다음 문제를 위해 1을 더해줍니다!
                num_str = str(current_idx)
                current_idx += 1
                
                parts = {}
                # 🚀 [v6-13] 모델마다 다른 표기 흡수: "발문:", "## 발문", 【발문】, [보기 / 지문], 번호와 같은 줄 표기
                norm_text = re.sub(r'(?m)^[ \t]*#{1,6}[ \t]*', '', full_text)
                norm_text = re.sub(r'【\s*(발문|보기\s*/\s*지문|보기|지문|선택지|정답|해설)\s*】', r'[\1]', norm_text)
                norm_text = re.sub(r'(?m)^[ \t]*(발문|보기\s*/\s*지문|정답|해설)[ \t]*[:：]', r'[\1]', norm_text)
                norm_text = re.sub(r'\[\s*보기\s*/\s*지문\s*\]', '[보기/지문]', norm_text)
                norm_text = re.sub(r'[ \t]*(\[(?:발문|보기/지문|선택지|정답|해설)\])', r'\n\1', norm_text)
                # 🚀 [수정됨] AI가 태그 뒤에 숫자를 바로 붙여 쓰든, 별표(**)를 치든 완벽하게 잘라내는 강력한 만능 패턴
                pattern = r'(?:^|\n)\s*\**\[\s*(발문|보기/지문|보기|지문|선택지|정답|해설)\s*\]\**\s*'
                splits = re.split(pattern, norm_text)
                
                if len(splits) > 1:
                    for i in range(1, len(splits), 2):
                        # 🚀 [돌연변이 버그 수정] replace 대신 정확한 조건문으로 태그 이름 통일!
                        tag_name = splits[i].strip()
                        if tag_name in ["보기", "지문", "선택지", "보기/지문"]:
                            tag_name = "보기/지문"
                            
                        # 🚀 lstrip(':')을 추가하여 "[정답]: ③" 처럼 콜론이 섞여 있어도 깔끔하게 숫자만 남기도록 방어
                        tag_content = splits[i+1].replace("---", "").strip().lstrip(':').strip()
                        parts[tag_name] = tag_content

                # 🚀 [v6-13] 표시 없이 쓴 앞부분(문제 번호 바로 뒤)을 발문/지문으로 복구
                _head = re.sub(r'【문제 \d+】', '', splits[0] if splits else '').strip()
                if _head and not parts.get("발문"):
                    if parts.get("보기/지문"):
                        parts["발문"] = _head
                    else:
                        _hl = _head.split("\n", 1)
                        parts["발문"] = _hl[0].strip()
                        if len(_hl) > 1:
                            parts["보기/지문"] = _hl[1].strip()
                # 발문 안에 지문·선택지가 섞여 들어온 경우 분리
                if parts.get("발문") and not parts.get("보기/지문") and "\n" in parts["발문"]:
                    _first, _rest = parts["발문"].split("\n", 1)
                    parts["발문"], parts["보기/지문"] = _first.strip(), _rest.strip()

                # 🚀 모든 분기에서 공통적으로 쓰일 변수를 미리 선언하여 NameError 원천 차단!
                new_passage = ""
                new_ans = ""
                new_exp = ""

                # 3개의 핵심 파트가 모두 무사히 추출되었다면 선지 길이순 재정렬 출격!
                if "보기/지문" in parts and "정답" in parts and "해설" in parts:
                    new_passage, new_ans, new_exp = sort_options(parts["보기/지문"], parts["정답"], parts["해설"])
                    dl_text = f"{num_str}. {parts.get('발문', '').strip()}\n\n{new_passage.strip()}\n\n정답: {new_ans.strip()}\n해설: {new_exp.strip()}\n"
                    full_text = f"【문제 {num_str}】\n[발문]\n{parts.get('발문', '')}\n\n[보기/지문]\n{new_passage}\n\n[정답]\n{new_ans}\n\n[해설]\n{new_exp}\n"
                else:
                    # 🚀 파싱 실패 시에도 변수명이 없어 터지지 않도록 확실하게 기본값 매핑
                    new_passage = parts.get("보기/지문", parts.get("지문", parts.get("보기", "")))
                    new_ans = parts.get("정답", "")
                    new_exp = parts.get("해설", "")
                    dl_text = full_text.replace("【", "").replace("】", ".").replace("[발문]\n", "").replace("[보기/지문]\n", "").replace("[정답]", "정답:").replace("[해설]", "해설:")

                is_valid = "🚨" not in full_text
                feedback = ("검수 통과" if use_validator else "검수 생략 (검증기 꺼짐)") if is_valid else "부분 재생성됨 (육안 확인 요망)"

                # excel_exporter가 안전하게 수신하도록 송신 바구니 완벽 조립
                batch_results.append({
                    "type": qtype, 
                    "group_header": group_header, 
                    "text": full_text, 
                    "dl_text": dl_text,
                    "is_valid": is_valid, 
                    "feedback": feedback,
                    "validator_used": use_validator,
                    "raw_diff": qdiff, 
                    "assigned_diff": assigned_diff,
                    "clean_question": parts.get("발문", ""), # default fallback은 엑셀 모듈이 알아서 처리
                    "clean_passage": new_passage,
                    "clean_answer": new_ans,
                    "clean_explanation": new_exp,
                    "parsed_parts": parts
                })
            # ── 4. 세션 히스토리에 최종 저장 ──
            if not batch_results:
                st.error("⚠️ AI에게서 문항을 하나도 받지 못했습니다. 위 오류 메시지를 확인한 뒤 다시 생성해 주세요. (이전 결과는 지웠습니다)")
                st.stop()
            entry = {
                "generated_at": datetime.now().strftime("%H:%M"),
                "major": selected_major,
                "mid": selected_mid,
                "minor": selected_minor_label,
                "difficulty": f"총 {total_num}문제 (상{final_high}/중{final_mid}/하{final_low})",
                "types": selected_types,
                "count": total_num,
                "level": "E" if IS_E_LEVEL else "H",
                "results": batch_results,
                "val_logs": validation_debug_logs  # 🚀 수집한 실시간 로그를 보따리에 함께 패킹!
            }
            st.session_state.history.append(entry)
            st.session_state.pending = [entry]
            
            st.rerun()  # 🚀 안심하고 새로고침 실행 (세션에 들어가 있으므로 증발하지 않음)

    # ── 결과 표시 및 다운로드 UI ─────────────────────────────────────────
    if st.session_state.pending:
        entry = st.session_state.pending[-1]
        st.markdown("---")
        st.markdown(f"### 📄 생성 완료 — {entry['major']} > {entry['mid']}")
        st.caption(f"유형: {', '.join(entry.get('types', []))} · 생성 시각 {entry.get('generated_at', '')}")
        _n_total = len(entry.get("results", []))
        _n_check = sum(1 for _r in entry.get("results", [])
                       if not _r.get("is_valid", True) or (_r.get("assigned_diff") and _r.get("assigned_diff") != _r.get("raw_diff")))
        st.caption(f"{_n_total}문항 생성 · 확인이 필요한 문항 {_n_check}개 (Word 문서 맨 끝 '검토 메모'에 정리)")

        # 🚀 [UI 정리] 검수 로그 화면은 사용자 요청으로 숨김 처리함.
        # (내부 검증 자체는 그대로 동작하고, entry["val_logs"]에 데이터도 계속 쌓임 —
        #  나중에 다시 보고 싶으면 아래 블록의 주석만 풀면 됩니다.)
        # if "val_logs" in entry and entry["val_logs"]:
        #     with st.expander("🔍 AI 문항 실시간 검수 및 자동 교정 로그 (자세히 보기)", expanded=True):
        #         for log in entry["val_logs"]:
        #             if "🔄" in log:
        #                 st.warning(log)
        #             elif "❌" in log or "🔺" in log:
        #                 st.error(log)
        #             elif "✨" in log or "✅" in log:
        #                 st.success(log)
        #             else:
        #                 st.info(log)

        prev_type = None
        for res in (entry["results"] if SHOW_RESULT_PREVIEW else []):
            current_header = res.get('group_header', f"🟦 【{res['type']}】 유형")
            
            if current_header != prev_type:
                st.markdown(f"### {current_header}")
                prev_type = current_header
            
            _as, _ac = res.get("assigned_diff"), res.get("raw_diff")
            if _as and _ac and _as != _ac:
                st.warning(f"📊 난이도 차이: 배정 **{_as}** → 실제 **{_ac}** (AI가 보고한 A·B·C 기준, 엑셀원고에는 실제 난이도로 기록)")
            if not res.get("is_valid", True):
                st.error(f"⚠️ **{res.get('feedback')}**")
            elif res.get("validator_used", True):
                st.success("✅ **검수 통과**")
            else:
                st.info("ℹ️ **검수 생략 (검증기 꺼짐)** — 내용은 직접 확인해 주세요.")

            raw = str(res.get("text", ""))
            
            if raw.startswith("[통신오류]"):
                st.error("⚠️ 통신 에러가 발생하여 생성이 중단되었습니다.")
                st.warning(raw)
                continue 
                
            problems = raw.split("【문제")
            if len(problems) <= 1:
                st.warning("⚠️ 양식이 깨졌거나 렌더링 오류가 발생했습니다. 원본을 확인하세요.")
                st.markdown(raw.replace("\n", "  \n"))
                continue

            valid_problem_found = False
            for prob in problems:
                prob = prob.strip()
                if not prob or not prob[0].isdigit():
                    continue
                
                valid_problem_found = True
                full = "【문제" + prob
                parts = {}
                tags = ["발문", "보기/지문", "정답", "해설"]
                for tag in tags:
                    key = f"[{tag}]"
                    if key in full:
                        start = full.index(key) + len(key)
                        nexts = [f"[{t}]" for t in tags if f"[{t}]" in full[start:]]
                        end = full.index(nexts[0], start) if nexts else len(full)
                        parts[tag] = full[start:end].replace("---", "").strip()

                st.markdown('<div class="question-box">', unsafe_allow_html=True)
                num_part = prob[:10].split("】")[0]
                st.markdown(f"**【문제{num_part}】**")
                if "발문" in parts:
                    st.markdown(f"**{parts['발문']}**", unsafe_allow_html=True)
                if "보기/지문" in parts:
                    st.markdown(parts["보기/지문"], unsafe_allow_html=True)
                if "정답" in parts:
                    st.markdown(f'<div class="answer-box">✅ <b>정답:</b> {parts["정답"]}</div>', unsafe_allow_html=True)
                if "해설" in parts:
                    st.markdown("💡 **해설:**")
                    st.markdown(parts["해설"].replace("\n", "  \n"))
                st.markdown('</div>', unsafe_allow_html=True)
            
            if not valid_problem_found:
                st.markdown(raw.replace("\n", "  \n"))

        st.markdown("---")
        set_text = f"[{entry['major']} > {entry['mid']} > {entry['minor']}] {entry.get('difficulty', '')}\n\n"
        
        prev_dl_type = None
        for r in entry["results"]:
            if r['type'] != prev_dl_type:
                set_text += f"\n🟦 {r['type']} 유형\n\n"
                prev_dl_type = r['type']
            set_text += f"{r.get('dl_text', r['text'])}\n\n"
            
        now_str = datetime.now().strftime("%y%m%d")
        safe_model = selected_model.split('/')[-1] 
        _types_tag = "+".join(entry.get("types", []))[:40]
        _time_tag = entry.get("generated_at", "").replace(":", "")
        f_name = re.sub(r'[\\/:*?"<>|]', '-', f"{entry['major']}_{entry['mid']}_{_types_tag}_{now_str}-{_time_tag}_{safe_model}")
    
        unique_key = len(st.session_state.history) 
        # 🚀 [v6-10] Word 문서 하나만 바로 받기
        st.download_button(
            "📄 Word 문서 다운로드 (.docx)",
            data=create_word_document(entry, is_multiple=False), file_name=f"{f_name}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True, type="primary", key=f"dl_main_docx_{unique_key}"
        )
        dl_col1, dl_col2, dl_col3 = st.columns(3) if SHOW_EXTRA_DOWNLOADS else (None, None, None)
        
        if SHOW_EXTRA_DOWNLOADS:
          with dl_col1:
            st.download_button(
                "⬇️ 방금 만든 문제 (.txt)",
                data=set_text.encode("utf-8"), file_name=f"{f_name}.txt",
                mime="text/plain", use_container_width=True, key=f"dl_current_txt_{unique_key}" 
            )
          with dl_col2:
            st.download_button(
                "📄 방금 만든 문제 (.docx)",
                data=create_word_document(entry, is_multiple=False), file_name=f"{f_name}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True, key=f"dl_current_docx_{unique_key}"
            )
          with dl_col3:
            st.download_button(
                "📊 엑셀원고 다운로드 (.xlsx)",
                # 🚀 외부 모듈에서 불러온 함수 사용!
                data=create_excel_document(entry, is_multiple=False, is_e_level=IS_E_LEVEL, concepts_dict=CONCEPTS), 
                file_name=f"{f_name}_wrap_up_item.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True, key=f"dl_current_xlsx_{unique_key}"
            )
# ════════════════════════════════════════════════════════
# TAB 2 : 기출 문제 탐색
# ════════════════════════════════════════════════════════

with tab2:
    st.markdown("### 📚 기출 문제 탐색")

    fc1, fc2, fc3 = st.columns(3)
    with fc1:
        UNLINKED_LABEL = "기타 · 챕터 미연결 (어법 종합 등)"
        f_major = st.selectbox("챕터 필터", ["전체"] + list(CONCEPTS.keys()) + [UNLINKED_LABEL], key="f_major",
                               help="챕터를 고르면 그 챕터에 연결된 기출(대분류 기준)이 나옵니다. 어법 종합처럼 교재 챕터에 연결되지 않는 기출은 '기타'에서 볼 수 있습니다.")
    with fc2:
        all_q_types = sorted(set(q["t"] for q in QUESTIONS if q["t"]))
        f_type = st.selectbox("문제유형 필터", ["전체"] + all_q_types, key="f_type")
    with fc3:
        kw = st.text_input("키워드", placeholder="예) 관계대명사, 현재완료")

    filtered = QUESTIONS
    # 🚀 [챕터 연결] 문제 생성과 같은 대응표(CHAPTER_KEYWORDS)로 기출을 거름
    if f_major == UNLINKED_LABEL:
        filtered = [q for q in filtered if not any(matches_chapter(q, ch) for ch in CONCEPTS.keys())]
    elif f_major != "전체":
        filtered = [q for q in filtered if matches_chapter(q, f_major)]
    if f_type != "전체":
        filtered = [q for q in filtered if q["t"] == f_type]
    if kw:
        kl = kw.lower()
        filtered = [q for q in filtered if kl in q["q"].lower() or kl in q["s"].lower() or kl in q["c"].lower()]

    def render_newlines(text: str) -> str:
        return text.replace("\n", "  \n")

    st.markdown(f"**검색 결과: {len(filtered)}문제**")
    for q in filtered[:30]:
        with st.expander(f"[{q['u']} > {q['s']}] {q['t']} — {q['q'][:60]}..."):
            st.markdown(f"**발문:** {q['q']}")
            if q["c"]:
                st.markdown("**보기/지문:**")
                st.markdown(render_newlines(q["c"]))
            st.markdown(f'<div class="answer-box">✅ <b>정답:</b> {q["a"]}</div>', unsafe_allow_html=True)
            if q["e"]:
                st.markdown("💡 **해설:**")
                st.markdown(render_newlines(q["e"]))
    if len(filtered) > 30:
        st.info("상위 30개만 표시됩니다. 필터를 좁혀 검색하세요.")


# ════════════════════════════════════════════════════════
# TAB 3 : 생성 기록
# ════════════════════════════════════════════════════════
with tab3:
    st.markdown("### 📋 생성 기록")

    if not st.session_state.history:
        st.info("아직 생성된 문제가 없습니다.")
    else:
        # 🚀 [수정 1] 전체 통합 다운로드 (txt / docx 분리)
        all_combined = ""
        for i, h in enumerate(st.session_state.history):
            all_combined += f"\n{'='*70}\n"
            all_combined += f"[세트 {i+1}] {h['major']} > {h['mid']} > {h['minor']} | 난이도: {h['difficulty']}\n"
            all_combined += f"{'='*70}\n\n"
            
            prev_dl_type = None
            for r in h["results"]:
                # 기존: all_combined += f"【{r['type']} 유형】\n\n{r['text']}\n\n"
                
                # 🚀 이렇게 교체
                if r['type'] != prev_dl_type:
                    all_combined += f"\n🟦 {r['type']} 유형\n\n"
                    prev_dl_type = r['type']
                all_combined += f"{r.get('dl_text', r['text'])}\n\n"

        c1, c2 = st.columns(2)
        with (c1 if SHOW_EXTRA_DOWNLOADS else st.empty()):
          if SHOW_EXTRA_DOWNLOADS:
            st.download_button(
                "⬇️ 전체 기록 통합 다운로드 (.txt)",
                data=all_combined.encode("utf-8"),
                file_name="전체_생성문제.txt",
                mime="text/plain",
                use_container_width=True,
                key="dl_history_all_txt"
            )
        with c2:
            st.download_button(
                "📄 전체 기록 통합 다운로드 (.docx)",
                data=create_word_document(st.session_state.history, is_multiple=True),
                file_name="전체_생성문제.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                key="dl_history_all_docx"
            )
        st.markdown("---")

        for i, h in enumerate(reversed(st.session_state.history)):
            idx = len(st.session_state.history) - i
            label = f"세트 {idx} | {h['major']} > {h['minor']} | {', '.join(h['types'])} | 각 {h['count']}문제"
            with st.expander(label):
                for r in h["results"]:
                    st.markdown(f"**▶ {r['type']} 유형**")
                    st.markdown(r["text"])
                    st.markdown("---")

                # 기존 파일명 변수 교체
                set_f_name = f"{datetime.now().strftime('%y%m%d')}_{selected_model.split('/')[-1]}_{h['major']}_{h['mid']}"

                # 🛠️ [버그 수정] 예전엔 여기서 tab1 쪽에서만 정의되는 전역 변수
                #    set_text를 그대로 재사용했습니다. 그 결과:
                #      1) 히스토리의 어떤 세트를 눌러도 항상 '최근에 만든 세트'의
                #         내용이 다운로드됨 (h가 아니라 tab1의 마지막 entry를 참조)
                #      2) "결과 초기화" 버튼으로 pending을 비운 뒤 히스토리 탭에서
                #         다운로드를 시도하면 set_text가 정의된 적이 없어 NameError로
                #         앱이 죽음
                #    지금 순회 중인 h(이 세트)를 기준으로 텍스트를 새로 조립해서 고쳤습니다.
                set_text_this = f"[{h['major']} > {h['mid']} > {h['minor']}] {h.get('difficulty', '')}\n\n"
                prev_set_type = None
                for r in h["results"]:
                    if r["type"] != prev_set_type:
                        set_text_this += f"\n🟦 {r['type']} 유형\n\n"
                        prev_set_type = r["type"]
                    set_text_this += f"{r.get('dl_text', r['text'])}\n\n"

                sc1, sc2 = st.columns(2)
                with sc1:
                  if SHOW_EXTRA_DOWNLOADS:
                    st.download_button(
                        f"⬇️ 세트 {idx} 다운로드 (.txt)",
                        data=set_text_this.encode("utf-8"),
                        file_name=f"{set_f_name}.txt",
                        mime="text/plain",
                        use_container_width=True,
                        key=f"dl_history_set_txt_{idx}",
                    )
                with sc2:
                    st.download_button(
                        f"📄 세트 {idx} 다운로드 (.docx)",
                        data=create_word_document(h, is_multiple=False),
                        file_name=f"{set_f_name}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                        key=f"dl_history_set_docx_{idx}",
                    )
