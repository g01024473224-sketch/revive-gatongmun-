"""AI 코멘트 프롬프트 규칙 테스트 (실 API 호출 없음).

가통문은 **해당 월이 시작되기 전**에 전달되므로 입력 데이터에 두 시간대가 섞인다.
  · 지난 기간 학습·평가 결과 → 과거형
  · 앞으로 진행할 진도계획   → 미래형/예정형
이 구분이 프롬프트와 입력 데이터 라벨에 실제로 반영돼 있는지 검사한다.
"""
import re

import pytest

import generate_comments as G

PAST_SECTIONS = ("지난 기간 완료한 학습량", "지난 기간 난이도별 학습 분포",
                 "잘한 단원", "부족한 단원", "주간 평가 진행 단원", "선행 평가 진행 단원")


def _student(*, progress=True, tp_plan=False, tp_done=False, evals=True):
    s = {
        "code": "중3S4", "name": "홍길동", "school_level": "중학교", "grade": "3",
        "test_prep_plan": tp_plan,
        "test_prep_done": tp_done,
        "analytics": {
            "total_count": 5, "total_problems": 120,
            "by_difficulty": {"2": {"label": "기본", "count": 3,
                                    "avg_score": 87, "total_problems": 70,
                                    "unit_count": 2}},
            "strengths": [{"단원": "삼각비", "avg_score": 87, "count": 2}],
            "weaknesses": [{"단원": "원의 성질", "avg_score": 63, "count": 1}],
        },
        "weekly_evals": [], "unit_evals": [],
        "pending_retests": [{"단원명": "원의 성질", "주차": 2, "점수": 63,
                             "최종재시차수": 0}],
    }
    if progress:
        s["progress"] = {"month": 4, "roles": [
            {"role": "본행", "role_index": 1, "교재": "쎈 3-2",
             "주차별": {1: "이차함수", 2: "이차함수"}},
            {"role": "선행", "role_index": 1, "교재": "개념원리 공통수학1",
             "주차별": {1: "다항식"}},
        ]}
    if evals:
        s["weekly_evals"] = [{"단원명": "삼각비", "재시차수": 0, "점수": 87,
                              "주차": 1, "전국평균": 75}]
        s["unit_evals"] = [{"단원명": "원의 성질", "재시차수": 1, "점수": 63,
                            "전국평균": 75}]
    return s


# ===================== 1. 지난 학습·평가 = 과거형 =====================

def test_1_past_sections_labeled_as_past():
    p = G.format_student_for_prompt(_student())
    assert "[지난 기간 완료한 학습량" in p
    assert "이미 끝난 활동, 반드시 과거형으로 표현" in p
    assert "지난 기간 난이도별 학습 분포 — 과거형" in p
    assert "과거형 칭찬" in p                       # 강점
    assert "과거형으로 부드럽게 언급" in p           # 약점


def test_1b_evaluation_sections_marked_past():
    p = G.format_student_for_prompt(_student())
    assert "주간 평가 진행 단원 (이미 본 평가, 과거)" in p
    assert "선행 평가 진행 단원 (이미 본 평가, 과거)" in p


def test_1c_system_prompt_declares_past_rule():
    sp = G.SYSTEM_PROMPT
    assert "시제(時制) 구분" in sp
    assert "이미 끝난 과거 학습입니다" in sp
    assert "반드시 과거형" in sp


# ===================== 2. 진도계획 = 미래형/예정형 =====================

def test_2_progress_section_labeled_as_future():
    p = G.format_student_for_prompt(_student())
    assert "[앞으로 진행할 학습 계획" in p
    assert "아직 학습 전, 반드시 미래형/예정형으로 표현할 것" in p
    assert "아직 학습하지 않은 미래 진도입니다" in p
    assert "진도(예정):" in p
    # 과거를 암시하는 옛 라벨이 남아 있으면 안 됨
    assert "[이번 달 진도 계획]" not in p


def test_2b_system_prompt_forbids_past_tense_for_plan():
    sp = G.SYSTEM_PROMPT
    assert "아직 시작하지 않은 미래 학습입니다" in sp
    assert "반드시 미래형/예정형" in sp
    for banned in ("~를 학습했습니다", "~를 다뤘습니다", "~를 마쳤습니다", "~를 진행했습니다"):
        assert banned in sp, f"금지 예시 누락: {banned}"
    assert "절대 금지" in sp


def test_2c_progress_units_only_appear_under_future_section():
    """진도 단원명이 과거 섹션 아래에 등장하면 안 된다."""
    p = G.format_student_for_prompt(_student())
    future_idx = p.index("[앞으로 진행할 학습 계획")
    for unit in ("이차함수", "다항식", "쎈 3-2", "개념원리 공통수학1"):
        assert unit in p
        for occ in [m.start() for m in re.finditer(re.escape(unit), p)]:
            # 진도 단원은 미래 섹션 이후에만 등장해야 한다
            assert occ > future_idx, f"'{unit}'이 과거 섹션에 노출됨"


# ===================== 3~5. 시험대비 시제 분기 =====================

def test_3_test_prep_done_is_past():
    p = G.format_student_for_prompt(_student(tp_done=True))
    assert "시험대비 완료" in p and "과거형으로 '~했습니다' 사용" in p
    assert "시험대비 예정" not in p


def test_4_test_prep_plan_is_future():
    p = G.format_student_for_prompt(_student(tp_plan=True))
    assert "시험대비 예정" in p and "미래형으로 '~할 계획입니다' 사용" in p
    assert "시험대비 완료 —" not in p


def test_5_both_flags_request_mixed_tense():
    p = G.format_student_for_prompt(_student(tp_plan=True, tp_done=True))
    assert "시험대비 완료 + 예정" in p
    assert "과거형과 미래형 혼합 사용" in p


def test_5b_no_flag_emits_no_test_prep_marker():
    p = G.format_student_for_prompt(_student())
    assert "시험대비" not in p


def test_5c_system_prompt_has_three_test_prep_branches():
    sp = G.SYSTEM_PROMPT
    assert "[시험대비 예정]" in sp and "**미래형**으로 작성" in sp
    assert "[시험대비 완료]" in sp and "**과거형**으로 작성" in sp
    assert "두 플래그 모두 있으면" in sp


# ===================== 6. 과거형/미래형 혼동 방지 지시 =====================

def test_6_prompt_separates_completed_and_planned_writing():
    sp = G.SYSTEM_PROMPT
    assert "지난 기간 학습 분량 언급" in sp and "**과거형**" in sp
    assert "앞으로 진행할 학습 계획" in sp
    assert "절대 \"○○ 단원을 학습했습니다\"처럼 쓰지 말 것" in sp
    assert "어느 섹션에서 온 정보인지 확인하고 시제를 맞추세요" in sp


def test_6b_past_and_future_labels_are_distinct_in_input():
    """입력 데이터에서 과거 섹션과 미래 섹션 라벨이 뚜렷이 구분된다."""
    p = G.format_student_for_prompt(_student())
    assert p.count("앞으로 진행할 학습 계획") == 1
    for sec in PAST_SECTIONS:
        assert sec in p, f"과거 섹션 누락: {sec}"


# ===================== 7. 점수 비공개 유지 =====================

def test_7_scores_never_sent_to_model():
    p = G.format_student_for_prompt(_student())
    for score in ("87", "63", "75"):     # 평가 점수 / 전국평균
        assert score not in p, f"점수 {score}가 프롬프트에 노출됨"


def test_7b_score_privacy_rules_still_in_system_prompt():
    sp = G.SYSTEM_PROMPT
    assert "점수 비공개 규칙" in sp
    assert "학생의 학습지 점수(숫자)를 코멘트에 절대 명시하지 마세요" in sp


# ===================== 8. 미래 재시 예고 금지 유지 =====================

def test_8_pending_retests_not_sent_to_model():
    p = G.format_student_for_prompt(_student())
    assert "재시 예정" not in p
    assert "최종재시차수" not in p


def test_8b_retest_ban_still_in_system_prompt():
    sp = G.SYSTEM_PROMPT
    assert "재시 예고 금지 규칙" in sp
    assert "앞으로의 재시·보충시험을 예고하는 문구를 절대 작성하지 마세요" in sp


# ===================== 9. 제목/Markdown 제거 기능 유지 =====================

def test_9_title_ban_rules_coexist_with_tense_rules():
    sp = G.SYSTEM_PROMPT
    assert "출력 형식" in sp
    assert "Markdown 헤더" in sp
    assert "시제(時制) 구분" in sp          # 두 규칙이 함께 살아 있어야 함


def test_9b_sanitizer_still_strips_titles():
    from comment_sanitizer import sanitize_ai_comment
    body = "지난 기간 학습지 120문항을 풀었습니다. 다음으로는 이차함수를 다룰 예정입니다."
    assert sanitize_ai_comment(f"# 4월 학습 코멘트(홍길동)\n\n{body}", "홍길동", 4) == body


# ===================== 진도 없는 학생 =====================

def test_no_progress_student_has_no_future_section():
    p = G.format_student_for_prompt(_student(progress=False))
    assert "앞으로 진행할 학습 계획" not in p
    assert "[지난 기간 완료한 학습량" in p
