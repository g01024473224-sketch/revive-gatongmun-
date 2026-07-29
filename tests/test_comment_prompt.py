"""AI 코멘트 프롬프트 규칙 테스트 (실 API 호출 없음).

정책: AI 코멘트는 **학생이 실제로 완료한 학습·평가만** 근거로 작성한다.
진도계획표에서 온 예정 데이터(교재·단원·주차별 진도·시험대비 계획)는
AI 입력에 전달하지 않고 가통문의 '수업 계획' 표에만 표시한다.
"""
import pytest

import generate_comments as G

COMPLETED_SECTIONS = (
    "지난 기간 완료한 학습지",
    "지난 기간 난이도별 학습 분포",
    "실제 평가에서 확인된 강점",
    "실제 평가에서 확인된 보완 영역",
    "지난 기간 실제 평가 결과 — 주간 평가",
    "지난 기간 실제 평가 결과 — 선행·단원 평가",
)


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


# ===================== 완료 학습 데이터는 과거형으로 전달 =====================

def test_completed_sections_present_and_marked_past():
    p = G.format_student_for_prompt(_student())
    for sec in COMPLETED_SECTIONS:
        assert sec in p, f"완료 데이터 섹션 누락: {sec}"
    assert "이미 끝난 활동, 반드시 과거형으로 표현" in p
    assert "이미 본 평가" in p


def test_prompt_declares_data_source_up_front():
    """프롬프트 첫머리에 '이미 완료한 기록'임을 명시한다."""
    p = G.format_student_for_prompt(_student())
    assert p.startswith("아래 자료는 학생이 **이미 완료한** 매쓰플랫 학습 및 평가 기록입니다.")
    assert "이 자료에 없는 교재, 단원, 향후 계획을 추측하거나 추가하지 마세요." in p


def test_system_prompt_declares_past_tense_rule():
    sp = G.SYSTEM_PROMPT
    assert "[★ 시제 규칙 ★]" in sp
    assert "전부 이미 끝난 과거 학습" in sp
    assert "반드시 과거형으로 서술하세요" in sp


# ===================== 미래 진도는 전달·작성 금지 =====================

def test_no_future_section_in_prompt():
    p = G.format_student_for_prompt(_student())
    assert "앞으로 진행할 학습 계획" not in p
    assert "진도(예정)" not in p


def test_system_prompt_declares_data_scope_rule():
    sp = G.SYSTEM_PROMPT
    assert "[★★★ 데이터 사용 범위 — 가장 중요한 규칙 ★★★]" in sp
    assert "실제로 완료한 학습과 평가만을" in sp
    assert "앞으로 배울 교재, 다음 달 진도, 본행·선행 계획, 예정 단원, 향후 시험대비 계획은" in sp
    assert "입력 데이터에 향후 진도 정보가 포함되어 있더라도 이를 언급하거나 추측하지 않습니다." in sp


def test_system_prompt_no_longer_asks_for_future_plan():
    """향후 진도를 미래형으로 쓰라는 옛 지시가 남아 있으면 안 된다."""
    sp = G.SYSTEM_PROMPT
    assert "미래형/예정형" not in sp
    assert "다음으로는 ○○ 단원을 다룰 예정이며" not in sp
    assert "[시험대비 예정]" not in sp


def test_generic_closing_allowed():
    sp = G.SYSTEM_PROMPT
    assert "부족한 부분을 차근차근 보완하며 안정적인 성취를 이어갈 수 있도록 지도하겠습니다" in sp
    assert "일반적인 지도 방향" in sp


# ===================== 시험대비: 완료만 전달 =====================

def test_test_prep_done_included_as_past():
    p = G.format_student_for_prompt(_student(tp_done=True))
    assert "[완료된 시험대비 활동" in p
    assert "과거형으로 언급" in p


def test_test_prep_plan_excluded():
    p = G.format_student_for_prompt(_student(tp_plan=True))
    assert "시험대비" not in p, "예정 시험대비가 프롬프트에 노출됨"


def test_both_flags_only_done_is_sent():
    p = G.format_student_for_prompt(_student(tp_plan=True, tp_done=True))
    assert "[완료된 시험대비 활동" in p
    assert "예정" not in p


def test_no_flag_emits_no_test_prep_marker():
    p = G.format_student_for_prompt(_student())
    assert "시험대비" not in p


def test_system_prompt_has_only_completed_test_prep_branch():
    sp = G.SYSTEM_PROMPT
    assert "[완료된 시험대비 활동]" in sp
    assert "앞으로의 시험 계획은 쓰지 않습니다" in sp


# ===================== 점수 비공개 유지 =====================

def test_scores_never_sent_to_model():
    p = G.format_student_for_prompt(_student())
    for score in ("87", "63", "75"):
        assert score not in p, f"점수 {score}가 프롬프트에 노출됨"


def test_score_privacy_rules_still_in_system_prompt():
    sp = G.SYSTEM_PROMPT
    assert "점수 비공개 규칙" in sp
    assert "학생의 학습지 점수(숫자)를 코멘트에 절대 명시하지 마세요" in sp


# ===================== 미래 재시 예고 금지 유지 =====================

def test_pending_retests_not_sent_to_model():
    p = G.format_student_for_prompt(_student())
    assert "재시 예정" not in p
    assert "최종재시차수" not in p


def test_retest_ban_still_in_system_prompt():
    sp = G.SYSTEM_PROMPT
    assert "재시 예고 금지 규칙" in sp
    assert "앞으로의 재시·보충시험을 예고하는 문구를 절대 작성하지 마세요" in sp


# ===================== 제목/Markdown 제거 기능 유지 =====================

def test_title_ban_rules_coexist_with_data_scope_rules():
    sp = G.SYSTEM_PROMPT
    assert "출력 형식" in sp
    assert "Markdown 헤더" in sp
    assert "데이터 사용 범위" in sp


def test_sanitizer_still_strips_titles():
    from comment_sanitizer import sanitize_ai_comment
    body = "지난 기간 학습지 120문항을 풀었습니다. 삼각비 단원에서 우수한 성취를 보였습니다."
    assert sanitize_ai_comment(f"# 4월 학습 코멘트(홍길동)\n\n{body}", "홍길동", 4) == body


# ===================== 진도 없는 학생 =====================

def test_student_without_progress_still_gets_completed_sections():
    p = G.format_student_for_prompt(_student(progress=False))
    assert "앞으로 진행할 학습 계획" not in p
    assert "[지난 기간 완료한 학습지" in p
