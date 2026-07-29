"""AI 코멘트 데이터 사용 범위 회귀 테스트.

정책:
    매쓰플랫 완료 데이터 → AI 학습 코멘트
    진도계획표 예정 데이터 → 가통문 수업계획 표 (AI 입력 전달 금지)
"""
import openpyxl
import pytest

import generate_comments as G
import render_gatongmun as R


def _record(*, with_progress=True, with_completed=True, tp_plan=False, tp_done=False,
            questions=150):
    """questions: 완료 문항 수 (기본 150 = AI 코멘트 생성 대상)."""
    r = {
        "code": "중1A", "name": "홍길동", "school_level": "중학교", "grade": "1",
        "progress_source": "self",
        "test_prep_plan": tp_plan, "test_prep_done": tp_done,
        "weekly_evals": [], "unit_evals": [],
        "analytics": {}, "pending_retests": [],
        "warnings": [], "dev_warnings": [],
        "has_evaluations": with_completed, "has_progress": with_progress,
        "completed_question_count": questions if with_completed else 0,
    }
    if with_completed:
        r["all_activities"] = [
            {"단원명": "중1 방정식", "재시차수": 0, "점수": 88,
             "문항수": questions, "난이도": 2},
        ]
        r["weekly_evals"] = [{"단원명": "중1 방정식", "재시차수": 0, "점수": 88,
                              "주차": 1, "전국평균": 75}]
        r["analytics"] = {
            "total_count": 4, "total_problems": 90,
            "by_difficulty": {"2": {"label": "기본", "count": 4,
                                    "avg_score": 88, "total_problems": 90,
                                    "unit_count": 1}},
            "strengths": [{"단원": "중1 방정식", "avg_score": 88, "count": 1}],
            "weaknesses": [],
        }
    if with_progress:
        r["progress"] = {"month": 4, "roles": [
            {"role": "본행", "role_index": 1, "교재": "공통수학2 개념원리",
             "주차별": {1: "공통수학2 행렬", 2: "3단원 여러 가지 방정식"}},
            {"role": "선행", "role_index": 1, "교재": "쎈 공통수학2",
             "주차별": {1: "행렬의 곱셈"}},
        ]}
    return r


# ===================== 테스트 1 — 미래 진도 데이터 전달 금지 =====================

def test_1_future_progress_not_in_prompt_but_completed_is():
    p = G.format_student_for_prompt(_record())
    assert "중1 방정식" in p, "완료 학습이 프롬프트에서 빠졌다"
    assert "공통수학2 행렬" not in p, "미래 진도가 프롬프트에 노출됐다"
    assert "공통수학2 개념원리" not in p
    assert "3단원 여러 가지 방정식" not in p


def test_1b_context_builder_drops_progress_fields():
    ctx = G.build_completed_learning_context(_record())
    for banned in ("progress", "progress_items", "test_prep_plan"):
        assert banned not in ctx, f"{banned}가 AI 컨텍스트에 포함됨"
    for kept in ("weekly_evals", "unit_evals", "analytics", "test_prep_done"):
        assert kept in ctx


# ===================== 테스트 2 — 본행·선행 계획 전달 금지 =====================

def test_2_main_and_ahead_plan_excluded_from_prompt():
    p = G.format_student_for_prompt(_record())
    assert "본행" not in p
    assert "선행 " not in p            # "선행·단원 평가" 라벨과 구분
    assert "쎈 공통수학2" not in p
    assert "행렬의 곱셈" not in p
    assert "주차별" not in p


# ===================== 테스트 3·4 — 시험대비 완료/예정 =====================

def test_3_test_prep_done_allowed():
    p = G.format_student_for_prompt(_record(tp_done=True))
    assert "[완료된 시험대비 활동" in p
    assert G.build_completed_learning_context(_record(tp_done=True))["test_prep_done"] is True


def test_4_test_prep_plan_forbidden():
    p = G.format_student_for_prompt(_record(tp_plan=True))
    assert "시험대비" not in p
    ctx = G.build_completed_learning_context(_record(tp_plan=True))
    assert "test_prep_plan" not in ctx
    assert ctx["test_prep_done"] is False


# ===================== 테스트 5 — 진도계획표 렌더링 유지 =====================

def test_5_progress_still_rendered_in_schedule_table():
    """AI 프롬프트에선 빠지지만 가통문 수업계획 표에는 그대로 나와야 한다."""
    rec = _record()
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    R.render_student_sheet(wb, rec, 2026, 4, notice_text="● 공지")
    texts = [c.value for row in wb.worksheets[0].iter_rows() for c in row
             if isinstance(c.value, str) and c.value.strip()]

    assert "본행" in texts and "선행" in texts
    assert "공통수학2 개념원리" in texts
    assert "쎈 공통수학2" in texts
    assert "공통수학2 행렬" in texts
    assert "3단원 여러 가지 방정식" in texts
    assert "행렬의 곱셈" in texts

    # 같은 데이터가 AI 프롬프트에는 없어야 함 (역할 분리 확인)
    p = G.format_student_for_prompt(rec)
    assert "공통수학2 개념원리" not in p


# ===================== 테스트 6·7·8 — 캐시 정책 버전 =====================

def test_6_cache_without_policy_version_is_regenerated():
    rec = _record()
    rec["ai_comment"] = "예전 정책으로 만든 코멘트입니다."
    assert G.needs_comment_regeneration(rec) is True


def test_7_cache_with_old_policy_version_is_regenerated():
    rec = _record()
    rec["ai_comment"] = "예전 정책 코멘트입니다."
    rec["ai_comment_policy_version"] = "some-older-policy-v0"
    assert G.needs_comment_regeneration(rec) is True


def test_8_cache_with_current_policy_version_is_reused():
    rec = _record()
    rec["ai_comment"] = "현재 정책 코멘트입니다."
    rec["ai_comment_status"] = G.STATUS_GENERATED
    rec["ai_comment_policy_version"] = G.AI_COMMENT_POLICY_VERSION
    assert G.needs_comment_regeneration(rec) is False
    # force가 걸리면 그래도 재생성
    assert G.needs_comment_regeneration(rec, force=True) is True


def test_8b_missing_comment_always_regenerated():
    rec = _record()
    rec["ai_comment_policy_version"] = G.AI_COMMENT_POLICY_VERSION
    assert G.needs_comment_regeneration(rec) is True


def test_8c_policy_version_value():
    assert G.AI_COMMENT_POLICY_VERSION == "completed-learning-min-101-questions-v1"


# ===================== 테스트 9 — 미래 진도만 있는 학생 =====================

def test_9_progress_only_student_gets_no_comment():
    """완료 학습이 없으면 기본 문구도 넣지 않고 코멘트를 비운다."""
    rec = _record(with_completed=False)
    assert G.calculate_completed_question_count(rec) == 0
    assert G.is_ai_comment_eligible(rec) is False

    G.mark_below_threshold(rec)
    assert rec["ai_comment"] == ""
    assert rec["ai_comment_status"] == "below_question_threshold"
    assert not hasattr(G, "NO_DATA_COMMENT"), "기본 안내 문구는 제거되어야 한다"


def test_9b_progress_only_prompt_has_no_achievement_data():
    """완료 학습이 없으면 프롬프트에 성취 근거 자체가 없어야 한다."""
    p = G.format_student_for_prompt(_record(with_completed=False))
    assert "지난 기간 완료한 학습지" not in p
    assert "실제 평가에서 확인된 강점" not in p
    assert "공통수학2 행렬" not in p


def test_9c_student_with_completed_data_is_eligible():
    assert G.is_ai_comment_eligible(_record()) is True


# ===================== 테스트 10 — 과거·미래에 같은 단원 =====================

def test_10_shared_unit_allowed_from_completed_side():
    """완료 학습에도 미래 진도에도 '방정식'이 있으면, 완료 근거로는 언급 가능."""
    rec = _record()
    rec["progress"]["roles"][0]["주차별"] = {1: "중1 방정식"}   # 미래에도 동일 단원

    p = G.format_student_for_prompt(rec)
    assert "중1 방정식" in p, "완료 기록의 단원까지 사라지면 안 된다"

    # 누출 탐지에서도 '완료에도 있는' 단원은 경고 대상이 아니다
    leaks = G.find_future_progress_leaks(rec, "중1 방정식 단원에서 우수한 성취를 보였습니다.")
    assert "중1 방정식" not in leaks


# ===================== 미래 진도 누출 탐지 =====================

def test_leak_detection_flags_future_only_textbook():
    rec = _record()
    comment = "지난 기간 성실히 학습했습니다. 다음 달에는 공통수학2 개념원리로 진행하겠습니다."
    leaks = G.find_future_progress_leaks(rec, comment)
    assert "공통수학2 개념원리" in leaks


def test_leak_detection_ignores_generic_words():
    """'수학', '방정식' 같은 일반 단어만으로는 경고하지 않는다."""
    rec = _record(with_progress=True)
    rec["progress"]["roles"] = [
        {"role": "본행", "role_index": 1, "교재": "수학", "주차별": {1: "함수"}},
    ]
    leaks = G.find_future_progress_leaks(rec, "수학 학습에 성실히 참여했고 함수를 다뤘습니다.")
    assert leaks == []


def test_leak_detection_clean_comment_has_no_hits():
    rec = _record()
    clean = ("지난 기간 교재 외 학습지 90문항을 풀었습니다. "
             "중1 방정식 단원에서 우수한 성취를 보였습니다. "
             "부족한 부분을 차근차근 보완하며 지도하겠습니다.")
    assert G.find_future_progress_leaks(rec, clean) == []


def test_leak_detection_is_warning_only():
    """탐지는 경고용 — 코멘트를 자동으로 바꾸지 않는다."""
    rec = _record()
    comment = "다음 달에는 공통수학2 개념원리로 진행하겠습니다."
    before = comment
    G.find_future_progress_leaks(rec, comment)
    assert comment == before
