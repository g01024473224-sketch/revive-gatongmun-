"""완료 문항 수 기준 AI 코멘트 생성·표시 회귀 테스트.

정책:
    완료 문항 100개 이하 → AI 호출 없음 + 가통문 코멘트 영역 전체 숨김
    완료 문항 101개 이상 → AI 코멘트 생성 + 영역 표시
"""
import openpyxl
import pytest

import generate_comments as G
import merge_student_data as M
import render_gatongmun as R


def _act(n, *, score=80, retry=0, unit="방정식"):
    return {"단원명": unit, "재시차수": retry, "점수": score,
            "문항수": n, "난이도": 2, "태그": "기본"}


def _rec(activities, *, comment=None, status=None, version=None, progress=True):
    r = {
        "code": "중1A", "name": "홍길동", "school_level": "중학교", "grade": "1",
        "progress_source": "self",
        "all_activities": list(activities),
        "weekly_evals": [], "unit_evals": [],
        "analytics": {"total_count": len(activities),
                      # 비정상 문항수 값도 섞이므로 안전 집계 함수를 그대로 사용
                      "total_problems": sum(M._valid_question_count(a) for a in activities),
                      "by_difficulty": {}, "strengths": [], "weaknesses": []},
        "pending_retests": [], "test_prep_plan": False, "test_prep_done": False,
        "warnings": [], "dev_warnings": [],
        "has_evaluations": bool(activities), "has_progress": progress,
    }
    if progress:
        r["progress"] = {"month": 4, "roles": [
            {"role": "본행", "role_index": 1, "교재": "공통수학2 개념원리",
             "주차별": {1: "공통수학2 행렬"}},
            {"role": "선행", "role_index": 1, "교재": "쎈 공통수학2",
             "주차별": {1: "행렬의 곱셈"}},
        ]}
    if comment is not None:
        r["ai_comment"] = comment
    if status is not None:
        r["ai_comment_status"] = status
    if version is not None:
        r["ai_comment_policy_version"] = version
    return r


# ===================== 경계값 (테스트 1~5) =====================

@pytest.mark.parametrize("n,eligible", [
    (0, False), (50, False), (99, False), (100, False), (101, True), (150, True),
])
def test_boundary_eligibility(n, eligible):
    rec = _rec([_act(n)] if n else [])
    assert M.calculate_completed_question_count(rec) == n
    assert G.is_ai_comment_eligible(rec) is eligible


@pytest.mark.parametrize("n", [0, 99, 100])
def test_below_threshold_never_calls_api(n):
    """100개 이하는 캐시가 있든 없든 재생성(=API 호출) 대상이 아니다."""
    rec = _rec([_act(n)] if n else [],
               comment="예전 코멘트", status="generated",
               version="some-old-version")
    assert G.needs_comment_regeneration(rec) is False
    assert G.needs_comment_regeneration(rec, force=True) is False


@pytest.mark.parametrize("n", [101, 150])
def test_above_threshold_is_api_target(n):
    rec = _rec([_act(n)])
    assert G.needs_comment_regeneration(rec) is True


def test_threshold_constant():
    assert M.COMMENT_QUESTION_THRESHOLD == 100
    assert G.COMMENT_QUESTION_THRESHOLD == 100


# ===================== 문항 수 집계 (테스트 6~11) =====================

def test_6_sums_across_activities():
    rec = _rec([_act(30), _act(40), _act(31)])
    assert M.calculate_completed_question_count(rec) == 101
    assert G.is_ai_comment_eligible(rec) is True


def test_7_invalid_records_excluded():
    rec = _rec([
        _act(50),
        _act(60, score=None),      # 점수 없음 → 제외
        _act(0),                   # 문항수 0 → 제외
    ])
    assert M.calculate_completed_question_count(rec) == 50


def test_8_retakes_counted_as_real_work():
    """원본 20 + 재시 20 = 실제로 40문제를 푼 것으로 계산."""
    rec = _rec([_act(20, retry=0), _act(20, retry=1)])
    assert M.calculate_completed_question_count(rec) == 40


def test_9_no_double_count_with_eval_lists():
    """all_activities 가 단일 원천 — weekly/unit에 같은 평가가 있어도 중복 계산 안 함."""
    a = _act(120, unit="삼각비")
    rec = _rec([a])
    rec["weekly_evals"] = [dict(a)]      # 같은 평가가 목록에도 존재
    rec["unit_evals"] = [dict(a)]
    assert M.calculate_completed_question_count(rec) == 120


def test_10_string_question_count():
    rec = _rec([{"단원명": "A", "재시차수": 0, "점수": 80, "문항수": "20"},
                {"단원명": "B", "재시차수": 0, "점수": 80, "문항수": "81"}])
    assert M.calculate_completed_question_count(rec) == 101


@pytest.mark.parametrize("bad", [None, "-", "", "abc", -5, -1])
def test_11_invalid_question_values_treated_as_zero(bad):
    rec = _rec([{"단원명": "A", "재시차수": 0, "점수": 80, "문항수": bad},
                _act(10)])
    assert M.calculate_completed_question_count(rec) == 10


def test_fallback_when_all_activities_missing():
    """구형 record: all_activities 없으면 저장된 카운트 → 평가 목록 순으로 fallback."""
    rec = _rec([])
    rec.pop("all_activities")
    rec["completed_question_count"] = 130
    assert M.calculate_completed_question_count(rec) == 130

    rec2 = _rec([])
    rec2.pop("all_activities")
    rec2["weekly_evals"] = [_act(60)]
    rec2["unit_evals"] = [_act(45)]
    assert M.calculate_completed_question_count(rec2) == 105


# ===================== 렌더링 (테스트 12~15) =====================

FORBIDDEN = ("학습 코멘트", "AI 코멘트", "선생님의 분석",
             "채점된 학습지와 평가 자료가 충분하지 않아")


def _render(rec):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    R.render_student_sheet(wb, rec, 2026, 4, notice_text="● 공지")
    return wb.worksheets[0]


def _texts(ws):
    return [c.value for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.strip()]


def test_12_below_threshold_has_no_comment_section():
    rec = _rec([_act(100)], comment="", status="below_question_threshold")
    ws = _render(rec)
    blob = "\n".join(_texts(ws))
    for bad in FORBIDDEN:
        assert bad not in blob, f"코멘트 흔적이 남음: {bad}"


def test_12b_below_threshold_leaves_no_empty_merged_box():
    """빈 코멘트 박스(큰 병합 셀 + 큰 행 높이)가 남지 않아야 한다."""
    low = _render(_rec([_act(100)], comment="", status="below_question_threshold"))
    high = _render(_rec([_act(150)], comment="본문입니다.", status="generated"))

    # 코멘트 섹션만큼 병합 셀과 행 수가 줄어야 함
    assert len(low.merged_cells.ranges) < len(high.merged_cells.ranges)
    assert low.max_row < high.max_row
    # 코멘트 본문 전용 큰 행 높이가 남아 있으면 안 됨
    tall = [r for r, d in low.row_dimensions.items()
            if d.height and d.height >= R.ROW_H_COMMENT_BODY]
    assert not tall, f"빈 코멘트 행 높이가 남음: {tall}"


def test_13_above_threshold_keeps_comment_design():
    rec = _rec([_act(150)], comment="지난 기간 성실히 학습했습니다.", status="generated")
    blob = "\n".join(_texts(_render(rec)))
    assert "이번 달 선생님의 분석 및 코멘트" in blob
    assert "지난 기간 성실히 학습했습니다." in blob


def test_14_layout_a_below_threshold_keeps_a4_one_page():
    """레이아웃 A(평가 있음) + 코멘트 없음."""
    rec = _rec([_act(80)], comment="", status="below_question_threshold")
    rec["weekly_evals"] = [{"단원명": "삼각비", "재시차수": 0, "점수": 80,
                            "주차": 1, "전국평균": 75}]
    rec["has_evaluations"] = True
    ws = _render(rec)
    blob = "\n".join(_texts(ws))

    assert "주간" in blob                      # 평가표는 유지
    for bad in FORBIDDEN:
        assert bad not in blob
    assert ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 1
    assert ws.sheet_properties.pageSetUpPr.fitToPage is True


def test_15_layout_b_below_threshold_keeps_schedule_and_calendar():
    """레이아웃 B(평가 없음) + 코멘트 없음 — 수업계획·달력은 유지."""
    rec = _rec([], comment="", status="below_question_threshold")
    rec["has_evaluations"] = False
    ws = _render(rec)
    blob = "\n".join(_texts(ws))

    assert "4월 수업 계획" in blob
    assert "공통수학2 개념원리" in blob        # 진도계획표 내용은 그대로
    assert "2026년 4월" in blob                # 달력
    for bad in FORBIDDEN:
        assert bad not in blob
    assert ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 1


# ===================== 캐시 (테스트 16~18) =====================

def test_16_old_cache_with_low_count_is_cleared_not_regenerated():
    rec = _rec([_act(80)],
               comment="이번 기간에는 채점된 학습지와 평가 자료가 충분하지 않아...",
               status="generated", version="completed-learning-only-v1")
    assert G.needs_comment_regeneration(rec) is False   # API 재호출 안 함

    G.mark_below_threshold(rec)
    assert rec["ai_comment"] == ""
    assert rec["ai_comment_status"] == "below_question_threshold"
    assert rec["ai_comment_policy_version"] == G.AI_COMMENT_POLICY_VERSION
    assert R.should_render_ai_comment(rec) is False


def test_17_old_version_cache_with_high_count_regenerates():
    rec = _rec([_act(150)], comment="구버전 코멘트", status="generated",
               version="completed-learning-only-v1")
    assert G.needs_comment_regeneration(rec) is True


def test_18_current_version_cache_with_high_count_reused():
    rec = _rec([_act(150)], comment="현재 정책 코멘트", status="generated",
               version=G.AI_COMMENT_POLICY_VERSION)
    assert G.needs_comment_regeneration(rec) is False
    assert R.should_render_ai_comment(rec) is True


# ===================== 실패 상태 구분 (테스트 6번 요구) =====================

def test_failed_status_is_distinct_from_below_threshold():
    failed = _rec([_act(150)], comment="", status=G.STATUS_FAILED,
                  version=G.AI_COMMENT_POLICY_VERSION)
    below = _rec([_act(50)], comment="", status=G.STATUS_BELOW_THRESHOLD,
                 version=G.AI_COMMENT_POLICY_VERSION)

    assert failed["ai_comment_status"] != below["ai_comment_status"]
    # 실패 학생은 여전히 생성 대상 (재시도 필요)
    assert G.needs_comment_regeneration(failed) is True
    # 미달 학생은 생성 대상 아님 (정상)
    assert G.needs_comment_regeneration(below) is False
    # 둘 다 코멘트 영역은 그리지 않음
    assert R.should_render_ai_comment(failed) is False
    assert R.should_render_ai_comment(below) is False


def test_status_constants():
    assert G.STATUS_GENERATED == "generated"
    assert G.STATUS_BELOW_THRESHOLD == "below_question_threshold"
    assert G.STATUS_FAILED == "failed"


# ===================== 데이터 범위 회귀 (테스트 19~21) =====================

def test_19_future_progress_still_excluded_from_prompt_when_eligible():
    rec = _rec([_act(150)])
    p = G.format_student_for_prompt(rec)
    assert "공통수학2 개념원리" not in p
    assert "공통수학2 행렬" not in p
    assert "쎈 공통수학2" not in p


def test_20_future_progress_still_rendered_when_below_threshold():
    rec = _rec([_act(50)], comment="", status="below_question_threshold")
    blob = "\n".join(_texts(_render(rec)))
    assert "공통수학2 개념원리" in blob
    assert "공통수학2 행렬" in blob
    assert "쎈 공통수학2" in blob


def test_21_sanitizer_still_applied_for_eligible_student():
    body = "지난 기간 학습지를 꾸준히 풀었습니다."
    rec = _rec([_act(150)],
               comment=f"# 4월 학습 코멘트(홍길동)\n\n{body}", status="generated")
    blob = "\n".join(_texts(_render(rec)))
    assert "학습 코멘트(홍길동)" not in blob
    assert body in blob


# ===================== 세 단계가 같은 기준을 쓰는지 =====================

@pytest.mark.parametrize("n", [0, 100, 101, 300])
def test_all_three_stages_agree(n):
    rec = _rec([_act(n)] if n else [], comment="본문", status="generated",
               version=G.AI_COMMENT_POLICY_VERSION)
    eligible = n > 100
    assert G.is_ai_comment_eligible(rec) is eligible          # ① API 호출 판정
    assert (G.needs_comment_regeneration(rec, force=True) is eligible)  # ② 캐시 판정
    assert R.should_render_ai_comment(rec) is eligible        # ③ 렌더링 판정
