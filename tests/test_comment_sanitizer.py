"""AI 코멘트 제목 혼입 방지 테스트.

가통문 코멘트에는 제목·헤더·학생 이름·월 표시가 들어가면 안 되고 본문만 들어가야 한다.
"""
import openpyxl
import pytest

import render_gatongmun as R
from comment_sanitizer import sanitize_ai_comment, sanitize_student_comment

BODY = "이번 기간 교재 외 학습지 120문항을 풀었습니다. 연산 숙달을 위해 반복 훈련을 진행했습니다."


# ===================== 테스트 13·14: 제목 제거 =====================

@pytest.mark.parametrize("title", [
    "# 3월 학습 코멘트(송지후)",
    "## 3월 학습 코멘트",
    "### 송지후 학습 코멘트",
    "3월 학습 코멘트",
    "학습 코멘트(송지후)",
    "송지후 학생 학습 코멘트",
    "#3월 학습 코멘트(송지후)",
    "[코멘트]",
])
def test_13_title_lines_removed(title):
    out = sanitize_ai_comment(f"{title}\n\n{BODY}", "송지후", 3)
    assert out == BODY
    assert "코멘트" not in out.split("\n")[0] or out == BODY


def test_14_markdown_header_leaves_no_title_text():
    """Markdown 기호만 떼고 제목 문구가 남으면 안 된다."""
    out = sanitize_ai_comment("## 송지후 학습 코멘트\n" + BODY, "송지후", 3)
    assert out == BODY
    assert "학습 코멘트" not in out


# ===================== 테스트 15: 정상 본문은 그대로 =====================

def test_15_clean_body_untouched():
    assert sanitize_ai_comment(BODY, "송지후", 3) == BODY


def test_15b_multi_paragraph_structure_preserved():
    text = f"{BODY}\n\n다음 달에는 이차방정식을 다룰 예정입니다."
    assert sanitize_ai_comment(text, "송지후", 3) == text


# ===================== 테스트 16: 본문 중간 표현은 보존 =====================

def test_16_midtext_month_expression_kept():
    text = f"{BODY} 3월 학습 내용을 바탕으로 보완해 나가겠습니다."
    out = sanitize_ai_comment(text, "송지후", 3)
    assert out == text
    assert "3월 학습 내용" in out


def test_16b_student_name_in_body_not_stripped():
    text = "송지후 학생은 이번 기간 꾸준한 학습 태도를 보였습니다. 앞으로도 지켜보겠습니다."
    out = sanitize_ai_comment(text, "송지후", 3)
    assert out == text, "본문 속 학생 이름을 무리하게 삭제하면 안 된다"


def test_16c_title_like_sentence_not_removed_when_complete():
    text = "3월 학습 코멘트를 참고하여 지도해 주시면 감사하겠습니다."
    out = sanitize_ai_comment(text, "송지후", 3)
    assert out == text


# ===================== 테스트 17: 정제 후 빈 문자열 =====================

def test_17_title_only_becomes_empty():
    assert sanitize_ai_comment("# 3월 학습 코멘트(송지후)", "송지후", 3) == ""
    assert sanitize_ai_comment("   \n\n  ", "송지후", 3) == ""


def test_17b_empty_result_drops_cache_entry_for_regeneration():
    """정제 결과가 비면 ai_comment를 제거해 재생성 대상으로 되돌린다."""
    s = {"name": "송지후", "ai_comment": "## 송지후 학습 코멘트"}
    changed = sanitize_student_comment(s, 3)
    assert changed is True
    assert "ai_comment" not in s


# ===================== 테스트 18: 캐시 정제 =====================

def test_18_cached_dirty_comment_cleaned_in_place():
    s = {"name": "송지후", "ai_comment": f"# 3월 학습 코멘트(송지후)\n\n{BODY}"}
    changed = sanitize_student_comment(s, 3)
    assert changed is True
    assert s["ai_comment"] == BODY


def test_18b_clean_cache_reports_no_change():
    s = {"name": "송지후", "ai_comment": BODY}
    assert sanitize_student_comment(s, 3) is False
    assert s["ai_comment"] == BODY


def test_18c_missing_comment_is_noop():
    s = {"name": "송지후"}
    assert sanitize_student_comment(s, 3) is False


# ===================== 테스트 19: 새 응답 저장 직전 정제 =====================

def test_19_generate_comment_sanitizes_response():
    import generate_comments as G

    class _Resp:
        content = [
            type("Thinking", (), {"type": "thinking"})(),
            type("Text", (), {"type": "text", "text": "# 3월 학습 코멘트(송지후)"})(),
            type("Text", (), {"type": "text", "text": BODY})(),
        ]
        usage = None

    class _Client:
        class messages:
            @staticmethod
            def create(**kw):
                assert kw["model"] == "claude-sonnet-5-5"
                assert kw["thinking"] == {"type": "between_tools"}
                return _Resp()

    out, _ = G.generate_comment(_Client(), {"name": "송지후", "code": "중3S4",
                                            "school_level": "중학교", "grade": "3"}, 3)
    assert out == BODY


def test_19b_title_only_response_raises():
    import generate_comments as G

    class _Resp:
        content = [type("Text", (), {"type": "text", "text": "# 3월 학습 코멘트(송지후)"})()]
        usage = None

    class _Client:
        class messages:
            @staticmethod
            def create(**kw):
                return _Resp()

    with pytest.raises(ValueError):
        G.generate_comment(_Client(), {"name": "송지후", "code": "중3S4",
                                       "school_level": "중학교", "grade": "3"}, 3)


# ===================== 테스트 20: 렌더러 최종 방어선 =====================

def test_20_renderer_strips_title_as_last_defense():
    student = {
        "code": "중3S4", "name": "송지후", "school_level": "중학교", "grade": "3",
        "progress": {"month": 4, "roles": [
            {"role": "본행", "role_index": 1, "교재": "쎈", "주차별": {1: "1. 삼각비"}}]},
        "progress_source": "self",
        "weekly_evals": [], "unit_evals": [], "analytics": {}, "pending_retests": [],
        "test_prep_plan": False, "test_prep_done": False,
        "warnings": [], "dev_warnings": [],
        "has_evaluations": False, "has_progress": True,
        "ai_comment": f"# 3월 학습 코멘트(송지후)\n\n{BODY}",
        # 코멘트 영역이 그려지려면 완료 문항 100개 초과 + 생성 성공 상태여야 한다
        "all_activities": [{"단원명": "삼각비", "재시차수": 0, "점수": 80,
                            "문항수": 150, "난이도": 2}],
        "ai_comment_status": "generated",
    }
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    R.render_student_sheet(wb, student, 2026, 4, notice_text="● 공지")
    texts = [c.value for row in wb.worksheets[0].iter_rows() for c in row
             if isinstance(c.value, str)]
    blob = "\n".join(texts)
    assert "학습 코멘트" not in blob, "렌더러 최종 방어선에서 제목이 걸러지지 않았다"
    assert BODY.split(".")[0] in blob
