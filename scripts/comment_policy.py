"""AI 코멘트 생성·표시 정책 (공통 소유 모듈).

★ 이 모듈은 **다른 프로젝트 모듈을 import 하지 않는다.**
  app.py / merge_student_data.py / generate_comments.py / render_gatongmun.py 가
  모두 여기서 같은 기준을 가져다 쓰므로, 순환 import가 생길 수 없는 최하위 모듈로 둔다.

정책:
    완료 문항 100개 이하 → AI 코멘트 생성 안 함 + 가통문 코멘트 영역 전체 숨김
    완료 문항 101개 이상 → AI 코멘트 생성 + 영역 표시
"""

from __future__ import annotations

# 완료 문항 수가 이 값을 **초과**해야 AI 코멘트를 만든다.
COMMENT_QUESTION_THRESHOLD = 100

# AI 코멘트 데이터 정책 버전.
# 정책이 바뀌면 이 값을 올린다 → 이전 정책으로 만든 캐시 코멘트는 자동 무효화된다.
#   completed-learning-only-v1              : 매쓰플랫 '완료' 데이터만 사용
#   completed-learning-min-101-questions-v1 : + 완료 문항 100개 초과 학생만 생성
AI_COMMENT_POLICY_VERSION = "completed-learning-min-101-questions-v1"

# 코멘트 상태 (정상 미표시 / 오류를 구분하기 위함)
STATUS_GENERATED = "generated"                       # 생성 성공 → 코멘트 영역 표시
STATUS_BELOW_THRESHOLD = "below_question_threshold"  # 100문항 이하 → 정상 미표시
STATUS_FAILED = "failed"                             # 생성 대상인데 실패 → 오류


def valid_question_count(activity: dict) -> int:
    """활동 1건의 유효 채점 문항 수. 무효(점수 없음·문항수 0/음수/비정상)면 0."""
    if activity.get("점수") is None:
        return 0
    raw = activity.get("문항수", 0)
    try:
        n = int(raw or 0)
    except (TypeError, ValueError):
        return 0
    return n if n > 0 else 0


def calculate_completed_question_count(record: dict) -> int:
    """학생이 **실제로 풀고 채점된** 문항 수 합계.

    원천은 all_activities 하나만 쓴다. weekly_evals/unit_evals는 all_activities의
    부분집합이라 함께 더하면 같은 평가가 중복 계산된다.
    재시(재시차수 >= 1)도 실제로 다시 푼 학습량이므로 포함한다.

    구형 record 호환:
      1) all_activities 가 있으면 그것으로 계산 (권장 경로)
      2) 병합 단계에서 저장해 둔 completed_question_count 사용
      3) 둘 다 없으면 weekly+unit 평가로 fallback (중복 없는 서로 다른 목록)
    """
    acts = record.get("all_activities")
    if acts:
        return sum(valid_question_count(a) for a in acts)

    stored = record.get("completed_question_count")
    if isinstance(stored, int) and stored >= 0:
        return stored

    return sum(
        valid_question_count(e)
        for e in list(record.get("weekly_evals") or []) + list(record.get("unit_evals") or [])
    )


def is_ai_comment_eligible(record: dict) -> bool:
    """AI 코멘트 생성·표시 대상인지 (완료 문항 100개 초과).

    ★ API 호출 여부 / 캐시 재사용 여부 / Excel 코멘트 영역 표시 여부
      세 단계가 모두 이 함수 하나를 기준으로 판단한다.
    """
    return calculate_completed_question_count(record) > COMMENT_QUESTION_THRESHOLD


def should_render_ai_comment(record: dict) -> bool:
    """가통문에 AI 코멘트 섹션을 그릴지 판정.

    완료 문항이 100개 이하면 제목·본문·테두리·병합셀을 **아예 만들지 않는다.**
    구형 레코드(status 없음) 호환: 상태 필드가 없으면 문항 수와 본문 유무로만 판단한다.
    """
    if not str(record.get("ai_comment") or "").strip():
        return False
    status = record.get("ai_comment_status")
    if status is not None and status != STATUS_GENERATED:
        return False
    return is_ai_comment_eligible(record)
