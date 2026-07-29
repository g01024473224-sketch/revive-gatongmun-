"""
학생별 AI 맞춤 코멘트 생성기

- 입력: merged_YYYY_MM.json
- 출력: merged_YYYY_MM.json (ai_comment 필드 추가)

특징:
- Claude Sonnet 4.6 사용 (가성비 우수)
- Prompt caching으로 시스템 프롬프트 재사용 (비용 90% 절감)
- 재시 이력, 점수, 진도 정보를 종합한 3~4문장 코멘트
"""

from __future__ import annotations

import json
import os
import sys
import time
from pathlib import Path

from anthropic import Anthropic
from dotenv import load_dotenv

sys.path.insert(0, str(Path(__file__).parent))
from comment_sanitizer import sanitize_ai_comment, sanitize_student_comment

BASE = Path(__file__).parent.parent
load_dotenv(BASE / ".env")

MODEL = "claude-sonnet-4-5-20250929"  # 가성비 우수한 Sonnet 최신
MAX_TOKENS = 700

# AI 코멘트 데이터 정책 버전.
# 정책이 바뀌면 이 값을 올린다 → 이전 정책으로 만든 캐시 코멘트는 자동 무효화된다.
#   completed-learning-only-v1        : 매쓰플랫 '완료' 데이터만 사용
#   completed-learning-min-101-questions-v1 : + 완료 문항 100개 초과 학생만 생성
AI_COMMENT_POLICY_VERSION = "completed-learning-min-101-questions-v1"

# 코멘트 상태 (정상 미표시 / 오류를 구분하기 위함)
STATUS_GENERATED = "generated"                    # 생성 성공 → 코멘트 영역 표시
STATUS_BELOW_THRESHOLD = "below_question_threshold"  # 100문항 이하 → 정상 미표시
STATUS_FAILED = "failed"                          # 생성 대상인데 실패 → 오류

# 문항 수 기준 판정은 merge_student_data 의 공통 함수를 그대로 쓴다.
# (API 호출 / 캐시 재사용 / Excel 표시 세 단계가 같은 기준을 쓰도록)
from merge_student_data import (  # noqa: E402
    COMMENT_QUESTION_THRESHOLD,
    calculate_completed_question_count,
    is_ai_comment_eligible,
)


def build_completed_learning_context(record: dict) -> dict:
    """AI에 전달할 **완료된 학습 데이터만** 추려낸다.

    ★ 진도계획표에서 온 예정 데이터(progress / test_prep_plan 등)는 절대 포함하지 않는다.
      가통문의 수업계획 표에는 그대로 쓰이지만, AI 코멘트의 근거로는 쓰지 않는다.
    """
    return {
        "code": record.get("code", ""),
        "name": record.get("name", ""),
        "school_level": record.get("school_level", ""),
        "grade": record.get("grade", ""),
        "weekly_evals": record.get("weekly_evals") or [],
        "unit_evals": record.get("unit_evals") or [],
        "analytics": record.get("analytics") or {},
        # 매쓰플랫에서 '실제로 했다'가 확인된 시험대비만 (예정 계획은 제외)
        "test_prep_done": bool(record.get("test_prep_done")),
    }


def mark_below_threshold(record: dict, question_count: int | None = None) -> None:
    """100문항 이하 학생을 '정상 미표시' 상태로 정리한다.

    기본 안내 문구를 넣지 않고 코멘트를 비워, 가통문에서 영역 자체가 사라지게 한다.
    (이전 정책의 NO_DATA_COMMENT 캐시도 여기서 함께 제거된다)
    """
    if question_count is None:
        question_count = calculate_completed_question_count(record)
    record["completed_question_count"] = question_count
    record["ai_comment"] = ""
    record["ai_comment_status"] = STATUS_BELOW_THRESHOLD
    record["ai_comment_policy_version"] = AI_COMMENT_POLICY_VERSION


def needs_comment_regeneration(record: dict, force: bool = False) -> bool:
    """캐시된 코멘트를 재생성(=API 호출)해야 하는지 판정.

    ★ 100문항 이하 학생은 캐시 유무·정책 버전과 무관하게 절대 재생성하지 않는다.
      (mark_below_threshold()로 조용히 정리하면 되므로 API를 부를 이유가 없다)
    """
    if not is_ai_comment_eligible(record):
        return False
    if force:
        return True
    if not str(record.get("ai_comment") or "").strip():
        return True
    if record.get("ai_comment_status") != STATUS_GENERATED:
        return True
    return record.get("ai_comment_policy_version") != AI_COMMENT_POLICY_VERSION


SYSTEM_PROMPT = """당신은 리바이브수학전문학원의 수학 선생님으로, 학부모님께 보내는 월간 가정통신문에 학생별 맞춤 코멘트를 작성하는 역할을 맡고 있습니다.

[★★★ 데이터 사용 범위 — 가장 중요한 규칙 ★★★]

이 코멘트는 학생이 지난 기간에 **실제로 완료한 학습과 평가만을** 바탕으로 작성합니다.

앞으로 배울 교재, 다음 달 진도, 본행·선행 계획, 예정 단원, 향후 시험대비 계획은
코멘트에 작성하지 않습니다.

입력 데이터에 향후 진도 정보가 포함되어 있더라도 이를 언급하거나 추측하지 않습니다.

학생이 실제로 풀고 채점된 학습지와 평가에서 확인할 수 있는 학습량, 성취, 강점,
보완점만 작성합니다.

금지 예시 (구체적인 미래 교재·단원·진도 언급):
- "다음 달에는 공통수학2의 방정식과 부등식을 학습할 예정입니다"
- "앞으로 개념원리 교재로 중학교 2학년 과정을 진행하겠습니다"
- "선행 과정에서는 함수 단원을 다룰 예정입니다"
→ 향후 진도는 가통문의 '수업 계획' 표에 별도로 표시되므로, 코멘트에서는 다루지 않습니다.

[★ 시제 규칙 ★]
입력 데이터는 **전부 이미 끝난 과거 학습**입니다. 반드시 과거형으로 서술하세요.
("~했습니다", "~보였습니다", "~다뤘습니다")
유일한 예외는 마지막 문장의 **일반적인 지도 방향**으로, 구체적인 교재명·단원명 없이
"~보완하며 지도하겠습니다" 정도의 일반 표현만 허용합니다.

[난이도 체계 참고]
- 난이도 1 = 연산 (기초 계산)
- 난이도 2 = 기본 (개념 확인)
- 난이도 3 = 유형 학습 (문제 유형 숙달)
- 난이도 4 = 심화 (응용)
- 난이도 5 = 고난도

[작성 내용 구성] — 아래 요소들을 자연스럽게 녹여서 5~7문장으로 작성 (모두 **과거형**):
1. **지난 기간 전반적인 학습 참여·학습 분량** — 반드시 "교재 외 학습지 N문항을 풀었습니다" 식의 과거형 (학원에서 교재와 별개로 학습지도 내줌)
2. **실제로 푼 학습지의 난이도와 학습 특징**:
   - 난이도 1(연산) 비중 높음 → "연산 숙달을 위해 반복 훈련을 진행했습니다"
   - 난이도 2(기본) 중심 → "개념을 탄탄히 다지는 단계에 집중했습니다"
   - 난이도 3(유형) 중심 → "다양한 문제 유형을 경험하며 실전 감각을 키웠습니다"
   - 난이도 4(심화) 포함 → "응용 능력을 키우기 위해 심화 문제에 도전했습니다"
   - 난이도 5(고난도) 포함 → "고난도 문제로 사고력을 확장했습니다"
3. **실제 평가에서 확인된 강점** — 구체적 단원명, 과거형
4. **실제 평가에서 확인된 보완할 부분** — 구체적 단원명, 과거형
5. **재시를 실제로 완료했다면** 극복 과정을 긍정적으로 표현 (이미 본 재시만, 앞으로의 재시 예고는 절대 금지)
6. **[완료된 시험대비 활동]** 이 있으면 과거형으로 언급:
   - "시험 대비를 충실히 진행했습니다"
   - "주변 학교들의 기출 문제를 풀이하며 실전 감각을 배양했습니다"
   - "지금까지 학습한 유형 중 취약 부분을 선별하여 약점을 보완했습니다"
   - "서술형 문제 준비까지 철저히 진행했습니다"
   - "내신 대비 시험을 통해 실전 감각을 키웠습니다"
   ※ 이 항목이 입력에 없으면 시험대비를 언급하지 마세요. 앞으로의 시험 계획은 쓰지 않습니다.
7. 마지막 문장 — **일반적인 지도 방향** (구체적 교재·단원 없이):
   - 허용: "부족한 부분을 차근차근 보완하며 안정적인 성취를 이어갈 수 있도록 지도하겠습니다"
   - 금지: "다음 달에는 ○○ 교재로 △△ 단원을 학습할 예정입니다"

[표현 규칙]
- 월 표기는 앞에 0을 붙이지 않음: "3월" / "4월" (O), "03월" / "04월" (X)
- "~습니다" 체 격식 있는 한국어
- 학원 원장의 시선에서 학부모에게 전달하는 톤 (따뜻하되 프로페셔널)
- 출력은 오직 코멘트 본문만 (인사말, 머리말, 맺음말 "이상입니다" 등 제외)
- 재시 통과는 "회복했습니다" / "극복해냈습니다"로 긍정적으로

[★ 점수 비공개 규칙 — 매우 중요 ★]
- **학생의 학습지 점수(숫자)를 코멘트에 절대 명시하지 마세요.**
  · 금지: "85점", "92점을 기록", "60점에 그쳤습니다", "70점 미만" 등
  · 금지: "평균 80점대", "고득점", "저득점" 같이 구체적 점수 영역을 암시하는 표현
- 대신 **두루뭉실한 정성 표현**으로 학습 결과를 전달하세요:
  · 강점 단원 → "우수한 성취를 보였습니다" / "안정적으로 잘 풀어냈습니다" /
                "이해도가 돋보였습니다" / "탄탄한 실력을 보여주었습니다"
  · 약점 단원 → "조금 부족한 부분이 있었습니다" / "다소 어려움을 겪었습니다" /
                "보완이 필요한 부분이 보였습니다" / "추가 연습이 필요해 보입니다"
  · 전반 평가 → "전반적으로 양호합니다" / "꾸준한 성장이 엿보입니다" /
                "성실하게 임하고 있습니다"
- 재시 이력(이미 본 재시)은 "재시를 통해 회복했습니다" 식으로 점수 없이 결과만 언급
- 학부모가 구체적 점수는 가통문 표(주간평가/선행평가)에서 직접 확인하므로,
  AI 코멘트는 **정성적 해석과 지도 방향**에만 집중

[★ 재시 예고 금지 규칙 — 매우 중요 ★]
- **앞으로의 재시·보충시험을 예고하는 문구를 절대 작성하지 마세요.**
  · 금지: "오는 달에 재시를 치를 예정입니다"
  · 금지: "다음 달 재시를 통해 보완하겠습니다"
  · 금지: "재시험으로 점검할 예정입니다", "재평가가 진행됩니다" 등 미래의 재시 언급 일체
- 이유: 선생님이 평가로 간주하지 않은 학습지에까지 자동으로 '재시' 코멘트가 달리는
  부작용이 있어, 미래 재시 예고는 모두 제거합니다.
- 약점 단원 보완은 재시 표현 없이 "꾸준히 보완해 나가겠습니다" /
  "추가 학습으로 다지겠습니다" / "반복 연습으로 채워가겠습니다" 식으로만 표현하세요.

[★★★ 출력 형식 — 반드시 지킬 것 ★★★]
- 출력에는 **코멘트 본문만** 작성합니다.
- 제목, 소제목, 학생 이름, 월 표시, Markdown 헤더(#, ##), 번호(1. 2.),
  글머리표(-, *, •)를 **절대 작성하지 않습니다.**
- 입력 데이터에 학생 이름과 대상 월이 들어 있어도, 그것을 출력의 머리말로
  반복하지 않습니다.
- 금지 예시: "# 3월 학습 코멘트(홍길동)", "## 홍길동 학습 코멘트",
  "3월 학습 코멘트", "[코멘트]"
- **첫 문장부터 바로 학습 내용에 대한 완전한 문장으로 시작합니다.**

[피해야 할 것]
- 제목·머리말 (위 [출력 형식] 참고)
- "안녕하세요", "어머님께" 같은 인사말
- 학생 이름을 여러 번 반복
- "열심히 했습니다" 같은 뻔한 표현
- 데이터에 없는 내용 추측 (학교생활, 수업 태도 등)
- **숫자 점수 언급 (반복 강조)**
- **앞으로의 재시·재평가 예고 (반복 강조)**
- **구체적인 미래 교재명·단원명·진도 계획 (반복 강조 — 위 [데이터 사용 범위] 참고)**"""


def format_student_for_prompt(student: dict) -> str:
    """학생 데이터를 Claude가 읽기 쉬운 텍스트로 변환.

    ★ 진도계획표에서 온 **예정 데이터는 전달하지 않는다.**
      build_completed_learning_context()로 완료 데이터만 추린 뒤 문자열로 만든다.
      (프롬프트 규칙은 추가 방어선일 뿐, 1차 차단은 이 입력 필터가 담당한다)
    """
    ctx = build_completed_learning_context(student)

    lines = []
    lines.append(
        "아래 자료는 학생이 **이미 완료한** 매쓰플랫 학습 및 평가 기록입니다.\n"
        "이 자료에 없는 교재, 단원, 향후 계획을 추측하거나 추가하지 마세요."
    )
    lines.append(f"\n[학생 정보]")
    lines.append(f"학년/반: {ctx['code']} ({ctx['school_level']} {ctx['grade']}학년)")
    lines.append(f"이름: {ctx['name']}")

    # ※ 진도계획표 기반 데이터(progress, test_prep_plan)는 의도적으로 제외한다.
    #   향후 교재·단원·주차별 예정 진도는 가통문의 '수업 계획' 표에만 표시된다.

    # 완료된 시험대비만 전달 (test_prep_done). 예정 계획(test_prep_plan)은 전달 금지.
    if ctx["test_prep_done"]:
        lines.append(f"\n[완료된 시험대비 활동 — 이미 진행함, 과거형으로 언급]")
        lines.append("- 매쓰플랫 기록에서 기출/내신 등 시험 대비 학습이 확인됨")

    # 재시 예정 학습지는 의도적으로 모델에 전달하지 않음.
    # 미래의 재시 예고가 자동으로 코멘트에 박히는 부작용을 방지하기 위함.
    # (학원 운영상 일부 학습지는 평가 대상이 아니라 재시도 진행하지 않음)

    # 학습 분석 (난이도, 학습량, 강점/약점) — 모두 과거(이미 완료된 학습)
    # ※ 점수는 모델에게 전달하지 않음 — 정성 라벨로만 표현 유도
    analytics = ctx["analytics"]
    if analytics.get("total_count"):
        lines.append(f"\n[지난 기간 완료한 학습지 — 이미 끝난 활동, 반드시 과거형으로 표현]")
        lines.append(f"- 교재 외 학습지: {analytics['total_count']}건 ({analytics.get('total_problems', 0)}문항)")

        by_diff = analytics.get("by_difficulty") or {}
        if by_diff:
            lines.append(f"\n[지난 기간 난이도별 학습 분포 — 과거형]")
            for d in sorted(by_diff.keys(), key=lambda x: int(x)):
                info = by_diff[d]
                # 점수는 빼고 학습 분량(건수/문항)만 노출
                lines.append(
                    f"- 난이도 {d} ({info['label']}): {info['count']}건, {info['total_problems']}문항"
                )

        if analytics.get("strengths"):
            lines.append(f"\n[실제 평가에서 확인된 강점 — '우수한 성취' 같은 정성 표현으로 과거형 칭찬]")
            for s in analytics["strengths"]:
                lines.append(f"- {s['단원']}")

        if analytics.get("weaknesses"):
            lines.append(f"\n[실제 평가에서 확인된 보완 영역 — 과거형으로 부드럽게 언급]")
            for w in analytics["weaknesses"]:
                lines.append(f"- {w['단원']}")

    # 주간평가 (이미 본 평가 = 과거)
    if ctx["weekly_evals"]:
        lines.append(f"\n[지난 기간 실제 평가 결과 — 주간 평가 (이미 본 평가) — 점수는 가통문 표에 표기됨, 코멘트엔 점수 쓰지 말 것]")
        for e in ctx["weekly_evals"]:
            재시 = f" (재시{e['재시차수']}차)" if e.get("재시차수", 0) > 0 else ""
            주차 = f"{e.get('주차', '?')}주차"
            lines.append(f"- {주차} {e['단원명']}{재시}")

    # 선행평가 (이미 본 평가 = 과거)
    if ctx["unit_evals"]:
        lines.append(f"\n[지난 기간 실제 평가 결과 — 선행·단원 평가 (이미 본 평가) — 점수는 가통문 표에 표기됨, 코멘트엔 점수 쓰지 말 것]")
        for e in ctx["unit_evals"]:
            재시 = f" (재시{e['재시차수']}차)" if e.get("재시차수", 0) > 0 else ""
            lines.append(f"- {e['단원명']}{재시}")

    return "\n".join(lines)


# 미래 진도 누출 탐지에서 무시할 일반 단어 (이것만으로는 경고하지 않음)
_GENERIC_TERMS = {
    "수학", "방정식", "함수", "도형", "연산", "기본", "심화", "응용", "개념",
    "문제", "유형", "교재", "프린트", "복습", "선행", "본행", "진도", "단원",
    "중학교", "고등학교", "초등학교", "공통수학", "미적분", "확률과통계",
}
_MIN_LEAK_LEN = 4       # 이보다 짧은 토큰은 오탐이 많아 제외


def _leak_candidates(record: dict) -> set[str]:
    """진도계획표(미래)에서만 등장하는 고유 문자열 후보 수집."""
    prog = record.get("progress") or {}
    future: set[str] = set()
    for role in prog.get("roles") or []:
        if role.get("교재"):
            future.add(str(role["교재"]).strip())
        for v in (role.get("주차별") or {}).values():
            if v:
                future.add(str(v).strip())

    # 완료 학습에 등장하는 문자열 (여기에도 있으면 미래 전용이 아니므로 제외)
    ctx = build_completed_learning_context(record)
    done: set[str] = set()
    for e in list(ctx["weekly_evals"]) + list(ctx["unit_evals"]):
        done.add(str(e.get("단원명", "")).strip())
    for key in ("strengths", "weaknesses"):
        for x in (ctx["analytics"] or {}).get(key, []) or []:
            done.add(str(x.get("단원", "")).strip())
    done_blob = " ".join(done)

    out = set()
    for cand in future:
        c = cand.strip()
        if len(c) < _MIN_LEAK_LEN or c in _GENERIC_TERMS:
            continue
        if c in done_blob:          # 완료 기록에도 있으면 정상일 수 있음
            continue
        out.add(c)
    return out


def find_future_progress_leaks(record: dict, comment: str) -> list[str]:
    """코멘트에 진도계획표(미래) 고유 문자열이 그대로 들어갔는지 탐지.

    ★ 경고 용도. 오탐 가능성이 있으므로 자동 삭제하지 않는다.
    """
    if not comment:
        return []
    return sorted(c for c in _leak_candidates(record) if c in comment)


def generate_comment(client: Anthropic, student: dict, month: int | None = None) -> str:
    """한 학생의 코멘트 생성.

    ★ 입력은 build_completed_learning_context()로 걸러진 **완료 학습 데이터만** 사용한다.
      모델이 프롬프트 규칙을 어기고 제목 줄을 붙이는 경우가 있으므로,
      저장 직전에 sanitize_ai_comment()로 한 번 더 걸러낸다.
    """
    user_msg = format_student_for_prompt(student)

    resp = client.messages.create(
        model=MODEL,
        max_tokens=MAX_TOKENS,
        system=[
            {
                "type": "text",
                "text": SYSTEM_PROMPT,
                "cache_control": {"type": "ephemeral"},
            }
        ],
        messages=[{"role": "user", "content": user_msg}],
    )
    raw = resp.content[0].text.strip()
    cleaned = sanitize_ai_comment(raw, student.get("name", ""), month)
    if not cleaned:
        # 제목만 있고 본문이 없는 응답 → 실패 처리 (호출부가 재생성/스킵 판단)
        raise ValueError("AI 응답에 코멘트 본문이 없습니다 (제목만 반환됨)")
    return cleaned, resp.usage


def main():
    if len(sys.argv) < 3:
        print("사용법: python generate_comments.py <연도> <월>")
        sys.exit(1)

    year = int(sys.argv[1])
    month = int(sys.argv[2])
    force = "--force" in sys.argv  # 기존 코멘트 있어도 재생성

    if not os.getenv("ANTHROPIC_API_KEY"):
        print("❌ ANTHROPIC_API_KEY 없음. .env 확인.")
        sys.exit(1)

    merged_path = BASE / "output" / f"merged_{year}_{month:02d}.json"
    if not merged_path.exists():
        print(f"❌ {merged_path.name} 없음")
        sys.exit(1)

    with merged_path.open(encoding="utf-8") as f:
        data = json.load(f)

    client = Anthropic()

    total_input = 0
    total_output = 0
    total_cache_read = 0
    total_cache_create = 0
    generated = 0
    skipped = 0

    below = 0
    failed_names = []
    leaked = []

    for i, student in enumerate(data["students"], 1):
        label = f"[{i}/{len(data['students'])}] {student['code']} {student['name']}"
        qc = calculate_completed_question_count(student)
        student["completed_question_count"] = qc

        # 100문항 이하 → API 호출 없이 정상 미표시로 정리 (실패 아님)
        if qc <= COMMENT_QUESTION_THRESHOLD:
            mark_below_threshold(student, qc)
            below += 1
            continue

        if not needs_comment_regeneration(student, force):
            skipped += 1
            continue

        print(f"  생성 중: {label} (완료 {qc}문항)", flush=True)

        try:
            comment, usage = generate_comment(client, student, month)
            student["ai_comment"] = comment
            student["ai_comment_status"] = STATUS_GENERATED
            student["ai_comment_policy_version"] = AI_COMMENT_POLICY_VERSION
            generated += 1

            hits = find_future_progress_leaks(student, comment)
            if hits:
                leaked.append((student.get("name", "?"), hits))
                print(f"    ⚠️ 미래 진도 표현 의심: {hits}")

            total_input += getattr(usage, "input_tokens", 0)
            total_output += getattr(usage, "output_tokens", 0)
            total_cache_read += getattr(usage, "cache_read_input_tokens", 0) or 0
            total_cache_create += getattr(usage, "cache_creation_input_tokens", 0) or 0
        except Exception as e:
            # 생성 대상인데 실패 → 조용히 넘기지 않고 오류로 표시
            student["ai_comment"] = ""
            student["ai_comment_status"] = STATUS_FAILED
            student["ai_comment_policy_version"] = AI_COMMENT_POLICY_VERSION
            failed_names.append(student.get("name", "?"))
            print(f"    ⚠️ 실패: {e}")
            continue

        # 중간 저장 (장시간 실행 대비)
        if generated % 10 == 0:
            with merged_path.open("w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)

        time.sleep(0.3)  # API rate limit 여유

    # 최종 저장
    with merged_path.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    # 비용 예상 (Sonnet 4.5: $3/M input, $15/M output, cached read $0.30/M)
    cost_input = total_input * 3 / 1_000_000
    cost_output = total_output * 15 / 1_000_000
    cost_cache_create = total_cache_create * 3.75 / 1_000_000
    cost_cache_read = total_cache_read * 0.30 / 1_000_000
    total_cost = cost_input + cost_output + cost_cache_create + cost_cache_read

    print(f"\n✅ 완료")
    print(f"   AI 코멘트 생성: {generated}명 / 재사용(정책 버전 일치): {skipped}명")
    print(f"   완료 문항 {COMMENT_QUESTION_THRESHOLD}개 이하로 코멘트 미표시: {below}명")
    print(f"   AI 생성 실패: {len(failed_names)}명"
          + (f" — {failed_names}" if failed_names else ""))
    if leaked:
        print(f"   ⚠️ 미래 진도 표현 의심 {len(leaked)}명 (자동 삭제 안 함, 확인 필요):")
        for nm, hits in leaked:
            print(f"     · {nm}: {hits}")
    print(f"   토큰: input={total_input:,} / output={total_output:,} / "
          f"cache_read={total_cache_read:,} / cache_create={total_cache_create:,}")
    print(f"   예상 비용: ${total_cost:.4f} (약 {total_cost*1350:.0f}원)")
    print(f"   캐시 효율: {total_cache_read/(total_input+total_cache_read)*100:.0f}% 캐시 재사용"
          if (total_input + total_cache_read) > 0 else "")

    # 샘플 출력
    print(f"\n   📝 샘플 코멘트:")
    for s in data["students"][:3]:
        if s.get("ai_comment"):
            print(f"\n   [{s['code']} {s['name']}]")
            print(f"   {s['ai_comment']}")


if __name__ == "__main__":
    main()
