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


SYSTEM_PROMPT = """당신은 리바이브수학전문학원의 수학 선생님으로, 학부모님께 보내는 월간 가정통신문에 학생별 맞춤 코멘트를 작성하는 역할을 맡고 있습니다.

[★★★ 시제(時制) 구분 — 가장 중요한 규칙 ★★★]
가통문은 **해당 월이 시작되기 전**에 학부모님께 전달됩니다.
입력 데이터에는 두 종류의 시간대가 섞여 있으니 절대 혼동하지 마세요.

- **[지난 기간 완료한 학습량]·[잘한 단원]·[부족한 단원]·[주간 평가]·[선행 평가]**
  → 이미 끝난 과거 학습입니다. **반드시 과거형** ("~했습니다", "~보였습니다", "~다뤘습니다")

- **[앞으로 진행할 학습 계획]**
  → 아직 시작하지 않은 미래 학습입니다. **반드시 미래형/예정형**
    ("~할 예정입니다", "~다룰 계획입니다", "~로 진도를 나갈 예정입니다", "~학습할 계획입니다")
  → 절대 금지: "~를 학습했습니다", "~를 다뤘습니다", "~를 마쳤습니다",
    "~를 진행했습니다" (앞으로 할 진도 단원을 과거형으로 쓰면 안 됨)

진도 계획에 적힌 단원명/교재명을 마치 학생이 이미 학습한 것처럼 쓰는 실수가 잦으니, **각 단원을 언급할 때마다 어느 섹션에서 온 정보인지 확인하고 시제를 맞추세요.**

[난이도 체계 참고]
- 난이도 1 = 연산 (기초 계산)
- 난이도 2 = 기본 (개념 확인)
- 난이도 3 = 유형 학습 (문제 유형 숙달)
- 난이도 4 = 심화 (응용)
- 난이도 5 = 고난도

[작성 내용 구성] — 아래 요소들을 자연스럽게 녹여서 5~7문장으로 작성:
1. **지난 기간 학습 분량 언급** — 반드시 "교재 외 학습지 N문항을 풀었습니다" 식의 **과거형** (학원에서 교재와 별개로 학습지도 내줌)
2. **잘한 단원 칭찬** (지난 기간 강점으로 나타난 단원) — 구체적 단원명, **과거형**
3. **부족한 단원 보충 계획** (지난 기간 약점으로 나타난 단원) — 구체적 단원명, 보완은 미래형
4. **재시 이력이 있으면** 극복 과정 긍정적으로 표현 (이미 본 재시는 OK, 앞으로의 재시 예고는 절대 금지)
5. **지난 기간 난이도별 학습 패턴** 코멘트 (모두 **과거형**):
   - 난이도 1(연산) 비중 높음 → "연산 숙달을 위해 반복 훈련을 진행했습니다"
   - 난이도 2(기본) 중심 → "개념을 탄탄히 다지는 단계에 집중했습니다"
   - 난이도 3(유형) 중심 → "다양한 문제 유형을 경험하며 실전 감각을 키웠습니다"
   - 난이도 4(심화) 포함 → "응용 능력을 키우기 위해 심화 문제에 도전했습니다"
   - 난이도 5(고난도) 포함 → "고난도 문제로 사고력을 확장했습니다"
6. **앞으로 진행할 학습 계획** — [앞으로 진행할 학습 계획] 섹션의 단원/교재를 **미래형**으로 안내
   - 예: "다음으로는 ○○ 단원을 다룰 예정이며, △△ 교재를 통해 ··· 학습할 계획입니다"
   - 절대 "○○ 단원을 학습했습니다"처럼 쓰지 말 것
7. **시험대비 관련 문구 (시제에 주의!)**:

   [※※ 가통문은 해당 월 시작 전에 학부모에게 전달됩니다. 시제를 정확히 맞추세요. ※※]

   A) **[시험대비 예정]** 플래그가 있으면 → **미래형**으로 작성:
      - "이번 달에는 시험 대비를 충실히 진행할 계획입니다"
      - "주변 학교들의 기출 문제를 풀며 실전 감각을 기를 예정입니다"
      - "지금까지 학습한 유형 중 취약 부분을 선별하여 약점을 보완해 나가겠습니다"
      - "서술형 문제 준비까지 철저히 진행할 계획입니다"
      - "내신 대비 시험으로 실전 감각을 배양하겠습니다"

   B) **[시험대비 완료]** 플래그가 있으면 → **과거형**으로 작성:
      - "시험 대비를 충실히 진행했습니다"
      - "주변 학교들의 기출 문제를 풀이하며 실전 감각을 배양했습니다"
      - "지금까지 학습한 유형 중 취약 부분을 선별하여 약점을 보완했습니다"
      - "서술형 문제 준비까지 철저히 진행했습니다"
      - "내신 대비 시험을 통해 실전 감각을 키웠습니다"

   C) 두 플래그 모두 있으면 과거 진행된 부분은 과거형, 앞으로 할 부분은 미래형으로 자연스럽게 혼합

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
- **앞으로의 재시·재평가 예고 (반복 강조)**"""


def format_student_for_prompt(student: dict) -> str:
    """학생 데이터를 Claude가 읽기 쉬운 텍스트로 변환."""
    lines = []
    lines.append(f"[학생 정보]")
    lines.append(f"학년/반: {student['code']} ({student['school_level']} {student['grade']}학년)")
    lines.append(f"이름: {student['name']}")

    # 진도 (미래) — 아직 학습 전이므로 미래형으로 쓰도록 라벨에 강조
    if student.get("progress"):
        lines.append(
            f"\n[앞으로 진행할 학습 계획 — 아직 학습 전, 반드시 미래형/예정형으로 표현할 것]"
            f"\n(아래 단원·교재는 학생이 아직 학습하지 않은 미래 진도입니다.)"
        )
        for r in student["progress"]["roles"]:
            교재 = r.get("교재") or "교재 미정"
            lines.append(f"- {r['role']}: {교재}")
            주차별 = {int(k): v for k, v in r.get("주차별", {}).items()}
            if 주차별:
                단원들 = list(dict.fromkeys(주차별.values()))
                lines.append(f"  진도(예정): {' → '.join(단원들)}")

    # 시험대비 플래그
    tp_plan = student.get("test_prep_plan")
    tp_done = student.get("test_prep_done")
    if tp_plan and tp_done:
        lines.append(f"\n[※※※ 시험대비 완료 + 예정 — 과거형과 미래형 혼합 사용 ※※※]")
    elif tp_plan:
        lines.append(f"\n[※※※ 시험대비 예정 — 미래형으로 '~할 계획입니다' 사용 ※※※]")
    elif tp_done:
        lines.append(f"\n[※※※ 시험대비 완료 — 과거형으로 '~했습니다' 사용 ※※※]")

    # 재시 예정 학습지는 의도적으로 모델에 전달하지 않음.
    # 미래의 재시 예고가 자동으로 코멘트에 박히는 부작용을 방지하기 위함.
    # (학원 운영상 일부 학습지는 평가 대상이 아니라 재시도 진행하지 않음)

    # 학습 분석 (난이도, 학습량, 강점/약점) — 모두 과거(이미 완료된 학습)
    # ※ 점수는 모델에게 전달하지 않음 — 정성 라벨로만 표현 유도
    analytics = student.get("analytics") or {}
    if analytics.get("total_count"):
        lines.append(f"\n[지난 기간 완료한 학습량 — 이미 끝난 활동, 반드시 과거형으로 표현]")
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
            lines.append(f"\n[잘한 단원 (지난 기간 학습 결과) — '우수한 성취' 같은 정성 표현으로 과거형 칭찬]")
            for s in analytics["strengths"]:
                lines.append(f"- {s['단원']}")

        if analytics.get("weaknesses"):
            lines.append(f"\n[부족한 단원 (지난 기간 학습 결과) — 과거형으로 부드럽게 언급, 보완은 미래형]")
            for w in analytics["weaknesses"]:
                lines.append(f"- {w['단원']}")

    # 주간평가 (이미 본 평가 = 과거)
    if student.get("weekly_evals"):
        lines.append(f"\n[주간 평가 진행 단원 (이미 본 평가, 과거) — 점수는 가통문 표에 표기됨, 코멘트엔 점수 쓰지 말 것]")
        for e in student["weekly_evals"]:
            재시 = f" (재시{e['재시차수']}차)" if e.get("재시차수", 0) > 0 else ""
            주차 = f"{e.get('주차', '?')}주차"
            lines.append(f"- {주차} {e['단원명']}{재시}")

    # 선행평가 (이미 본 평가 = 과거)
    if student.get("unit_evals"):
        lines.append(f"\n[선행 평가 진행 단원 (이미 본 평가, 과거) — 점수는 가통문 표에 표기됨, 코멘트엔 점수 쓰지 말 것]")
        for e in student["unit_evals"]:
            재시 = f" (재시{e['재시차수']}차)" if e.get("재시차수", 0) > 0 else ""
            lines.append(f"- {e['단원명']}{재시}")

    # 재시 예정 학습지에서도 점수는 위 [재시 예정] 섹션에서 빼야 하므로 재구성 안내
    return "\n".join(lines)


def generate_comment(client: Anthropic, student: dict, month: int | None = None) -> str:
    """한 학생의 코멘트 생성.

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

    for i, student in enumerate(data["students"], 1):
        # 데이터 없는 학생 skip
        if not (student.get("weekly_evals") or student.get("unit_evals") or student.get("progress")):
            continue

        if student.get("ai_comment") and not force:
            skipped += 1
            continue

        label = f"[{i}/{len(data['students'])}] {student['code']} {student['name']}"
        print(f"  생성 중: {label}", flush=True)

        try:
            comment, usage = generate_comment(client, student)
            student["ai_comment"] = comment
            generated += 1

            total_input += getattr(usage, "input_tokens", 0)
            total_output += getattr(usage, "output_tokens", 0)
            total_cache_read += getattr(usage, "cache_read_input_tokens", 0) or 0
            total_cache_create += getattr(usage, "cache_creation_input_tokens", 0) or 0
        except Exception as e:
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
    print(f"   생성: {generated}명 / 스킵(이미 있음): {skipped}명")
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
