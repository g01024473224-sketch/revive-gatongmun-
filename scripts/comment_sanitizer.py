"""AI 코멘트 정제기 — 제목/머리말 혼입 제거.

가통문 코멘트는 **본문만** 들어가야 한다. 모델이 규칙을 어기고
`# 3월 학습 코멘트(홍길동)` 같은 제목 줄을 붙이는 경우가 있어,
저장·재사용·렌더링 세 지점에서 동일한 기준으로 걷어낸다.

설계 원칙:
- 문서 **앞부분의 제목성 행만** 제거한다. 본문 중간 문장은 건드리지 않는다.
- Markdown 기호만 떼고 제목 문구를 남기지 않는다 (둘 다 제거).
- 학생 이름을 본문 전체에서 무조건 지우지 않는다.
- 정제 결과가 비면 빈 문자열을 돌려주고, 호출부가 실패로 처리한다.
"""

from __future__ import annotations

import re

_MD_HEADER_RE = re.compile(r"^\s*#{1,6}\s*(.*)$")

# 제목으로 판정할 패턴 (문서 맨 앞 행에만, 그리고 '완전한 문장이 아닐 때만' 적용)
_TITLE_PATTERNS = [
    re.compile(r"^\s*\d{1,2}\s*월\s*학습\s*코멘트.*$"),      # 3월 학습 코멘트(...)
    re.compile(r"^\s*\d{1,2}\s*월\s*코멘트.*$"),
    re.compile(r"^\s*학습\s*코멘트\s*[（(].*$"),             # 학습 코멘트(홍길동)
    re.compile(r"^\s*학습\s*코멘트\s*$"),
    re.compile(r"^\s*.{1,12}\s*(학생)?\s*학습\s*코멘트\s*$"),  # 홍길동 학생 학습 코멘트
    re.compile(r"^\s*[\[【<(（].{0,30}코멘트.{0,10}[\]】>)）]\s*$"),
]

# 완결된 문장으로 끝나면 제목이 아니라 본문으로 본다.
_SENTENCE_END = ("다.", "요.", "다!", "요!", "다?", "요?", "니다.", "습니다.")

_MAX_TITLE_LINES = 3   # 앞에서 최대 이 개수까지만 제목으로 간주


def _is_sentence(s: str) -> bool:
    return s.strip().endswith(_SENTENCE_END)


def _looks_like_title(line: str, student_name: str, month: int | None) -> bool:
    """제목성 행인지 판정. **완전한 문장은 절대 제목으로 보지 않는다.**"""
    s = line.strip()
    if not s or _is_sentence(s):
        return False
    for p in _TITLE_PATTERNS:
        if p.match(s):
            return True
    # "홍길동 3월 학습" 처럼 이름+월이 함께 있는 짧은 비문장 행
    if len(s) <= 30:
        has_name = bool(student_name) and student_name in s
        has_month = month is not None and re.search(rf"{month}\s*월", s) is not None
        if has_name and (has_month or "코멘트" in s):
            return True
    return False


def sanitize_ai_comment(text: str, student_name: str = "",
                        month: int | None = None) -> str:
    """코멘트 앞부분의 제목/헤더 행을 제거하고 본문만 남긴다.

    반환값이 빈 문자열이면 '정제 후 남은 본문 없음' = 실패로 취급해야 한다.
    """
    if not text or not str(text).strip():
        return ""

    lines = str(text).replace("\r\n", "\n").split("\n")

    removed = 0
    while lines and removed < _MAX_TITLE_LINES:
        head = lines[0]
        if not head.strip():          # 앞쪽 빈 줄은 그냥 버림 (제목 카운트 아님)
            lines.pop(0)
            continue

        md = _MD_HEADER_RE.match(head)
        if md:
            inner = md.group(1).strip()
            # 헤더 기호 안의 내용이 완결된 문장이면 본문 → 기호만 떼고 유지
            if inner and _is_sentence(inner):
                lines[0] = inner
                break
            lines.pop(0)              # 제목성 헤더 → 행 전체 제거
            removed += 1
            continue

        if _looks_like_title(head, student_name, month):
            lines.pop(0)
            removed += 1
            continue
        break

    # 남은 앞쪽 빈 줄 정리
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()

    return "\n".join(lines).strip()


def sanitize_student_comment(student: dict, month: int | None = None) -> bool:
    """학생 레코드의 ai_comment를 제자리 정제. 내용이 바뀌었으면 True.

    정제 후 본문이 사라지면 ai_comment를 제거해 재생성 대상으로 되돌린다.
    """
    original = student.get("ai_comment")
    if not original:
        return False
    cleaned = sanitize_ai_comment(original, student.get("name", ""), month)
    if cleaned == original:
        return False
    if cleaned:
        student["ai_comment"] = cleaned
    else:
        student.pop("ai_comment", None)
    return True
