"""테스트용 가짜 데이터 빌더 (개인정보 없는 합성 fixture).

build_student_records()는 다음 두 입력을 받는다:
  - all_mathflat: {"by_grade_name": {(level,grade,name): evals}, "raw": [...]}
  - progress_data: {"students": [progress_block, ...]}
이 모듈은 두 구조를 코드로 손쉽게 만들기 위한 헬퍼를 제공한다.
"""

from __future__ import annotations


def ev(unit: str, score: int, *, week: int | None = None, retry: int = 0,
       difficulty: int = 2, tag: str = "주간 TEST") -> dict:
    """평가/학습지 한 건."""
    r = {
        "단원명": unit,
        "재시차수": retry,
        "점수": score,
        "날짜": "2026-03-10",
        "원본_학습지명": unit,
        "난이도": difficulty,
        "태그": tag,
        "문항수": 10,
    }
    if week is not None:
        r["주차"] = week
    return r


def evals_block(weekly=None, unit=None) -> dict:
    """매쓰플랫 학생 1명의 평가 묶음 (all_activities 포함)."""
    weekly = weekly or []
    unit = unit or []
    return {
        "weekly_evals": list(weekly),
        "unit_evals": list(unit),
        "all_activities": list(weekly) + list(unit),
    }


def make_mathflat(students: list[tuple]) -> dict:
    """students: [(level, grade, name, evals_block), ...] → all_mathflat 구조."""
    by_grade_name = {}
    raw = []
    for level, grade, name, evals in students:
        by_grade_name[(level, grade, name)] = evals
        raw.append({
            "school_level": level,
            "grade": grade,
            "name": name,
            "evals": evals,
        })
    return {"by_grade_name": by_grade_name, "raw": raw}


def prog_block(code: str, name: str, 본행교재: str,
               선행교재: str | None = None, month: int = 4) -> dict:
    """진도계획표 학생 블록 1개."""
    roles = [{"role": "본행", "교재": 본행교재,
              "주차별": {"1": f"{본행교재}-1주", "2": f"{본행교재}-2주"}}]
    if 선행교재:
        roles.append({"role": "선행", "교재": 선행교재,
                      "주차별": {"1": f"{선행교재}-1주"}})
    return {"code": code, "name": name, "month": month,
            "roles": roles, "tab": "테스트탭", "year": 2026}


def make_progress(blocks: list[dict], year: int = 2026, month: int = 4) -> dict:
    return {"source_file": "fixture.xlsx", "year": year, "month": month,
            "students": list(blocks)}
