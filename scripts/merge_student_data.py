"""
학생별 데이터 병합기: 매쓰플랫 평가 + 진도계획표 진도 → 통합 가통문 데이터

핵심 규칙:
- 학년은 매쓰플랫이 우선 (진도계획표와 다르면 매쓰플랫 사용 + 경고)
- 전국 평균 = 같은 학년 + 같은 학습지를 푼 학생들의 평균 점수
- 재시 이력은 원본 + 재시/재재시... 모두 포함
- 매쓰플랫에만 있음 → 경고 (진도 없이 평가만)
- 진도계획표에만 있음 → 평가 섹션 생략 (진도만)
"""

from __future__ import annotations

import json
import re
import sys
from collections import defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from parse_progress import progress_item_has_content


# AI 코멘트 생성 기준: 완료 문항 수가 이 값을 **초과**해야 한다.
#   100문항 이하 → 코멘트 미생성 + 가통문 코멘트 영역 전체 숨김
#   101문항 이상 → 코멘트 생성 + 영역 표시
COMMENT_QUESTION_THRESHOLD = 100


def _valid_question_count(activity: dict) -> int:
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
        return sum(_valid_question_count(a) for a in acts)

    stored = record.get("completed_question_count")
    if isinstance(stored, int) and stored >= 0:
        return stored

    return sum(
        _valid_question_count(e)
        for e in list(record.get("weekly_evals") or []) + list(record.get("unit_evals") or [])
    )


def is_ai_comment_eligible(record: dict) -> bool:
    """AI 코멘트 생성·표시 대상인지 (완료 문항 100개 초과).

    ★ API 호출 여부 / 캐시 재사용 여부 / Excel 코멘트 영역 표시 여부
      세 단계가 모두 이 함수 하나를 기준으로 판단한다.
    """
    return calculate_completed_question_count(record) > COMMENT_QUESTION_THRESHOLD


def has_completed_learning(record: dict) -> bool:
    """완료된 학습·평가 기록이 하나라도 있는지 (진단·표시용).

    ※ 코멘트 표시 여부는 is_ai_comment_eligible()(문항 수 기준)로 판단한다.
    """
    if record.get("weekly_evals") or record.get("unit_evals"):
        return True
    if (record.get("analytics") or {}).get("total_count"):
        return True
    return bool(record.get("test_prep_done"))


def progress_has_content(progress: dict | None) -> bool:
    """진도 블록에 실제 내용이 있는지 (파싱·병합·렌더링 공통 기준).

    교재명 또는 주차 내용이 하나라도 있으면 True. 역할 라벨만 있으면 False.
    """
    if not progress:
        return False
    return any(progress_item_has_content(item) for item in (progress.get("roles") or []))

DEFAULT_AVG_FALLBACK = 75.0  # 반 평균 계산 불가 시 기본값
MAX_DISPLAYED_AVG = 85.0  # 90% 이상이면 이 값으로 고정 (원장님 요청)

# 난이도 → 라벨 매핑
DIFFICULTY_LABELS = {
    1: "연산",
    2: "기본",
    3: "유형 학습",
    4: "심화",
    5: "고난도",
}

# 학교급 → 짧은 표기 (진단 목록 표시용: "중학교 2학년" → "중2")
LEVEL_SHORT = {"초등학교": "초", "중학교": "중", "고등학교": "고"}

# 이름 정규화 시 제거할 제로폭 문자 (Excel 복사·붙여넣기에서 섞여 들어옴)
_ZERO_WIDTH_CHARS = dict.fromkeys(map(ord, "​‌‍﻿"), None)


def normalize_student_name(name: str | None) -> str:
    """이름 **비교 전용** 정규화 — 모든 공백과 제로폭 문자를 제거한다.

    "김민수" / " 김민수 " / "김 민수" / "김　민수"(전각) 를 모두 같은 값으로 만든다.
    ※ 화면 표시와 가통문 출력에는 항상 **원본 이름**을 사용하고, 이 값은 매칭에만 쓴다.
    """
    if not name:
        return ""
    # str.split()은 전각 공백(　) 포함 모든 whitespace를 기준으로 분리한다.
    return "".join(str(name).translate(_ZERO_WIDTH_CHARS).split())


def student_key(level: str, grade, name: str) -> tuple[str, str, str]:
    """학생 동일성 판정 키 — (정규화 이름, 학교급, 학년).

    이름만으로 비교하면 동명이인이 오매칭되므로 학년까지 함께 본다.
    """
    return (normalize_student_name(name), str(level), str(grade))


def record_student_key(record: dict) -> tuple[str, str, str]:
    """가통문 레코드에서 student_key 추출."""
    return student_key(record["school_level"], record["grade"], record["name"])


# ---------- 반 진도 강제 적용 (CLASS_PROGRESS_OVERRIDES) ----------
# 아래 학생들은 진도계획표의 "지정 반 블록"(학생코드 == 반코드) 진도를 **항상** 사용한다.
# - 개인 진도 블록이 따로 있어도 반 블록이 우선이다.
# - 진도의 원천은 "반코드(중3S2) 블록"이며, 특정 대표 학생 이름(예: 박관우)에 의존하지 않는다.
#   (진도계획표에서 code == 반코드 인 블록을 찾아 사용 → 대표 학생이 바뀌어도 동작)
# - 반 블록이 진도계획표에 없으면 다른 학생 진도를 대신 넣지 않고 경고만 남긴다.
#
# ★ 이 매핑은 **재원 여부를 결정하지 않는다.**
#   현재 진도계획표에 학생 블록이 없으면 이 매핑에 이름이 있어도 가통문을 만들지 않는다.
#   (적용 순서: ① 진도계획표로 재원 확인 → ② 재원생에게만 반 매핑 적용 → ③ 반 진도 사용)
#   퇴원생 이름이 이 dict에 남아 있어도 매달 되살아나지 않도록 하기 위함이다.
#
# 반 인원/반명이 바뀌면 이 매핑만 수정하면 된다. (이름 → 반코드)
CLASS_PROGRESS_OVERRIDES = {
    "주소연": "중3S2",
    "이정원": "중3S2",
    "박태상": "중3S2",
    "박관우": "중3S2",
}

# 위 매핑에 등장하는 반코드 집합 (진도계획표에서 반 블록을 찾을 때 사용)
OVERRIDE_CLASS_CODES = set(CLASS_PROGRESS_OVERRIDES.values())


def load_mathflat_all(output_dir: Path) -> dict:
    """output/*_parsed.json 모두 로드 → 학년별 구조로 반환."""
    combined = {"by_grade_name": {}, "raw": []}
    for jf in sorted(output_dir.glob("*_parsed.json")):
        # 진도계획표_전체.parsed.json 같은 것은 제외
        if "진도계획표" in jf.name or jf.name.startswith("progress_"):
            continue
        with jf.open(encoding="utf-8") as f:
            data = json.load(f)
        grade = data.get("grade")
        level = data.get("school_level")
        for student_name, evals in data.get("students", {}).items():
            key = (level, grade, student_name)
            combined["by_grade_name"][key] = evals
            combined["raw"].append({
                "school_level": level,
                "grade": grade,
                "name": student_name,
                "evals": evals,
            })
    return combined


def load_progress(progress_json: Path) -> dict:
    """progress_YYYY_MM.json 로드."""
    with progress_json.open(encoding="utf-8") as f:
        return json.load(f)


def grade_to_level_grade(code: str) -> tuple[str, int] | None:
    """학생코드에서 학교급+학년 추출. '중1U2' → ('중학교', 1)."""
    if not code:
        return None
    import re
    m = re.match(r"^(초|중|고)(\d)", code)
    if not m:
        return None
    level_map = {"초": "초등학교", "중": "중학교", "고": "고등학교"}
    return (level_map[m.group(1)], int(m.group(2)))


def compute_national_averages(all_mathflat: list[dict]) -> dict:
    """
    학년별 × 학습지명별 평균 점수 계산.
    키: (school_level, grade, 학습지명)
    값: 평균 점수 (float)
    """
    # 같은 학습지 원본(재시차수=0)만 모아서 평균 계산
    # 재시는 평균 왜곡하므로 제외 (가통문 샘플에서도 원본 기준으로 보임)
    scores_by_key: dict = defaultdict(list)
    for rec in all_mathflat:
        level = rec["school_level"]
        grade = rec["grade"]
        name = rec["name"]
        evals = rec["evals"]
        for kind in ("weekly_evals", "unit_evals"):
            for e in evals.get(kind, []):
                if e.get("재시차수", 0) == 0 and e.get("점수") is not None:
                    key = (level, grade, e["단원명"])
                    scores_by_key[key].append(e["점수"])

    result = {}
    for k, v in scores_by_key.items():
        if not v:
            continue
        avg = round(sum(v) / len(v))
        # 원장님 요청: 90% 이상은 85%로 고정 (학부모 기대치 관리)
        if avg >= 90:
            avg = int(MAX_DISPLAYED_AVG)
        result[k] = avg
    return result


def detect_test_prep_done(activities: list[dict]) -> bool:
    """
    매쓰플랫 학습지 데이터에서 시험 대비를 '실제로 한' 흔적 찾기.
    → 가통문에 "시험 대비를 했습니다" (과거형)
    """
    keywords = ["기출", "내신", "중간고사", "기말고사", "시험 대비", "시험대비"]
    for a in activities:
        name = str(a.get("원본_학습지명") or a.get("단원명") or "")
        tag = str(a.get("태그") or "")
        for kw in keywords:
            if kw in name or kw in tag:
                return True
    return False


def detect_pending_retests(weekly_evals: list[dict], unit_evals: list[dict]) -> list[dict]:
    """
    70점 미만인데 아직 재시를 치지 못한 학습지 찾기.
    같은 학습지(단원명+주차)에 재시차수 0인 점수가 70 미만이고,
    재시차수 >= 1인 기록이 없으면 '재시 예정'으로 판단.
    """
    def key_of(e):
        # 주간평가는 주차로 구분, 선행평가는 단원명만
        return (e.get("주차"), e["단원명"])

    pending = []
    for evals in (weekly_evals, unit_evals):
        # 학습지별 그룹핑
        groups: dict = defaultdict(list)
        for e in evals:
            groups[key_of(e)].append(e)

        for key, records in groups.items():
            # 원본(재시차수 0) 점수가 70 미만인 것만
            originals = [r for r in records if r.get("재시차수", 0) == 0]
            if not originals:
                continue
            last_original = max(originals, key=lambda r: r.get("날짜") or "")
            if last_original.get("점수") is None or last_original["점수"] >= 70:
                continue
            # 최종 재시 차수 확인: 재시 중 가장 높은 차수가 70 이상이면 통과, 아니면 재시 필요
            latest_retry = max(records, key=lambda r: r.get("재시차수", 0))
            if latest_retry.get("재시차수", 0) >= 1 and latest_retry.get("점수") and latest_retry["점수"] >= 70:
                continue  # 재시 통과
            pending.append({
                "단원명": last_original["단원명"],
                "주차": last_original.get("주차"),
                "점수": last_original["점수"],
                "최종재시차수": latest_retry.get("재시차수", 0),
            })
    return pending


def compute_student_analytics(activities: list[dict]) -> dict:
    """
    학생의 모든 학습지 활동을 분석.
    반환: {
      "total_count": 총 학습지 수,
      "total_problems": 총 문항 수,
      "by_difficulty": {1: {...}, 2: {...}, ...},
      "strengths": [상위 단원들],
      "weaknesses": [하위 단원들],
    }
    """
    # 원본만 (재시 제외, 중복 점수 왜곡 방지)
    base = [a for a in activities if a.get("재시차수", 0) == 0 and a.get("점수") is not None]

    # 난이도별 집계
    by_diff: dict = defaultdict(lambda: {"count": 0, "scores": [], "problems": 0, "단원": set()})
    for a in base:
        d = a.get("난이도")
        if d is None:
            continue
        by_diff[d]["count"] += 1
        by_diff[d]["scores"].append(a["점수"])
        by_diff[d]["problems"] += a.get("문항수", 0)
        by_diff[d]["단원"].add(a["단원명"])

    difficulty_summary = {}
    for d, info in by_diff.items():
        scores = info["scores"]
        difficulty_summary[d] = {
            "label": DIFFICULTY_LABELS.get(d, f"난이도{d}"),
            "count": info["count"],
            "avg_score": round(sum(scores) / len(scores)) if scores else None,
            "total_problems": info["problems"],
            "unit_count": len(info["단원"]),
        }

    # 단원별 평균 (같은 단원 여러 건 있으면 평균)
    unit_scores: dict = defaultdict(list)
    for a in base:
        unit_scores[a["단원명"]].append(a["점수"])

    unit_avg = [
        {"단원": u, "avg_score": round(sum(s) / len(s)), "count": len(s)}
        for u, s in unit_scores.items()
    ]
    # 점수 상위/하위 (학습지 명 중에서 "주차" 식이 아닌 실제 단원명만)
    # 주간 TEST 제목은 "03월 2주 (중1)" 같은 형식이라 제외
    is_real_unit = lambda u: not re.match(r"^\d+월\s*\d+주", u)
    real_units = [x for x in unit_avg if is_real_unit(x["단원"])]
    real_units.sort(key=lambda x: x["avg_score"], reverse=True)

    strengths = [x for x in real_units if x["avg_score"] >= 85][:5]
    weaknesses = [x for x in real_units if x["avg_score"] < 70][:5]

    return {
        "total_count": len(base),
        "total_problems": sum(a.get("문항수", 0) for a in base),
        "by_difficulty": difficulty_summary,
        "strengths": strengths,
        "weaknesses": weaknesses,
    }


def build_mathflat_index(mathflat_by_key: dict) -> dict:
    """매쓰플랫 학생을 **정규화 이름** 기준으로 색인한다.

    원본 키는 (school_level, grade, name) 이지만 매쓰플랫 Excel의 이름에는
    앞뒤·중간 공백이 섞여 들어오는 경우가 있어 원문 그대로 비교하면
    진도계획표 학생과 매칭되지 않는다.

    반환: {
      "by_key":  {(norm_name, level, grade): (원본키, evals)},
      "by_name": {norm_name: [(원본키, evals), ...]},
    }
    """
    by_key: dict = {}
    by_name: dict = defaultdict(list)
    for orig_key, evals in mathflat_by_key.items():
        level, grade, name = orig_key
        by_key.setdefault(student_key(level, grade, name), (orig_key, evals))
        by_name[normalize_student_name(name)].append((orig_key, evals))
    return {"by_key": by_key, "by_name": dict(by_name)}


def _empty_evals() -> dict:
    return {"weekly_evals": [], "unit_evals": [], "all_activities": []}


def _find_mathflat_evals(
    mathflat_index: dict,
    level: str,
    grade,
    name: str,
) -> tuple[dict, str, str, str | None]:
    """
    진도계획표 학생(level, grade, name)에 해당하는 매쓰플랫 평가 데이터를 찾는다.

    매칭 순서:
      1) (정규화 이름, 학교급, 학년) 완전 일치
      2) 정규화 이름이 매쓰플랫 전체에서 **유일**하면 학년이 달라도 연결 (개발 경고)
      3) 동명이인이 여러 명이면 오매칭 방지를 위해 연결하지 않고 경고만 남김

    반환: (evals_dict, eval_level, eval_grade, dev_warning)
      - evals_dict: weekly_evals / unit_evals / all_activities 를 담은 dict (없으면 빈 dict)
      - eval_level/eval_grade: 전국평균 키 매칭에 쓸 매쓰플랫 기준 학교급/학년
      - dev_warning: 학년 불일치 등 개발 확인용 메시지 (학부모 출력 X) 또는 None
    """
    hit = mathflat_index["by_key"].get(student_key(level, grade, name))
    if hit is not None:
        (lv, gr, _), evals = hit
        return evals, lv, str(gr), None

    same_name = mathflat_index["by_name"].get(normalize_student_name(name), [])

    # 학년이 달라도 동명이 1명뿐이면 같은 학생으로 보고 평가 연결 (개발 경고만)
    if len(same_name) == 1:
        (lv, gr, _), evals = same_name[0]
        warn = (
            f"매쓰플랫 학년({lv} {gr})과 진도계획표 학년({level} {grade}) 불일치 "
            f"— 진도계획표 기준으로 생성, 평가는 동명 학생 데이터 연결."
        )
        return evals, lv, str(gr), warn

    # 동명이인 다수 → 어느 쪽인지 확정 불가. 임의 연결하면 남의 점수가 나가므로 보류.
    if len(same_name) > 1:
        others = ", ".join(f"{k[0]} {k[1]}" for k, _ in same_name)
        warn = (
            f"🚨 매쓰플랫에 동명이인 {len(same_name)}명({others})이 있는데 "
            f"진도계획표 학년({level} {grade})과 일치하는 학생이 없음 "
            f"— 오매칭 방지를 위해 평가를 연결하지 않음(레이아웃 B). 운영자 확인 필요."
        )
        return _empty_evals(), level, str(grade), warn

    # 평가 데이터 없음 (진도만 있는 학생 → 레이아웃 B)
    return _empty_evals(), level, str(grade), None


def _build_record(
    *,
    code: str,
    name: str,
    level: str,
    grade,
    progress: dict | None,
    progress_source: str | None,
    evals: dict,
    eval_level: str,
    eval_grade: str,
    avg_table: dict,
    dev_warnings: list[str],
) -> dict:
    """한 학생의 최종 가통문 레코드 생성 (평가 정렬 + 전국평균 + 분석 + 시험대비 플래그)."""
    weekly = sorted(
        evals.get("weekly_evals", []),
        key=lambda e: (e.get("주차") or 99, e.get("재시차수", 0), e.get("날짜") or ""),
    )
    unit = sorted(
        evals.get("unit_evals", []),
        key=lambda e: (e.get("단원명") or "", e.get("재시차수", 0), e.get("날짜") or ""),
    )

    # 각 평가에 전국 평균 붙이기 (90% 이상은 85%로 고정 — MAX_DISPLAYED_AVG)
    # ※ 평균 키는 매쓰플랫 기준 학교급/학년(eval_level/eval_grade)을 사용해 일관성 유지
    for lst in (weekly, unit):
        for e in lst:
            key = (eval_level, eval_grade, e["단원명"])
            avg = avg_table.get(key, DEFAULT_AVG_FALLBACK)
            if avg >= 90:
                avg = int(MAX_DISPLAYED_AVG)
            e["전국평균"] = avg

    analytics = compute_student_analytics(evals.get("all_activities", []))
    pending_retests = detect_pending_retests(weekly, unit)

    # 시험대비 모드 (1) plan: 진도계획표에 "시험대비" → 이번 달 시험 계획 ("~할 예정")
    test_prep_plan = False
    if progress:
        for role in progress.get("roles", []):
            all_content = list(role.get("주차별", {}).values()) + [role.get("교재", "")]
            for c in all_content:
                if "시험" in str(c) and "대비" in str(c):
                    test_prep_plan = True
                    break

    # (2) done: 매쓰플랫에 시험 대비 흔적 → 이미 진행 ("~했습니다")
    test_prep_done = detect_test_prep_done(evals.get("all_activities", []))

    # 진도 파싱 경고를 개발 확인용으로 전달 (학부모 출력 X)
    if progress and progress.get("parse_warnings"):
        dev_warnings = list(dev_warnings) + [
            f"진도 파싱: {w}" for w in progress["parse_warnings"]
        ]

    return {
        "code": code,
        "name": name,
        "school_level": level,
        "grade": str(grade),
        "progress": progress,            # None or full progress dict
        "progress_source": progress_source,  # 진도 출처 (디버그용, 학부모 출력 X)
        "weekly_evals": weekly,
        "unit_evals": unit,
        "analytics": analytics,
        "pending_retests": pending_retests,
        "test_prep_plan": test_prep_plan,
        "test_prep_done": test_prep_done,
        "warnings": [],            # 학부모 출력용 경고 (현재 사용 안 함)
        "dev_warnings": dev_warnings,  # 개발 확인용 (렌더링 X)
        "has_evaluations": bool(weekly or unit),
        # 진도 '존재'가 아니라 진도 '내용'이 있는지로 판정 (렌더러와 동일 기준)
        "has_progress": progress_has_content(progress),
        # 실제 채점된 문항 수 (재시 포함, all_activities 단일 원천).
        # 레코드에 all_activities 전체를 싣지 않으므로 여기서 미리 계산해 저장한다.
        "completed_question_count": sum(
            _valid_question_count(a) for a in evals.get("all_activities", [])
        ),
    }


def iter_progress_roster(progress_data: dict):
    """진도계획표에서 **재원생으로 인정되는** 학생 블록만 순회한다.

    학생코드에서 학교급/학년을 뽑을 수 없는 블록(파싱 실패·머리글 등)은 건너뛰고,
    정규화 이름 기준으로 중복(과거 학년 블록)을 1차 제거한다.

    yield: (block, level, grade, norm_name)
    """
    seen: set[str] = set()
    for p in progress_data.get("students", []):
        name = p.get("name")
        lg = grade_to_level_grade(p.get("code", ""))
        if not name or not lg:
            continue
        norm = normalize_student_name(name)
        if norm in seen:
            continue
        seen.add(norm)
        yield p, lg[0], lg[1], norm


def progress_roster_names(progress_data: dict) -> set[str]:
    """진도계획표에 **개인 학생 블록**이 있는 학생의 정규화 이름 집합.

    ※ 이것만으로는 재원생 전체가 아니다. 공유 반 학생(개인 블록 없이 반 블록 진도를
      함께 쓰는 학생)은 포함되지 않으므로, 재원 판정에는 active_roster_names()를 쓸 것.
    """
    return {norm for _, _, _, norm in iter_progress_roster(progress_data)}


def find_class_blocks(progress_data: dict) -> dict[str, dict]:
    """진도계획표에서 반 블록(학생코드 == 반코드)을 찾아 {반코드: 블록}으로 반환.

    같은 반코드 블록이 여러 개면 첫 번째를 사용한다. 반 블록은 특정 대표 학생
    이름이 아니라 **반코드**로 식별하므로, 반 대표가 바뀌어도 동작한다.
    """
    blocks: dict[str, dict] = {}
    for p in progress_data.get("students", []):
        code = p.get("code")
        if code in OVERRIDE_CLASS_CODES and code not in blocks:
            blocks[code] = p
    return blocks


def valid_shared_class_students(progress_data: dict) -> dict[str, str]:
    """공유 반 진도로 재원이 확인되는 학생 → {정규화 이름: 반코드}.

    CLASS_PROGRESS_OVERRIDES에 등록되어 있고 **그 반 블록이 현재 진도계획표에
    실제로 존재**하는 학생만 포함한다. 반 블록이 없으면 하드코딩된 이름만으로는
    절대 재원생으로 인정하지 않는다(퇴원생 부활 방지).
    """
    class_blocks = find_class_blocks(progress_data)
    return {
        normalize_student_name(name): cls
        for name, cls in CLASS_PROGRESS_OVERRIDES.items()
        if cls in class_blocks
    }


def active_roster_names(progress_data: dict) -> set[str]:
    """현재 재원생의 정규화 이름 집합 (★ 재원 판정의 단일 기준).

        active = 개인 진도 블록 보유 학생 ∪ 반 블록이 존재하는 공유 반 학생

    중3S2처럼 개인 블록 없이 반 블록 진도를 공유하는 학생도 재원생이다.
    """
    return progress_roster_names(progress_data) | set(valid_shared_class_students(progress_data))


def progress_roster_keys(progress_data: dict) -> set[tuple[str, str, str]]:
    """현재 재원생의 student_key 집합 — 생성 직전 방어적 필터링에 사용."""
    return {
        student_key(level, grade, block["name"])
        for block, level, grade, _ in iter_progress_roster(progress_data)
    }


def active_student_keys(records: list[dict]) -> set[tuple[str, str, str]]:
    """레코드 목록에서 student_key 집합 추출."""
    return {record_student_key(r) for r in records}


def filter_records_to_roster(
    records: list[dict],
    roster_names: set[str],
) -> tuple[list[dict], list[dict]]:
    """레코드를 현재 재원생 명단 기준으로 걸러낸다.

    UI 세션에 남아 있던 과거 레코드가 최종 생성에 섞이는 것을 막기 위한
    **2차 방어선**이다. 반환: (통과한 레코드, 제외된 레코드)

    ※ roster_names에는 반드시 active_roster_names()(개인 블록 ∪ 공유 반) 결과를
      넘길 것. progress_roster_names()만 넘기면 공유 반 학생이 생성 직전에
      사라진다(미리보기엔 보이는데 최종 생성에서 누락되는 버그).
    """
    kept, dropped = [], []
    for r in records:
        target = kept if normalize_student_name(r.get("name")) in roster_names else dropped
        target.append(r)
    return kept, dropped


def find_excluded_students(
    all_mathflat: dict,
    progress_data: dict,
) -> list[dict]:
    """매쓰플랫에는 있으나 현재 진도계획표에 없는 학생 목록(진단 전용).

    build_student_records()의 반환 형식을 바꾸면 호출부가 연쇄로 깨지므로
    제외 학생은 이 별도 함수로 조회한다. 생성 대상에는 절대 포함되지 않는다.

    판정 순서:
      1) 개인 진도 블록이 있으면 재원생 → 제외 안 함
      2) 없으면 CLASS_PROGRESS_OVERRIDES 확인
      3) 공유 반 매핑이 있고 그 반 블록이 진도계획표에 존재하면 재원생 → 제외 안 함
      4) 둘 다 아닐 때만 제외 학생으로 처리

    반환 원소: {
      "name", "grade"(예: "중2"), "school_level", "grade_num",
      "reason", "has_mathflat_data", "has_progress",
      "mathflat_evaluation_count",
    }
    """
    active = active_roster_names(progress_data)          # 개인 블록 ∪ 유효 공유 반
    override_names = {normalize_student_name(n) for n in CLASS_PROGRESS_OVERRIDES}

    excluded: list[dict] = []
    seen: set[tuple[str, str, str]] = set()
    for (level, grade, name), evals in all_mathflat.get("by_grade_name", {}).items():
        norm = normalize_student_name(name)
        if norm in active:
            continue          # 개인 블록 또는 유효한 공유 반 블록으로 재원 확인됨
        key = student_key(level, grade, name)
        if key in seen:
            continue
        seen.add(key)

        reason = "현재 진도계획표에 없음"
        if norm in override_names:
            # 공유 반 매핑은 있는데 그 반 블록 자체가 진도계획표에 없는 경우
            cls = CLASS_PROGRESS_OVERRIDES.get(name) or next(
                (c for n, c in CLASS_PROGRESS_OVERRIDES.items()
                 if normalize_student_name(n) == norm), "?"
            )
            reason = f"지정된 공유 반 진도 블록('{cls}')을 진도계획표에서 찾을 수 없음"

        excluded.append({
            "name": name,
            "grade": f"{LEVEL_SHORT.get(level, '?')}{grade}",
            "school_level": level,
            "grade_num": str(grade),
            "reason": reason,
            "has_mathflat_data": True,
            "has_progress": False,
            "mathflat_evaluation_count": (
                len(evals.get("weekly_evals", [])) + len(evals.get("unit_evals", []))
            ),
        })

    level_order = {"초등학교": 0, "중학교": 1, "고등학교": 2}
    excluded.sort(key=lambda e: (
        level_order.get(e["school_level"], 9),
        int(e["grade_num"]) if str(e["grade_num"]).isdigit() else 9,
        e["name"],
    ))
    return excluded


def build_student_records(
    all_mathflat: dict,
    progress_data: dict,
) -> list[dict]:
    """
    매쓰플랫 + 진도계획표를 병합하여 학생별 통합 레코드 생성.

    ★ 가통문 생성 대상(roster)의 단일 기준은 **현재 진도계획표** 다.

        재원생 = 개인 진도 블록 보유 학생 ∪ 반 블록이 존재하는 공유 반 학생

      - 매쓰플랫은 그 학생의 평가 데이터를 보완하는 입력일 뿐, 학생을 새로 만들지 않는다.
      - 개인 블록도 유효한 공유 반도 없는 학생(퇴원·과거 학생)은 제외(개발 로그 + 진단 파일).
      - 진도계획표에만 있고 평가가 없는 학생은 유지 → 레이아웃 B(평가 없음).

    ★ 공유 반 진도(CLASS_PROGRESS_OVERRIDES):
      - 중3S2처럼 개인 블록 없이 반 블록 진도를 함께 쓰는 반이 존재한다.
      - 지정 학생은 진도계획표의 반코드(예: 중3S2) 블록 진도를 항상 사용하며,
        개인 블록이 따로 있어도 반 블록이 우선이다.
      - 재원 근거는 '하드코딩된 이름'이 아니라 '진도계획표에 존재하는 반 블록'이다.
        반 블록이 없으면 매핑에 이름이 있어도 생성하지 않는다(퇴원생 부활 방지).
      - 반 블록은 반코드로 직접 조회하므로 특정 대표 학생 이름에 의존하지 않는다.

    ★ 이름 비교는 normalize_student_name()으로 공백을 제거한 뒤 수행하므로
      "김 민수" / " 김민수 " 같은 표기 차이로 재원생이 잘못 제외되지 않는다.
    """
    mathflat_by_key = all_mathflat["by_grade_name"]
    mathflat_index = build_mathflat_index(mathflat_by_key)
    avg_table = compute_national_averages(all_mathflat["raw"])

    # 반 블록(반코드 == 학생코드) 인덱스 — 공유 반 학생의 진도 원천.
    class_blocks = find_class_blocks(progress_data)

    records: list[dict] = []
    roster_names: set[str] = set()

    # 진도 비움 처리된 강제 적용 학생(반 블록 부재) — 운영자 경고용
    overrides_blanked: list[str] = []        # roster엔 있으나 진도 비움

    # 반 매핑 조회도 정규화 이름 기준 (매핑 dict 표기 흔들림 방어)
    overrides_by_norm = {
        normalize_student_name(nm): cls
        for nm, cls in CLASS_PROGRESS_OVERRIDES.items()
    }

    # ===== 1) 진도계획표 학생 = canonical roster (유일한 재원 판정 기준) =====
    for p, level, grade, norm_name in iter_progress_roster(progress_data):
        name = p["name"]
        dev_warnings: list[str] = []
        override_cls = overrides_by_norm.get(norm_name)

        if override_cls:
            block = class_blocks.get(override_cls)
            if block is not None:
                # 반 블록 우선 — 개인 블록이 있어도 반 진도를 사용
                progress = block
                progress_source = override_cls
                code = override_cls
                level, grade = grade_to_level_grade(override_cls)
            else:
                # 반 블록이 없음 → 개인/타반 진도를 절대 사용하지 않고 진도 영역을 비운다.
                #   (요구사항: '중3S2 학생은 중3S2 계획표만 사용' — 개인 fallback 금지)
                progress = None
                progress_source = None
                code = p["code"]
                dev_warnings.append(
                    f"🚨 '{override_cls}' 반 진도 블록이 진도계획표에 없음 "
                    f"— 진도 영역을 비우고 생성(개인/타반 진도 미적용). 운영자 확인 필요."
                )
                overrides_blanked.append(name)
        else:
            progress = p
            progress_source = "self"
            code = p["code"]

        evals, ev_level, ev_grade, ev_warn = _find_mathflat_evals(
            mathflat_index, level, grade, name
        )
        if ev_warn:
            dev_warnings.append(ev_warn)

        records.append(_build_record(
            code=code, name=name, level=level, grade=grade,
            progress=progress, progress_source=progress_source,
            evals=evals, eval_level=ev_level, eval_grade=ev_grade,
            avg_table=avg_table, dev_warnings=dev_warnings,
        ))
        roster_names.add(norm_name)

    # ===== 2) 공유 반 학생 추가 (★ 그 반 블록이 진도계획표에 실제로 있을 때만) =====
    # 중3S2처럼 개인 블록 없이 반 블록 진도를 함께 쓰는 학생도 엄연한 재원생이다.
    # 재원 근거는 '하드코딩된 이름'이 아니라 '진도계획표에 존재하는 반 블록'이다.
    #   반 블록 O → 재원생으로 인정하고 반 진도 사용
    #   반 블록 X → 이름이 매핑에 있어도 생성하지 않음 (퇴원생 부활 방지)
    overrides_no_class_block: list[str] = []
    for name, cls in CLASS_PROGRESS_OVERRIDES.items():
        norm = normalize_student_name(name)
        if norm in roster_names:
            continue                      # 1)에서 개인 블록으로 이미 처리됨
        block = class_blocks.get(cls)
        if block is None:
            overrides_no_class_block.append(name)
            continue
        lg = grade_to_level_grade(cls)
        if not lg:
            continue
        level, grade = lg
        evals, ev_level, ev_grade, ev_warn = _find_mathflat_evals(
            mathflat_index, level, grade, name
        )
        records.append(_build_record(
            code=cls, name=name, level=level, grade=grade,
            progress=block, progress_source=cls,
            evals=evals, eval_level=ev_level, eval_grade=ev_grade,
            avg_table=avg_table, dev_warnings=[ev_warn] if ev_warn else [],
        ))
        roster_names.add(norm)

    # ===== 개발/운영자 로그 (학부모 출력 X — stderr → 실행 콘솔에 표시) =====
    excluded = [
        f"{lv} {gr} {nm}"
        for (lv, gr, nm) in mathflat_by_key.keys()
        if normalize_student_name(nm) not in roster_names
    ]
    if excluded:
        print(
            f"[merge] 진도계획표 미존재로 제외된 매쓰플랫 학생 {len(excluded)}명: "
            f"{', '.join(excluded)}",
            file=sys.stderr,
        )
    if overrides_blanked:
        print(
            f"[merge] 🚨 강제 반 진도({sorted(OVERRIDE_CLASS_CODES)}) 블록을 진도계획표에서 "
            f"찾지 못해 진도를 비움(roster 유지): {overrides_blanked}. "
            f"진도계획표에 반 블록이 있는지 운영자 확인 필요.",
            file=sys.stderr,
        )
    if overrides_no_class_block:
        print(
            f"[merge] 🚨 지정된 공유 반 진도 블록({sorted(OVERRIDE_CLASS_CODES)})을 "
            f"진도계획표에서 찾을 수 없어 생성 제외: {overrides_no_class_block}. "
            f"재원생이면 진도계획표에 반 블록을 추가하세요.",
            file=sys.stderr,
        )

    # 정렬: 학교급 → 학년 → 학생코드
    level_order = {"초등학교": 0, "중학교": 1, "고등학교": 2}
    records.sort(key=lambda r: (
        level_order.get(r["school_level"], 9),
        int(r["grade"]) if str(r["grade"]).isdigit() else 9,
        r["code"], r["name"],
    ))

    return records


def main():
    if len(sys.argv) < 3:
        print("사용법: python merge_student_data.py <연도> <월>")
        print("예시:   python merge_student_data.py 2026 4")
        sys.exit(1)

    year = int(sys.argv[1])
    month = int(sys.argv[2])

    base = Path(__file__).parent.parent
    output_dir = base / "output"
    progress_json = output_dir / f"progress_{year}_{month:02d}.json"

    if not progress_json.exists():
        print(f"❌ {progress_json.name} 없음. 먼저 parse_progress.py 실행.")
        sys.exit(1)

    mf = load_mathflat_all(output_dir)
    pg = load_progress(progress_json)
    records = build_student_records(mf, pg)
    excluded_students = find_excluded_students(mf, pg)

    out_path = output_dir / f"merged_{year}_{month:02d}.json"
    with out_path.open("w", encoding="utf-8") as f:
        json.dump({
            "year": year,
            "month": month,
            "students": records,
        }, f, ensure_ascii=False, indent=2)

    # 진단 파일: 왜 특정 학생이 제외됐는지 사후 확인용 (점수·학습 상세는 넣지 않음)
    excl_path = output_dir / f"excluded_students_{year}_{month:02d}.json"
    with excl_path.open("w", encoding="utf-8") as f:
        json.dump(excluded_students, f, ensure_ascii=False, indent=2)

    # 리포트
    n_total = len(records)
    n_both = sum(1 for r in records if r["has_evaluations"] and r["has_progress"])
    n_only_math = sum(1 for r in records if r["has_evaluations"] and not r["has_progress"])
    n_only_prog = sum(1 for r in records if not r["has_evaluations"] and r["has_progress"])

    print(f"✅ 병합 완료: {year}년 {month}월")
    print(f"   생성 대상 (현재 재원생): {n_total}명")
    print(f"     ├─ 완전 (매쓰플랫 + 진도계획표 ): {n_both}명")
    print(f"     ├─ 매쓰플랫만 있음 ⚠️: {n_only_math}명")
    print(f"     └─ 진도계획표만 있음 (평가 없음): {n_only_prog}명")
    print(f"   자동 제외 (진도계획표에 없음): {len(excluded_students)}명")
    for e in excluded_students:
        print(f"     · {e['grade']} {e['name']} | 평가 {e['mathflat_evaluation_count']}건 | {e['reason']}")
    print()
    print("   ⚠️ 경고 대상 학생:")
    has_warn = False
    for r in records:
        if r["warnings"]:
            has_warn = True
            for w in r["warnings"]:
                print(f"     · {r['code']} {r['name']}: {w}")
    if not has_warn:
        print("     (없음)")

    print()
    print("   👤 샘플 학생 (상위 5명):")
    for r in records[:5]:
        n_w = len(r["weekly_evals"])
        n_u = len(r["unit_evals"])
        roles = "+".join(x["role"] for x in (r["progress"]["roles"] if r["progress"] else []))
        print(f"     {r['code']:8s} {r['name']:5s} | 주간평가 {n_w}건, 선행평가 {n_u}건 | 진도({roles or 'X'})")

    print(f"\n   출력: {out_path}")
    print(f"   진단: {excl_path}")


if __name__ == "__main__":
    main()
