"""
대한민국 법정공휴일 계산 (대체공휴일 포함) — `holidays` 라이브러리 래퍼.

가통문 달력에서 공휴일 날짜를 빨간 글씨로 표시하기 위한 헬퍼.
- 입력 연/월 기준으로 동적 계산 (특정 연도 하드코딩 없음).
- 대체공휴일(설/추석/어린이날/광복절/개천절 등 일요일 겹침)도 라이브러리가 반영.
- 제헌절은 국경일이지만 '관공서의 공휴일'(휴무)이 아니므로 제외한다.
"""

from __future__ import annotations

import sys

_MISSING_MSG = (
    "[holiday] holidays 라이브러리를 불러오지 못했습니다. "
    "공휴일 빨간 표시가 비활성화됩니다 — requirements.txt 설치 상태를 확인하세요 "
    "(pip install -r requirements.txt)."
)

try:
    import holidays as _holidays
except Exception:  # 라이브러리 미설치 — 조용히 넘기지 않고 즉시 경고
    _holidays = None

_warned = False


def _warn_missing_once() -> None:
    """holidays 미로드를 운영자가 알 수 있게 stderr로 1회 경고."""
    global _warned
    if not _warned:
        print(_MISSING_MSG, file=sys.stderr)
        _warned = True


# 라이브러리 import 자체가 실패하면 모듈 로드 시점에 즉시 1회 경고
if _holidays is None:
    _warn_missing_once()

# 국경일이지만 관공서 공휴일(휴무일)이 아닌 항목 → 달력 빨간색 제외.
# (holidays 라이브러리는 제헌절을 SouthKorea PUBLIC 으로 포함하지만 실제로는 휴무 아님)
# holidays 라이브러리는 로케일/버전에 따라 한국어("제헌절") 또는 영어("Constitution Day")로
# 이름을 돌려주므로 두 표기를 모두 등록한다.
NON_PUBLIC_HOLIDAY_NAMES = {"Constitution Day", "제헌절"}


def get_kr_holiday_days(year: int, month: int) -> set[int]:
    """
    주어진 연·월의 대한민국 공휴일 '일(day)' 번호 집합을 반환.

    예) get_kr_holiday_days(2026, 3) -> {1, 2}  (삼일절 + 대체공휴일)

    holidays 라이브러리가 없으면 경고 후 빈 집합을 반환(렌더링은 중단되지 않음).
    """
    if _holidays is None:
        _warn_missing_once()
        return set()

    try:
        kr = _holidays.SouthKorea(years=year)
    except Exception:  # pragma: no cover - 예기치 못한 라이브러리 오류 방어
        return set()

    days: set[int] = set()
    for d, name in kr.items():
        if d.year != year or d.month != month:
            continue
        # 이름이 ';' 로 합쳐질 수 있음(예: "Buddha's Birthday; Children's Day").
        # 구성 요소가 전부 비공휴일(제헌절 등)일 때만 제외.
        parts = [p.strip() for p in str(name).split(";")]
        if parts and all(p in NON_PUBLIC_HOLIDAY_NAMES for p in parts):
            continue
        days.add(d.day)
    return days
