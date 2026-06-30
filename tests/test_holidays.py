"""요구사항 1 — 공휴일 계산 단위 테스트."""
import holidays_kr
from holidays_kr import get_kr_holiday_days


def test_march_2026_independence_day_and_substitute():
    # 삼일절(3/1, 일) + 대체공휴일(3/2, 월)
    days = get_kr_holiday_days(2026, 3)
    assert 1 in days
    assert 2 in days  # 평일(월) 대체공휴일도 포함


def test_may_2026_children_and_buddha():
    days = get_kr_holiday_days(2026, 5)
    assert 5 in days     # 어린이날
    assert 24 in days    # 부처님오신날(일)
    assert 25 in days    # 대체공휴일(월)


def test_constitution_day_excluded():
    # 제헌절(7/17)은 국경일이나 공휴일(휴무)이 아님 → 빨간색 제외
    days = get_kr_holiday_days(2026, 7)
    assert 17 not in days


def test_common_single_day_holidays():
    assert 1 in get_kr_holiday_days(2026, 1)    # 신정
    assert 6 in get_kr_holiday_days(2026, 6)    # 현충일
    assert 15 in get_kr_holiday_days(2026, 8)   # 광복절
    assert 3 in get_kr_holiday_days(2026, 10)   # 개천절
    assert 9 in get_kr_holiday_days(2026, 10)   # 한글날
    assert 25 in get_kr_holiday_days(2026, 12)  # 크리스마스


def test_non_holiday_weekday_absent():
    # 3월에 평일이며 공휴일 아닌 날(예: 3/10)은 집합에 없어야 함
    days = get_kr_holiday_days(2026, 3)
    assert 10 not in days


def test_missing_library_warns_not_silent(monkeypatch, capsys):
    """라이브러리 미로드 시 조용히 무시하지 않고 stderr 경고 + 빈 집합."""
    monkeypatch.setattr(holidays_kr, "_holidays", None)
    monkeypatch.setattr(holidays_kr, "_warned", False)

    result = holidays_kr.get_kr_holiday_days(2026, 3)

    assert result == set()
    err = capsys.readouterr().err
    assert "holidays" in err and "requirements.txt" in err
