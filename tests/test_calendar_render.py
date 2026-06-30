"""요구사항 1 (렌더링) + 통합 — 공휴일 빨간 글씨, roster/중3S2 xlsx 검증."""
import io

from openpyxl import Workbook, load_workbook

import render_gatongmun as R
import merge_student_data as M
from fixtures import ev, evals_block, make_mathflat, prog_block, make_progress

RED = "CC0000"
BLUE = "0066CC"


def _color_endswith(cell, suffix: str) -> bool:
    c = cell.font.color
    return bool(c is not None and c.rgb is not None and str(c.rgb).endswith(suffix))


def _find_day_cells(ws, day: int):
    """달력 날짜 셀(값이 해당 일과 일치)을 모두 반환."""
    out = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == str(day):
                out.append(cell)
    return out


# ---------- render_calendar 직접 단위 테스트 ----------

def _render_cal(small: bool):
    wb = Workbook()
    ws = wb.active
    if small:
        R.render_calendar(ws, 1, 2026, 3, small=True, start_col="G", end_col="M")
    else:
        R.render_calendar(ws, 1, 2026, 3, small=False, start_col="A", end_col="M")
    return ws


def test_holiday_weekday_red_small_calendar():
    """레이아웃 A(작은 달력): 3/2 평일 대체공휴일 빨강, 3/3 평일 비공휴일은 빨강 아님."""
    ws = _render_cal(small=True)
    cells2 = _find_day_cells(ws, 2)
    assert cells2 and all(_color_endswith(c, RED) for c in cells2)   # 월요일 공휴일 → 빨강
    cells3 = _find_day_cells(ws, 3)
    assert cells3 and not any(_color_endswith(c, RED) for c in cells3)  # 평일 → 빨강 아님


def test_holiday_weekday_red_large_calendar():
    """레이아웃 B(큰 달력): 동일하게 공휴일 빨강 / 평일 비공휴일 비빨강."""
    ws = _render_cal(small=False)
    cells2 = _find_day_cells(ws, 2)
    assert cells2 and all(_color_endswith(c, RED) for c in cells2)
    cells3 = _find_day_cells(ws, 3)
    assert cells3 and not any(_color_endswith(c, RED) for c in cells3)


def test_sunday_red_saturday_blue_preserved():
    """기존 일요일=빨강 / 토요일=파랑 규칙 유지 (비공휴일 토요일)."""
    ws = _render_cal(small=False)
    # 2026-03: 1일(일) 빨강
    assert all(_color_endswith(c, RED) for c in _find_day_cells(ws, 1))
    # 3/7(토)은 비공휴일 토요일 → 파랑
    cells7 = _find_day_cells(ws, 7)
    assert cells7 and all(_color_endswith(c, BLUE) for c in cells7)


# ---------- 통합: build → render → xlsx 재검증 ----------

def _build_records_for_integration():
    class_block = prog_block("중3S2", "박관우", "쎈수학3(상)", "풍산자필수유형")
    pg = make_progress([
        class_block,
        prog_block("중3A", "박태상", "박태상개인교재"),     # 개인 블록 → 중3S2로 덮임
        prog_block("중1A", "신규학생", "개념원리"),          # 평가 없음 → 레이아웃 B
    ])
    mf = make_mathflat([
        ("중학교", "3", "박관우", evals_block(weekly=[ev("이차방정식", 80, week=1)])),
        ("중학교", "3", "박태상", evals_block(weekly=[ev("이차방정식", 75, week=1)])),
        ("중학교", "1", "과거학생", evals_block(weekly=[ev("정수", 90, week=1)])),  # 제외 대상
    ])
    return M.build_student_records(mf, pg), class_block


def test_integration_xlsx(tmp_path):
    records, class_block = _build_records_for_integration()
    names = {r["name"] for r in records}
    assert "과거학생" not in names          # roster=진도계획표
    assert {"박관우", "박태상", "신규학생"} <= names

    wb = Workbook()
    wb.remove(wb.active)
    for s in records:
        R.render_student_sheet(wb, s, 2026, 3, notice_text="● 테스트 공지")

    out = tmp_path / "가통문_test.xlsx"
    wb.save(out)

    wb2 = load_workbook(out)
    sheet_names = set(wb2.sheetnames)

    # 시트명 = code_name, 과거학생 시트 없음
    assert "중3S2_박관우" in sheet_names
    assert "중3S2_박태상" in sheet_names         # 박태상도 중3S2 코드로 생성
    assert not any("과거학생" in n for n in sheet_names)

    # 박태상 시트에 중3S2 반 교재가 들어가고 개인 교재는 없어야 함
    ws_t = wb2["중3S2_박태상"]
    all_text = "\n".join(
        str(c.value) for row in ws_t.iter_rows() for c in row if c.value
    )
    assert "쎈수학3(상)" in all_text           # 반 공통 교재
    assert "박태상개인교재" not in all_text     # 개인 블록 누출 금지

    # 공휴일 빨간 글씨: 레이아웃 A(박태상, 평가 있음) & 레이아웃 B(신규학생, 평가 없음) 모두
    for sheet in ("중3S2_박태상", "중1A_신규학생"):
        ws = wb2[sheet]
        red2 = [c for c in _find_day_cells(ws, 2) if _color_endswith(c, RED)]
        assert red2, f"{sheet}: 3/2 대체공휴일이 빨강이 아님"


def test_integration_missing_class_block_blanks_progress_in_xlsx(tmp_path):
    """시나리오 ③: 중3S2 블록 없음 + 개인 블록·평가 있음 → 개인 진도가 xlsx에 안 섞임."""
    pg = make_progress([prog_block("중3A", "박태상", "박태상개인교재")])  # 반 블록 없음
    mf = make_mathflat([
        ("중학교", "3", "박태상", evals_block(weekly=[ev("이차방정식", 75, week=1)])),
    ])
    records = M.build_student_records(mf, pg)
    t = [r for r in records if r["name"] == "박태상"][0]
    assert t["progress"] is None and t["has_evaluations"] is True  # 평가는 있고 진도는 비움

    wb = Workbook()
    wb.remove(wb.active)
    R.render_student_sheet(wb, t, 2026, 3, notice_text="● 테스트")
    out = tmp_path / "blank.xlsx"
    wb.save(out)

    ws = load_workbook(out)[wb.sheetnames[0]]
    all_text = "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    assert "박태상개인교재" not in all_text   # 개인 진도 누출 금지
    assert "수업 계획" not in all_text         # 진도 섹션 자체가 렌더되지 않음
