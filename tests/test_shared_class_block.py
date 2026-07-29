"""공유 반(중3S2) 블록 탐지·생성 회귀 테스트.

배경: 공유 반 전용 탭의 헤더는 학생 이름 없이 반 코드만("중3S2") 적혀 있는데,
is_student_name()이 이름을 요구해 이 블록을 전혀 보지 못했다.
과거 표기("중3S2 박관우")가 남아 있을 때만 우연히 동작했다.
"""
import openpyxl
import pytest

import comment_policy as CP
import merge_student_data as M
import parse_progress as P
import render_gatongmun as R
from fixtures import ev, evals_block, make_mathflat, make_progress, prog_block

S2 = ["박관우", "박태상", "이정원", "주소연"]


def _shared_block(code="중3S2", 본행="중3-1 풍산자 필수유형", 선행="공통수학1 개념원리"):
    """이름 없는 공유 반 블록 (전용 탭 형태)."""
    b = prog_block(code, "", 본행, 선행)
    b["name"] = ""
    b["is_shared_class"] = True
    return b


def _mf_four(counts=(200, 300, 400, 500)):
    return make_mathflat([
        ("중학교", "3", nm, {
            "weekly_evals": [ev("이차방정식", 80, week=1)],
            "unit_evals": [],
            "all_activities": [dict(ev("이차방정식", 80, week=1), 문항수=n)],
        })
        for nm, n in zip(S2, counts)
    ])


# ===================== 헤더 탐지 =====================

@pytest.mark.parametrize("cell,shared", [
    ("중3S2", True), ("중2U2", True), ("초6U1", True), ("고1S2", True),
    ("중3S2 박관우", False),          # 개인 블록 표기
    ("교재", False), ("담당T", False), ("4월", False), ("1주차", False),
    ("중3", False),                   # 영문자 없는 학년 라벨
    ("이번 달 진도 계획입니다", False),  # 일반 설명문
    ("", False),
])
def test_shared_class_header_detection(cell, shared):
    assert P.is_shared_class_header(cell) is shared


def test_personal_and_shared_headers_are_distinct():
    assert P.is_student_name("중3S2 박관우") and not P.is_shared_class_header("중3S2 박관우")
    assert P.is_shared_class_header("중3S2") and not P.is_student_name("중3S2")


# ===================== xlsx 파싱 =====================

def _write_shared_tab(ws, r0, c0, code, labels, books, weeks, month=4):
    ws.cell(r0, c0, code)                       # 이름 없이 코드만
    for cc, lbl in labels.items():
        ws.cell(r0 + 2, cc, lbl)
    mr = r0 + 3
    ws.cell(mr, c0 - 1, f"{month}월")
    ws.cell(mr, c0, "교재")
    for cc, b in books.items():
        ws.cell(mr, cc, b)
    ws.cell(mr + 1, c0, "담당T")
    for i in range(1, 5):
        ws.cell(mr + 1 + i, c0, f"{i}주차")
        for cc, wk in weeks.items():
            if i in wk:
                ws.cell(mr + 1 + i, cc, wk[i])


def test_shared_class_tab_is_parsed(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "중3S2"
    _write_shared_tab(ws, 2, 3, "중3S2",
                      labels={4: "선행", 6: "본행"},
                      books={4: "공통수학1 개념원리", 6: "중3-1 풍산자 필수유형"},
                      weeks={4: {1: "제곱근"}, 6: {1: "시험 대비"}})
    p = tmp_path / "t.xlsx"
    wb.save(p)

    data = P.parse_progress_workbook(p, 2026, 4)
    blocks = [s for s in data["students"] if s["code"] == "중3S2"]
    assert len(blocks) == 1, "공유 반 블록이 파싱되지 않았다"
    b = blocks[0]
    assert b["is_shared_class"] is True
    assert b["name"] == ""
    assert {r["role"] for r in b["roles"]} == {"본행", "선행"}


def test_multiple_shared_blocks_not_collapsed(tmp_path):
    """공유 반 블록은 name이 모두 빈 문자열 — 이름 기준 dedup으로 뭉개지면 안 된다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    _write_shared_tab(ws, 2, 3, "중3S2", {4: "본행"}, {4: "교재A"}, {4: {1: "A"}})
    _write_shared_tab(ws, 14, 3, "중2U2", {4: "본행"}, {4: "교재B"}, {4: {1: "B"}})
    p = tmp_path / "t.xlsx"
    wb.save(p)

    codes = {s["code"] for s in P.parse_progress_workbook(p, 2026, 4)["students"]}
    assert {"중3S2", "중2U2"} <= codes


# ===================== 1·2. 네 명 모두 포함 =====================

def test_1_shared_block_only_all_four_included():
    """공유 반 블록만 있고 개인 블록은 하나도 없어도 네 명 모두 포함."""
    pg = make_progress([_shared_block()])
    by = {r["name"]: r for r in M.build_student_records(_mf_four(), pg)}
    for nm in S2:
        assert nm in by, f"{nm} 누락"
        assert by[nm]["progress_source"] == "중3S2"
        assert by[nm]["code"] == "중3S2"


def test_2_legacy_named_block_still_treats_all_four_equally():
    """과거 표기('중3S2 박관우')만 있어도 네 명 모두 공유 반 방식으로 포함."""
    pg = make_progress([prog_block("중3S2", "박관우", "반공통")])
    by = {r["name"]: r for r in M.build_student_records(_mf_four(), pg)}
    for nm in S2:
        assert nm in by
        assert by[nm]["roster_source"] == "progress_shared_class"
        assert by[nm]["shared_class_code"] == "중3S2"
    # 박관우만 다른 경로를 타면 안 됨
    assert len({by[nm]["roster_source"] for nm in S2}) == 1
    assert len({by[nm]["progress_source"] for nm in S2}) == 1


def test_2b_shared_block_preferred_over_legacy():
    """두 표기가 함께 있으면 전용 공유 반 블록을 사용한다."""
    pg = make_progress([
        prog_block("중3S2", "박관우", "과거표기교재"),
        _shared_block(본행="공유반교재"),
    ])
    block = M.find_class_blocks(pg)["중3S2"]
    assert block.get("is_shared_class") is True
    by = {r["name"]: r for r in M.build_student_records(_mf_four(), pg)}
    교재 = [x["교재"] for x in by["박관우"]["progress"]["roles"]]
    assert "공유반교재" in 교재 and "과거표기교재" not in 교재


# ===================== 3·4. 진도 동일 / 평가 개별 =====================

def test_3_all_four_share_identical_progress():
    pg = make_progress([_shared_block()])
    by = {r["name"]: r for r in M.build_student_records(_mf_four(), pg)}
    base = by[S2[0]]["progress"]["roles"]
    for nm in S2[1:]:
        assert by[nm]["progress"]["roles"] == base


def test_4_evaluations_and_question_counts_are_per_student():
    pg = make_progress([_shared_block()])
    by = {r["name"]: r for r in M.build_student_records(_mf_four(), pg)}
    counts = {nm: CP.calculate_completed_question_count(by[nm]) for nm in S2}
    assert counts == {"박관우": 200, "박태상": 300, "이정원": 400, "주소연": 500}


# ===================== 5·6. roster 필터 / 제외 진단 =====================

def test_5_pre_generation_filter_keeps_all_four():
    pg = make_progress([_shared_block()])
    records = M.build_student_records(_mf_four(), pg)
    kept, dropped = M.filter_records_to_roster(records, M.active_roster_names(pg))
    assert not dropped
    assert {r["name"] for r in kept} >= set(S2)


def test_6_four_not_in_excluded_list():
    pg = make_progress([_shared_block()])
    excluded = {e["name"] for e in M.find_excluded_students(_mf_four(), pg)}
    for nm in S2:
        assert nm not in excluded


# ===================== 7. 최종 Excel 시트 =====================

def test_7_all_four_sheets_created():
    pg = make_progress([_shared_block()])
    records = M.build_student_records(_mf_four(), pg)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for r in records:
        R.render_student_sheet(wb, r, 2026, 4, notice_text="● 공지")
    for nm in S2:
        assert f"중3S2_{nm}" in wb.sheetnames, f"중3S2_{nm} 시트 없음"


# ===================== 8. 블록 없음 → 자동 포함 금지 =====================

def test_8_no_shared_block_means_no_auto_inclusion():
    """중3S2 블록이 없으면 하드코딩 이름만으로 포함하지 않는다."""
    pg = make_progress([prog_block("중1A", "무관학생", "교재")])
    recs = M.build_student_records(_mf_four(), pg)
    names = {r["name"] for r in recs}
    for nm in S2:
        assert nm not in names, f"{nm}이(가) 반 블록 없이 부활함"

    excluded = {e["name"]: e for e in M.find_excluded_students(_mf_four(), pg)}
    for nm in S2:
        assert nm in excluded
        assert "공유 반 진도 블록" in excluded[nm]["reason"]
        assert "중3S2" in excluded[nm]["reason"]


def test_8b_no_shared_block_but_personal_block_keeps_student_with_warning():
    """개인 블록이 따로 있는 학생은 남기되, 잘못된 진도를 넣지 않고 경고한다."""
    pg = make_progress([prog_block("중3A", "박태상", "박태상개인교재")])
    by = {r["name"]: r for r in M.build_student_records(_mf_four(), pg)}
    assert "박태상" in by
    assert by["박태상"]["progress"] is None          # 개인 진도 미사용
    assert any("중3S2" in w for w in by["박태상"]["dev_warnings"])
    # 개인 교재가 다른 학생에게 새지 않음
    all_교재 = [role["교재"] for r in by.values() if r["progress"]
                for role in r["progress"]["roles"]]
    assert "박태상개인교재" not in all_교재


# ===================== 유령 학생 방지 =====================

def test_shared_block_does_not_create_ghost_student():
    """이름 없는 공유 반 블록이 이름 빈 학생 레코드를 만들면 안 된다."""
    pg = make_progress([_shared_block(), prog_block("중1A", "일반학생", "교재")])
    mf = make_mathflat([("중학교", "1", "일반학생",
                         evals_block(weekly=[ev("정수", 80, week=1)]))])
    recs = M.build_student_records(mf, pg)
    assert all(r["name"].strip() for r in recs), "이름 없는 유령 레코드 생성됨"
    assert "" not in M.progress_roster_names(pg)
