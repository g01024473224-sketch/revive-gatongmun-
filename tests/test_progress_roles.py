"""진도계획표 본행·선행 파싱/병합/렌더링 회귀 테스트.

사용자 피드백: "선행과 본행이 모두 있는데 본행만 가통문에 입력" /
"진도계획표에 내용이 있는데 가통문은 공란".
"""
import openpyxl
import pytest

import merge_student_data as M
import parse_progress as P
import render_gatongmun as R
from fixtures import ev, evals_block, make_mathflat, make_progress, prog_block


# ===================== 역할 라벨 정규화 (테스트 6) =====================

@pytest.mark.parametrize("raw,expected", [
    ("본행", "본행"), ("선행", "선행"),
    ("본 행", "본행"), ("선 행", "선행"),          # 중간 공백
    ("  본행  ", "본행"),                          # 앞뒤 공백
    ("본행1", "본행1"), ("본행 1", "본행1"),
    ("선행2", "선행2"), ("선행 2", "선행2"),
    ("본행진도", "본행"), ("선행진도", "선행"),
    ("본행계획", "본행"),
    ("본행+선행", "본행+선행"),
    ("복습", "복습"),                              # 명시적 allowlist
])
def test_6_role_label_normalization(raw, expected):
    assert P.normalize_role_label(raw) == expected


@pytest.mark.parametrize("raw", [
    "교재", "담당T", "2026.0", "4월", "1주차", "",
    "수학Ⅱ", "미적분", "(비움새)",                 # 과목명·메모는 역할이 아님
    "본행은 이번 달에 진도를 많이 나갔습니다",       # 긴 설명문 오인 금지
])
def test_6b_non_role_labels_rejected(raw):
    assert P.normalize_role_label(raw) is None


# ===================== 진도 유효성 공통 기준 (테스트 7·8·9) =====================

def test_7_textbook_only_is_valid():
    assert P.progress_item_has_content({"교재": "쎈 3-1", "주차별": {}}) is True


def test_8_weeks_only_is_valid():
    assert P.progress_item_has_content({"교재": "", "주차별": {1: "1. 다항식"}}) is True


def test_9_label_only_is_not_valid():
    assert P.progress_item_has_content({"교재": "", "주차별": {}}) is False
    assert P.progress_item_has_content({"교재": "-", "주차별": {2: "  "}}) is False


def test_9b_merge_and_render_share_the_same_rule():
    """병합과 렌더링이 서로 다른 has_progress 기준을 쓰면 안 된다."""
    empty = {"roles": [{"role": "본행", "교재": "", "주차별": {}}]}
    filled = {"roles": [{"role": "본행", "교재": "쎈", "주차별": {}}]}
    assert M.progress_has_content(empty) is False
    assert M.progress_has_content(filled) is True
    assert R._role_has_content(filled["roles"][0]) is True
    assert R._role_has_content(empty["roles"][0]) is False


def test_9c_has_progress_false_when_content_empty():
    """내용이 없으면 has_progress=False (반대로 내용이 있으면 절대 False 아님)."""
    mf = make_mathflat([("중학교", "1", "가", evals_block(weekly=[ev("정수", 80, week=1)]))])
    empty_block = {"code": "중1A", "name": "가", "month": 4, "roles": [], "tab": "t", "year": 2026}
    recs = M.build_student_records(mf, {"students": [empty_block]})
    # roles가 비면 진도 없음으로 취급
    assert recs == [] or recs[0]["has_progress"] is False


# ===================== xlsx 파싱 통합 (테스트 4·5) =====================

def _write_block(ws, r0, c0, code, name, labels, books, weeks, month=4):
    """학생 블록 하나를 시트에 기록. labels/books/weeks는 컬럼별 dict."""
    ws.cell(r0, c0, f"{code} {name}")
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


def test_4_main_and_ahead_both_parsed(tmp_path):
    """본행·선행이 모두 있으면 둘 다 파싱된다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    _write_block(ws, 2, 3, "중1A", "홍길동",
                 labels={4: "본행", 6: "선행"},
                 books={4: "쎈 1-1", 6: "개념원리 1-2"},
                 weeks={4: {1: "1. 소인수분해"}, 6: {1: "1. 기본도형"}})
    p = tmp_path / "t.xlsx"
    wb.save(p)

    data = P.parse_progress_workbook(p, 2026, 4)
    roles = data["students"][0]["roles"]
    assert [r["role"] for r in roles] == ["본행", "선행"]
    assert roles[0]["교재"] == "쎈 1-1" and roles[1]["교재"] == "개념원리 1-2"


def test_5_four_roles_all_preserved(tmp_path):
    """본행1·본행2·선행1·선행2 네 항목이 모두 보존된다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    _write_block(ws, 2, 3, "중3A", "김사랑",
                 labels={4: "본행1", 6: "본행2", 8: "선행 1", 10: "선행2"},
                 books={4: "교재A", 6: "교재B", 8: "교재C", 10: "교재D"},
                 weeks={4: {1: "A1"}, 6: {1: "B1"}, 8: {1: "C1"}, 10: {1: "D1"}})
    p = tmp_path / "t.xlsx"
    wb.save(p)

    roles = P.parse_progress_workbook(p, 2026, 4)["students"][0]["roles"]
    assert [r["role"] for r in roles] == ["본행1", "본행2", "선행1", "선행2"]
    assert [r["교재"] for r in roles] == ["교재A", "교재B", "교재C", "교재D"]


def test_unlabeled_data_column_is_not_dropped(tmp_path):
    """역할 라벨이 없어도 교재/주차 데이터가 있으면 버리지 않고 경고를 남긴다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    _write_block(ws, 2, 3, "중1A", "이라벨",
                 labels={4: "본행"},                       # 6번 컬럼은 라벨 없음
                 books={4: "쎈 1-1", 6: "프린트"},
                 weeks={4: {1: "1. 소인수분해"}, 6: {1: "1.1 유리수"}})
    p = tmp_path / "t.xlsx"
    wb.save(p)

    stu = P.parse_progress_workbook(p, 2026, 4)["students"][0]
    assert len(stu["roles"]) == 2, "라벨 없는 진도 컬럼이 사라졌다"
    assert stu["roles"][1]["교재"] == "프린트"
    assert any("추정" in w for w in stu.get("parse_warnings", []))


def test_label_only_column_not_emitted(tmp_path):
    """라벨만 있고 내용이 없는 컬럼은 진도 항목으로 만들지 않는다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    _write_block(ws, 2, 3, "중1A", "박빈칸",
                 labels={4: "본행", 6: "선행"},
                 books={4: "쎈 1-1"},                      # 6번은 교재/주차 모두 없음
                 weeks={4: {1: "1. 소인수분해"}})
    p = tmp_path / "t.xlsx"
    wb.save(p)

    roles = P.parse_progress_workbook(p, 2026, 4)["students"][0]["roles"]
    assert [r["role"] for r in roles] == ["본행"]


# ===================== 렌더링 (테스트 10) =====================

def _render_one(student, year=2026, month=4):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    R.render_student_sheet(wb, student, year, month, notice_text="● 공지")
    ws = wb.worksheets[0]
    texts = [c.value for row in ws.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.strip()]
    return texts


def _student_with_roles(roles, has_evals=True):
    return {
        "code": "중1A", "name": "홍길동", "school_level": "중학교", "grade": "1",
        "progress": {"month": 4, "roles": roles}, "progress_source": "self",
        "weekly_evals": [dict(ev("정수와유리수", 80, week=1), 전국평균=75)] if has_evals else [],
        "unit_evals": [], "analytics": {}, "pending_retests": [],
        "test_prep_plan": False, "test_prep_done": False,
        "warnings": [], "dev_warnings": [],
        "has_evaluations": has_evals, "has_progress": True,
    }


def test_10_both_roles_reach_final_cells():
    """JSON에 본행·선행 2개가 있으면 최종 셀에 둘 다 나타난다 (회귀)."""
    roles = [
        {"role": "본행", "role_index": 1, "교재": "쎈 1-1", "주차별": {1: "1. 소인수분해"}},
        {"role": "선행", "role_index": 1, "교재": "개념원리 1-2", "주차별": {1: "1. 기본도형"}},
    ]
    texts = _render_one(_student_with_roles(roles))
    assert "본행" in texts and "선행" in texts
    assert "쎈 1-1" in texts and "개념원리 1-2" in texts
    assert "1. 소인수분해" in texts and "1. 기본도형" in texts


def test_10b_four_roles_all_reach_final_cells():
    """★ 이전에는 zip()이 3개에서 잘려 4번째 역할이 사라졌다."""
    roles = [
        {"role": "본행1", "role_index": 1, "교재": "교재A", "주차별": {1: "A1"}},
        {"role": "본행2", "role_index": 1, "교재": "교재B", "주차별": {1: "B1"}},
        {"role": "선행1", "role_index": 1, "교재": "교재C", "주차별": {1: "C1"}},
        {"role": "선행2", "role_index": 1, "교재": "교재D", "주차별": {1: "D1"}},
    ]
    texts = _render_one(_student_with_roles(roles))
    for t in ("교재A", "교재B", "교재C", "교재D", "A1", "B1", "C1", "D1"):
        assert t in texts, f"{t} 누락"


def test_10c_three_roles_not_hidden_in_spacer_column():
    """3개일 때 세 번째가 여백 컬럼(F)에 들어가 보이지 않던 문제."""
    roles = [
        {"role": "본행", "role_index": 1, "교재": "교재A", "주차별": {1: "A1"}},
        {"role": "선행", "role_index": 1, "교재": "교재B", "주차별": {1: "B1"}},
        {"role": "복습", "role_index": 1, "교재": "교재C", "주차별": {1: "C1"}},
    ]
    texts = _render_one(_student_with_roles(roles))
    for t in ("교재A", "교재B", "교재C"):
        assert t in texts
    # 좁은 폭에서 세 번째 구간이 F(여백)로 넘어가면 안 됨
    ranges = R._role_ranges_for(3, full_width=False)
    assert all(end <= "E" for _, end in ranges), f"여백 컬럼 침범: {ranges}"


def test_10d_layout_b_also_renders_all_roles():
    """레이아웃 B(평가 없음)에서도 모든 항목이 표시된다."""
    roles = [
        {"role": "본행", "role_index": 1, "교재": "교재A", "주차별": {1: "A1"}},
        {"role": "선행", "role_index": 1, "교재": "교재B", "주차별": {1: "B1"}},
        {"role": "선행", "role_index": 2, "교재": "교재C", "주차별": {1: "C1"}},
    ]
    s = _student_with_roles(roles, has_evals=False)
    texts = _render_one(s)
    for t in ("교재A", "교재B", "교재C"):
        assert t in texts


def test_10e_display_order_main_then_ahead():
    """표시 순서: 본행 → 본행2 → 선행 → 선행2."""
    roles = [
        {"role": "선행", "role_index": 1, "교재": "선행교재", "주차별": {1: "S1"}},
        {"role": "본행", "role_index": 1, "교재": "본행교재", "주차별": {1: "B1"}},
    ]
    texts = _render_one(_student_with_roles(roles))
    assert texts.index("본행교재") < texts.index("선행교재")


# ===================== 공유 반 / 동명이인 (테스트 11·12) =====================

def test_11_shared_class_same_progress_separate_evals():
    class_block = prog_block("중3S2", "박관우", "반공통교재")
    pg = make_progress([class_block])
    mf = make_mathflat([
        ("중학교", "3", "박관우", evals_block(weekly=[ev("A", 80, week=1)])),
        ("중학교", "3", "박태상", evals_block(weekly=[ev("B", 70, week=1), ev("C", 90, week=2)])),
        ("중학교", "3", "이정원", evals_block(unit=[ev("D", 60)])),
        ("중학교", "3", "주소연", evals_block(weekly=[ev("E", 85, week=1)])),
    ])
    by = {r["name"]: r for r in M.build_student_records(mf, pg)}

    for nm in ("박관우", "박태상", "이정원", "주소연"):
        assert by[nm]["progress"]["roles"] == class_block["roles"]      # 동일 진도
    counts = {nm: len(by[nm]["weekly_evals"]) + len(by[nm]["unit_evals"])
              for nm in ("박관우", "박태상", "이정원", "주소연")}
    assert counts == {"박관우": 1, "박태상": 2, "이정원": 1, "주소연": 1}  # 개별 평가 유지


def test_12_homonym_progress_not_cross_linked():
    """다른 학년 동명이인의 진도가 서로 섞이지 않는다."""
    pg = make_progress([
        prog_block("중1A", "김동명", "중1교재"),
        prog_block("중3A", "김동명", "중3교재"),   # 같은 이름, 다른 학년
    ])
    mf = make_mathflat([
        ("중학교", "1", "김동명", evals_block(weekly=[ev("정수", 80, week=1)])),
    ])
    recs = M.build_student_records(mf, pg)
    # 이름 기준 dedup으로 1명만 생성되며, 그 진도는 첫 블록 것이어야 한다
    assert len(recs) == 1
    assert recs[0]["progress"]["roles"][0]["교재"] == "중1교재"
    assert "중3교재" not in [
        role["교재"] for r in recs if r["progress"] for role in r["progress"]["roles"]
    ]
