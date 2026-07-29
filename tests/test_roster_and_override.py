"""요구사항 2·3 — roster=진도계획표, 중3S2 반 진도 강제 적용 회귀 테스트."""
import merge_student_data as M
from fixtures import ev, evals_block, make_mathflat, prog_block, make_progress


def _by_name(records):
    return {r["name"]: r for r in records}


# ===================== 요구사항 2: roster = 진도계획표 =====================

def test_only_progress_students_in_roster():
    """매쓰플랫에만 있는 과거 학생은 제외, 진도계획표 학생만 생성 대상."""
    mf = make_mathflat([
        ("중학교", "1", "현재학생", evals_block(weekly=[ev("정수와유리수", 80, week=1)])),
        ("중학교", "1", "과거학생", evals_block(weekly=[ev("문자와식", 90, week=1)])),
    ])
    pg = make_progress([prog_block("중1A", "현재학생", "RPM")])

    recs = M.build_student_records(mf, pg)
    names = {r["name"] for r in recs}

    assert "현재학생" in names
    assert "과거학생" not in names           # 진도계획표에 없으므로 제외
    assert names == {"현재학생"}


def test_progress_only_student_kept_as_layout_b():
    """진도계획표에만 있고 평가 없는 학생은 유지 → 레이아웃 B."""
    mf = make_mathflat([
        ("중학교", "1", "평가있는학생", evals_block(weekly=[ev("정수", 80, week=1)])),
    ])
    pg = make_progress([
        prog_block("중1A", "평가있는학생", "RPM"),
        prog_block("중1A", "신규학생", "개념원리"),   # 매쓰플랫 평가 없음
    ])

    recs = M.build_student_records(mf, pg)
    by = _by_name(recs)

    assert "신규학생" in by
    nb = by["신규학생"]
    assert nb["has_progress"] is True
    assert nb["has_evaluations"] is False     # 레이아웃 B 조건
    assert by["평가있는학생"]["has_evaluations"] is True


def test_cache_scenario_withdrawn_student_not_resurrected():
    """과거 실행/매쓰플랫에 기록이 남아도 진도계획표에 없으면 절대 부활 안 됨."""
    mf = make_mathflat([
        ("중학교", "3", "재학생", evals_block(weekly=[ev("이차함수", 70, week=1)])),
        ("중학교", "3", "퇴원생", evals_block(
            weekly=[ev("삼각비", 88, week=1)],
            unit=[ev("원의성질", 75)],
        )),
    ])
    pg = make_progress([prog_block("중3A", "재학생", "쎈")])

    recs = M.build_student_records(mf, pg)
    names = {r["name"] for r in recs}
    assert "퇴원생" not in names
    assert "재학생" in names


# ===================== 요구사항 3: 중3S2 강제 적용 =====================

S2_FOUR = ["주소연", "이정원", "박태상", "박관우"]


def test_class_override_applies_to_enrolled_members():
    """중3S2 블록이 있으면 **진도계획표에 등록된** 매핑 학생이 그 진도를 사용, 개인 블록은 무시.

    ※ 정책 변경(퇴원생 차단): 예전에는 진도계획표에 없는 매핑 학생도 force-add 했으나,
      이제 재원 판정은 진도계획표만 한다. 주소연은 블록이 없으므로 생성되지 않는다.
    """
    class_block = prog_block("중3S2", "박관우", "쎈수학3(상)", "풍산자필수유형")
    personal_taesang = prog_block("중3A", "박태상", "박태상개인교재")
    personal_jeongwon = prog_block("중3A", "이정원", "이정원개인교재")
    # 주소연은 진도계획표에 개인 블록조차 없음 (반 블록으로만 등장)
    pg = make_progress([class_block, personal_taesang, personal_jeongwon])

    mf = make_mathflat([
        ("중학교", "3", nm, evals_block(weekly=[ev("이차방정식", 80, week=1)]))
        for nm in S2_FOUR
    ])

    recs = M.build_student_records(mf, pg)
    by = _by_name(recs)

    for nm in ("박관우", "박태상", "이정원"):
        assert nm in by, f"{nm} 누락"
        r = by[nm]
        assert r["progress_source"] == "중3S2", f"{nm} 진도 출처 != 중3S2"
        assert r["code"] == "중3S2"
        assert r["school_level"] == "중학교" and r["grade"] == "3"
        # 진도 내용이 반 블록과 동일해야 함
        assert r["progress"]["roles"] == class_block["roles"], f"{nm} 진도 불일치"

    # 진도계획표에 블록이 없는 매핑 학생은 부활하지 않음
    assert "주소연" not in by

    # 개인 블록 교재가 어떤 학생 출력에도 섞이지 않아야 함
    all_교재 = [
        role["교재"]
        for r in recs if r["progress"]
        for role in r["progress"]["roles"]
    ]
    assert "박태상개인교재" not in all_교재
    assert "이정원개인교재" not in all_교재


def test_class_override_missing_block_blanks_progress_no_personal_fallback():
    """중3S2 블록이 없으면 개인 진도로 대체하지 않고 진도를 비운다(개인 fallback 제거)."""
    # 박태상만 개인 블록 보유, 중3S2 반 블록은 없음. 주소연은 진도계획표에 전혀 없음.
    personal_taesang = prog_block("중3A", "박태상", "박태상개인교재")
    pg = make_progress([personal_taesang])

    mf = make_mathflat([
        ("중학교", "3", "박태상", evals_block(weekly=[ev("이차방정식", 80, week=1)])),
        ("중학교", "3", "주소연", evals_block(weekly=[ev("이차방정식", 80, week=1)])),
    ])

    recs = M.build_student_records(mf, pg)
    by = _by_name(recs)

    # 박태상: roster엔 남되 진도 비움(progress=None), 개인 교재 미노출 + 강한 경고
    assert "박태상" in by
    t = by["박태상"]
    assert t["progress"] is None
    assert t["has_progress"] is False
    assert t["progress_source"] is None
    assert any("중3S2" in w for w in t["dev_warnings"])

    # 어떤 학생 출력에도 박태상 개인 교재가 섞이면 안 됨
    all_교재 = [
        role["교재"]
        for r in recs if r["progress"]
        for role in r["progress"]["roles"]
    ]
    assert "박태상개인교재" not in all_교재

    # 주소연: 개인 블록도 반 블록도 없음 → 잘못된 진도로 부활하지 않음 (제외)
    assert "주소연" not in by


def test_override_student_with_personal_block_prefers_class_block():
    """개인 블록이 있어도 중3S2 반 블록이 존재하면 반 블록이 우선."""
    class_block = prog_block("중3S2", "박관우", "반공통교재")
    personal_taesang = prog_block("중3B", "박태상", "박태상개인교재")
    pg = make_progress([class_block, personal_taesang])

    mf = make_mathflat([
        ("중학교", "3", "박태상", evals_block(weekly=[ev("이차방정식", 80, week=1)])),
        ("중학교", "3", "박관우", evals_block(weekly=[ev("이차방정식", 80, week=1)])),
    ])

    recs = M.build_student_records(mf, pg)
    by = _by_name(recs)
    assert by["박태상"]["progress"]["roles"] == class_block["roles"]
    assert by["박태상"]["progress_source"] == "중3S2"


# ----- 요구사항 3 명시적 4-시나리오 매트릭스 (피드백 필수 테스트) -----

def _mf_four():
    return make_mathflat([
        ("중학교", "3", nm, evals_block(weekly=[ev("이차방정식", 80, week=1)]))
        for nm in S2_FOUR
    ])


def test_matrix_1_class_present_personal_present():
    """① 반 블록 O + 개인 블록 O → 4명 모두 중3S2 진도."""
    class_block = prog_block("중3S2", "박관우", "반공통")
    pg = make_progress([
        class_block,
        prog_block("중3A", "박태상", "개인T"),
        prog_block("중3A", "이정원", "개인J"),
        prog_block("중3A", "주소연", "개인S"),
    ])
    by = _by_name(M.build_student_records(_mf_four(), pg))
    for nm in S2_FOUR:
        assert by[nm]["progress"]["roles"] == class_block["roles"]
        assert by[nm]["progress_source"] == "중3S2"


def test_matrix_2_class_present_personal_absent():
    """② 반 블록 O + 개인 블록 X → 반 블록에 이름이 있는 학생만 생성.

    ※ 정책 변경(퇴원생 차단): force-add 제거. 반 블록은 '진도 출처'일 뿐
      '재원 명단'이 아니므로, 자기 블록이 없는 3명은 생성 대상이 아니다.
    """
    class_block = prog_block("중3S2", "박관우", "반공통")
    pg = make_progress([class_block])  # 나머지 3명 개인 블록 없음
    by = _by_name(M.build_student_records(_mf_four(), pg))

    assert by["박관우"]["progress"]["roles"] == class_block["roles"]
    assert by["박관우"]["progress_source"] == "중3S2"
    for nm in ("주소연", "이정원", "박태상"):
        assert nm not in by, f"{nm}이(가) force-add로 부활함"


def test_matrix_3_class_absent_personal_present():
    """③ 반 블록 X + 개인 블록 O → 개인 진도가 출력되지 않음(진도 비움)."""
    pg = make_progress([
        prog_block("중3A", "박태상", "개인T"),
        prog_block("중3A", "이정원", "개인J"),
    ])
    recs = M.build_student_records(_mf_four(), pg)
    by = _by_name(recs)
    for nm in ("박태상", "이정원"):
        assert nm in by
        assert by[nm]["progress"] is None          # 개인 진도 미사용
        assert by[nm]["has_progress"] is False
    all_교재 = [
        role["교재"] for r in recs if r["progress"] for role in r["progress"]["roles"]
    ]
    assert "개인T" not in all_교재 and "개인J" not in all_교재


def test_matrix_4_class_absent_personal_absent():
    """④ 반 블록 X + 개인 블록 X → 매쓰플랫/캐시로 부활하지 않음(제외)."""
    pg = make_progress([prog_block("중1A", "무관학생", "아무교재")])
    by = _by_name(M.build_student_records(_mf_four(), pg))
    for nm in S2_FOUR:
        assert nm not in by   # 진도계획표에 반·개인 블록 모두 없으므로 미생성


def test_force_add_bound_to_class_block_existence():
    """force-add는 '반 블록 존재'에 묶여야 함: 반 블록 없으면 매쓰플랫만으로 추가 금지."""
    # 진도계획표에 중3S2 반 블록도, 4명 개인 블록도 전혀 없음 (다른 학생만 존재)
    pg = make_progress([prog_block("중3A", "다른학생", "교재")])
    mf = _mf_four()  # 매쓰플랫에는 4명 전부 존재
    names = {r["name"] for r in M.build_student_records(mf, pg)}
    assert names == {"다른학생"}
    for nm in S2_FOUR:
        assert nm not in names
