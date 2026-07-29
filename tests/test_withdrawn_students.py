"""퇴원생(진도계획표 미등록 학생) 차단 회귀 테스트.

정책: **현재 진도계획표에 있는 학생 = 현재 재원생**. 그 외에는 매쓰플랫 평가가
아무리 많아도, 반 강제 매핑에 이름이 있어도 가통문을 만들지 않는다.
"""
import merge_student_data as M
from fixtures import ev, evals_block, make_mathflat, prog_block, make_progress


def _by_name(records):
    return {r["name"]: r for r in records}


def _excl_by_name(excluded):
    return {e["name"]: e for e in excluded}


# ===================== 테스트 1: 매쓰플랫 O / 진도계획표 X =====================

def test_1_mathflat_only_student_excluded_and_listed():
    """매쓰플랫에만 있는 학생은 생성 대상에서 빠지고, 제외 목록에 나타난다."""
    mf = make_mathflat([
        ("중학교", "2", "재원생", evals_block(weekly=[ev("일차함수", 82, week=1)])),
        ("중학교", "2", "퇴원생", evals_block(
            weekly=[ev("연립방정식", 88, week=1), ev("연립방정식", 91, week=2)],
            unit=[ev("부등식", 76)],
        )),
    ])
    pg = make_progress([prog_block("중2A", "재원생", "쎈")])

    recs = M.build_student_records(mf, pg)
    excluded = M.find_excluded_students(mf, pg)

    # 생성 대상에 없음
    assert {r["name"] for r in recs} == {"재원생"}

    # 제외 목록에 있음 + 필수 필드 확인
    by = _excl_by_name(excluded)
    assert set(by) == {"퇴원생"}
    e = by["퇴원생"]
    assert e["grade"] == "중2"
    assert e["reason"] == "현재 진도계획표에 없음"
    assert e["has_mathflat_data"] is True
    assert e["has_progress"] is False
    assert e["mathflat_evaluation_count"] == 3   # weekly 2 + unit 1


def test_1b_excluded_student_never_reaches_render_input():
    """제외 학생은 render_gatongmun 입력(merged students)에 절대 포함되지 않는다."""
    mf = make_mathflat([
        ("초등학교", "5", "현재", evals_block(weekly=[ev("분수", 90, week=1)])),
        ("초등학교", "5", "과거", evals_block(weekly=[ev("소수", 70, week=1)])),
    ])
    pg = make_progress([prog_block("초5A", "현재", "디딤돌")])

    recs = M.build_student_records(mf, pg)
    # 최종 xlsx는 이 목록 그대로 시트를 만든다 → 시트 수 == 재원생 수
    assert len(recs) == 1
    assert all(r["name"] != "과거" for r in recs)


# ============ 테스트 2: 진도계획표 O / 매쓰플랫 X → 레이아웃 B ============

def test_2_progress_only_student_included_as_layout_b():
    mf = make_mathflat([
        ("중학교", "1", "평가있음", evals_block(weekly=[ev("정수", 80, week=1)])),
    ])
    pg = make_progress([
        prog_block("중1A", "평가있음", "RPM"),
        prog_block("중1A", "평가없음", "개념원리"),
    ])

    by = _by_name(M.build_student_records(mf, pg))

    assert "평가없음" in by
    assert by["평가없음"]["has_evaluations"] is False   # 레이아웃 B
    assert by["평가없음"]["has_progress"] is True
    # 진도계획표에 있으므로 제외 목록에는 없어야 함
    assert "평가없음" not in _excl_by_name(M.find_excluded_students(mf, pg))


# ==================== 테스트 3: 양쪽 모두 존재 (정상) ====================

def test_3_student_in_both_sources_unchanged():
    mf = make_mathflat([
        ("중학교", "3", "정상학생", evals_block(
            weekly=[ev("이차함수", 85, week=1)],
            unit=[ev("삼각비", 78)],
        )),
    ])
    pg = make_progress([prog_block("중3A", "정상학생", "쎈수학3(상)", "풍산자")])

    by = _by_name(M.build_student_records(mf, pg))
    r = by["정상학생"]

    assert r["has_evaluations"] is True and r["has_progress"] is True
    assert len(r["weekly_evals"]) == 1 and len(r["unit_evals"]) == 1
    assert r["progress"]["roles"][0]["교재"] == "쎈수학3(상)"
    assert M.find_excluded_students(mf, pg) == []


# ==================== 테스트 4: 이름 공백 차이 매칭 ====================

def test_4_whitespace_variants_match_same_student():
    """앞뒤/중간/연속/전각 공백이 달라도 같은 학생으로 매칭된다."""
    assert M.normalize_student_name("김민수") == "김민수"
    assert M.normalize_student_name(" 김민수 ") == "김민수"
    assert M.normalize_student_name("김 민수") == "김민수"
    assert M.normalize_student_name("김  민수") == "김민수"
    assert M.normalize_student_name("김　민수") == "김민수"      # 전각 공백
    assert M.normalize_student_name("김​민수") == "김민수"  # 제로폭
    assert M.normalize_student_name(None) == ""


def test_4b_spaced_mathflat_name_still_gets_evaluations():
    """매쓰플랫 이름에 공백이 섞여도 평가가 연결되고, 잘못 제외되지 않는다."""
    mf = make_mathflat([
        ("중학교", "2", " 김 민수 ", evals_block(weekly=[ev("일차함수", 84, week=1)])),
    ])
    pg = make_progress([prog_block("중2A", "김민수", "쎈")])

    recs = M.build_student_records(mf, pg)
    excluded = M.find_excluded_students(mf, pg)

    assert len(recs) == 1
    r = recs[0]
    assert r["name"] == "김민수"                 # 표시는 진도계획표의 정상 이름
    assert r["has_evaluations"] is True          # 평가는 정상 연결
    assert len(r["weekly_evals"]) == 1
    assert excluded == []                        # 잘못 제외되지 않음


def test_4c_spaced_name_not_double_counted_as_excluded():
    """공백 표기 차이 학생이 '제외 목록'에도 동시에 뜨지 않아야 한다."""
    mf = make_mathflat([
        ("중학교", "2", "이 서준", evals_block(weekly=[ev("확률", 77, week=1)])),
        ("중학교", "2", "진짜퇴원", evals_block(weekly=[ev("확률", 60, week=1)])),
    ])
    pg = make_progress([prog_block("중2A", "이서준", "쎈")])

    names = {r["name"] for r in M.build_student_records(mf, pg)}
    excl = {e["name"] for e in M.find_excluded_students(mf, pg)}

    assert names == {"이서준"}
    assert excl == {"진짜퇴원"}


# ============ 테스트 5: 기존 merged 캐시에 퇴원생이 남아 있는 상태 ============

def test_5_stale_records_filtered_by_roster():
    """세션/캐시에 남은 과거 레코드는 현재 재원생 명단으로 걸러진다."""
    mf = make_mathflat([
        ("중학교", "1", "현재생", evals_block(weekly=[ev("정수", 80, week=1)])),
    ])
    pg = make_progress([prog_block("중1A", "현재생", "RPM")])
    current = M.build_student_records(mf, pg)

    # 지난달 merged 파일에서 살아남은 퇴원생 레코드를 흉내 (ai_comment 캐시까지 보유)
    stale = dict(current[0])
    stale["name"] = "지난달퇴원생"
    stale["ai_comment"] = "지난달에 생성된 코멘트"

    roster = M.active_roster_names(pg)
    kept, dropped = M.filter_records_to_roster(current + [stale], roster)

    assert [r["name"] for r in kept] == ["현재생"]
    assert [r["name"] for r in dropped] == ["지난달퇴원생"]


def test_5b_roster_names_are_normalized():
    pg = make_progress([prog_block("중1A", "박하늘", "RPM")])
    assert M.progress_roster_names(pg) == {"박하늘"}
    # 공백 섞인 레코드도 재원생으로 통과
    rec = {"name": " 박 하늘 ", "school_level": "중학교", "grade": "1"}
    kept, dropped = M.filter_records_to_roster([rec], M.progress_roster_names(pg))
    assert kept and not dropped


# ============ 테스트 6: FORCED_CLASS 학생이 진도계획표에 없음 ============

S2_FOUR = ["주소연", "이정원", "박태상", "박관우"]


def _mf_four():
    return make_mathflat([
        ("중학교", "3", nm, evals_block(weekly=[ev("이차방정식", 80, week=1)]))
        for nm in S2_FOUR
    ])


def test_6_shared_class_block_present_all_four_enrolled():
    """[공유 반 테스트 1] 중3S2 반 블록이 있으면 개인 블록이 없어도 4명 모두 재원생."""
    class_block = prog_block("중3S2", "박관우", "반공통교재")
    pg = make_progress([class_block])   # 4명 모두 개인 블록 없음

    recs = M.build_student_records(_mf_four(), pg)
    by = _by_name(recs)
    excluded = _excl_by_name(M.find_excluded_students(_mf_four(), pg))

    for nm in S2_FOUR:
        assert nm in by, f"{nm} 누락 — 공유 반 재원생이 제외됨"
        assert by[nm]["progress_source"] == "중3S2"
        assert by[nm]["progress"]["roles"] == class_block["roles"]
        # 제외 목록에 나타나면 안 됨
        assert nm not in excluded, f"{nm}이(가) 제외 목록에 잘못 표시됨"

    # 평가 데이터는 학생별로 각각 연결 (진도만 공유)
    for nm in S2_FOUR:
        assert by[nm]["has_evaluations"] is True
    # 학생별로 1장씩 → 시트명이 서로 달라야 함
    sheets = {f"{by[nm]['code']}_{by[nm]['name']}" for nm in S2_FOUR}
    assert len(sheets) == 4


def test_6b_shared_class_block_missing_none_enrolled():
    """[공유 반 테스트 2] 반 블록이 없으면 매핑에 이름이 있어도 자동 포함하지 않는다."""
    pg = make_progress([prog_block("중1A", "무관학생", "아무교재")])   # 중3S2 블록 없음

    recs = M.build_student_records(_mf_four(), pg)
    names = {r["name"] for r in recs}
    excluded = _excl_by_name(M.find_excluded_students(_mf_four(), pg))

    for nm in S2_FOUR:
        assert nm not in names, f"{nm}이(가) 반 블록 없이 부활함"
        # 빈 진도로 잘못 생성되지 않고, 제외 사유가 명확해야 함
        assert nm in excluded
        assert "공유 반 진도 블록" in excluded[nm]["reason"]
        assert "중3S2" in excluded[nm]["reason"]


def test_6c_shared_class_block_wins_over_personal_block():
    """개인 블록이 있어도 반 블록이 우선이고, 개인 교재는 노출되지 않는다."""
    class_block = prog_block("중3S2", "박관우", "반공통교재")
    pg = make_progress([
        class_block,
        prog_block("중3A", "박태상", "박태상개인교재"),
        prog_block("중3A", "이정원", "이정원개인교재"),
    ])

    by = _by_name(M.build_student_records(_mf_four(), pg))

    for nm in S2_FOUR:
        assert by[nm]["progress_source"] == "중3S2"
        assert by[nm]["code"] == "중3S2"
        assert by[nm]["progress"]["roles"] == class_block["roles"]
    all_교재 = [
        role["교재"]
        for r in by.values() if r["progress"]
        for role in r["progress"]["roles"]
    ]
    assert "박태상개인교재" not in all_교재
    assert "이정원개인교재" not in all_교재


def test_6d_shared_class_students_survive_pre_generation_filter():
    """[공유 반 테스트 4] 공유 반 학생이 생성 직전 2차 필터에서 제거되지 않는다."""
    class_block = prog_block("중3S2", "박관우", "반공통교재")
    pg = make_progress([class_block, prog_block("중1A", "개인블록학생", "RPM")])

    records = M.build_student_records(_mf_four(), pg)

    # ★ 개인 블록만 보는 명단으로 거르면 4명이 사라진다 (회귀 방지용 대조군)
    personal_only = M.progress_roster_names(pg)
    _, dropped_wrong = M.filter_records_to_roster(records, personal_only)
    assert {r["name"] for r in dropped_wrong} == {"주소연", "이정원", "박태상"}

    # 실제 사용하는 active 명단으로는 아무도 탈락하지 않아야 한다
    active = M.active_roster_names(pg)
    kept, dropped = M.filter_records_to_roster(records, active)
    assert not dropped
    for nm in S2_FOUR:
        assert nm in {r["name"] for r in kept}


def test_6e_active_roster_is_union_of_personal_and_shared():
    """재원생 집합 = 개인 블록 학생 ∪ 유효 공유 반 학생."""
    class_block = prog_block("중3S2", "박관우", "반공통교재")
    pg = make_progress([class_block, prog_block("중1A", "개인학생", "RPM")])

    assert M.progress_roster_names(pg) == {"박관우", "개인학생"}
    assert set(M.valid_shared_class_students(pg)) == set(S2_FOUR)
    assert M.active_roster_names(pg) == set(S2_FOUR) | {"개인학생"}

    # 반 블록이 없으면 공유 반 집합이 비고, active == 개인 블록 집합
    pg_no_class = make_progress([prog_block("중1A", "개인학생", "RPM")])
    assert M.valid_shared_class_students(pg_no_class) == {}
    assert M.active_roster_names(pg_no_class) == {"개인학생"}


# ============ 테스트 7: 진도 40명 / 매쓰플랫 48명 규모 시나리오 ============

def test_7_roster_size_is_bounded_by_progress_sheet():
    enrolled = [f"재원{i:02d}" for i in range(40)]
    withdrawn = [f"퇴원{i:02d}" for i in range(8)]

    mf = make_mathflat([
        ("중학교", "2", nm, evals_block(weekly=[ev("일차함수", 80, week=1)]))
        for nm in enrolled + withdrawn
    ])
    pg = make_progress([prog_block("중2A", nm, "쎈") for nm in enrolled])

    recs = M.build_student_records(mf, pg)
    excluded = M.find_excluded_students(mf, pg)

    assert len(recs) == 40
    assert len(excluded) == 8
    assert {r["name"] for r in recs} == set(enrolled)
    assert {e["name"] for e in excluded} == set(withdrawn)

    # 사용자가 3명 체크 해제 → 최종 생성은 37명 (최대 40명을 넘지 않음)
    selected = recs[:37]
    kept, dropped = M.filter_records_to_roster(selected, M.active_roster_names(pg))
    assert len(kept) == 37 and not dropped


# ==================== 동명이인 오매칭 방지 ====================

def test_homonym_across_grades_not_mismatched():
    """같은 이름이 여러 학년에 있으면 임의 연결하지 않고 경고만 남긴다."""
    mf = make_mathflat([
        ("중학교", "1", "김동명", evals_block(weekly=[ev("정수", 95, week=1)])),
        ("중학교", "2", "김동명", evals_block(weekly=[ev("일차함수", 55, week=1)])),
    ])
    # 진도계획표에는 중3 김동명 (양쪽 어디와도 학년 불일치)
    pg = make_progress([prog_block("중3A", "김동명", "쎈")])

    recs = M.build_student_records(mf, pg)
    assert len(recs) == 1
    r = recs[0]
    assert r["has_evaluations"] is False          # 남의 점수를 끌어오지 않음
    assert any("동명이인" in w for w in r["dev_warnings"])


def test_homonym_exact_grade_match_wins():
    """학년이 정확히 일치하면 동명이인이 있어도 올바른 쪽에 연결된다."""
    mf = make_mathflat([
        ("중학교", "1", "김동명", evals_block(weekly=[ev("정수", 95, week=1)])),
        ("중학교", "2", "김동명", evals_block(weekly=[ev("일차함수", 55, week=1)])),
    ])
    pg = make_progress([prog_block("중2A", "김동명", "쎈")])

    r = M.build_student_records(mf, pg)[0]
    assert r["has_evaluations"] is True
    assert r["weekly_evals"][0]["단원명"] == "일차함수"
