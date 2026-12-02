"""
리바이브 수학 가통문 자동 생성기 (Streamlit 웹 앱)

워크플로우:
1. 연도/월 선택
2. 매쓰플랫 Excel 파일 업로드 (학년별 다중)
3. 진도계획표 Google Sheet URL (또는 로컬 xlsx)
4. 공지사항 입력
5. [학생 목록 미리보기] 클릭 → 학생 목록 병합
6. 학년별 expander에서 가통문 생성 대상 학생 체크 (휴원생/고등학생 제외 등)
7. [선택한 학생으로 가통문 생성] 클릭 → AI 코멘트 + xlsx 생성
8. 완성된 xlsx 다운로드
"""

from __future__ import annotations

import json
import os
import shutil
import sys
from tempfile import TemporaryDirectory
from pathlib import Path

import streamlit as st
import streamlit_authenticator as stauth
import yaml
from dotenv import load_dotenv

# --- 스크립트 경로 등록 ---
# ※ Streamlit Cloud(Linux)에서는 현재 작업 디렉터리를 가정할 수 없으므로
#   반드시 __file__ 기준 **절대경로**로 sys.path를 구성한다.
BASE = Path(__file__).resolve().parent
SCRIPTS = BASE / "scripts"
SHARED_TEMPLATES = BASE / "output"
if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))

load_dotenv(BASE / ".env")

# 모듈 import (스크립트 재사용) — sys.path 등록 이후에만 수행
from parse_mathflat import parse_mathflat_excel
from parse_progress import parse_progress_workbook
from office_excel_upload import office_excel_upload
from office_identity import office_sign_in
from comment_policy import (
    COMMENT_QUESTION_THRESHOLD,
    calculate_completed_question_count,
)
from merge_student_data import (
    load_mathflat_all,
    load_progress,
    build_student_records,
    find_excluded_students,
    active_roster_names,
    filter_records_to_roster,
    normalize_student_name,
)

# --- 페이지 설정 ---
st.set_page_config(
    page_title="리바이브 가통문 자동 생성기",
    page_icon="📝",
    layout="wide",
)

def standalone_sign_in():
    config_path = BASE / "config.yaml"
    if "auth" in st.secrets:
        # Authenticator updates nested credentials, so give it a mutable copy.
        config = st.secrets["auth"].to_dict()
    elif config_path.exists():
        with config_path.open(encoding="utf-8") as f:
            config = yaml.safe_load(f)
    else:
        st.error(
            "❌ 인증 설정이 없습니다. "
            "로컬 실행 시 `config.yaml`을 두거나, Streamlit Cloud에서는 "
            "Settings → Secrets에 [auth] 섹션을 추가하세요."
        )
        st.stop()

    authenticator = stauth.Authenticate(
        config["credentials"],
        config["cookie"]["name"],
        config["cookie"]["key"],
        config["cookie"]["expiry_days"],
    )
    authenticator.login()

    status = st.session_state.get("authentication_status")
    if status is None:
        st.info("🔐 로그인이 필요합니다. 아이디와 비밀번호를 입력하세요.")
        st.stop()
    if status is not True:
        st.error("❌ 아이디 또는 비밀번호가 올바르지 않습니다.")
        st.stop()
    return authenticator


office_subject = office_sign_in()
authenticator = None if office_subject else standalone_sign_in()

# --- 로그인 성공 후 ---
# Keep the directory alive across Streamlit reruns of this session only.
if "generator_workspace" not in st.session_state:
    st.session_state["generator_workspace"] = TemporaryDirectory(prefix="revive-generator-")
OUTPUT = Path(st.session_state["generator_workspace"].name)
UPLOAD = OUTPUT / "uploads"
UPLOAD.mkdir(exist_ok=True)
# --- 사이드바: 기본 정보 ---
st.sidebar.title("📝 리바이브 가통문")
st.sidebar.markdown("매쓰플랫 + 진도계획표 → AI 코멘트 → 가통문 xlsx")
st.sidebar.divider()
if authenticator:
    st.sidebar.write(f"👤 {st.session_state.get('name', '')} 님")
    authenticator.logout("로그아웃", "sidebar")
else:
    st.sidebar.caption("REVIVE AI OFFICE 계정으로 연결됨")
st.sidebar.caption("업로드와 생성 파일은 이 접속 세션에만 보관됩니다.")
st.sidebar.divider()

st.sidebar.subheader("📅 대상 월")
col_y, col_m = st.sidebar.columns(2)
with col_y:
    year = st.number_input("연도", min_value=2024, max_value=2030, value=2026, step=1)
with col_m:
    month = st.number_input("월", min_value=1, max_value=12, value=4, step=1)

# API 키 상태 확인
api_status = "✅" if os.getenv("ANTHROPIC_API_KEY") else "❌"
st.sidebar.caption(f"Anthropic API 키: {api_status}")

# --- 메인 영역 ---
st.title("🧮 가통문 자동 생성기")

st.warning("⚠️ **꼭 인쇄는 '한 페이지에 모든 열 맞추기' 선택하기!!!**", icon="🖨️")

# ---------- STEP 1: 매쓰플랫 Excel 업로드 ----------
st.header("1️⃣ 매쓰플랫 Excel 업로드")
st.caption(
    "매쓰플랫에서 다운로드한 학년별 학습지 학습내역 Excel 파일을 모두 업로드하세요. "
    "파일명 예시: `이상준선생님_중1_2026년 03월_학습지 학습내역.xlsx`"
)
if office_subject:
    uploaded_files = office_excel_upload(
        "Excel 파일 (여러 개 선택 가능)", key="office_mathflat", multiple=True
    )
else:
    uploaded_files = st.file_uploader(
        "Excel 파일 (여러 개 선택 가능)", type=["xlsx"], accept_multiple_files=True
    )
    if uploaded_files:
        st.caption(f"업로드된 매쓰플랫 파일 {len(uploaded_files)}개")

# ---------- STEP 2: 진도계획표 ----------
st.header("2️⃣ 진도계획표 (Google Sheet)")
progress_source = st.radio(
    "진도계획표 가져오기 방식",
    ["공개 URL에서 자동 다운로드", "로컬 xlsx 업로드"],
    horizontal=True,
)

progress_url = ""
progress_file = None
if progress_source == "공개 URL에서 자동 다운로드":
    progress_url = st.text_input(
        "Google Sheet URL",
        value="https://docs.google.com/spreadsheets/d/13byzXWxaPeqqoVfrINvurKxq1GehXhXp_Q643M-muWA/edit",
        help="시트가 '링크가 있는 모든 사용자' 또는 공개 권한이어야 함",
    )
elif office_subject:
    progress_file = office_excel_upload("진도계획표 xlsx", key="office_progress")
else:
    progress_file = st.file_uploader("진도계획표 xlsx", type=["xlsx"], key="progress_file")

# ---------- STEP 3: 공지사항 ----------
st.header("3️⃣ 공지사항")
st.caption("학원 휴일, 시험 일정, 특강 공지 등. 모든 학생의 가통문에 동일하게 표시됩니다.")
notice_path = OUTPUT / f"notice_{int(year)}_{int(month):02d}.txt"
notice_source = notice_path if notice_path.exists() else SHARED_TEMPLATES / notice_path.name
default_notice = notice_source.read_text(encoding="utf-8") if notice_source.exists() else (
    "● \n"
    "● \n"
    "● \n"
)
notice_text = st.text_area(
    "공지사항 내용",
    value=default_notice,
    height=140,
    help="각 줄 시작에 '●' 기호를 쓰면 깔끔하게 표시됩니다.",
)

# ---------- STEP 4: AI 코멘트 설정 ----------
st.header("4️⃣ AI 코멘트 설정")
col1, col2 = st.columns(2)
with col1:
    skip_ai = st.checkbox("AI 코멘트 생략 (빠른 테스트용)", value=False)
with col2:
    force_regen = st.checkbox("기존 코멘트 무시하고 재생성", value=False)

# ---------- STEP 5: 학생 목록 미리보기 (병합) ----------
st.header("5️⃣ 학생 목록 미리보기")
st.caption(
    "먼저 매쓰플랫 + 진도계획표를 병합해 학생 목록을 확인하세요. "
    "휴원생·고등학생 등 가통문을 만들 필요가 없는 학생은 다음 단계에서 체크를 해제할 수 있습니다."
)


def _stu_key(record: dict) -> str:
    """학생 체크박스용 session_state 키.

    이름의 공백 표기가 흔들려도 같은 학생이 같은 키를 갖도록 정규화하고,
    동명이인 충돌을 막기 위해 학생코드·학교급·학년까지 포함한다.
    """
    return (
        f"stu__{record['code']}__{normalize_student_name(record['name'])}"
        f"__{record['school_level']}__{record['grade']}"
    )


def _progress_summary(record: dict) -> str:
    """진도 인식 상태 한 줄 요약 — 교사가 생성 전에 오류를 발견하기 위한 정보."""
    prog = record.get("progress") or {}
    roles = prog.get("roles") or []
    has_main = any(str(x.get("role", "")).startswith("본행") for x in roles)
    has_ahead = any(str(x.get("role", "")).startswith("선행") for x in roles)
    n_books = sum(1 for x in roles if str(x.get("교재") or "").strip())
    n_weeks = sum(len(x.get("주차별") or {}) for x in roles)
    src = record.get("progress_source")
    src_txt = "개인 진도" if src == "self" else (f"{src} 공유 반" if src else "진도 없음")
    return (
        f"본행 {'O' if has_main else 'X'} | 선행 {'O' if has_ahead else 'X'} | "
        f"교재 {n_books}개 | 주차 {n_weeks}개 | {src_txt}"
    )


def _comment_summary(record: dict) -> str:
    """완료 문항 수와 AI 코멘트 표시 여부 요약."""
    qc = calculate_completed_question_count(record)
    verdict = "AI 코멘트 생성 대상" if qc > COMMENT_QUESTION_THRESHOLD else "코멘트 미표시"
    return f"완료 문항 {qc}개 | {verdict}"


def _progress_needs_review(record: dict) -> bool:
    """진도 인식 확인이 필요한 학생인지 판정."""
    if not record.get("has_progress"):
        return True
    return any("진도 파싱" in w for w in (record.get("dev_warnings") or []))


def _clear_student_selection() -> None:
    """기존 학생 선택 상태 모두 제거."""
    for k in list(st.session_state.keys()):
        if k.startswith("stu__"):
            del st.session_state[k]


def _set_grade_selection(level: str, grade: str, value: bool) -> None:
    """학년 전체 선택/해제 콜백."""
    for r in st.session_state.get("merge_records", []):
        if r["school_level"] == level and str(r["grade"]) == str(grade):
            st.session_state[_stu_key(r)] = value


if st.button("🔍 학생 목록 미리보기", type="secondary", use_container_width=True):
    if not uploaded_files:
        st.error("매쓰플랫 Excel 파일을 하나 이상 업로드하세요.")
        st.stop()

    file_count = len(uploaded_files)
    progress_bar = st.progress(0, text=f"매쓰플랫 파일 저장 0/{file_count}개 완료")
    status = st.empty()

    try:
        # === 업로드 파일 저장 ===
        for f in UPLOAD.glob("*.xlsx"):
            f.unlink()
        saved_files = []
        for i, uf in enumerate(uploaded_files, 1):
            p = UPLOAD / uf.name
            with p.open("wb") as f:
                f.write(uf.getbuffer())
            saved_files.append(p)
            progress_bar.progress(
                round(15 * i / file_count), text=f"매쓰플랫 파일 저장 {i}/{file_count}개 완료"
            )

        # === 매쓰플랫 파싱 ===
        for jf in OUTPUT.glob("*_parsed.json"):
            jf.unlink()
        import re as _re
        progress_bar.progress(15, text=f"매쓰플랫 Excel 읽기 0/{file_count}개 완료")
        for i, xlsx in enumerate(saved_files, 1):
            status.info(f"📊 매쓰플랫 Excel 읽는 중 ({i}/{file_count}) · {xlsx.name}")
            data = parse_mathflat_excel(xlsx)
            m = _re.search(r"(초\d|중\d)", xlsx.name)
            key = m.group(1) if m else xlsx.stem
            out_path = OUTPUT / f"{key}_parsed.json"
            with out_path.open("w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2, default=str)
            progress_bar.progress(
                15 + round(30 * i / file_count), text=f"매쓰플랫 Excel 읽기 {i}/{file_count}개 완료"
            )

        # === 진도계획표 로드 ===
        if progress_source == "공개 URL에서 자동 다운로드":
            status.info("📅 Google에서 진도계획표 다운로드 중…")
            import urllib.request
            m = _re.search(r"/d/([^/]+)", progress_url)
            if not m:
                st.error("URL에서 Sheet ID를 추출할 수 없습니다.")
                st.stop()
            sheet_id = m.group(1)
            export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
            progress_xlsx_path = OUTPUT / "진도계획표_전체.xlsx"
            urllib.request.urlretrieve(export_url, progress_xlsx_path)
        else:
            if not progress_file:
                st.error("진도계획표 파일을 업로드하세요.")
                st.stop()
            progress_xlsx_path = OUTPUT / "진도계획표_전체.xlsx"
            with progress_xlsx_path.open("wb") as f:
                f.write(progress_file.getbuffer())

        status.info("📅 진도계획표 Excel 읽는 중…")
        progress_data = parse_progress_workbook(progress_xlsx_path, int(year), int(month))
        progress_json = OUTPUT / f"progress_{int(year)}_{int(month):02d}.json"
        with progress_json.open("w", encoding="utf-8") as f:
            json.dump(progress_data, f, ensure_ascii=False, indent=2)
        progress_bar.progress(80, text="학생별 데이터 병합 중…")

        # === 병합 ===
        # ★ 생성 대상(roster)의 유일한 기준은 **방금 읽은 진도계획표**다.
        #   매쓰플랫에만 있는 학생(퇴원생 등)은 records에 들어오지 않는다.
        status.info("🔗 학생별 데이터 병합 중...")
        mf = load_mathflat_all(OUTPUT)
        pg = load_progress(progress_json)
        records = build_student_records(mf, pg)
        excluded_students = find_excluded_students(mf, pg)

        # 진단 파일 — 왜 특정 학생이 빠졌는지 사후 확인용
        excluded_json = OUTPUT / f"excluded_students_{int(year)}_{int(month):02d}.json"
        with excluded_json.open("w", encoding="utf-8") as f:
            json.dump(excluded_students, f, ensure_ascii=False, indent=2)
        progress_bar.progress(100, text="학생 목록 준비 완료")

        # 세션에 저장 — 학생 선택 UI에서 사용
        # ※ 이전 미리보기의 레코드/체크 상태는 여기서 완전히 교체된다(퇴원생 잔류 방지).
        _clear_student_selection()
        st.session_state["merge_records"] = records
        st.session_state["excluded_students"] = excluded_students
        # 개인 블록 ∪ 공유 반 학생 — 생성 직전 2차 필터에서 동일 기준을 써야
        # 미리보기엔 보이던 공유 반 학생이 최종 생성에서 사라지지 않는다.
        st.session_state["roster_names"] = sorted(active_roster_names(pg))
        st.session_state["merge_year"] = int(year)
        st.session_state["merge_month"] = int(month)
        # 기본값: 모든 학생 선택
        for r in records:
            st.session_state[_stu_key(r)] = True

        msg = f"✅ 병합 완료 — 현재 재원생 {len(records)}명. 아래에서 학생을 선택하세요."
        if excluded_students:
            msg += f" (진도계획표에 없어 자동 제외 {len(excluded_students)}명)"
        status.success(msg)
        # 학생 목록 섹션으로 자동 스크롤되도록 rerun
        st.rerun()

    except Exception as e:
        status.error(f"❌ 미리보기 오류: {e}")
        import traceback
        with st.expander("상세 오류"):
            st.code(traceback.format_exc())


# ---------- STEP 6: 학생 선택 ----------
if "merge_records" in st.session_state:
    st.divider()
    st.header("6️⃣ 가통문 생성 대상 선택")

    # 미리보기 시점의 연도/월과 현재 사이드바 값 불일치 경고
    if (st.session_state["merge_year"] != int(year)
            or st.session_state["merge_month"] != int(month)):
        st.warning(
            f"⚠️ 현재 선택된 월({int(year)}-{int(month):02d})과 "
            f"미리보기 시점({st.session_state['merge_year']}-"
            f"{st.session_state['merge_month']:02d})이 다릅니다. "
            "다시 미리보기를 권장합니다."
        )

    records = st.session_state["merge_records"]

    # 학년별 그룹화
    from collections import defaultdict as _dd
    groups: dict = _dd(list)
    for r in records:
        groups[(r["school_level"], str(r["grade"]))].append(r)

    level_order = {"초등학교": 0, "중학교": 1, "고등학교": 2}
    sorted_keys = sorted(
        groups.keys(),
        key=lambda k: (level_order.get(k[0], 9),
                       int(k[1]) if str(k[1]).isdigit() else 99),
    )

    # 상단 요약 & 전체 토글
    n_sel_total = sum(1 for r in records if st.session_state.get(_stu_key(r), True))
    st.markdown(
        f"**총 {len(records)}명** 중 **{n_sel_total}명** 선택됨"
    )
    col_all_on, col_all_off = st.columns(2)
    with col_all_on:
        if st.button("✅ 모두 선택", use_container_width=True, key="btn_all_on"):
            for r in records:
                st.session_state[_stu_key(r)] = True
            st.rerun()
    with col_all_off:
        if st.button("❌ 모두 해제", use_container_width=True, key="btn_all_off"):
            for r in records:
                st.session_state[_stu_key(r)] = False
            st.rerun()

    # 학년별 expander
    for (level, grade) in sorted_keys:
        members = groups[(level, grade)]
        n_sel_grp = sum(
            1 for m in members if st.session_state.get(_stu_key(m), True)
        )
        with st.expander(
            f"📚 {level} {grade}학년  —  {n_sel_grp}/{len(members)}명 선택됨",
            expanded=True,
        ):
            cg_on, cg_off = st.columns(2)
            with cg_on:
                if st.button(
                    f"✅ {level} {grade}학년 전체 선택",
                    key=f"grp_on__{level}__{grade}",
                    use_container_width=True,
                ):
                    _set_grade_selection(level, grade, True)
                    st.rerun()
            with cg_off:
                if st.button(
                    f"❌ {level} {grade}학년 전체 해제",
                    key=f"grp_off__{level}__{grade}",
                    use_container_width=True,
                ):
                    _set_grade_selection(level, grade, False)
                    st.rerun()

            for m in members:
                if m["has_evaluations"] and m["has_progress"]:
                    badge = "✅ 평가O 진도O"
                elif m["has_evaluations"]:
                    badge = "⚠️ 평가O 진도X"
                elif m["has_progress"]:
                    badge = "⚠️ 평가X 진도O (평가 없이 진도만 — 레이아웃 B)"
                else:
                    badge = "❌ 데이터 없음"
                label = (
                    f"{m['code']}  {m['name']}  —  {badge}  |  {_comment_summary(m)}"
                    f"  |  {_progress_summary(m)}"
                )
                st.checkbox(label, key=_stu_key(m))

    # ---- 진도계획표 인식 확인이 필요한 학생 ----
    suspicious = [r for r in records if _progress_needs_review(r)]
    if suspicious:
        with st.expander(
            f"⚠️ 진도계획표 인식 확인이 필요한 학생 ({len(suspicious)}명)",
            expanded=False,
        ):
            st.caption(
                "아래 학생은 진도가 비어 있거나, 역할(본행/선행) 라벨을 인식하지 못해 "
                "위치로 추정한 경우입니다. 진도계획표의 '본행/선행' 라벨과 "
                "교재·주차 칸을 확인해주세요."
            )
            st.table([
                {
                    "학생": f"{r['code']} {r['name']}",
                    "진도 인식": _progress_summary(r),
                    "확인 사유": " / ".join(
                        w.replace("진도 파싱: ", "") for w in (r.get("dev_warnings") or [])
                    ) or ("진도 데이터 없음" if not r["has_progress"] else "-"),
                }
                for r in suspicious
            ])

    # ---- 제외 학생 안내 (확인용 — 생성 대상 아님) ----
    excluded_students = st.session_state.get("excluded_students", [])
    if excluded_students:
        with st.expander(
            f"⚠️ 매쓰플랫에는 있지만 현재 진도계획표에는 없는 학생 ({len(excluded_students)}명)",
            expanded=False,
        ):
            st.caption(
                "아래 학생들은 현재 진도계획표에서 확인되지 않아 가통문 생성 대상에서 "
                "자동 제외되었습니다. 퇴원생이 아니라면 진도계획표의 학생 이름과 학년 "
                "표기를 확인해주세요. (수정 후 다시 [학생 목록 미리보기]를 실행하세요.)"
            )
            st.table([
                {
                    "이름": e["name"],
                    "매쓰플랫 학년": e["grade"],
                    "평가 데이터": f"{e['mathflat_evaluation_count']}건",
                    "제외 사유": e["reason"],
                }
                for e in excluded_students
            ])
            st.caption(
                f"진단 파일: `output/excluded_students_"
                f"{st.session_state['merge_year']}_"
                f"{st.session_state['merge_month']:02d}.json`"
            )


# ---------- STEP 7: 가통문 생성 ----------
if "merge_records" in st.session_state:
    st.divider()
    st.header("7️⃣ 가통문 생성")

    selected = [
        r for r in st.session_state["merge_records"]
        if st.session_state.get(_stu_key(r), False)
    ]
    st.markdown(
        f"➡️ **선택된 학생 {len(selected)}명**으로 가통문을 생성합니다."
    )

    if st.button(
        "🚀 선택한 학생으로 가통문 생성",
        type="primary",
        use_container_width=True,
        disabled=(len(selected) == 0),
    ):
        progress_bar = st.progress(0.0)
        status = st.empty()

        try:
            year_v = st.session_state["merge_year"]
            month_v = st.session_state["merge_month"]

            # === 최종 검증 (2차 방어선) ===
            # 세션에 남아 있던 과거 레코드가 섞이는 것을 막기 위해, 생성 직전에
            # 디스크의 진도계획표 JSON을 다시 읽어 현재 재원생 명단으로 한 번 더 거른다.
            status.info("🔎 현재 진도계획표 기준으로 최종 대상 검증 중...")
            progress_json_v = OUTPUT / f"progress_{year_v}_{month_v:02d}.json"
            if progress_json_v.exists():
                # 개인 블록 학생 + 유효한 공유 반 학생을 모두 인정
                roster = active_roster_names(load_progress(progress_json_v))
            else:
                # 진도계획표 JSON이 없으면 미리보기 시점의 명단으로 대체 (열린 실패 방지)
                roster = set(st.session_state.get("roster_names", []))

            if not roster:
                st.error(
                    "❌ 현재 재원생 명단을 확인할 수 없습니다. "
                    "[학생 목록 미리보기]를 다시 실행하세요."
                )
                st.stop()

            final_records, auto_dropped = filter_records_to_roster(selected, roster)

            if auto_dropped:
                names = ", ".join(f"{r['code']} {r['name']}" for r in auto_dropped)
                st.warning(
                    f"⚠️ 현재 진도계획표에 없는 학생 {len(auto_dropped)}명이 "
                    f"최종 생성 대상에서 제외되었습니다: {names}"
                )

            if not final_records:
                st.error(
                    "❌ 생성할 수 있는 재원생이 없습니다. "
                    "진도계획표를 확인한 뒤 [학생 목록 미리보기]를 다시 실행하세요."
                )
                st.stop()

            # === 검증을 통과한 학생만 merged JSON으로 저장 ===
            # ※ 파일을 통째로 덮어쓰므로 지난달 merged에 남아 있던 퇴원생 레코드와
            #   그 ai_comment 캐시는 이 시점에 완전히 사라진다.
            status.info(f"📦 검증 통과 {len(final_records)}명만 추려서 저장 중...")
            merged_json = OUTPUT / f"merged_{year_v}_{month_v:02d}.json"
            with merged_json.open("w", encoding="utf-8") as f:
                json.dump(
                    {"year": year_v, "month": month_v, "students": final_records},
                    f, ensure_ascii=False, indent=2,
                )
            progress_bar.progress(0.1)

            # === 공지사항 저장 ===
            notice_path.write_text(notice_text, encoding="utf-8")

            # === AI 코멘트 생성 ===
            if not skip_ai:
                if not os.getenv("ANTHROPIC_API_KEY"):
                    st.error(
                        "❌ ANTHROPIC_API_KEY가 없어 AI 코멘트를 생성할 수 없습니다. "
                        ".env 파일을 확인하세요."
                    )
                else:
                    status.info("🤖 AI 코멘트 생성 중... (1~2분 소요)")
                    from anthropic import Anthropic
                    from generate_comments import (
                        generate_comment,
                        needs_comment_regeneration,
                        mark_below_threshold,
                        find_future_progress_leaks,
                        AI_COMMENT_POLICY_VERSION,
                        COMMENT_QUESTION_THRESHOLD,
                        calculate_completed_question_count,
                        STATUS_GENERATED,
                        STATUS_FAILED,
                    )
                    client = Anthropic()

                    from comment_sanitizer import sanitize_student_comment

                    with merged_json.open(encoding="utf-8") as f:
                        data = json.load(f)

                    # 기존 캐시 코멘트에 제목이 섞여 있으면 재사용 직전에 정제
                    # (코멘트 전문은 로그에 남기지 않음 — 개인정보)
                    cleaned_names = [
                        s.get("name", "?") for s in data["students"]
                        if sanitize_student_comment(s, month_v)
                    ]
                    for nm in cleaned_names:
                        st.caption(f"AI 코멘트 제목 형식 정제: {nm}")

                    generated, skipped, below = 0, 0, 0
                    failed_names, leaked = [], []
                    n_total = len(data["students"])

                    for i, student in enumerate(data["students"]):
                        qc = calculate_completed_question_count(student)
                        student["completed_question_count"] = qc

                        # 완료 문항 100개 이하 → API 호출 없이 정상 미표시로 정리
                        # (기본 안내 문구도 넣지 않아 가통문에서 코멘트 영역이 사라짐)
                        if qc <= COMMENT_QUESTION_THRESHOLD:
                            mark_below_threshold(student, qc)
                            below += 1
                            continue

                        # 정책 버전이 다르면 캐시 무효 → 재생성
                        if not needs_comment_regeneration(student, force_regen):
                            skipped += 1
                            continue

                        try:
                            comment, _ = generate_comment(client, student, month_v)
                            student["ai_comment"] = comment
                            student["ai_comment_status"] = STATUS_GENERATED
                            student["ai_comment_policy_version"] = AI_COMMENT_POLICY_VERSION
                            generated += 1
                            hits = find_future_progress_leaks(student, comment)
                            if hits:
                                leaked.append((student.get("name", "?"), hits))
                        except Exception as e:
                            # 생성 대상인데 실패 → 조용히 넘기지 않고 오류로 기록
                            student["ai_comment"] = ""
                            student["ai_comment_status"] = STATUS_FAILED
                            student["ai_comment_policy_version"] = AI_COMMENT_POLICY_VERSION
                            failed_names.append(f"{student.get('code','')} {student.get('name','')}")
                            st.warning(f"코멘트 실패: {student.get('name')} - {e}")
                        progress_bar.progress(
                            0.1 + 0.7 * (i + 1) / max(1, n_total)
                        )
                        status.info(
                            f"🤖 AI 코멘트 생성 중... "
                            f"[{i+1}/{n_total}] {student.get('name','')}"
                        )

                    with merged_json.open("w", encoding="utf-8") as f:
                        json.dump(data, f, ensure_ascii=False, indent=2)
                    status.success(
                        f"✅ AI 코멘트 생성: {generated}명 (재사용 {skipped}명)\n\n"
                        f"완료 문항 {COMMENT_QUESTION_THRESHOLD}개 이하로 코멘트 미표시: {below}명\n\n"
                        f"AI 생성 실패: {len(failed_names)}명"
                    )
                    if failed_names:
                        st.error(
                            f"⚠️ AI 코멘트 생성 실패 학생 {len(failed_names)}명: "
                            f"{', '.join(failed_names)}\n\n"
                            "이 학생들은 완료 문항이 충분한데도 코멘트가 만들어지지 않았습니다. "
                            "가통문에는 코멘트 영역이 비어 있으니 재생성이 필요합니다."
                        )
                    if leaked:
                        with st.expander(
                            f"⚠️ 코멘트에 향후 진도 표현이 의심되는 학생 ({len(leaked)}명)"
                        ):
                            st.caption(
                                "아래 학생의 코멘트에 진도계획표의 교재·단원 표현이 "
                                "그대로 들어갔을 수 있습니다. 자동 삭제하지 않았으니 "
                                "가통문에서 직접 확인해주세요."
                            )
                            for nm, hits in leaked:
                                st.write(f"- **{nm}**: {', '.join(hits)}")
            progress_bar.progress(0.85)

            # === 가통문 렌더링 ===
            status.info("📄 가통문 xlsx 생성 중...")
            from render_gatongmun import render_workbook
            out_xlsx = render_workbook(year_v, month_v, OUTPUT)
            progress_bar.progress(1.0)

            n_excluded_total = (
                len(st.session_state.get("excluded_students", [])) + len(auto_dropped)
            )
            st.success(
                f"🎉 생성 완료: 현재 재원생 {len(final_records)}명\n\n"
                f"자동 제외: 진도계획표에 없는 학생 {n_excluded_total}명"
            )
            st.balloons()

            # 최종 xlsx 시트 수 == 생성 학생 수 검증
            if out_xlsx.exists():
                try:
                    import openpyxl
                    _wb = openpyxl.load_workbook(out_xlsx, read_only=True)
                    n_sheets = len(_wb.sheetnames)
                    _wb.close()
                    if n_sheets != len(final_records):
                        st.error(
                            f"❌ 시트 수 불일치 — 생성 대상 {len(final_records)}명 / "
                            f"xlsx 시트 {n_sheets}개 ({out_xlsx.name}). "
                            "동명이인 시트명 중복 등을 확인하세요."
                        )
                    else:
                        st.caption(
                            f"✅ 검증: xlsx 시트 {n_sheets}개 = 생성 학생 "
                            f"{len(final_records)}명 ({out_xlsx.name})"
                        )
                except Exception as e:
                    st.caption(f"(시트 수 검증 건너뜀: {e})")

            # 다운로드 버튼
            if out_xlsx.exists():
                st.warning(
                    "⚠️ **꼭 인쇄는 '한 페이지에 모든 열 맞추기' 선택하기!!!**",
                    icon="🖨️",
                )
                with out_xlsx.open("rb") as f:
                    st.download_button(
                        "📥 가통문 xlsx 다운로드",
                        f.read(),
                        file_name=out_xlsx.name,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                    )

            # 통계
            n_a = sum(1 for r in final_records if r["has_evaluations"])
            n_b = len(final_records) - n_a
            n_warn = sum(1 for r in final_records if r.get("warnings"))

            st.subheader("📊 생성 요약")
            col_a, col_b, col_c, col_d = st.columns(4)
            col_a.metric("생성 (재원생)", f"{len(final_records)}명")
            col_b.metric("레이아웃 A (평가+진도)", f"{n_a}명")
            col_c.metric("레이아웃 B (진도만)", f"{n_b}명")
            col_d.metric("자동 제외", f"{n_excluded_total}명")

            if n_warn > 0:
                st.warning(
                    f"⚠️ 경고 있는 학생 {n_warn}명 — 가통문에 경고 메시지 표시됨"
                )
                with st.expander("경고 상세 보기"):
                    for r in final_records:
                        if r.get("warnings"):
                            st.write(
                                f"- **{r['code']} {r['name']}**: "
                                f"{' / '.join(r['warnings'])}"
                            )

        except Exception as e:
            status.error(f"❌ 오류 발생: {e}")
            import traceback
            with st.expander("상세 오류"):
                st.code(traceback.format_exc())


# ---------- PDF 일괄 변환 ----------
import platform
_is_windows = platform.system() == "Windows"

st.divider()
st.header("8️⃣ PDF 일괄 변환 (선택)")

if not _is_windows:
    st.info(
        "📌 PDF 변환은 Excel이 설치된 **Windows PC**에서만 가능합니다. "
        "xlsx 파일을 다운로드한 뒤 로컬에서 변환하세요."
    )
else:
    st.caption(
        "생성된 가통문 xlsx를 학생별 PDF로 일괄 변환합니다. "
        "Excel이 설치된 Windows에서만 동작하며, 40~50명 기준 1~2분 소요됩니다."
    )

current_xlsx = OUTPUT / f"가통문_{int(year)}_{int(month):02d}.xlsx"
if not current_xlsx.exists():
    st.info(f"먼저 가통문 xlsx를 생성하세요. (찾는 파일: `{current_xlsx.name}`)")
elif not _is_windows:
    st.success(f"대상 파일: `{current_xlsx.name}` (xlsx 다운로드 후 로컬에서 PDF 변환)")
elif _is_windows:
    st.success(f"대상 파일: `{current_xlsx.name}`")
    if st.button("📄 PDF로 변환 시작", use_container_width=True):
        pdf_status = st.empty()
        pdf_status.info("📄 PDF 변환 중... (1~2분 소요, Excel이 백그라운드에서 실행됩니다)")
        try:
            import subprocess
            result = subprocess.run(
                [sys.executable, str(SCRIPTS / "export_pdf.py"),
                 str(int(year)), str(int(month)), str(OUTPUT)],
                capture_output=True, text=True, timeout=600,
                cwd=str(BASE),
            )
            if result.returncode == 0:
                zip_path = OUTPUT / f"가통문_{int(year)}_{int(month):02d}.zip"
                # 생성된 PDF 수 세기
                pdf_dir = OUTPUT / "pdf"
                n_pdfs = len(list(pdf_dir.glob("*.pdf"))) if pdf_dir.exists() else 0
                pdf_status.success(f"✅ {n_pdfs}개 PDF 변환 완료")

                if zip_path.exists():
                    with zip_path.open("rb") as f:
                        st.download_button(
                            f"📦 PDF 전체 다운로드 ({zip_path.name})",
                            f.read(),
                            file_name=zip_path.name,
                            mime="application/zip",
                            type="primary",
                            use_container_width=True,
                        )
                with st.expander("변환 로그"):
                    st.code(result.stdout)
            else:
                pdf_status.error("❌ PDF 변환 실패")
                st.code(result.stderr or result.stdout)
        except subprocess.TimeoutExpired:
            pdf_status.error("❌ PDF 변환 시간 초과 (10분). Excel 프로세스 확인 필요.")
        except Exception as e:
            pdf_status.error(f"❌ PDF 변환 실패: {e}")
            import traceback
            with st.expander("상세 오류"):
                st.code(traceback.format_exc())


# --- 푸터 ---
st.divider()
st.caption("리바이브수학전문학원 | Made with Claude Sonnet 5.5 + Streamlit")
