"""
진도계획표 Google Sheet 파서 (단순화 버전)

핵심 규칙:
- 각 학생 블록의 **위쪽 블록(첫 월 블록, 약 row+3 ~ row+9)만** 가통문용 데이터
- 아래 행들은 선생님 참고용 → 무시
- 블록 헤더의 연도는 무시 → 사용자가 지정한 연도+월 사용
- 4주차/5주차는 데이터 유무로 자동 판정
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any

import openpyxl

ROLE_LABELS = {"본행", "선행", "본행1", "본행2", "선행1", "선행2"}
WEEK_RE = re.compile(r"^(\d+)\s*주차$")
MONTH_RE = re.compile(r"^(\d+)\s*월$")

# 역할 라벨 허용 패턴 — 공백 제거 후 매칭.
#   본행 / 선행 (+ 1~9 인덱스) (+ 진도·계획 등 접미사)
# 예: "본 행" → 본행, "선행 1" → 선행1, "본행진도" → 본행, "선행 2" → 선행2
_ROLE_RE = re.compile(r"^(본행|선행)\s*(\d)?\s*(진도|계획|반)?$")
# 한 컬럼에 두 역할을 합쳐 적은 경우 ("본행+선행")
_ROLE_COMBINED_RE = re.compile(r"^(본행|선행)\s*[+/]\s*(본행|선행)$")
# 본행/선행 외에 학원에서 실제로 쓰는 진도 트랙 라벨 (명시적 allowlist).
# ※ 여기에 없는 임의 텍스트(과목명·메모 등)는 역할로 인정하지 않는다.
_EXTRA_ROLE_LABELS = {"복습", "심화", "내신", "시험대비", "특강", "보충"}


def norm(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val).strip())


def normalize_role_label(value: Any) -> str | None:
    """역할 라벨을 표준형(본행/본행1/선행2/…)으로 정규화. 역할이 아니면 None.

    공백만 제거하는 느슨한 부분일치가 아니라 **허용 패턴을 명시적으로 관리**해서,
    '복습'·'교재'·'2026.0' 같은 일반 텍스트를 역할로 오인하지 않는다.
    """
    s = norm(value).replace(" ", "")
    if not s or len(s) > 8:
        return None
    if s in _EXTRA_ROLE_LABELS:
        return s
    m = _ROLE_COMBINED_RE.match(s)
    if m:
        return f"{m.group(1)}+{m.group(2)}"
    m = _ROLE_RE.match(s)
    if not m:
        return None
    return m.group(1) + (m.group(2) or "")


def is_role_label(value: Any) -> bool:
    return normalize_role_label(value) is not None


def clean_text(value: Any) -> str:
    """진도 내용 셀 정리. 의미 없는 자리표시자는 빈 값으로 취급."""
    s = norm(value)
    return "" if s in {"-", "—", "·", ".", "`"} else s


def progress_item_has_content(item: dict) -> bool:
    """진도 항목이 실제 내용을 갖는지 판정 (파싱·병합·렌더링 공통 기준).

    교재명 또는 한 주 이상의 주차 내용이 있으면 유효.
    역할 라벨만 있고 둘 다 비어 있으면 무효.
    """
    if clean_text(item.get("교재")):
        return True
    return any(clean_text(v) for v in (item.get("주차별") or {}).values())


def is_student_name(val: Any) -> bool:
    s = norm(val)
    return bool(re.match(r"^(초\d|중\d|고\d)[A-Za-z]*\d*\s+[가-힣]{2,4}$", s))


def parse_student_code(val: Any) -> tuple[str, str] | None:
    s = norm(val)
    m = re.match(r"^((?:초|중|고)\d[A-Za-z]*\d*)\s+([가-힣]{2,4})$", s)
    return (m.group(1), m.group(2)) if m else None


# 공유 반 블록 헤더: 학생 이름 없이 **반 코드만** 적힌 셀 (예: "중3S2").
# 여러 학생이 같은 진도를 공유하는 반은 전용 탭에 코드만 적어 두는데,
# is_student_name()은 이름을 요구하므로 이런 블록을 전혀 보지 못했다.
# 일반 설명문을 반 코드로 오인하지 않도록 글자 수와 형태를 좁게 제한한다.
SHARED_CLASS_CODE_RE = re.compile(r"^(초|중|고)\d[A-Za-z]{1,2}\d{0,2}$")


def is_shared_class_header(val: Any) -> bool:
    """학생 이름 없이 반 코드만 적힌 공유 반 블록 헤더인지."""
    return bool(SHARED_CLASS_CODE_RE.match(norm(val)))


def parse_shared_class_code(val: Any) -> str | None:
    s = norm(val)
    return s if SHARED_CLASS_CODE_RE.match(s) else None


def parse_tab(ws, target_month: int | None = None) -> list[dict]:
    """
    탭 하나에서 학생 블록 스캔 → 각 학생의 **첫 번째 월 블록**만 추출.
    선생님들이 진도계획표의 월 라벨을 잘 안 고치므로,
    시트에 적힌 월 값과 무관하게 사용자가 지정한 target_month로 강제 사용.
    """
    max_row, max_col = ws.max_row, ws.max_column

    # 전체 셀 → 2D 리스트 (1-based)
    grid = [[None] * (max_col + 1)]
    for r in range(1, max_row + 1):
        row = [None]
        for c in range(1, max_col + 1):
            row.append(ws.cell(r, c).value)
        grid.append(row)

    # 1단계: 블록 헤더 찾기
    #   (a) 개인 학생 블록 — "중1U2 고하율" 처럼 코드 + 이름
    #   (b) 공유 반 블록   — "중3S2" 처럼 코드만 (여러 학생이 같은 진도를 공유)
    blocks = []
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            cell = grid[r][c]
            if is_student_name(cell):
                parsed = parse_student_code(cell)
                if parsed:
                    blocks.append({"row": r, "col": c, "code": parsed[0],
                                   "name": parsed[1], "is_shared_class": False})
            elif is_shared_class_header(cell):
                code = parse_shared_class_code(cell)
                if code:
                    blocks.append({"row": r, "col": c, "code": code,
                                   "name": "", "is_shared_class": True})

    # 중복 제거: 개인 블록은 이름 기준, 공유 반 블록은 반 코드 기준 (첫 등장만 유지)
    seen_names, seen_codes = set(), set()
    unique_blocks = []
    for b in blocks:
        if b["is_shared_class"]:
            if b["code"] in seen_codes:
                continue
            seen_codes.add(b["code"])
        else:
            if b["name"] in seen_names:
                continue
            seen_names.add(b["name"])
        unique_blocks.append(b)
    blocks = unique_blocks

    # 2단계: 각 블록에서 위쪽 월 블록 데이터만 추출
    results = []
    for b in blocks:
        anchor = b["col"]  # 학생명 셀 컬럼

        # 첫 번째 월 라벨 위치 찾기 (anchor 주변 넓은 범위에서)
        month_row, month_val, month_col = None, None, None
        for dr in range(1, 8):
            r = b["row"] + dr
            if r > max_row:
                break
            for cc in range(max(1, anchor - 2), min(max_col + 1, anchor + 5)):
                m = MONTH_RE.match(norm(grid[r][cc]))
                if m:
                    month_row = r
                    month_val = int(m.group(1))
                    month_col = cc
                    break
            if month_row:
                break

        if month_row is None:
            continue

        # 시트에 적힌 월 라벨은 신뢰하지 않고 사용자가 지정한 target_month로 덮어씀.
        # (선생님들이 진도계획표의 월 표기를 잘 갱신하지 않기 때문)
        if target_month is not None:
            month_val = target_month

        # 월 라벨 위치 기준 상대 오프셋:
        #   month_col+1 = sub-label 컬럼 (교재/담당T/N주차)
        #   month_col+2 = 첫 번째 역할 값 컬럼 (본행)
        #   month_col+4 = 두 번째 역할 값 컬럼 (선행 또는 본행2)
        sub_col = month_col + 1

        # 이 학생 블록이 차지하는 컬럼 상한 = 다음 학생 헤더 직전(그 학생의 월 컬럼 전).
        # 고정 오프셋(+2/+4)만 쓰면 세 번째 이후 역할 컬럼을 통째로 놓친다.
        next_name_cols = [x["col"] for x in blocks if x["col"] > anchor]
        col_limit = (min(next_name_cols) - 1) if next_name_cols else (max_col + 1)
        col_limit = max(col_limit, month_col + 3)

        warnings: list[str] = []

        # --- 1) 라벨이 붙은 역할 컬럼 (헤더~월라벨 사이 어느 행이든) ---
        role_cols: dict[int, str] = {}
        for r in range(b["row"], month_row):
            for cc in range(month_col, min(col_limit, max_col + 1)):
                lbl = normalize_role_label(grid[r][cc])
                if lbl and cc not in role_cols:
                    role_cols[cc] = lbl

        # --- 2) 라벨은 없지만 실제 데이터가 있는 컬럼도 반드시 살린다 ---
        #     (라벨 누락·오타 때문에 진도가 통째로 사라지던 문제)
        block_rows = list(range(month_row, min(month_row + 9, max_row + 1)))

        def _is_structural_col(cc: int) -> bool:
            """그 컬럼 자체가 월 라벨/서브라벨 컬럼이면 진도 값 컬럼이 아니다.

            (같은 탭 안에 중첩된 하위 블록이 있을 때 '12월'·'교재' 같은 구조 텍스트가
             진도 내용으로 딸려 들어오는 것을 막는다.)
            """
            for rr in block_rows:
                v = norm(grid[rr][cc])
                if not v:
                    continue
                if MONTH_RE.match(v) or WEEK_RE.match(v) or v in {"교재", "담당T"}:
                    return True
            return False

        data_cols: list[int] = []
        for cc in range(month_col + 2, min(col_limit, max_col + 1)):
            if _is_structural_col(cc):
                continue
            for rr in block_rows:
                lbl = norm(grid[rr][sub_col]) if sub_col <= max_col else ""
                if (lbl == "교재" or WEEK_RE.match(lbl)) and clean_text(grid[rr][cc]):
                    data_cols.append(cc)
                    break

        # 라벨을 못 읽은 데이터 컬럼은 위치로 역할을 추정하되, 반드시 경고를 남긴다.
        # (임의 텍스트를 역할명으로 채택하면 과목명·메모가 역할로 둔갑하므로 금지)
        for cc in [c for c in data_cols if c not in role_cols]:
            guess = "본행" if not role_cols else "선행"
            role_cols[cc] = guess
            raw = ""
            for rr in range(b["row"], month_row):
                v = norm(grid[rr][cc])
                if v and not MONTH_RE.match(v):
                    raw = v
                    break
            detail = f" (원문 표기: '{raw[:20]}')" if raw else ""
            warnings.append(
                f"역할 라벨을 인식하지 못해 위치로 '{guess}' 추정{detail} — 진도계획표 라벨 확인 권장"
            )

        if not role_cols:
            continue

        # 같은 역할명이 중복되면 인덱스를 붙여 서로 덮어쓰지 않게 한다
        role_data: dict[int, dict] = {}
        used: dict[str, int] = {}
        for cc in sorted(role_cols):
            base = role_cols[cc]
            used[base] = used.get(base, 0) + 1
            role_data[cc] = {
                "role": base,
                "role_index": used[base],
                "교재": "",
                "주차별": {},
                "source_column": cc,
            }

        for rr in range(month_row, min(month_row + 9, max_row + 1)):
            label = norm(grid[rr][sub_col]) if sub_col <= max_col else ""

            # 다음 월 라벨이 나오면 중단
            if rr != month_row:
                next_month_found = False
                for cc in range(max(1, month_col - 2), min(max_col + 1, month_col + 5)):
                    if MONTH_RE.match(norm(grid[rr][cc])):
                        next_month_found = True
                        break
                if next_month_found:
                    break

            if label == "교재":
                for c in role_data:
                    role_data[c]["교재"] = clean_text(grid[rr][c])
            elif label == "담당T":
                pass
            else:
                wm = WEEK_RE.match(label)
                if wm:
                    week_n = int(wm.group(1))
                    for c in role_data:
                        val = clean_text(grid[rr][c])
                        if val:
                            role_data[c]["주차별"][week_n] = val

        # 내용이 있는 항목만 유지 (역할 라벨만 있고 비어 있으면 유효 진도 아님)
        roles = []
        for c in sorted(role_data):
            rd = role_data[c]
            if progress_item_has_content(rd):
                roles.append({
                    "role": rd["role"],
                    "role_index": rd["role_index"],
                    "교재": rd["교재"],
                    "주차별": rd["주차별"],
                    "source_column": rd["source_column"],
                })

        if roles:
            entry = {
                "code": b["code"],
                "name": b["name"],
                "month": month_val,
                "roles": roles,
                "source_row": b["row"],
                "is_shared_class": b.get("is_shared_class", False),
            }
            if warnings:
                entry["parse_warnings"] = warnings
            results.append(entry)

    return results


def parse_progress_workbook(
    xlsx_path: str | Path,
    target_year: int,
    target_month: int,
) -> dict:
    """모든 탭 파싱 → target_month 데이터만 추출. 연도는 사용자 지정."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    all_students = []

    for tab_name in wb.sheetnames:
        ws = wb[tab_name]
        tab_results = parse_tab(ws, target_month)
        for s in tab_results:
            s["tab"] = tab_name
            s["year"] = target_year
        all_students.extend(tab_results)

    # 중복 제거 (첫 등장 = 최신 탭 기준)
    #   개인 블록은 이름 기준, 공유 반 블록은 반 코드 기준.
    #   ※ 공유 반 블록은 name이 빈 문자열이라 이름으로 dedup하면 서로 충돌해
    #     첫 번째 반 하나만 살아남는다.
    seen_names, seen_codes = set(), set()
    deduped = []
    for s in all_students:
        if s.get("is_shared_class"):
            if s["code"] in seen_codes:
                continue
            seen_codes.add(s["code"])
        else:
            if s["name"] in seen_names:
                continue
            seen_names.add(s["name"])
        deduped.append(s)

    return {
        "source_file": Path(xlsx_path).name,
        "year": target_year,
        "month": target_month,
        "students": deduped,
    }


def main():
    if len(sys.argv) < 4:
        print("사용법: python parse_progress.py <xlsx경로> <연도> <월>")
        print("예시:   python parse_progress.py 진도계획표.xlsx 2026 4")
        sys.exit(1)

    xlsx = Path(sys.argv[1])
    year = int(sys.argv[2])
    month = int(sys.argv[3])

    data = parse_progress_workbook(xlsx, year, month)

    out_path = xlsx.parent / f"progress_{year}_{month:02d}.json"
    with out_path.open("w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    print(f"✅ 파싱 완료: {xlsx.name}  → {year}년 {month}월")
    print(f"   학생 수: {len(data['students'])}")
    for s in data["students"]:
        roles_desc = []
        for r in s["roles"]:
            weeks = sorted(r["주차별"].keys())
            week_range = f"{min(weeks)}~{max(weeks)}주차" if weeks else "주차없음"
            roles_desc.append(f"{r['role']}({r['교재'][:12] or '교재미정'}, {week_range})")
        print(f"   {s['code']:8s} {s['name']:5s} | {' / '.join(roles_desc)}")
    print(f"   출력: {out_path}")


if __name__ == "__main__":
    main()
