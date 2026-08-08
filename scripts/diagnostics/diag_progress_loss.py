"""진도계획표 원본 → 파싱 → 병합 과정의 본행/선행 손실 탐지.

파서와 동일한 로직을 재현해, 값이 있는데 버려진 컬럼을 정확히 찾아낸다.

탐지 유형
  A) 값이 있는데 역할 컬럼으로 잡히지 않아 버려진 컬럼
  B) 첫 월 블록이 비어 진도계획표에서 통째로 누락된 학생
  C) 역할 라벨을 못 읽어 위치로 추정한 학생 (역할명이 틀릴 수 있음)
  D) 병합 결과 has_progress=False 인데 원본에는 내용이 있는 학생

사용:
  python scripts/diagnostics/diag_progress_loss.py
  python scripts/diagnostics/diag_progress_loss.py --student 정윤주   # 원본 블록 덤프
"""

from __future__ import annotations

import argparse

import openpyxl

from _common import add_common_args, head, load_current, ok, require


def _grid(ws):
    max_row, max_col = ws.max_row, ws.max_column
    g = [[None] * (max_col + 1)]
    for r in range(1, max_row + 1):
        row = [None]
        for c in range(1, max_col + 1):
            row.append(ws.cell(r, c).value)
        g.append(row)
    return g, max_row, max_col


def scan(xlsx, P, year, month):
    """(버려진 컬럼, 빈 블록, 위치추정) 수집.

    ★ '버려진 컬럼'은 라벨 유무가 아니라 **파서가 실제로 내보낸 컬럼**
      (roles[].source_column)과 대조해 판정한다. 라벨이 없어도 파서가
      데이터 컬럼을 복구하므로, 라벨만 보고 판정하면 오탐이 쏟아진다.
    """
    parsed = P.parse_progress_workbook(xlsx, year, month)
    emitted: dict[tuple, set] = {}
    for s in parsed["students"]:
        key = (s.get("tab"), s["name"] or f"#{s['code']}")
        emitted[key] = {r.get("source_column") for r in s["roles"]}

    wb = openpyxl.load_workbook(xlsx, data_only=True)
    dropped, empty, guessed = [], [], []

    for tab in wb.sheetnames:
        ws = wb[tab]
        grid, max_row, max_col = _grid(ws)

        blocks = []
        for r in range(1, max_row + 1):
            for c in range(1, max_col + 1):
                v = grid[r][c]
                if P.is_student_name(v):
                    pc = P.parse_student_code(v)
                    if pc:
                        blocks.append({"row": r, "col": c, "code": pc[0], "name": pc[1]})
                elif P.is_shared_class_header(v):
                    code = P.parse_shared_class_code(v)
                    if code:
                        blocks.append({"row": r, "col": c, "code": code, "name": ""})

        seen = set()
        for b in blocks:
            key = b["name"] or f"#{b['code']}"
            if key in seen:
                continue
            seen.add(key)

            month_row = month_col = None
            for dr in range(1, 8):
                r = b["row"] + dr
                if r > max_row:
                    break
                for cc in range(max(1, b["col"] - 2), min(max_col + 1, b["col"] + 5)):
                    if P.MONTH_RE.match(P.norm(grid[r][cc])):
                        month_row, month_col = r, cc
                        break
                if month_row:
                    break
            if month_row is None:
                continue

            sub_col = month_col + 1
            next_cols = [x["col"] for x in blocks if x["col"] > b["col"]]
            col_limit = (min(next_cols) - 1) if next_cols else (max_col + 1)
            col_limit = max(col_limit, month_col + 3)
            rows = list(range(month_row, min(month_row + 9, max_row + 1)))

            def structural(cc):
                for rr in rows:
                    v = P.norm(grid[rr][cc])
                    if v and (P.MONTH_RE.match(v) or P.WEEK_RE.match(v)
                              or v in {"교재", "담당T"}):
                        return True
                return False

            labeled = {}
            for r in range(b["row"], month_row):
                for cc in range(month_col, min(col_limit, max_col + 1)):
                    lbl = P.normalize_role_label(grid[r][cc])
                    if lbl and cc not in labeled:
                        labeled[cc] = lbl

            data_cols, values = [], {}
            for cc in range(month_col + 2, min(col_limit, max_col + 1)):
                if structural(cc):
                    continue
                vals = []
                for rr in rows:
                    lbl = P.norm(grid[rr][sub_col]) if sub_col <= max_col else ""
                    if lbl == "교재" or P.WEEK_RE.match(lbl):
                        v = P.clean_text(grid[rr][cc])
                        if v:
                            vals.append(v)
                if vals:
                    data_cols.append(cc)
                    values[cc] = vals

            got = emitted.get((tab, b["name"] or f"#{b['code']}"))
            if got is None:
                # 이 블록이 파싱 결과에 없음 (중복 제거로 밀렸거나 내용 없음)
                if data_cols:
                    dropped.append((tab, b["code"], b["name"],
                                    {c: values[c][:2] for c in data_cols}))
            else:
                missed = {c: values[c][:2] for c in data_cols if c not in got}
                if missed:
                    dropped.append((tab, b["code"], b["name"], missed))

            if not data_cols:
                empty.append((tab, b["code"], b["name"]))
            if data_cols and not labeled:
                guessed.append((tab, b["code"], b["name"], data_cols))

    wb.close()
    return dropped, empty, guessed


def dump_student(xlsx, P, name):
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    for tab in wb.sheetnames:
        ws = wb[tab]
        grid, max_row, max_col = _grid(ws)
        for r in range(1, max_row + 1):
            for c in range(1, max_col + 1):
                v = P.norm(grid[r][c])
                if name and name in v and (P.is_student_name(grid[r][c])):
                    print(f"\n[{tab}] {v}  (row {r}, col {c})")
                    for rr in range(r, min(r + 14, max_row + 1)):
                        cells = []
                        for cc in range(max(1, c - 1), min(max_col + 1, c + 9)):
                            val = P.norm(grid[rr][cc])
                            cells.append(f"[{cc}]{val[:20]}" if val else f"[{cc}]·")
                        print(f"  r{rr:3d} " + " ".join(cells))
    wb.close()


def main() -> int:
    ap = add_common_args(argparse.ArgumentParser(description=__doc__))
    ap.add_argument("--student", help="특정 학생의 원본 블록을 덤프")
    args = ap.parse_args()

    import parse_progress as P

    xlsx = require(args.progress)

    if args.student:
        head(f"원본 블록 덤프 — {args.student}")
        dump_student(xlsx, P, args.student)
        return 0

    head("진도계획표 파싱 손실 탐지")
    dropped, empty, guessed = scan(xlsx, P, args.year, args.month)

    print(f"[A] 값이 있는데 버려진 컬럼 : {len(dropped)}건 {ok(not dropped)}")
    for tab, code, nm, missed in dropped:
        print(f"   [{tab}] {code} {nm or '(공유 반)'}: {missed}")

    print(f"\n[B] 첫 월 블록이 비어 누락  : {len(empty)}건")
    for t in empty:
        print(f"   [{t[0]}] {t[1]} {t[2] or '(공유 반)'}")

    print(f"\n[C] 역할 라벨 위치 추정      : {len(guessed)}건 (역할명이 틀릴 수 있음)")
    for t in guessed:
        print(f"   [{t[0]}] {t[1]} {t[2] or '(공유 반)'} cols={t[3]}")

    # D) 병합 결과와 대조
    _mf, _pg, records = load_current(args.year, args.month, args.progress)
    no_prog = [f"{r['code']} {r['name']}" for r in records if not r["has_progress"]]
    warned = [f"{r['code']} {r['name']}" for r in records
              if any("진도 파싱" in w for w in (r.get("dev_warnings") or []))]

    print(f"\n[D] 병합 결과 has_progress=False : {len(no_prog)}명")
    for n in no_prog[:15]:
        print(f"   {n}")
    print(f"\n    진도 파싱 경고가 붙은 학생   : {len(warned)}명")
    for n in warned[:15]:
        print(f"   {n}")

    role_dist = {}
    for r in records:
        roles = tuple(sorted(x["role"] for x in (r.get("progress") or {}).get("roles") or []))
        role_dist[roles] = role_dist.get(roles, 0) + 1
    print("\n■ 역할 분포")
    for k, v in sorted(role_dist.items(), key=lambda x: -x[1]):
        print(f"   {k or '(진도 없음)'}: {v}명")

    return 0 if not dropped else 1


if __name__ == "__main__":
    raise SystemExit(main())
