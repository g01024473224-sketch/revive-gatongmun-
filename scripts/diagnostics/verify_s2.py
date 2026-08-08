"""중3S2 공유 반 학생 end-to-end 검증.

확인 항목
  - 진도계획표에서 공유 반 블록을 찾았는지 (전용 코드-only / 과거 코드+이름)
  - 네 학생이 모두 roster에 포함되는지
  - 진도 출처·roster_source가 네 명 모두 동일한지 (박관우 예외 없음)
  - 진도는 동일하고 완료 문항·평가는 학생별로 다른지
  - 생성 직전 roster 필터에서 제거되지 않는지
  - 제외 학생 목록에 나타나지 않는지
  - 최종 xlsx에 4시트가 모두 생성되는지

사용:  python scripts/diagnostics/verify_s2.py [--year 2026 --month 4]
"""

from __future__ import annotations

import argparse

from _common import (add_common_args, fill_comment_state, head, load_current,
                     ok, temp_workbook)


def main() -> int:
    ap = add_common_args(argparse.ArgumentParser(description=__doc__))
    ap.add_argument("--code", default="중3S2", help="공유 반 코드 (기본 중3S2)")
    args = ap.parse_args()

    import comment_policy as CP
    import merge_student_data as M

    members = [n for n, c in M.CLASS_PROGRESS_OVERRIDES.items() if c == args.code]
    if not members:
        raise SystemExit(f"❌ CLASS_PROGRESS_OVERRIDES 에 {args.code} 소속 학생이 없습니다.")

    mf, pg, records = load_current(args.year, args.month, args.progress)
    by = {r["name"]: r for r in records}
    excluded = {e["name"] for e in M.find_excluded_students(mf, pg)}
    active = M.active_roster_names(pg)

    head(f"{args.code} 공유 반 검증 — 대상 {len(members)}명: {members}")

    # 1) 원본 블록
    blocks = [s for s in pg["students"] if s["code"] == args.code]
    print("■ 진도계획표에서 찾은 블록")
    for b in blocks:
        kind = "전용 공유 반(코드만)" if b.get("is_shared_class") else "과거 표기(코드+이름)"
        print(f"   {kind}: tab={b.get('tab')} row={b.get('source_row')} name={b['name']!r}")
    if not blocks:
        print(f"   ❌ 없음 — {args.code} 블록을 찾지 못했습니다. 네 학생은 생성되지 않습니다.")
        return 1

    chosen = M.find_class_blocks(pg).get(args.code)
    print(f"   → 채택된 블록: {'전용 공유 반' if chosen.get('is_shared_class') else '과거 표기'}")
    print("\n■ 채택된 진도")
    for r in chosen["roles"]:
        weeks = sorted(int(k) for k in r["주차별"])
        print(f"   {r['role']:6} 교재={(r['교재'] or '-')[:30]:32} 주차={weeks}")

    # 2) 학생별 상태
    print("\n■ 학생별 상태")
    problems = []
    for nm in members:
        r = by.get(nm)
        if not r:
            print(f"   {nm}: ❌ roster 누락")
            problems.append(f"{nm} roster 누락")
            continue
        qc = CP.calculate_completed_question_count(r)
        n_ev = len(r["weekly_evals"]) + len(r["unit_evals"])
        print(f"   {nm}: code={r['code']} progress_source={r['progress_source']} "
              f"roster_source={r.get('roster_source')} shared_class_code={r.get('shared_class_code')}")
        print(f"        완료문항={qc} 평가={n_ev}건 제외목록={'포함❌' if nm in excluded else '미포함 ✅'}")
        if nm in excluded:
            problems.append(f"{nm} 제외목록 포함")

    present = [n for n in members if n in by]

    # 3) 동일 경로 확인 (대표 학생 예외 없음)
    srcs = {by[n].get("roster_source") for n in present}
    psrcs = {by[n]["progress_source"] for n in present}
    print(f"\n■ 네 명 동일 경로: roster_source={srcs} progress_source={psrcs} "
          f"{ok(len(srcs) == 1 and len(psrcs) == 1)}")
    if len(srcs) != 1 or len(psrcs) != 1:
        problems.append("학생별 처리 경로 불일치 (대표 학생 예외 의심)")

    # 4) 진도 동일 / 평가 개별
    progs = [by[n]["progress"]["roles"] for n in present if by[n].get("progress")]
    same = bool(progs) and all(p == progs[0] for p in progs)
    qcs = {n: CP.calculate_completed_question_count(by[n]) for n in present}
    print(f"■ 진도 동일: {ok(same)}   완료 문항 개별: {qcs} {ok(len(set(qcs.values())) > 1)}")
    if not same:
        problems.append("진도 불일치")

    # 5) 생성 직전 필터
    kept, dropped = M.filter_records_to_roster(records, active)
    dropped_members = [r["name"] for r in dropped if r["name"] in members]
    print(f"■ 생성 직전 필터에서 제거: {dropped_members or '없음'} {ok(not dropped_members)}")
    if dropped_members:
        problems.append(f"생성 직전 제거: {dropped_members}")

    # 6) 최종 시트
    fill_comment_state(records)
    with temp_workbook(records, args.year, args.month) as (wb, _path):
        print("\n■ 최종 xlsx 시트")
        for nm in members:
            want = f"{args.code}_{nm}"
            exists = want in wb.sheetnames
            print(f"   {want}: {'존재 ✅' if exists else '없음 ❌'}")
            if not exists:
                problems.append(f"{want} 시트 없음")
        wb.close()

    print(f"\n결과: {'모두 정상 ✅' if not problems else '문제 ' + str(len(problems)) + '건 ❌'}")
    for p in problems:
        print(f"   - {p}")
    return 0 if not problems else 1


if __name__ == "__main__":
    raise SystemExit(main())
