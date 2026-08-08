"""AI 프롬프트에 진도계획표(미래) 데이터가 섞이지 않는지 검사.

정책: 매쓰플랫 완료 데이터 → AI 코멘트 / 진도계획표 예정 데이터 → 수업계획 표

확인 항목
  - 각 학생 프롬프트에 진도계획표 교재·예정 단원이 들어갔는지
  - test_prep_plan(예정)이 전달되지 않는지 / test_prep_done(완료)은 전달되는지
  - 완료 평가 단원은 정상적으로 프롬프트에 들어가는지
  - 같은 진도 데이터가 Excel 수업계획 표에는 그대로 표시되는지

사용:  python scripts/diagnostics/verify_scope.py [--year 2026 --month 4]
"""

from __future__ import annotations

import argparse

from _common import (add_common_args, fill_comment_state, head, load_current,
                     ok, sheet_texts, temp_workbook)

MIN_TOKEN = 4          # 이보다 짧은 문자열은 우연 일치가 많아 제외
GENERIC = {"시험대비", "시험 대비", "교재 미정", "프린트"}


def future_strings(record: dict) -> set[str]:
    out = set()
    for role in (record.get("progress") or {}).get("roles") or []:
        if role.get("교재"):
            out.add(str(role["교재"]).strip())
        for v in (role.get("주차별") or {}).values():
            if v:
                out.add(str(v).strip())
    return {s for s in out if len(s) >= MIN_TOKEN and s not in GENERIC}


def main() -> int:
    ap = add_common_args(argparse.ArgumentParser(description=__doc__))
    args = ap.parse_args()

    import generate_comments as G

    _mf, _pg, records = load_current(args.year, args.month, args.progress)

    head("AI 프롬프트 데이터 범위 검증")

    leaked, plan_leaked, missing_completed = [], [], []
    for r in records:
        p = G.format_student_for_prompt(r)

        hits = sorted(s for s in future_strings(r) if s in p)
        if hits or "앞으로 진행할 학습 계획" in p:
            leaked.append((r["name"], hits))

        # 예정 시험대비가 전달되면 안 됨 (완료는 허용)
        if r.get("test_prep_plan") and not r.get("test_prep_done"):
            if "시험대비" in p or "시험 대비" in p:
                plan_leaked.append(r["name"])

        units = {e["단원명"] for e in (r.get("weekly_evals") or []) + (r.get("unit_evals") or [])}
        if units and not all(u in p for u in units):
            missing_completed.append(r["name"])

    print(f"대상 학생                       : {len(records)}명")
    print(f"[검증] 미래 진도 누출           : {len(leaked)}명 {ok(not leaked)}")
    for nm, hits in leaked[:10]:
        print(f"   {nm}: {hits}")
    print(f"[검증] 예정 시험대비 누출       : {plan_leaked or '없음'} {ok(not plan_leaked)}")
    print(f"[검증] 완료 평가 단원 누락      : {missing_completed or '없음'} {ok(not missing_completed)}")

    n_done = sum(1 for r in records if r.get("test_prep_done"))
    n_plan = sum(1 for r in records if r.get("test_prep_plan"))
    print(f"\n참고: test_prep_done(완료·전달가능) {n_done}명 / "
          f"test_prep_plan(예정·전달금지) {n_plan}명")

    # 같은 진도가 Excel 수업계획 표에는 남아 있어야 한다
    fill_comment_state(records)
    with temp_workbook(records, args.year, args.month) as (wb, _path):
        kept = 0
        broken = []
        for ws in wb.worksheets:
            nm = ws.title.split("_")[-1]
            rec = next((r for r in records if r["name"] == nm), None)
            if not rec or not rec.get("progress"):
                continue
            texts = set(sheet_texts(ws))
            books = [b["교재"] for b in rec["progress"]["roles"] if b.get("교재")]
            if books and all(b in texts for b in books):
                kept += 1
            elif books:
                broken.append(nm)
        wb.close()

    print(f"\n[검증] 수업계획 표에 진도 교재 유지: {kept}명 / 누락 {broken or '없음'} {ok(not broken)}")

    bad = bool(leaked or plan_leaked or missing_completed or broken)
    return 1 if bad else 0


if __name__ == "__main__":
    raise SystemExit(main())
