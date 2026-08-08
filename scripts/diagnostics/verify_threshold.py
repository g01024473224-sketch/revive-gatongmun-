"""완료 문항 수 기준(100/101) 판정 + 코멘트 표시/미표시 렌더링 검증.

확인 항목
  - 완료 문항 분포 (0 / 1~100 / 101+)
  - 경계 근처(90~110) 학생
  - 코멘트 영역이 있는 시트 / 없는 시트 수가 기준과 일치하는지
  - 미표시 시트에 코멘트 흔적(제목·기본 문구)이 남지 않았는지
  - 모든 시트 A4 1페이지 설정 유지

사용:  python scripts/diagnostics/verify_threshold.py [--year 2026 --month 4]
"""

from __future__ import annotations

import argparse

from _common import (add_common_args, fill_comment_state, head, load_current,
                     ok, sheet_texts, temp_workbook)

# 미표시 시트에 절대 남으면 안 되는 문자열
FORBIDDEN = ("이번 달 선생님의 분석 및 코멘트", "학습 코멘트", "AI 코멘트",
             "채점된 학습지와 평가 자료가 충분하지 않아")


def main() -> int:
    ap = add_common_args(argparse.ArgumentParser(description=__doc__))
    args = ap.parse_args()

    import comment_policy as CP

    _mf, _pg, records = load_current(args.year, args.month, args.progress)
    counts = {r["name"]: CP.calculate_completed_question_count(r) for r in records}

    zero = [n for n, c in counts.items() if c == 0]
    low = [n for n, c in counts.items() if 1 <= c <= CP.COMMENT_QUESTION_THRESHOLD]
    high = [n for n, c in counts.items() if c > CP.COMMENT_QUESTION_THRESHOLD]

    head(f"완료 문항 수 기준 검증 (임계값 {CP.COMMENT_QUESTION_THRESHOLD} 초과 = 생성)")
    print(f"전체 재원생            : {len(records)}명")
    print(f"0문항                  : {len(zero)}명")
    print(f"1~{CP.COMMENT_QUESTION_THRESHOLD}문항              : {len(low)}명")
    print(f"{CP.COMMENT_QUESTION_THRESHOLD + 1}문항 이상            : {len(high)}명  ← AI 호출 대상")

    near = sorted((c, n) for n, c in counts.items() if 90 <= c <= 110)
    print(f"\n경계 근처(90~110문항)  : {len(near)}명")
    for c, n in near:
        print(f"   {n} {c}문항 → {'생성' if c > CP.COMMENT_QUESTION_THRESHOLD else '미표시'}")
    if not near:
        print("   (없음 — 경계값 변경에 민감한 학생 없음)")

    # 렌더링 검증 (임시 디렉터리, output/ 미변경)
    fill_comment_state(records)
    with temp_workbook(records, args.year, args.month) as (wb, path):
        n_with = n_without = 0
        mismatched, leftover, no_a4 = [], [], []
        for ws in wb.worksheets:
            nm = ws.title.split("_")[-1]
            c = counts.get(nm, 0)
            blob = "\n".join(sheet_texts(ws))
            has_sec = "이번 달 선생님의 분석 및 코멘트" in blob
            expect = c > CP.COMMENT_QUESTION_THRESHOLD
            if expect:
                n_with += 1
            else:
                n_without += 1
                for f in FORBIDDEN:
                    if f in blob:
                        leftover.append((ws.title, f))
            if has_sec != expect:
                mismatched.append((ws.title, c, "있음" if has_sec else "없음"))
            if not (ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 1):
                no_a4.append(ws.title)
        wb.close()

    print(f"\n최종 시트 수           : {len(records)}")
    print(f"코멘트 영역 있는 시트  : {n_with}")
    print(f"코멘트 영역 없는 시트  : {n_without}")
    print(f"\n[검증] 기준과 다른 시트        : {mismatched or '없음'} {ok(not mismatched)}")
    print(f"[검증] 미표시 시트 코멘트 흔적 : {leftover or '없음'} {ok(not leftover)}")
    print(f"[검증] A4 1페이지 미적용       : {no_a4 or '없음'} {ok(not no_a4)}")

    return 0 if not (mismatched or leftover or no_a4) else 1


if __name__ == "__main__":
    raise SystemExit(main())
