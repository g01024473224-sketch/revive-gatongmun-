"""진단 스크립트 공통 헬퍼.

★ 안전 규칙
  - 운영 `output/` 은 **읽기 전용**으로만 사용한다. 절대 쓰지 않는다.
  - 렌더링 검증은 메모리에서 Workbook을 만들어 임시 디렉터리에 저장하고
    컨텍스트를 빠져나갈 때 삭제한다. (render_gatongmun.main() 은 output/ 에
    직접 쓰므로 진단에서는 쓰지 않는다)
  - 학생 개인정보(점수·코멘트 전문)는 출력하지 않는다. 집계와 판정 결과만 낸다.
"""

from __future__ import annotations

import argparse
import contextlib
import shutil
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent.parent   # 프로젝트 루트
SCRIPTS = ROOT / "scripts"
OUTPUT = ROOT / "output"

if str(SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SCRIPTS))


def add_common_args(parser: argparse.ArgumentParser) -> argparse.ArgumentParser:
    parser.add_argument("--year", type=int, default=2026, help="대상 연도 (기본 2026)")
    parser.add_argument("--month", type=int, default=4, help="대상 월 (기본 4)")
    parser.add_argument(
        "--progress",
        default=str(OUTPUT / "진도계획표_전체.xlsx"),
        help="진도계획표 xlsx 경로 (기본: output/진도계획표_전체.xlsx)",
    )
    return parser


def require(path: Path, hint: str = "") -> Path:
    p = Path(path)
    if not p.exists():
        raise SystemExit(
            f"❌ 파일이 없습니다: {p}\n"
            f"   {hint or '앱에서 [학생 목록 미리보기]를 한 번 실행해 output/ 를 채우세요.'}"
        )
    return p


def load_current(year: int, month: int, progress_xlsx: str | Path):
    """진도계획표 재파싱 + 매쓰플랫 로드 + 병합. (output/ 읽기 전용)

    저장된 progress_YYYY_MM.json 은 오래됐을 수 있으므로 xlsx를 **다시 파싱**한다.
    """
    import merge_student_data as M
    import parse_progress as P

    require(Path(progress_xlsx), "진도계획표 xlsx 경로를 --progress 로 지정하세요.")
    pg = P.parse_progress_workbook(progress_xlsx, year, month)
    mf = M.load_mathflat_all(OUTPUT)
    if not mf.get("by_grade_name"):
        print("⚠️  output/*_parsed.json 이 없습니다. 매쓰플랫 평가가 비어 있는 상태로 진행합니다.")
    records = M.build_student_records(mf, pg)
    return mf, pg, records


@contextlib.contextmanager
def temp_workbook(records, year: int, month: int, notice: str = "● 진단용"):
    """레코드를 임시 디렉터리의 xlsx로 렌더링. 컨텍스트 종료 시 통째로 삭제.

    ※ output/ 에는 아무것도 쓰지 않는다.
    """
    import openpyxl
    from render_gatongmun import render_student_sheet

    tmpdir = Path(tempfile.mkdtemp(prefix="gatongmun_diag_"))
    try:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for r in records:
            render_student_sheet(wb, r, year, month, notice_text=notice)
        path = tmpdir / f"가통문_{year}_{month:02d}.xlsx"
        wb.save(path)
        wb.close()
        yield openpyxl.load_workbook(path, data_only=True), path
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def fill_comment_state(records, *, body: str = "진단용 코멘트 본문입니다."):
    """AI 호출 없이 코멘트 상태만 채운다 (렌더링 검증용).

    문항 수 기준을 그대로 적용하므로, 실제 생성 시의 표시/미표시와 동일해진다.
    """
    import comment_policy as CP

    for r in records:
        qc = CP.calculate_completed_question_count(r)
        r["completed_question_count"] = qc
        if qc > CP.COMMENT_QUESTION_THRESHOLD:
            r["ai_comment"] = body
            r["ai_comment_status"] = CP.STATUS_GENERATED
            r["ai_comment_policy_version"] = CP.AI_COMMENT_POLICY_VERSION
        else:
            r["ai_comment"] = ""
            r["ai_comment_status"] = CP.STATUS_BELOW_THRESHOLD
            r["ai_comment_policy_version"] = CP.AI_COMMENT_POLICY_VERSION
    return records


def sheet_texts(ws) -> list[str]:
    return [c.value for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.strip()]


def head(title: str) -> None:
    print("=" * 78)
    print(title)
    print("=" * 78)


def ok(flag: bool) -> str:
    return "✅" if flag else "❌"
