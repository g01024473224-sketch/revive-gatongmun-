"""현재 코드 vs 특정 커밋 코드의 결과 비교.

같은 입력(진도계획표 + 매쓰플랫)으로 두 버전을 돌려 무엇이 달라졌는지 본다.
"고쳤다고 생각했는데 다른 학생이 영향받지 않았나?" 를 확인하는 용도.

비교 항목
  - 재원생 명단 (추가/삭제된 학생)
  - 학생별 진도 역할 구성 변화
  - AI 프롬프트 섹션 변화 (--prompt)

사용:
  python scripts/diagnostics/before_after.py --rev HEAD~1
  python scripts/diagnostics/before_after.py --rev ef8a607 --prompt 송지후 정윤주
"""

from __future__ import annotations

import argparse
import importlib.util
import subprocess
import sys
import tempfile
from pathlib import Path

from _common import ROOT, SCRIPTS, add_common_args, head, ok, require

MODULES = ["comment_policy", "parse_progress", "merge_student_data",
           "parse_mathflat", "comment_sanitizer", "generate_comments"]


def checkout_rev(rev: str) -> Path:
    """해당 커밋의 scripts/*.py 를 임시 디렉터리에 풀어 반환."""
    tmp = Path(tempfile.mkdtemp(prefix="gatongmun_rev_"))
    for m in MODULES:
        r = subprocess.run(["git", "show", f"{rev}:scripts/{m}.py"],
                           cwd=ROOT, capture_output=True)
        if r.returncode == 0:
            (tmp / f"{m}.py").write_bytes(r.stdout)
    return tmp


def load_from(dirpath: Path, name: str):
    """지정 디렉터리에서 모듈을 독립적으로 로드 (현재 코드와 섞이지 않게)."""
    saved_path = list(sys.path)
    saved_mods = {m: sys.modules.pop(m, None) for m in MODULES}
    try:
        sys.path.insert(0, str(dirpath))
        spec = importlib.util.spec_from_file_location(name, dirpath / f"{name}.py")
        mod = importlib.util.module_from_spec(spec)
        sys.modules[name] = mod
        spec.loader.exec_module(mod)
        return mod, {m: sys.modules.get(m) for m in MODULES}
    finally:
        sys.path[:] = saved_path
        for m, old in saved_mods.items():
            if old is not None:
                sys.modules[m] = old
            else:
                sys.modules.pop(m, None)


def run_version(dirpath: Path, year, month, progress_xlsx, output_dir):
    """해당 버전으로 (records, prompts) 계산."""
    saved = {m: sys.modules.pop(m, None) for m in MODULES}
    saved_path = list(sys.path)
    try:
        sys.path.insert(0, str(dirpath))
        import merge_student_data as M
        import parse_progress as P
        pg = P.parse_progress_workbook(progress_xlsx, year, month)
        mf = M.load_mathflat_all(output_dir)
        records = M.build_student_records(mf, pg)
        prompts = {}
        try:
            import generate_comments as G
            for r in records:
                prompts[r["name"]] = G.format_student_for_prompt(r)
        except Exception as e:
            print(f"   (프롬프트 계산 생략: {e})")
        return records, prompts
    finally:
        sys.path[:] = saved_path
        for m, old in saved.items():
            sys.modules.pop(m, None)
            if old is not None:
                sys.modules[m] = old


def roles_of(rec):
    return tuple((x["role"], (x.get("교재") or "")[:20])
                 for x in (rec.get("progress") or {}).get("roles") or [])


def main() -> int:
    ap = add_common_args(argparse.ArgumentParser(description=__doc__))
    ap.add_argument("--rev", required=True, help="비교할 커밋 (예: HEAD~1, ef8a607)")
    ap.add_argument("--prompt", nargs="*", metavar="이름",
                    help="이 학생들의 프롬프트 섹션 변화를 비교")
    args = ap.parse_args()

    from _common import OUTPUT
    require(Path(args.progress))

    head(f"현재 코드  vs  {args.rev}")

    old_dir = checkout_rev(args.rev)
    try:
        old_recs, old_prompts = run_version(old_dir, args.year, args.month,
                                            args.progress, OUTPUT)
        new_recs, new_prompts = run_version(SCRIPTS, args.year, args.month,
                                            args.progress, OUTPUT)
    finally:
        import shutil
        shutil.rmtree(old_dir, ignore_errors=True)

    old_by = {r["name"]: r for r in old_recs}
    new_by = {r["name"]: r for r in new_recs}

    print(f"재원생 수: {len(old_recs)}명 → {len(new_recs)}명")
    added = sorted(set(new_by) - set(old_by))
    removed = sorted(set(old_by) - set(new_by))
    print(f"  추가된 학생: {added or '없음'} {ok(True)}")
    print(f"  사라진 학생: {removed or '없음'} {ok(not removed)}")

    print("\n진도 역할 구성이 달라진 학생")
    changed = 0
    for nm in sorted(set(old_by) & set(new_by)):
        o, n = roles_of(old_by[nm]), roles_of(new_by[nm])
        if o != n:
            changed += 1
            print(f"  {nm}")
            print(f"     구: {list(o)}")
            print(f"     신: {list(n)}")
    if not changed:
        print("  (없음)")
    print(f"  총 {changed}명 변경")

    if args.prompt:
        import re
        sec = re.compile(r"^\[([^\]]{2,60})")
        print("\n프롬프트 섹션 변화 (내용은 출력하지 않음)")
        for nm in args.prompt:
            if nm not in old_prompts or nm not in new_prompts:
                print(f"  {nm}: 대상 아님")
                continue
            o = [m.group(1).split("—")[0].strip()
                 for m in (sec.match(l) for l in old_prompts[nm].split("\n")) if m]
            n = [m.group(1).split("—")[0].strip()
                 for m in (sec.match(l) for l in new_prompts[nm].split("\n")) if m]
            print(f"  {nm}: 제거 {[s for s in o if s not in n] or '없음'} / "
                  f"추가 {[s for s in n if s not in o] or '없음'} "
                  f"({len(old_prompts[nm])}자 → {len(new_prompts[nm])}자)")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
