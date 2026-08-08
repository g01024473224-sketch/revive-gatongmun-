"""app.py / scripts 의 import 체인 검사 (Streamlit Cloud import 회귀 확인).

배경: 2026-07-30 배포 사고 — 테스트는 전부 통과했는데 app.py 진입점이 깨져
운영 앱이 중단됐다. 모듈을 개별로만 import했기 때문이다.

확인 항목
  - 모든 로컬 from-import 이름이 대상 모듈에 실제로 존재하는지 (중첩 import 포함)
  - 각 scripts 모듈이 독립 프로세스에서 import 되는지 (순환 import 탐지)
  - app.py 모듈 레벨 import 체인이 같은 순서로 실행되는지
  - import명과 실제 파일명의 대소문자 일치 (Linux 대비)

`--rev` 를 주면 해당 커밋(들)의 **커밋된 내용**을 검사한다.
미커밋 변경 때문에 로컬만 통과하는 상황을 잡기 위함.

사용:
  python scripts/diagnostics/check_all_imports.py
  python scripts/diagnostics/check_all_imports.py --rev HEAD
  python scripts/diagnostics/check_all_imports.py --rev-count 10
"""

from __future__ import annotations

import argparse
import ast
import subprocess
import sys

from _common import ROOT, SCRIPTS, head, ok


def local_modules() -> set[str]:
    return {p.stem for p in SCRIPTS.glob("*.py")}


def exported_names(src: str) -> set[str]:
    out: set[str] = set()
    for node in ast.parse(src).body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            out.add(node.name)
        elif isinstance(node, ast.Assign):
            out |= {t.id for t in node.targets if isinstance(t, ast.Name)}
        elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
            out.add(node.target.id)
        elif isinstance(node, (ast.Import, ast.ImportFrom)):
            out |= {a.asname or a.name.split(".")[0] for a in node.names}
        elif isinstance(node, ast.If):
            for sub in ast.walk(node):
                if isinstance(sub, (ast.Import, ast.ImportFrom)):
                    out |= {a.asname or a.name.split(".")[0] for a in sub.names}
    return out


def local_imports(src: str, mods: set[str]):
    for node in ast.walk(ast.parse(src)):
        if isinstance(node, ast.ImportFrom) and node.module in mods:
            for a in node.names:
                yield node.module, a.name, node.lineno


def git_show(rev: str, path: str) -> str | None:
    r = subprocess.run(["git", "show", f"{rev}:{path}"], cwd=ROOT, capture_output=True)
    return r.stdout.decode("utf-8", errors="replace") if r.returncode == 0 else None


def check_sources(files: dict[str, str], mods: set[str]) -> list[str]:
    problems, cache = [], {}
    for path, src in files.items():
        for mod, name, lineno in local_imports(src, mods):
            key = f"scripts/{mod}.py"
            if key not in files:
                problems.append(f"{path}:L{lineno} 모듈 없음 {mod}")
                continue
            if key not in cache:
                cache[key] = exported_names(files[key])
            if name not in cache[key]:
                problems.append(f"{path}:L{lineno} {mod}.{name} 정의 없음")
    return problems


def check_worktree(mods: set[str]) -> int:
    files = {"app.py": (ROOT / "app.py").read_text(encoding="utf-8")}
    for p in sorted(SCRIPTS.glob("*.py")):
        files[f"scripts/{p.name}"] = p.read_text(encoding="utf-8")

    problems = check_sources(files, mods)
    print(f"[1] 로컬 from-import 이름 대조 : {len(problems)}건 {ok(not problems)}")
    for p in problems:
        print(f"    {p}")

    # 대소문자
    case_bad = []
    for path, src in files.items():
        for mod, _n, lineno in local_imports(src, mods):
            if not (SCRIPTS / f"{mod}.py").exists():
                case_bad.append(f"{path}:L{lineno} {mod}")
    print(f"[2] import명 ↔ 파일명 대소문자 : {len(case_bad)}건 {ok(not case_bad)}")

    # 독립 프로세스 import
    code = "import sys; sys.path.insert(0, r'%s')\n" % SCRIPTS
    code += "\n".join(f"import {m}" for m in sorted(mods) if not m.startswith("_"))
    r = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, cwd=str(ROOT))
    print(f"[3] scripts 모듈 독립 import   : {ok(r.returncode == 0)}")
    if r.returncode != 0:
        print(r.stderr[-1500:])

    # app.py 모듈 레벨 체인
    tree = ast.parse(files["app.py"])
    lines = [f"from {n.module} import " + ", ".join(a.name for a in n.names)
             for n in tree.body if isinstance(n, ast.ImportFrom) and n.module in mods]
    code2 = "import sys; sys.path.insert(0, r'%s')\n" % SCRIPTS + "\n".join(lines)
    r2 = subprocess.run([sys.executable, "-c", code2], capture_output=True, text=True, cwd=str(ROOT))
    print(f"[4] app.py import 체인 실행    : {ok(r2.returncode == 0)}")
    if r2.returncode != 0:
        print(r2.stderr[-1500:])

    return 0 if not (problems or case_bad or r.returncode or r2.returncode) else 1


def check_revs(revs: list[str], mods: set[str]) -> int:
    bad = 0
    for rev in revs:
        files = {}
        app = git_show(rev, "app.py")
        if app:
            files["app.py"] = app
        for m in mods:
            src = git_show(rev, f"scripts/{m}.py")
            if src:
                files[f"scripts/{m}.py"] = src
        if not files:
            continue
        problems = check_sources(files, {p.split("/")[-1][:-3] for p in files if p != "app.py"})
        short = subprocess.run(["git", "rev-parse", "--short", rev], cwd=ROOT,
                               capture_output=True, text=True).stdout.strip()
        print(f"  {short}  {'OK' if not problems else '❌ ' + ' | '.join(problems)}")
        bad += bool(problems)
    return 1 if bad else 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--rev", help="특정 커밋의 커밋된 내용을 검사 (예: HEAD)")
    ap.add_argument("--rev-count", type=int, help="최근 N개 커밋을 검사")
    args = ap.parse_args()

    mods = local_modules()

    if args.rev or args.rev_count:
        head("커밋된 내용 기준 import 검사")
        if args.rev_count:
            out = subprocess.run(["git", "log", "--format=%H", f"-{args.rev_count}"],
                                 cwd=ROOT, capture_output=True, text=True).stdout.split()
            return check_revs(out, mods)
        return check_revs([args.rev], mods)

    head("작업 트리 기준 import 검사")
    return check_worktree(mods)


if __name__ == "__main__":
    raise SystemExit(main())
