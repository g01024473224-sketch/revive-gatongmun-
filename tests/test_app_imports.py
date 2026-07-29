"""앱 진입점 import 회귀 테스트.

배포 중단 사고 재발 방지: 기존 테스트는 모듈을 개별로 import 해서
app.py 전체 import 체인이 깨진 것을 잡지 못했다.

여기서는 저장소에 **커밋된 파일만** 기준으로,
app.py와 scripts/*.py 의 모든 로컬 from-import 이름이 실제로 존재하는지 검사한다.
"""
import ast
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "scripts"

LOCAL_MODULES = {p.stem for p in SCRIPTS.glob("*.py")}


def _module_source(name: str) -> str | None:
    p = SCRIPTS / f"{name}.py"
    return p.read_text(encoding="utf-8") if p.exists() else None


def _top_level_names(src: str) -> set[str]:
    """모듈이 밖으로 노출하는 이름 (정의 + import한 이름)."""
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
        elif isinstance(node, ast.If):        # if 블록 안의 import도 노출됨
            for sub in ast.walk(node):
                if isinstance(sub, (ast.Import, ast.ImportFrom)):
                    out |= {a.asname or a.name.split(".")[0] for a in sub.names}
    return out


def _local_imports(src: str):
    """(module, name, lineno) — 중첩(함수 안) import 포함 전수."""
    for node in ast.walk(ast.parse(src)):
        if isinstance(node, ast.ImportFrom) and node.module in LOCAL_MODULES:
            for alias in node.names:
                yield node.module, alias.name, node.lineno


ALL_SOURCES = [("app.py", (ROOT / "app.py").read_text(encoding="utf-8"))] + [
    (f"scripts/{p.name}", p.read_text(encoding="utf-8")) for p in sorted(SCRIPTS.glob("*.py"))
]


@pytest.mark.parametrize("path,src", ALL_SOURCES, ids=[p for p, _ in ALL_SOURCES])
def test_local_imports_resolve(path, src):
    """모든 로컬 from-import 이름이 대상 모듈에 실제로 존재해야 한다."""
    missing = []
    cache: dict[str, set[str]] = {}
    for mod, name, lineno in _local_imports(src):
        if mod not in cache:
            msrc = _module_source(mod)
            if msrc is None:
                missing.append(f"L{lineno}: 모듈 없음 scripts/{mod}.py")
                cache[mod] = set()
                continue
            cache[mod] = _top_level_names(msrc)
        if name not in cache[mod]:
            missing.append(f"L{lineno}: {mod}.{name} 정의 없음")
    assert not missing, f"{path} import 불일치:\n  " + "\n  ".join(missing)


def test_module_filenames_are_lowercase_exact():
    """Linux는 대소문자를 구분한다 — import명과 실제 파일명이 정확히 일치해야 한다."""
    for path, src in ALL_SOURCES:
        for mod, _name, lineno in _local_imports(src):
            assert (SCRIPTS / f"{mod}.py").exists(), \
                f"{path}:L{lineno} 대소문자 불일치 가능: {mod}"


def test_all_script_modules_import_cleanly():
    """각 scripts 모듈을 독립 프로세스에서 import (순환 import·실행 오류 탐지)."""
    mods = sorted(m for m in LOCAL_MODULES if not m.startswith("_"))
    code = (
        "import sys; sys.path.insert(0, r'{}')\n".format(SCRIPTS)
        + "\n".join(f"import {m}" for m in mods)
        + "\nprint('OK')"
    )
    r = subprocess.run([sys.executable, "-c", code], capture_output=True,
                       text=True, cwd=str(ROOT))
    assert r.returncode == 0, f"scripts 모듈 import 실패:\n{r.stderr[-2000:]}"


def test_app_module_level_imports_execute():
    """app.py의 모듈 레벨 로컬 import를 같은 순서로 실제 실행한다.

    (app.py 전체 import는 streamlit secrets/runtime이 필요해 CI에서 불안정하므로,
     import 체인만 동일하게 재현한다 — 이번 배포 오류가 바로 이 구간이었다.)
    """
    src = (ROOT / "app.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    lines = []
    for node in tree.body:                       # 모듈 레벨만
        if isinstance(node, ast.ImportFrom) and node.module in LOCAL_MODULES:
            names = ", ".join(a.name for a in node.names)
            lines.append(f"from {node.module} import {names}")
    assert lines, "app.py에서 모듈 레벨 로컬 import를 찾지 못했다"

    code = "import sys; sys.path.insert(0, r'{}')\n".format(SCRIPTS) + "\n".join(lines) + "\nprint('OK')"
    r = subprocess.run([sys.executable, "-c", code], capture_output=True,
                       text=True, cwd=str(ROOT))
    assert r.returncode == 0, f"app.py import 체인 실패:\n{r.stderr[-2000:]}"


def test_comment_policy_is_single_owner():
    """정책 상수/함수는 comment_policy 가 소유하고, 다른 모듈은 재정의하지 않는다."""
    import comment_policy  # noqa: F401

    owned = ["COMMENT_QUESTION_THRESHOLD", "AI_COMMENT_POLICY_VERSION",
             "calculate_completed_question_count", "is_ai_comment_eligible",
             "should_render_ai_comment"]
    for n in owned:
        assert hasattr(comment_policy, n), f"comment_policy.{n} 없음"

    # 다른 모듈은 def/대입으로 재정의하지 않고 import만 해야 한다
    for mod in ("merge_student_data", "generate_comments", "render_gatongmun"):
        src = _module_source(mod)
        tree = ast.parse(src)
        for node in tree.body:
            if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
                assert node.name not in owned, f"{mod}가 {node.name}을 재정의함"
            elif isinstance(node, ast.Assign):
                for t in node.targets:
                    if isinstance(t, ast.Name):
                        assert t.id not in owned, f"{mod}가 {t.id}를 재정의함"


def test_comment_policy_has_no_local_dependencies():
    """comment_policy는 최하위 모듈 — 다른 프로젝트 모듈을 import하면 순환 위험."""
    src = _module_source("comment_policy")
    for node in ast.walk(ast.parse(src)):
        if isinstance(node, ast.ImportFrom):
            assert node.module not in LOCAL_MODULES, \
                f"comment_policy가 로컬 모듈 {node.module}을 import함"
