"""Checkpoint 4 architecture guards for writer commit reservations."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

pytestmark = pytest.mark.architecture

BACKEND_ROOT = Path(__file__).resolve().parents[2]
PACKAGE_ROOT = BACKEND_ROOT / "excel_assistant"
TEST_ROOT = BACKEND_ROOT / "tests"
COMMIT_PATH = PACKAGE_ROOT / "commit_authority.py"
WRITER_PATH = PACKAGE_ROOT / "execution" / "writer.py"
PIPELINE_PATH = PACKAGE_ROOT / "pipeline.py"
CLI_PATH = PACKAGE_ROOT / "cli.py"
FRONTEND_PATH = BACKEND_ROOT.parent / "frontend" / "service.py"

_MINT_NAMES = frozenset({"_issue_commit_reservation"})
_ALLOWED_MINT_CALLERS = frozenset(
    {
        (PACKAGE_ROOT / "schemas" / "resume.py").resolve(),
        COMMIT_PATH.resolve(),
        (TEST_ROOT / "unit" / "test_phase5c_contracts.py").resolve(),
        (TEST_ROOT / "unit" / "test_phase5c_commit_reservation.py").resolve(),
        Path(__file__).resolve(),
    }
)


def _module_level_imports(path: Path) -> list[tuple[str, tuple[str, ...]]]:
    tree = ast.parse(path.read_text(encoding="utf-8"))
    imports: list[tuple[str, tuple[str, ...]]] = []
    for node in tree.body:
        if isinstance(node, ast.ImportFrom):
            imports.append(
                (node.module or "", tuple(alias.name for alias in node.names))
            )
        elif isinstance(node, ast.Import):
            for alias in node.names:
                imports.append((alias.name, ()))
    return imports


def test_commit_reservation_minting_is_isolated() -> None:
    offenders: list[str] = []
    for root in (PACKAGE_ROOT, TEST_ROOT):
        for path in root.rglob("*.py"):
            resolved = path.resolve()
            tree = ast.parse(path.read_text(encoding="utf-8"))
            for node in ast.walk(tree):
                if isinstance(node, ast.ImportFrom) and resolved not in _ALLOWED_MINT_CALLERS:
                    for alias in node.names:
                        if alias.name in _MINT_NAMES:
                            offenders.append(
                                f"{path.relative_to(BACKEND_ROOT)}: import {alias.name}"
                            )
                elif isinstance(node, ast.Call):
                    if isinstance(node.func, ast.Name):
                        name = node.func.id
                    elif isinstance(node.func, ast.Attribute):
                        name = node.func.attr
                    else:
                        continue
                    if name in _MINT_NAMES and resolved not in _ALLOWED_MINT_CALLERS:
                        offenders.append(
                            f"{path.relative_to(BACKEND_ROOT)}: call {name}"
                        )
    assert offenders == []


def test_writer_imports_only_the_narrow_authorizer_protocol() -> None:
    offenders: list[str] = []
    for module, names in _module_level_imports(WRITER_PATH):
        if module == "excel_assistant.schemas.resume":
            offenders.extend(
                f"write import {name}" for name in names if name != "CommitAuthorizer"
            )
        if module == "excel_assistant.commit_authority":
            offenders.append("writer imports the authority module directly")
    assert offenders == []


def test_public_entry_points_do_not_import_commit_authority() -> None:
    for path in (PIPELINE_PATH, CLI_PATH, FRONTEND_PATH):
        if not path.exists():
            continue
        modules = {module for module, _ in _module_level_imports(path)}
        assert "excel_assistant.commit_authority" not in modules, str(path)


def test_commit_authority_is_not_a_public_export() -> None:
    import excel_assistant as package
    import excel_assistant.commit_authority as commit_authority

    assert "CommitAuthority" not in getattr(package, "__all__", ())
    assert commit_authority.__all__ == ["CommitAuthority"]
    assert "_BoundCommitAuthorizer" not in commit_authority.__all__
    assert "_CommitState" not in commit_authority.__all__


def test_writer_uses_one_critical_section_with_nested_pivot_boundary() -> None:
    source = WRITER_PATH.read_text(encoding="utf-8")

    assert "_WRITER_LOCK = Lock()" in source
    assert "with _WRITER_LOCK:" in source
    assert "with _pivot_commit_lock(" in source
    assert source.index("with _WRITER_LOCK:") < source.index("with _pivot_commit_lock(")


def test_writer_guards_replacement_and_post_replace_checkpoint() -> None:
    source = WRITER_PATH.read_text(encoding="utf-8")

    assert "_verify_temp_workbook(" in source
    assert 'commit_authorizer.validate("pre_backup")' in source
    assert 'commit_authorizer.validate("pre_replace")' in source
    assert 'authorizer.validate("post_replace")' in source
    assert '"committed_unverified"' in source
    assert '"rollback_claimed": False' in source


def test_process_local_limitation_is_documented() -> None:
    commit_source = COMMIT_PATH.read_text(encoding="utf-8")
    writer_source = WRITER_PATH.read_text(encoding="utf-8")

    assert "process-local" in commit_source
    assert "multi-process coordination" in commit_source
    assert "cannot prevent non-cooperative external edits" in writer_source
