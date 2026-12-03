"""Phase 5C authority-boundary architecture guards."""

from __future__ import annotations

import ast
import os
import subprocess
import sys
from pathlib import Path

import pytest

pytestmark = pytest.mark.architecture

BACKEND_ROOT = Path(__file__).resolve().parents[2]
PACKAGE_ROOT = BACKEND_ROOT / "excel_assistant"
SCHEMA_ROOT = PACKAGE_ROOT / "schemas"
TEST_ROOT = BACKEND_ROOT / "tests"

_PRIVATE_EXPORTS = frozenset(
    {
        "ConfirmationGrant",
        "ConfirmedDecision",
        "_confirmation_fingerprint",
        "_confirmation_grant_is_valid",
        "_issue_confirmation_grant",
        "_issue_confirmed_decision",
        "_waived_confirmation_warning",
    }
)
_MINT_NAMES = frozenset(
    {"ConfirmationGrant", "_issue_confirmation_grant", "_issue_confirmed_decision"}
)
_ALLOWED_MINT_CALLERS = frozenset(
    {
        (SCHEMA_ROOT / "confidence.py").resolve(),
        (PACKAGE_ROOT / "pipeline_session.py").resolve(),
        (TEST_ROOT / "unit" / "test_phase5c_contracts.py").resolve(),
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


def test_private_grant_helpers_are_not_public_exports() -> None:
    import excel_assistant.schemas as schemas
    import excel_assistant.schemas.confidence as confidence

    assert _PRIVATE_EXPORTS.isdisjoint(set(getattr(schemas, "__all__", ())))
    assert _PRIVATE_EXPORTS.isdisjoint(set(confidence.__all__))
    for name in _PRIVATE_EXPORTS:
        assert not hasattr(schemas, name), name


def test_grant_minting_call_sites_are_isolated() -> None:
    offenders: list[str] = []
    for root in (PACKAGE_ROOT, TEST_ROOT):
        for path in root.rglob("*.py"):
            resolved = path.resolve()
            tree = ast.parse(path.read_text(encoding="utf-8"))
            for node in ast.walk(tree):
                name: str | None = None
                if isinstance(node, ast.Call):
                    if isinstance(node.func, ast.Name):
                        name = node.func.id
                    elif isinstance(node.func, ast.Attribute):
                        name = node.func.attr
                elif isinstance(node, ast.ImportFrom) and (
                    resolved not in _ALLOWED_MINT_CALLERS
                ):
                    for alias in node.names:
                        if alias.name in _MINT_NAMES:
                            offenders.append(
                                f"{path.relative_to(BACKEND_ROOT)}: import {alias.name}"
                            )
                if name in _MINT_NAMES and resolved not in _ALLOWED_MINT_CALLERS:
                    offenders.append(
                        f"{path.relative_to(BACKEND_ROOT)}: call {name}"
                    )
    assert offenders == []


def test_resume_schema_has_no_module_level_confidence_import() -> None:
    imports = _module_level_imports(SCHEMA_ROOT / "resume.py")
    offenders = [
        module for module, _ in imports if module.endswith("schemas.confidence")
    ]
    assert offenders == []


def test_dialogue_and_plan_schemas_do_not_import_resume_contracts() -> None:
    for filename in ("dialogue.py", "plan.py"):
        imports = _module_level_imports(SCHEMA_ROOT / filename)
        offenders = [
            module for module, _ in imports if module.endswith("schemas.resume")
        ]
        assert offenders == []


def test_confidence_schema_may_import_resume_but_not_vice_versa() -> None:
    confidence_imports = _module_level_imports(SCHEMA_ROOT / "confidence.py")
    assert any(
        module == "excel_assistant.schemas.resume" for module, _ in confidence_imports
    )
    resume_imports = _module_level_imports(SCHEMA_ROOT / "resume.py")
    assert not any(
        module == "excel_assistant.schemas.confidence" for module, _ in resume_imports
    )


def test_resume_and_confidence_schemas_import_in_both_orders() -> None:
    env = os.environ.copy()
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    for code in (
        "import excel_assistant.schemas.resume; import excel_assistant.schemas.confidence",
        "import excel_assistant.schemas.confidence; import excel_assistant.schemas.resume",
    ):
        result = subprocess.run(
            [sys.executable, "-B", "-c", code],
            cwd=BACKEND_ROOT,
            env=env,
            capture_output=True,
            text=True,
            timeout=180,
            check=False,
        )
        assert result.returncode == 0, result.stderr
