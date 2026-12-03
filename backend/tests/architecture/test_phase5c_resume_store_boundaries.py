"""Checkpoint 2 architecture guards for the resume store."""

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
STORE_PATH = PACKAGE_ROOT / "resume_store.py"
PIPELINE_PATH = PACKAGE_ROOT / "pipeline.py"

_FORBIDDEN_MODULES = (
    "excel_assistant.cli",
    "excel_assistant.execution",
    "excel_assistant.pipeline",
    "excel_assistant.workbook",
    "excel_assistant.schemas.plan",
    "excel_assistant.schemas.planning",
    "frontend",
)
_FORBIDDEN_NAMES = frozenset(
    {
        "ConfirmationGrant",
        "ConfirmedDecision",
        "ValidatedPlan",
        "_issue_confirmation_grant",
        "_issue_confirmed_decision",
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


def test_store_module_has_no_execution_or_authority_imports() -> None:
    offenders: list[str] = []
    for module, names in _module_level_imports(STORE_PATH):
        if any(module == prefix or module.startswith(prefix + ".") for prefix in _FORBIDDEN_MODULES):
            offenders.append(f"module {module}")
        for name in names:
            if name in _FORBIDDEN_NAMES:
                offenders.append(f"name {name}")
    assert offenders == []


def test_store_module_has_no_grant_or_plan_symbols() -> None:
    import excel_assistant.resume_store as module

    for name in _FORBIDDEN_NAMES:
        assert not hasattr(module, name), name
    assert all(name not in _FORBIDDEN_NAMES for name in getattr(module, "__all__", ()))


def test_store_source_has_no_debug_code_or_authority_markers() -> None:
    source = STORE_PATH.read_text(encoding="utf-8")
    for marker in (
        "ConfirmationGrant",
        "ValidatedPlan",
        "import logging",
        "print(",
        "uuid",
        "random",
    ):
        assert marker not in source, marker


def test_store_uses_secure_randomness_and_monotonic_clock() -> None:
    source = STORE_PATH.read_text(encoding="utf-8")
    assert "import secrets" in source
    assert "secrets.token_urlsafe(" in source
    assert "import time" in source
    assert "time.monotonic" in source
    assert "hashlib.sha256(" in source
    assert "hmac.compare_digest(" in source


def test_store_and_resume_schemas_import_in_any_order() -> None:
    env = os.environ.copy()
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    codes = (
        "import excel_assistant.resume_store; "
        "import excel_assistant.schemas.resume; "
        "import excel_assistant.schemas.confidence",
        "import excel_assistant.schemas.confidence; "
        "import excel_assistant.schemas.resume; "
        "import excel_assistant.resume_store",
        "import excel_assistant; import excel_assistant.resume_store",
    )
    for code in codes:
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


def test_public_api_surfaces_are_unchanged() -> None:
    import excel_assistant
    import excel_assistant.resume_store as resume_store
    import excel_assistant.schemas as schemas

    assert excel_assistant.__all__ == ["OFFLINE_ENV_DEFAULTS", "__version__"]
    assert schemas.__all__ == [
        "PlanRejectionReason",
        "PlanStatus",
        "PlanningOutcome",
        "ValidatedPlan",
        "ValidatedPlanBoundary",
        "require_validation_issued_plan",
        "require_validated_plan",
        "validated_plan_from_outcome",
    ]
    assert "ResumeStore" not in excel_assistant.__all__
    assert "ResumeStore" not in schemas.__all__
    assert "ResumeStore" in resume_store.__all__


def test_run_query_public_signature_is_unchanged() -> None:
    tree = ast.parse(PIPELINE_PATH.read_text(encoding="utf-8"))
    function = next(
        node
        for node in tree.body
        if isinstance(node, ast.FunctionDef) and node.name == "run_query"
    )
    args = [arg.arg for arg in function.args.args]
    kwargs = [arg.arg for arg in function.args.kwonlyargs]
    assert args == ["query", "workbook"]
    assert kwargs == [
        "session_id",
        "config",
        "write_policy",
        "header_config",
        "sample_limit",
        "predictor",
        "clarification_answer",
        "resume_store",
        "binding_id",
    ]


def test_no_checkpoint4_runtime_modules_were_added() -> None:
    # Checkpoint 3 adds pipeline_session.py as the confirmation authority.
    # Checkpoint 4 commit/writer modules remain out of scope.
    names = {path.name for path in PACKAGE_ROOT.rglob("*.py")}
    assert "commit_coordinator.py" not in names
    assert "writer_commit.py" not in names
