"""Checkpoint 3 architecture guards for confirmation authority."""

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
AUTHORITY_PATH = PACKAGE_ROOT / "pipeline_session.py"
CONFIDENCE_PATH = PACKAGE_ROOT / "schemas" / "confidence.py"
PIPELINE_PATH = PACKAGE_ROOT / "pipeline.py"
FRONTEND_PATH = BACKEND_ROOT.parent / "frontend" / "service.py"
CLI_PATH = PACKAGE_ROOT / "cli.py"

_FORBIDDEN_MODULES = (
    "excel_assistant.cli",
    "excel_assistant.execution",
    "excel_assistant.pipeline",
    "excel_assistant.workbook",
    "excel_assistant.schemas.plan",
    "excel_assistant.schemas.planning",
    "frontend",
)
_FORBIDDEN_SYMBOLS = frozenset(
    {
        "ValidatedPlan",
        "ValidatedPlanBoundary",
        "execute_validated_plan",
        "ConfirmationGrant",
        "logging",
        "print",
        "uuid",
        "random",
    }
)
_MINT_NAMES = frozenset(
    {"ConfirmationGrant", "_issue_confirmation_grant", "_issue_confirmed_decision"}
)
_ALLOWED_MINT_FILES = frozenset({CONFIDENCE_PATH.resolve(), AUTHORITY_PATH.resolve()})


def _tree(path: Path) -> ast.Module:
    return ast.parse(path.read_text(encoding="utf-8"))


def _import_targets(path: Path) -> list[str]:
    targets: list[str] = []
    for node in ast.walk(_tree(path)):
        if isinstance(node, ast.ImportFrom):
            targets.append(node.module or "")
        elif isinstance(node, ast.Import):
            targets.extend(alias.name for alias in node.names)
    return targets


def test_authority_has_no_execution_workbook_or_pipeline_imports() -> None:
    offenders: list[str] = []
    for target in _import_targets(AUTHORITY_PATH):
        if any(
            target == prefix or target.startswith(prefix + ".")
            for prefix in _FORBIDDEN_MODULES
        ):
            offenders.append(target)
    assert offenders == []


def test_authority_source_has_no_debug_or_execution_markers() -> None:
    source = AUTHORITY_PATH.read_text(encoding="utf-8")
    for marker in (
        "ValidatedPlan",
        "execute_validated_plan",
        "import logging",
        "print(",
        "uuid",
        "random",
        "http://",
        "https://",
    ):
        assert marker not in source, marker


def test_private_grant_symbols_are_not_public_exports() -> None:
    import excel_assistant
    import excel_assistant.pipeline_session as authority
    import excel_assistant.schemas as schemas
    import excel_assistant.schemas.confidence as confidence

    for module in (excel_assistant, schemas, confidence, authority):
        exported = set(getattr(module, "__all__", ()))
        assert _MINT_NAMES.isdisjoint(exported), module.__name__
    for name in ("ConfirmationGrant", "_issue_confirmation_grant"):
        assert not hasattr(authority, name), name


def test_runtime_grant_minting_is_isolated_to_two_modules() -> None:
    offenders: list[str] = []
    for path in PACKAGE_ROOT.rglob("*.py"):
        if path.resolve() in _ALLOWED_MINT_FILES:
            continue
        for node in ast.walk(_tree(path)):
            name: str | None = None
            if isinstance(node, ast.Call):
                if isinstance(node.func, ast.Name):
                    name = node.func.id
                elif isinstance(node.func, ast.Attribute):
                    name = node.func.attr
            if name in _MINT_NAMES:
                offenders.append(f"{path.relative_to(BACKEND_ROOT)}: {name}")
    assert offenders == []


def test_p2_reason_parser_uses_exact_fullmatch() -> None:
    source = AUTHORITY_PATH.read_text(encoding="utf-8")
    assert "_P2_REASON_RE.fullmatch(reason)" in source
    assert "reason.startswith(" not in source
    assert "re.search(" not in source
    assert "re.match(" not in source


def test_p2_blocker_denylist_covers_all_planner_blocking_prefixes() -> None:
    from excel_assistant.pipeline_session import _NON_CONFIRMABLE_WARNING_PREFIXES
    from excel_assistant.planning.planner import (
        _BLOCKING_PREFIXES,
        _PIVOT_DEFERRED_PREFIXES,
    )

    planner_prefixes = frozenset(_BLOCKING_PREFIXES) | frozenset(
        _PIVOT_DEFERRED_PREFIXES
    )
    missing = planner_prefixes - frozenset(_NON_CONFIRMABLE_WARNING_PREFIXES)
    assert missing == set(), sorted(missing)


def test_confirmed_decision_issuance_requires_snapshot_fingerprint() -> None:
    tree = _tree(CONFIDENCE_PATH)
    function = next(
        node
        for node in tree.body
        if isinstance(node, ast.FunctionDef) and node.name == "_issue_confirmed_decision"
    )
    assert "expected_fingerprint" in [arg.arg for arg in function.args.kwonlyargs]
    assert len(function.args.kw_defaults) == len(function.args.kwonlyargs)
    assert all(item is None for item in function.args.kw_defaults)


def test_confirmation_modules_import_in_any_order() -> None:
    env = os.environ.copy()
    env["PYTHONPATH"] = str(BACKEND_ROOT)
    codes = (
        "import excel_assistant.pipeline_session; import excel_assistant.planning.planner",
        "import excel_assistant.planning.planner; import excel_assistant.pipeline_session",
        "import excel_assistant.schemas.confidence; import excel_assistant.pipeline_session; "
        "import excel_assistant.schemas.resume; import excel_assistant.resume_store",
        "import excel_assistant.resume_store; import excel_assistant.schemas.resume; "
        "import excel_assistant.pipeline_session; import excel_assistant.schemas.confidence",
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


def _signature_args(path: Path, name: str) -> tuple[list[str], list[str]]:
    function = next(
        node
        for node in _tree(path).body
        if isinstance(node, ast.FunctionDef) and node.name == name
    )
    return (
        [arg.arg for arg in function.args.args],
        [arg.arg for arg in function.args.kwonlyargs],
    )


def test_public_api_signatures_are_unchanged() -> None:
    assert _signature_args(PIPELINE_PATH, "run_query") == (
        ["query", "workbook"],
        [
            "session_id",
            "config",
            "write_policy",
            "header_config",
            "sample_limit",
            "predictor",
            "clarification_answer",
            "resume_store",
            "binding_id",
        ],
    )
    assert _signature_args(FRONTEND_PATH, "run_assistant") == (
        ["query", "workbook"],
        [
            "write_policy",
            "header_config",
            "session_id",
            "config",
            "clarification_answer",
            "resume_store",
            "binding_id",
            "runner",
        ],
    )


def test_no_pipeline_or_ui_dispatch_was_added() -> None:
    for path in (PIPELINE_PATH, FRONTEND_PATH, CLI_PATH):
        targets = _import_targets(path)
        assert "excel_assistant.pipeline_session" not in targets, path


def test_checkpoint4_modules_remain_absent() -> None:
    names = {path.name for path in PACKAGE_ROOT.rglob("*.py")}
    assert "commit_coordinator.py" not in names
    assert "writer_commit.py" not in names
