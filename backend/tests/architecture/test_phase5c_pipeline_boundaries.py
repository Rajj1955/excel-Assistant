"""Checkpoint 5 architecture guards for the public pipeline boundary."""

from __future__ import annotations

import ast
import inspect
from dataclasses import fields
from pathlib import Path

import pytest

from excel_assistant.pipeline import run_query
from excel_assistant.schemas.api import AssistantResponse, ResponseStatus
from excel_assistant.schemas.resume import CommitReservation

pytestmark = pytest.mark.architecture

BACKEND_ROOT = Path(__file__).resolve().parents[2]
PACKAGE_ROOT = BACKEND_ROOT / "excel_assistant"
PIPELINE_PATH = PACKAGE_ROOT / "pipeline.py"
ADAPTER_PATH = PACKAGE_ROOT / "pipeline_resume.py"
FRONTEND_PATH = BACKEND_ROOT.parent / "frontend" / "service.py"
CLI_PATH = PACKAGE_ROOT / "cli.py"


def _imported_modules(path: Path) -> set[str]:
    tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
    names: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            names.update(alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom) and node.module:
            names.add(node.module)
            names.update(
                f"{node.module}.{alias.name}" for alias in node.names if alias.name != "*"
            )
    return names


def test_run_query_signature_is_additive_and_keyword_only() -> None:
    signature = inspect.signature(run_query)
    parameters = signature.parameters

    assert list(parameters)[:2] == ["query", "workbook"]
    for name in ("clarification_answer", "resume_store", "binding_id"):
        parameter = parameters[name]
        assert parameter.kind is inspect.Parameter.KEYWORD_ONLY
        assert parameter.default is None
    assert not any(
        parameter.kind is inspect.Parameter.VAR_POSITIONAL
        for parameter in parameters.values()
    )


def test_run_query_never_accepts_private_authority_material() -> None:
    names = set(inspect.signature(run_query).parameters)
    for forbidden in (
        "proof",
        "grant",
        "reservation",
        "token",
        "confirmed",
        "consumed",
    ):
        assert forbidden not in names


def test_pipeline_uses_only_the_private_resume_adapter() -> None:
    imports = _imported_modules(PIPELINE_PATH)
    forbidden = {
        "excel_assistant.commit_authority",
        "excel_assistant.pipeline_session",
        "excel_assistant.resume_store",
        "excel_assistant.schemas.resume",
        "excel_assistant.cli",
        "frontend",
    }
    assert not (imports & forbidden)
    assert "excel_assistant.pipeline_resume" in imports

    text = PIPELINE_PATH.read_text(encoding="utf-8")
    for marker in (
        "ConfirmationAuthority(",
        "CommitAuthority(",
        "ResumeStore(",
        "ResumeProof(",
        "cancel_pending(",
        "_confirmation_grant",
        "execute_validated_plan(",
    ):
        assert marker not in text


def test_cancel_clarification_delegates_only_to_the_resume_adapter() -> None:
    text = PIPELINE_PATH.read_text(encoding="utf-8")

    assert "def cancel_clarification(" in text
    assert "resume_integration.cancel_clarification(" in text
    assert "store.cancel_pending(" not in text
    assert "resume_store." not in text


def test_adapter_never_imports_frontend_cli_or_execution_authority() -> None:
    imports = _imported_modules(ADAPTER_PATH)
    forbidden = {
        "excel_assistant.cli",
        "excel_assistant.execution.executor",
        "excel_assistant.pipeline",
        "excel_assistant.planning",
        "frontend",
    }
    assert not (imports & forbidden)

    text = ADAPTER_PATH.read_text(encoding="utf-8")
    for marker in (
        "execute_validated_plan",
        "run_query(",
        "quick_reply_control",
        "checkpoint 6",
        "phase 6",
    ):
        assert marker not in text.lower()


def test_public_envelope_has_no_new_status_or_field() -> None:
    assert {status.value for status in ResponseStatus} == {
        "ok",
        "clarification_required",
        "unsupported",
        "error",
    }
    fields = set(AssistantResponse.model_fields)
    assert {
        "session_id",
        "status",
        "message",
        "data",
        "warnings",
        "error",
    } <= fields
    assert not fields & {"resume", "commit", "pending", "resume_token"}


def test_frontend_and_cli_use_only_public_cp5_contracts() -> None:
    """CP6 may submit public resume inputs, never private authority objects."""

    for path in (FRONTEND_PATH, CLI_PATH):
        text = path.read_text(encoding="utf-8")
        for marker in (
            "CommitReservation",
            "ResumeProof",
            "CommitAuthority",
            "ConfirmationAuthority",
            "ConfirmationGrant",
            "reserve_commit",
            "resume_proof",
            "commit_reservation",
            "_proof",
            "_grant",
        ):
            assert marker not in text


def test_reservation_id_never_appears_in_a_repr() -> None:
    reservation_fields = {field.name: field for field in fields(CommitReservation)}
    assert "reservation_id" in reservation_fields
    assert reservation_fields["reservation_id"].repr is False
