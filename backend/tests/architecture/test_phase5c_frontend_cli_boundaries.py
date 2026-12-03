"""Architecture guards for CP6 frontend/CLI resume integration."""

from __future__ import annotations

import ast
import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import frontend.service as frontend_service  # noqa: F401,E402
from excel_assistant.schemas.api import (  # noqa: E402
    AssistantResponse,
    ResponseStatus,
    redacted_payload,
)

pytestmark = pytest.mark.architecture

APP_PATH = REPO_ROOT / "frontend" / "app.py"
SERVICE_PATH = REPO_ROOT / "frontend" / "service.py"
CLI_PATH = REPO_ROOT / "backend" / "excel_assistant" / "cli.py"

_PRIVATE_MARKERS = (
    "ResumeProof",
    "CommitReservation",
    "CommitAuthority",
    "ConfirmationAuthority",
    "ConfirmationGrant",
    "_resume_proof",
    "_commit_reservation",
    "_confirmation_grant",
    "reserve_commit",
)

_STORE_METHODS = (
    "create(",
    "consume(",
    "session_epoch(",
    "invalidate_session(",
    "invalidate_pending(",
    "cancel_pending(",
    "purge_expired(",
)


def _imports(path: Path) -> set[str]:
    tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
    names: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            names.update(alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom) and node.module:
            names.add(node.module)
            names.update(
                f"{node.module}.{alias.name}" for alias in node.names
            )
    return names


def test_service_imports_only_public_resume_contracts() -> None:
    imports = _imports(SERVICE_PATH)
    assert "excel_assistant.resume_store.ResumeStore" in imports
    assert "excel_assistant.pipeline.cancel_clarification" in imports
    assert "excel_assistant.schemas.dialogue.ClarificationAnswer" in imports
    assert "excel_assistant.schemas.dialogue.ResumeDescriptor" in imports
    forbidden = {
        "excel_assistant.commit_authority",
        "excel_assistant.pipeline_session",
        "excel_assistant.execution.writer",
        "excel_assistant.schemas.resume",
    }
    assert not (imports & forbidden)

    text = SERVICE_PATH.read_text(encoding="utf-8")
    for marker in _PRIVATE_MARKERS:
        assert marker not in text
    for method in _STORE_METHODS:
        assert method not in text


def test_app_delegates_authority_shapes_to_the_service() -> None:
    text = APP_PATH.read_text(encoding="utf-8")
    imports = _imports(APP_PATH)
    assert not any("excel_assistant.resume_store" in name for name in imports)
    assert not any("excel_assistant.schemas.dialogue" in name for name in imports)
    for marker in _PRIVATE_MARKERS:
        assert marker not in text
    for method in _STORE_METHODS:
        assert method not in text

    assert "safe_response_json" in text
    assert "safe_error_details" in text
    assert "st.json(response.data)" not in text
    assert "st.json(safe_details(response.data))" in text
    assert "st.code(response_json(" not in text
    assert "cancel_clarification(" in text
    assert "_claim_quick_reply" in text
    assert "_claim_new_query" in text


def test_cli_never_imports_or_mints_private_authority() -> None:
    text = CLI_PATH.read_text(encoding="utf-8")
    imports = _imports(CLI_PATH)
    forbidden = {
        "excel_assistant.commit_authority",
        "excel_assistant.pipeline_session",
        "excel_assistant.execution.writer",
        "excel_assistant.schemas.resume",
    }
    assert not (imports & forbidden)
    for marker in _PRIVATE_MARKERS:
        assert marker not in text
    for method in _STORE_METHODS:
        assert method not in text
    assert "--answer" in text
    assert "--resume-token" not in text
    assert "--grant" not in text
    assert "--proof" not in text


def test_cli_has_no_second_execution_path() -> None:
    tree = ast.parse(CLI_PATH.read_text(encoding="utf-8"))
    run_query_calls = [
        node
        for node in ast.walk(tree)
        if isinstance(node, ast.Call)
        and isinstance(node.func, ast.Name)
        and node.func.id == "run_query"
    ]
    assert len(run_query_calls) == 2  # initial clarification + one opt-in resume
    for forbidden in ("execute_validated_plan", "plan_operation", "open_workbook_source"):
        assert forbidden not in CLI_PATH.read_text(encoding="utf-8")


def test_redaction_helper_removes_all_private_key_classes() -> None:
    payload = {
        "token": "t",
        "proof": "p",
        "grant": "g",
        "reservation_id": "r",
        "private_token": "pt",
        "nested": [{"ResumeProof": "x", "commit": {"status": "committed"}}],
    }
    redacted = redacted_payload(payload)
    assert redacted["token"] == "[redacted]"
    assert redacted["proof"] == "[redacted]"
    assert redacted["grant"] == "[redacted]"
    assert redacted["reservation_id"] == "[redacted]"
    assert redacted["private_token"] == "[redacted]"
    assert redacted["nested"][0]["ResumeProof"] == "[redacted]"
    assert redacted["nested"][0]["commit"]["status"] == "committed"


def test_public_envelope_is_unchanged_by_cp6() -> None:
    assert {status.value for status in ResponseStatus} == {
        "ok",
        "clarification_required",
        "unsupported",
        "error",
    }
    assert set(AssistantResponse.model_fields) >= {
        "session_id",
        "status",
        "message",
        "data",
        "warnings",
        "error",
    }
    assert not set(AssistantResponse.model_fields) & {
        "resume",
        "commit",
        "pending",
        "resume_token",
    }
