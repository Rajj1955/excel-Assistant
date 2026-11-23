"""API envelope contract tests."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from excel_assistant.errors import FormulaArityError, UnsupportedOperationError
from excel_assistant.schemas.api import AssistantResponse, ResponseStatus
from excel_assistant.schemas.dialogue import (
    ClarificationKind,
    ClarificationRequest,
    QuickReply,
)

pytestmark = pytest.mark.unit


def test_clarification_response_preserves_contract() -> None:
    request = ClarificationRequest(
        session_id="s-1",
        message="Which column?",
        quick_replies=(QuickReply(label="Salary", value="Employees!C"),),
        kind=ClarificationKind.COLUMN_DISAMBIGUATION,
    )
    response = AssistantResponse.clarification(request)
    payload = response.model_dump(mode="json")
    assert payload["status"] == "clarification_required"
    assert payload["session_id"] == "s-1"
    assert payload["quick_replies"] == [{"label": "Salary", "value": "Employees!C"}]
    assert payload["allow_free_text"] is True
    assert payload["data"]["kind"] == "column_disambiguation"


def test_clarification_requires_a_way_to_answer() -> None:
    with pytest.raises(ValidationError):
        AssistantResponse(
            session_id="s-1",
            status=ResponseStatus.CLARIFICATION_REQUIRED,
            message="Which column?",
            allow_free_text=False,
        )


def test_error_response_requires_payload() -> None:
    with pytest.raises(ValidationError):
        AssistantResponse(
            session_id="s-1",
            status=ResponseStatus.ERROR,
            message="boom",
        )

    response = AssistantResponse.from_error("s-1", FormulaArityError("bad arity"))
    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "formula_arity_error"


def test_only_error_status_carries_error_payload() -> None:
    response = AssistantResponse.from_error("s-1", FormulaArityError("bad arity"))
    with pytest.raises(ValidationError):
        AssistantResponse(
            session_id="s-1",
            status=ResponseStatus.OK,
            message="fine",
            error=response.error,
        )


def test_unsupported_response_carries_phase() -> None:
    error = UnsupportedOperationError("lookup", required_phase=2, current_phase=1)
    response = AssistantResponse.unsupported_operation("s-1", error)
    assert response.status is ResponseStatus.UNSUPPORTED
    assert response.unsupported is not None
    assert response.unsupported.required_phase == 2
