"""Dialogue and clarification contract tests."""

from __future__ import annotations

import pytest

from excel_assistant.schemas.dialogue import (
    ClarificationKind,
    ClarificationRequest,
    PendingClarification,
    QuickReply,
    SessionState,
)

pytestmark = pytest.mark.unit


def test_clarification_payload_matches_contract() -> None:
    request = ClarificationRequest(
        session_id="s-1",
        message="Which sales column did you mean?",
        quick_replies=(
            QuickReply(label="Q1 | Sales", value="Employees!D"),
            QuickReply(label="Q2 | Sales", value="Employees!E"),
        ),
        kind=ClarificationKind.COLUMN_DISAMBIGUATION,
    )
    payload = request.model_dump(mode="json")
    assert payload["status"] == "clarification_required"
    assert payload["allow_free_text"] is True
    assert payload["quick_replies"] == [
        {"label": "Q1 | Sales", "value": "Employees!D"},
        {"label": "Q2 | Sales", "value": "Employees!E"},
    ]
    assert payload["kind"] == "column_disambiguation"


def test_empty_message_rejected() -> None:
    from pydantic import ValidationError

    with pytest.raises(ValidationError):
        ClarificationRequest(session_id="s-1", message="")


def test_session_state_is_immutable_and_tracks_turns() -> None:
    initial = SessionState(session_id="s-1")
    pending = PendingClarification(
        kind=ClarificationKind.MISSING_PARAMETER,
        original_query="total sales",
        options=(QuickReply(label="Sales Amount", value="Employees!C"),),
    )

    paused = initial.with_pending(pending)
    assert initial.pending is None
    assert paused.pending is not None
    assert paused.session_id == initial.session_id

    conversed = paused.with_turn("user", "Sales Amount")
    assert initial.history == ()
    assert len(paused.history) == 0
    assert len(conversed.history) == 1
    assert conversed.history[0].role == "user"

    resumed = conversed.with_pending_cleared()
    assert resumed.pending is None
    assert len(resumed.history) == 1
