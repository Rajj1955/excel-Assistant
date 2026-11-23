"""Dialogue and clarification contracts.

The clarification payload mirrors the agreed HITL contract:
``session_id``, ``status``, ``message``, ``quick_replies`` and
``allow_free_text``. Extra diagnostic fields are optional so the wire format
stays stable.
"""

from __future__ import annotations

from datetime import datetime, timezone
from enum import StrEnum
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field


class ClarificationKind(StrEnum):
    COLUMN_DISAMBIGUATION = "column_disambiguation"
    MISSING_PARAMETER = "missing_parameter"
    SOURCE_INTEGRITY = "source_integrity"
    REPHRASE = "rephrase"
    CONFIRM_INTERPRETATION = "confirm_interpretation"
    WRITE_POLICY = "write_policy"


class QuickReply(BaseModel):
    """Clickable clarification option."""

    model_config = ConfigDict(frozen=True)

    label: str = Field(min_length=1)
    value: str = Field(min_length=1)


class ClarificationRequest(BaseModel):
    """Structured response returned instead of a final answer."""

    model_config = ConfigDict(frozen=True)

    session_id: str = Field(min_length=1)
    status: Literal["clarification_required"] = "clarification_required"
    message: str = Field(min_length=1)
    quick_replies: tuple[QuickReply, ...] = ()
    allow_free_text: bool = True
    kind: ClarificationKind | None = None
    context: dict[str, Any] = Field(default_factory=dict)


class PendingClarification(BaseModel):
    """State persisted against a session while the user is answering."""

    model_config = ConfigDict(frozen=True)

    kind: ClarificationKind
    original_query: str = Field(min_length=1)
    options: tuple[QuickReply, ...] = ()
    resume_state: dict[str, Any] = Field(default_factory=dict)
    created_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))


class Turn(BaseModel):
    model_config = ConfigDict(frozen=True)

    role: Literal["user", "assistant"]
    content: str
    timestamp: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))


class SessionState(BaseModel):
    """Conversation state held per session. Updates return new instances."""

    model_config = ConfigDict(frozen=True)

    session_id: str = Field(min_length=1)
    created_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))
    updated_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))
    pending: PendingClarification | None = None
    history: tuple[Turn, ...] = ()

    def _next(self, **updates: Any) -> "SessionState":
        payload: dict[str, Any] = {
            "session_id": self.session_id,
            "created_at": self.created_at,
            "updated_at": datetime.now(timezone.utc),
            "pending": self.pending,
            "history": self.history,
        }
        payload.update(updates)
        return SessionState.model_validate(payload)

    def with_pending(self, pending: PendingClarification) -> "SessionState":
        return self._next(pending=pending)

    def with_pending_cleared(self) -> "SessionState":
        return self._next(pending=None)

    def with_turn(self, role: Literal["user", "assistant"], content: str) -> "SessionState":
        return self._next(history=(*self.history, Turn(role=role, content=content)))
