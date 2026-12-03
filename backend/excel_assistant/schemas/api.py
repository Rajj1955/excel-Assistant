"""API response envelope shared by the pipeline and any future frontend."""

from __future__ import annotations

import math
from collections.abc import Mapping
from enum import Enum, StrEnum
from typing import Any

from pydantic import BaseModel, ConfigDict, Field, ValidationError, model_validator

from excel_assistant.errors import ExcelAssistantError, UnsupportedOperationError
from excel_assistant.schemas.dialogue import ClarificationRequest, QuickReply


class ResponseStatus(StrEnum):
    OK = "ok"
    CLARIFICATION_REQUIRED = "clarification_required"
    UNSUPPORTED = "unsupported"
    ERROR = "error"


_SENSITIVE_KEY_PARTS = (
    "token",
    "proof",
    "grant",
    "reservation",
    "private",
    "secret",
)


def _redact_authority_material(value: Any, seen: frozenset[int] = frozenset()) -> Any:
    """Return a JSON-safe copy with client-invisible authority material removed."""

    if value is None or isinstance(value, (str, int, bool)):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else str(value)
    identity = id(value)
    if identity in seen:
        return "<recursive>"
    nested = seen | {identity}
    if isinstance(value, Mapping):
        redacted: dict[str, Any] = {}
        for key, item in value.items():
            text_key = str(key)
            if any(part in text_key.casefold() for part in _SENSITIVE_KEY_PARTS):
                redacted[text_key] = "[redacted]"
            else:
                redacted[text_key] = _redact_authority_material(item, nested)
        return redacted
    if isinstance(value, (list, tuple, set, frozenset)):
        return [_redact_authority_material(item, nested) for item in value]
    if isinstance(value, BaseModel):
        return _redact_authority_material(value.model_dump(mode="json"), nested)
    if isinstance(value, Enum):
        return _redact_authority_material(value.value, nested)
    return str(value)


def redacted_payload(value: Any) -> Any:
    """Return a JSON-safe copy of arbitrary payload data with secrets redacted."""

    return _redact_authority_material(value)


def redacted_response_payload(response: "AssistantResponse") -> dict[str, Any]:
    """Serialize an envelope for UI/CLI diagnostics without bearer material."""

    payload = _redact_authority_material(response.model_dump(mode="json"))
    return payload if isinstance(payload, dict) else {}


def _jsonable(value: Any, seen: frozenset[int] = frozenset()) -> Any:
    """Convert arbitrary Pydantic error context into JSON-safe primitives."""

    if value is None or isinstance(value, (str, int, bool)):
        return value
    if isinstance(value, float):
        return value if math.isfinite(value) else str(value)
    if isinstance(value, Enum):
        return _jsonable(value.value, seen)
    if isinstance(value, Exception):
        return {"type": type(value).__name__, "message": str(value)}
    if isinstance(value, bytes):
        return value.decode("utf-8", errors="replace")
    if isinstance(value, BaseModel):
        return value.model_dump(mode="json")

    identity = id(value)
    if identity in seen:
        return "<recursive>"
    nested = seen | {identity}
    if isinstance(value, Mapping):
        return {str(key): _jsonable(item, nested) for key, item in value.items()}
    if isinstance(value, (list, tuple, set, frozenset)):
        return [_jsonable(item, nested) for item in value]
    return str(value)


class ErrorPayload(BaseModel):
    model_config = ConfigDict(frozen=True)

    code: str = Field(min_length=1)
    message: str = Field(min_length=1)
    details: dict[str, Any] = Field(default_factory=dict)

    @classmethod
    def from_exception(cls, error: ExcelAssistantError) -> "ErrorPayload":
        payload = error.to_dict()
        return cls(
            code=payload["code"],
            message=payload["message"],
            details=payload["details"],
        )

    @classmethod
    def from_validation_error(cls, error: ValidationError) -> "ErrorPayload":
        """Build a payload whose error context survives JSON serialization."""

        return cls(
            code="validation_error",
            message=str(error),
            details={"errors": _jsonable(error.errors())},
        )


class UnsupportedOperation(BaseModel):
    model_config = ConfigDict(frozen=True)

    operation: str = Field(min_length=1)
    required_phase: int = Field(ge=1)
    message: str = Field(min_length=1)


class AssistantResponse(BaseModel):
    """Uniform response for every pipeline outcome."""

    model_config = ConfigDict(frozen=True)

    session_id: str = Field(min_length=1)
    status: ResponseStatus
    message: str = Field(min_length=1)
    data: dict[str, Any] = Field(default_factory=dict)
    warnings: tuple[str, ...] = ()
    quick_replies: tuple[QuickReply, ...] = ()
    allow_free_text: bool = False
    error: ErrorPayload | None = None
    unsupported: UnsupportedOperation | None = None

    @model_validator(mode="after")
    def _check_status_payload(self) -> "AssistantResponse":
        if self.status is ResponseStatus.ERROR and self.error is None:
            raise ValueError("error responses must carry an error payload")
        if self.status is not ResponseStatus.ERROR and self.error is not None:
            raise ValueError("only error responses may carry an error payload")
        if self.status is ResponseStatus.UNSUPPORTED and self.unsupported is None:
            raise ValueError("unsupported responses must carry unsupported details")
        if self.status is not ResponseStatus.UNSUPPORTED and self.unsupported is not None:
            raise ValueError("only unsupported responses may carry unsupported details")
        if (
            self.status is ResponseStatus.CLARIFICATION_REQUIRED
            and not self.quick_replies
            and not self.allow_free_text
        ):
            raise ValueError(
                "clarification responses need quick replies or a free-text option"
            )
        return self

    @classmethod
    def clarification(cls, request: ClarificationRequest) -> "AssistantResponse":
        data: dict[str, Any] = {}
        if request.kind is not None:
            data["kind"] = request.kind.value
        if request.context:
            data["context"] = dict(request.context)
        return cls(
            session_id=request.session_id,
            status=ResponseStatus.CLARIFICATION_REQUIRED,
            message=request.message,
            data=data,
            quick_replies=tuple(request.quick_replies),
            allow_free_text=request.allow_free_text,
        )

    @classmethod
    def from_error(
        cls, session_id: str, error: ExcelAssistantError
    ) -> "AssistantResponse":
        return cls(
            session_id=session_id,
            status=ResponseStatus.ERROR,
            message=error.message,
            error=ErrorPayload.from_exception(error),
        )

    @classmethod
    def unsupported_operation(
        cls, session_id: str, error: UnsupportedOperationError
    ) -> "AssistantResponse":
        operation = str(error.details.get("operation", "unknown"))
        required_phase = int(error.details.get("required_phase", 1))
        return cls(
            session_id=session_id,
            status=ResponseStatus.UNSUPPORTED,
            message=error.message,
            unsupported=UnsupportedOperation(
                operation=operation,
                required_phase=required_phase,
                message=error.message,
            ),
        )
