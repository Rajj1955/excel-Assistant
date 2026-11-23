"""Typed, deterministic planning error helpers (Step 6)."""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any, Final

from pydantic import ValidationError

from excel_assistant.errors import PlanningError
from excel_assistant.schemas.planning import PlanRejectionReason


def planning_error(
    reason: PlanRejectionReason,
    message: str,
    **details: Any,
) -> PlanningError:
    """Create a ``PlanningError`` with a stable machine-readable reason."""

    payload: dict[str, Any] = {"reason": reason.value}
    payload.update(details)
    return PlanningError(message, details=payload)


def validation_error(error: ValidationError) -> PlanningError:
    """Convert contract validation failures into the planning error family."""

    return planning_error(
        PlanRejectionReason.INVALID_PLAN,
        "Operation plan failed contract validation",
        errors=[
            {
                "location": list(item.get("loc", ())),
                "message": item.get("msg", ""),
            }
            for item in error.errors()
        ],
    )


def error_details(error: Exception) -> Mapping[str, Any]:
    """Best-effort stable details from a typed planning failure."""

    if isinstance(error, PlanningError):
        return dict(error.details)
    return {"reason": PlanRejectionReason.INVALID_PLAN.value}


_TRACE_ATTR: Final[str] = "_planning_traces"


def with_traces(
    error: PlanningError,
    traces: tuple[object, ...],
) -> PlanningError:
    """Attach request-local resolution traces to an in-flight planning error.

    The attribute is private and is removed by :func:`take_traces`, so it never
    enters the public ``details`` of a rejection outcome.
    """

    setattr(error, _TRACE_ATTR, traces)
    return error


def take_traces(error: PlanningError) -> tuple[object, ...]:
    """Take and clear traces carried by a planning error, if any."""

    value = getattr(error, _TRACE_ATTR, ())
    try:
        delattr(error, _TRACE_ATTR)
    except AttributeError:  # pragma: no cover - absent on validation failures
        pass
    if isinstance(value, tuple):
        return value
    if isinstance(value, list):
        return tuple(value)
    return ()


__all__ = [
    "error_details",
    "planning_error",
    "take_traces",
    "validation_error",
    "with_traces",
]
