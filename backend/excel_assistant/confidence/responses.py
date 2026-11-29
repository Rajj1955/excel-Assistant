"""Map an orchestration decision onto the stable API envelope."""

from __future__ import annotations

from excel_assistant.config import AppConfig, load_config
from excel_assistant.enums import Decision
from excel_assistant.errors import UnsupportedOperationError
from excel_assistant.schemas.api import AssistantResponse, ErrorPayload, ResponseStatus
from excel_assistant.schemas.confidence import ConfidenceBand, ConfidenceDecision
from excel_assistant.schemas.dialogue import ClarificationRequest
from excel_assistant.schemas.nlu import intent_phase

_MESSAGES = {
    "confirm_interpretation": "Please confirm the interpretation before continuing.",
    "missing_parameter": "The request is missing a required detail. Nothing was guessed.",
    "rephrase": "Please rephrase the request; the interpretation is not reliable enough.",
}


def _context(decision: ConfidenceDecision) -> dict[str, object]:
    payload: dict[str, object] = {
        "band": decision.band.value,
        "source": decision.source.value,
        "intent": decision.result.intent.value,
        "reasons": list(decision.reasons),
        "warnings": list(decision.result.warnings),
    }
    if decision.model_prediction is not None:
        payload["model_prediction"] = decision.model_prediction.model_dump(mode="json")
    if decision.conflicts:
        payload["conflicts"] = list(decision.conflicts)
    return payload


def to_assistant_response(
    decision: ConfidenceDecision,
    *,
    session_id: str = "session",
    config: AppConfig | None = None,
) -> AssistantResponse:
    """Convert a :class:`ConfidenceDecision` without reinterpreting the query."""

    active_config = config or load_config()
    if decision.decision is Decision.PROCEED:
        return AssistantResponse(
            session_id=session_id,
            status=ResponseStatus.OK,
            message=decision.reasons[0],
            data=_context(decision),
            warnings=decision.result.warnings,
        )

    if decision.decision is Decision.CLARIFY:
        kind = decision.clarification_kind
        message = (
            _MESSAGES.get(kind.value, "Please clarify the request.")
            if kind is not None
            else decision.reasons[0]
        )
        request = ClarificationRequest(
            session_id=session_id,
            message=message,
            quick_replies=decision.clarification_options,
            allow_free_text=True,
            kind=kind,
            context=_context(decision),
        )
        response = AssistantResponse.clarification(request)
        # ``AssistantResponse.clarification`` does not accept warnings; copy
        # them in so Step 3 evidence stays visible at the envelope level too.
        return response.model_copy(update={"warnings": decision.result.warnings})

    if decision.band is ConfidenceBand.UNSUPPORTED:
        aggregate_warning = next(
            (
                item
                for item in decision.result.warnings
                if item.startswith("unsupported-aggregate:")
            ),
            None,
        )
        recipe_only_warning = next(
            (
                item
                for item in decision.result.warnings
                if item.startswith("unsupported-pivot-output-mode:")
            ),
            None,
        )
        if recipe_only_warning is not None:
            operation = "recipe-only-pivot"
            required_phase = intent_phase(decision.result.intent)
        elif aggregate_warning is not None:
            operation = "unsupported-aggregate"
            required_phase = 1
        else:
            operation = decision.result.intent.value
            required_phase = intent_phase(decision.result.intent)
        error = UnsupportedOperationError(
            operation=operation,
            required_phase=required_phase,
            current_phase=active_config.phase.current_phase,
        )
        return AssistantResponse.unsupported_operation(session_id, error)

    return AssistantResponse(
        session_id=session_id,
        status=ResponseStatus.ERROR,
        message=decision.reasons[0],
        error=ErrorPayload(
            code="low_confidence",
            message=decision.reasons[0],
            details=_context(decision),
        ),
        warnings=decision.result.warnings,
    )


__all__ = ["to_assistant_response"]
