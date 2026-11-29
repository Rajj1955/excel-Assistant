"""Unit tests for mapping confidence decisions onto the API envelope."""

from __future__ import annotations

import pytest

from excel_assistant.confidence.responses import to_assistant_response
from excel_assistant.enums import Decision
from excel_assistant.schemas.api import ResponseStatus
from excel_assistant.schemas.confidence import (
    ConfidenceBand,
    ConfidenceDecision,
    ConfidenceSource,
)
from excel_assistant.schemas.dialogue import ClarificationKind, QuickReply
from excel_assistant.schemas.nlu import ConfidenceReport, Intent, NLUResult

pytestmark = pytest.mark.unit


def _decision(
    decision: Decision,
    band: ConfidenceBand,
    *,
    intent: Intent = Intent.AGGREGATE,
    warnings: tuple[str, ...] = (),
    reasons: tuple[str, ...] = ("test reason",),
    kind: ClarificationKind | None = None,
    options: tuple[QuickReply, ...] = (),
    conflicts: tuple[str, ...] = (),
) -> ConfidenceDecision:
    return ConfidenceDecision(
        raw_query="test query",
        result=NLUResult(raw_query="test query", intent=intent, warnings=warnings),
        confidence=ConfidenceReport(
            intent=0.9,
            entity_resolution=1.0,
            schema_validity=1.0,
            required_parameters=1.0,
            ambiguity=0.0,
        ),
        decision=decision,
        band=band,
        source=ConfidenceSource.RULES,
        reasons=reasons,
        conflicts=conflicts,
        clarification_kind=kind,
        clarification_options=options,
    )


def test_proceed_maps_to_ok_with_preserved_context(config) -> None:
    decision = _decision(
        Decision.PROCEED,
        ConfidenceBand.HIGH,
        warnings=("preserve-me",),
    )
    response = to_assistant_response(decision, config=config)
    assert response.status is ResponseStatus.OK
    assert response.warnings == ("preserve-me",)
    assert response.data["band"] == "high"
    assert response.data["source"] == "rules"
    assert response.data["warnings"] == ["preserve-me"]


def test_clarify_maps_to_clarification_with_options(config) -> None:
    decision = _decision(
        Decision.CLARIFY,
        ConfidenceBand.CONFLICT,
        kind=ClarificationKind.CONFIRM_INTERPRETATION,
        options=(QuickReply(label="Yes", value="yes"),),
        conflicts=("model-conflict",),
    )
    response = to_assistant_response(decision, session_id="abc", config=config)
    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED
    assert response.session_id == "abc"
    assert response.quick_replies == (QuickReply(label="Yes", value="yes"),)
    assert response.allow_free_text is True
    assert response.data["kind"] == "confirm_interpretation"
    assert response.data["context"]["conflicts"] == ["model-conflict"]


def test_unsupported_maps_to_unsupported_operation(config) -> None:
    decision = _decision(
        Decision.REJECT,
        ConfidenceBand.UNSUPPORTED,
        warnings=("unsupported-aggregate: median is not approved.",),
    )
    response = to_assistant_response(decision, config=config)
    assert response.status is ResponseStatus.UNSUPPORTED
    assert response.unsupported is not None
    assert response.unsupported.operation == "unsupported-aggregate"
    assert response.unsupported.required_phase == 1


def test_recipe_only_pivot_maps_to_structured_unsupported(config) -> None:
    decision = _decision(
        Decision.REJECT,
        ConfidenceBand.UNSUPPORTED,
        intent=Intent.PIVOT_SUMMARY,
        warnings=("unsupported-pivot-output-mode: recipe-only pivots are not supported.",),
    )
    response = to_assistant_response(decision, config=config)
    assert response.status is ResponseStatus.UNSUPPORTED
    assert response.unsupported is not None
    assert response.unsupported.operation == "recipe-only-pivot"
    assert response.unsupported.required_phase == 4


def test_phase_gated_maps_to_unsupported_with_intent(config) -> None:
    decision = _decision(
        Decision.REJECT,
        ConfidenceBand.UNSUPPORTED,
        intent=Intent.PIVOT_SUMMARY,
    )
    response = to_assistant_response(decision, config=config)
    assert response.status is ResponseStatus.UNSUPPORTED
    assert response.unsupported is not None
    assert response.unsupported.operation == "pivot_summary"
    assert response.unsupported.required_phase == 4


def test_low_confidence_reject_maps_to_error(config) -> None:
    decision = _decision(Decision.REJECT, ConfidenceBand.LOW)
    response = to_assistant_response(decision, config=config)
    assert response.status is ResponseStatus.ERROR
    assert response.error is not None
    assert response.error.code == "low_confidence"
    assert response.error.details["band"] == "low"


def test_model_prediction_is_exposed_as_advisory_context(config, make_prediction) -> None:
    prediction = make_prediction(Intent.SCHEMA_QUERY, calibrated=0.95)
    decision = _decision(
        Decision.CLARIFY,
        ConfidenceBand.HIGH,
        kind=ClarificationKind.CONFIRM_INTERPRETATION,
        options=(QuickReply(label="Confirm", value="confirm"),),
    ).model_copy(update={"model_prediction": prediction})
    response = to_assistant_response(decision, config=config)
    context = response.data["context"]
    assert context["model_prediction"]["advisory"] is True
    assert context["model_prediction"]["calibrated_confidence"] == pytest.approx(0.95)
