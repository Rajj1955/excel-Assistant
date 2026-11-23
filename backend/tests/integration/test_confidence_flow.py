"""Integration tests for the end-to-end rules-first confidence flow."""

from __future__ import annotations

import pytest

from excel_assistant.confidence import (
    ConfidenceOrchestrator,
    SemanticFallback,
    to_assistant_response,
)
from excel_assistant.enums import Decision
from excel_assistant.schemas.api import ResponseStatus
from excel_assistant.schemas.confidence import (
    ConfidenceBand,
    ConfidenceSource,
)
from excel_assistant.schemas.dialogue import ClarificationKind
from excel_assistant.schemas.nlu import Intent

pytestmark = pytest.mark.integration


def _run(query: str, predictor=None, config=None):
    orchestrator = ConfidenceOrchestrator(config, predictor=predictor)
    return orchestrator.orchestrate(query)


def test_clean_rule_query_proceeds_without_semantic_model(config, stub_predictor) -> None:
    predictor = stub_predictor()
    decision = _run("what columns are in the workbook", predictor, config)

    assert decision.decision is Decision.PROCEED
    assert decision.source is ConfidenceSource.RULES
    assert decision.band is ConfidenceBand.HIGH
    assert decision.result.intent is Intent.SCHEMA_QUERY
    assert decision.model_prediction is None
    assert predictor.calls == []
    assert to_assistant_response(decision, config=config).status is ResponseStatus.OK


def test_medium_confidence_rule_proceeds_without_model(config, stub_predictor) -> None:
    predictor = stub_predictor()
    decision = _run("show rows where region is West", predictor, config)

    assert decision.decision is Decision.PROCEED
    assert decision.band is ConfidenceBand.MEDIUM
    assert decision.result.intent is Intent.FILTER_ROWS
    assert predictor.calls == []


def test_unsupported_aggregate_from_real_rules_is_rejected(config, stub_predictor) -> None:
    predictor = stub_predictor()
    decision = _run("median salary by department", predictor, config)

    assert decision.decision is Decision.REJECT
    assert decision.band is ConfidenceBand.UNSUPPORTED
    assert decision.result.aggregate_function is None
    assert predictor.calls == []
    response = to_assistant_response(decision, config=config)
    assert response.status is ResponseStatus.UNSUPPORTED


def test_future_phase_intent_from_real_rules_is_rejected(config, stub_predictor) -> None:
    decision = _run("draw a chart of revenue", stub_predictor(), config)

    assert decision.decision is Decision.REJECT
    assert decision.band is ConfidenceBand.UNSUPPORTED
    assert decision.result.intent is Intent.CREATE_CHART
    assert "phase-gated" in decision.reasons[0]


def test_negated_operation_from_real_rules_requires_confirmation(config) -> None:
    decision = _run("do not sum salary", None, config)

    assert decision.decision is Decision.CLARIFY
    assert decision.clarification_kind is ClarificationKind.CONFIRM_INTERPRETATION
    assert decision.result.modifiers.negated is True
    assert any("operation-negated" in reason for reason in decision.reasons)


def test_unknown_query_with_high_confidence_model_stays_advisory(
    config, make_prediction, stub_predictor
) -> None:
    predictor = stub_predictor(
        make_prediction(Intent.AGGREGATE, calibrated=0.99, gap=0.95)
    )
    decision = _run("please summarise the figures", predictor, config)

    assert decision.decision is Decision.CLARIFY
    assert decision.band is ConfidenceBand.HIGH
    assert decision.source is ConfidenceSource.SEMANTIC
    assert decision.result.aggregate_function is None
    assert not decision.conflicts
    response = to_assistant_response(decision, config=config)
    assert response.status is ResponseStatus.CLARIFICATION_REQUIRED


def test_missing_model_never_blocks_rules_short_circuit(config) -> None:
    from excel_assistant.errors import ModelUnavailableError

    class _Missing:
        def predict(self, query: str):  # noqa: ARG002
            raise ModelUnavailableError("intent-model", "missing")

    decision = _run("sum the sales column", _Missing(), config)
    assert decision.decision is Decision.PROCEED
    assert decision.result.intent is Intent.AGGREGATE
    assert decision.result.aggregate_function is not None
    assert decision.model_prediction is None


def test_real_calibrated_fallback_is_deterministic_if_available(config) -> None:
    """When local artefacts are present, repeated calls must be identical."""

    fallback = SemanticFallback(config)
    if not fallback.available():
        pytest.skip("local calibrated intent artefacts are not present")

    query = "please summarise the figures"
    first = _run(query, fallback, config)
    second = _run(query, fallback, config)
    assert first == second
    assert first.model_prediction is not None
    assert first.decision is not Decision.PROCEED
    assert first.model_prediction.advisory is True


def test_response_preserves_step3_warnings_end_to_end(config) -> None:
    decision = _run("do not sum salary", None, config)
    response = to_assistant_response(decision, session_id="s-1", config=config)
    assert response.session_id == "s-1"
    assert any("operation-negated" in warning for warning in response.warnings)
    assert response.data["context"]["warnings"] == list(decision.result.warnings)
