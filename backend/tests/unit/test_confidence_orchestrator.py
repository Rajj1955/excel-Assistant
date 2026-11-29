"""Unit tests for rules-first confidence orchestration (Step 5)."""

from __future__ import annotations

import pytest

from excel_assistant.config import (
    AppConfig,
    ConfidenceConfig,
    OrchestrationConfig,
    PhaseConfig,
    load_config,
)
from excel_assistant.enums import Decision
from excel_assistant.errors import ModelArtifactError, ModelUnavailableError
from excel_assistant.schemas.confidence import (
    ConfidenceBand,
    ConfidenceSource,
)
from excel_assistant.schemas.dialogue import ClarificationKind
from excel_assistant.schemas.nlu import AggregateFunction, Intent
from excel_assistant.confidence import ConfidenceOrchestrator, to_assistant_response
from tests.planning_helpers import make_pivot_result

pytestmark = pytest.mark.unit


def _config(config: AppConfig, **overrides: object) -> AppConfig:
    """Produce a config copy with nested overrides applied."""

    nested = {
        "phase": PhaseConfig,
        "orchestration": OrchestrationConfig,
        "confidence": ConfidenceConfig,
    }
    update: dict[str, object] = {}
    for key, factory in nested.items():
        values = overrides.pop(key, None)
        if values is not None:
            update[key] = factory(**values)  # type: ignore[arg-type]
    update.update(overrides)
    return config.model_copy(update=update)


def _orchestrator(interpretation, predictor=None, config=None, **overrides):
    active = _config(config or load_config(), **overrides)

    def fake_interpret(query: str, config: object = None):  # noqa: ARG001
        return interpretation

    return ConfidenceOrchestrator(active, predictor=predictor, interpret=fake_interpret)


# --- rules priority ---------------------------------------------------------


def test_resolved_rules_short_circuit_without_consulting_model(
    make_interpretation, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.SCHEMA_QUERY, confidence=0.97, query="show the columns"
    )
    predictor = stub_predictor()
    decision = _orchestrator(interpretation, predictor).orchestrate("show the columns")

    assert decision.decision is Decision.PROCEED
    assert decision.band is ConfidenceBand.HIGH
    assert decision.source is ConfidenceSource.RULES
    assert decision.model_prediction is None
    assert predictor.calls == []
    assert "semantic fallback was not consulted" in decision.reasons[0]


def test_rules_take_priority_over_high_confidence_semantic_disagreement(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.AGGREGATE,
        confidence=0.97,
        aggregate_function=AggregateFunction.SUM,
        ambiguities=("intent-ambiguity: aggregate vs sort",),
        query="total sales sorted",
    )
    # Even a near-perfect calibrated model must not overwrite the rules intent.
    predictor = stub_predictor(
        make_prediction(Intent.SORT_ROWS, calibrated=0.99, gap=0.95)
    )
    decision = _orchestrator(interpretation, predictor).orchestrate(
        "total sales sorted"
    )

    assert decision.decision is Decision.CLARIFY
    assert decision.band is ConfidenceBand.CONFLICT
    assert decision.result.intent is Intent.AGGREGATE
    assert decision.source is ConfidenceSource.RULES
    assert decision.conflicts
    assert "model-conflict" in decision.conflicts[0]
    assert predictor.calls == ["total sales sorted"]


def test_semantic_prediction_can_never_set_decision_to_proceed(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    """High confidence on a familiar template is not execution authority."""

    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
        query="please summarise the figures",
    )
    predictor = stub_predictor(
        make_prediction(Intent.SCHEMA_QUERY, calibrated=0.99, gap=0.95)
    )
    decision = _orchestrator(interpretation, predictor).orchestrate(
        "please summarise the figures"
    )

    assert decision.band is ConfidenceBand.HIGH
    assert decision.decision is Decision.CLARIFY
    assert decision.source is ConfidenceSource.SEMANTIC
    assert decision.clarification_kind is ClarificationKind.CONFIRM_INTERPRETATION
    assert any("advisory-only" in reason for reason in decision.reasons)


def test_high_confidence_semantic_without_parameters_invents_nothing(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
        query="kindly work out the totals",
    )
    predictor = stub_predictor(
        make_prediction(Intent.AGGREGATE, calibrated=0.98, gap=0.9)
    )
    decision = _orchestrator(interpretation, predictor).orchestrate(
        "kindly work out the totals"
    )

    assert decision.decision is Decision.CLARIFY
    assert decision.confidence.required_parameters == 0.0
    assert decision.clarification_kind is ClarificationKind.MISSING_PARAMETER
    assert decision.result.aggregate_function is None
    assert any("no column, value, operator or aggregate was invented" in reason
               for reason in decision.reasons)


# --- confidence bands -------------------------------------------------------


@pytest.mark.parametrize(
    ("score", "gap", "expected_band"),
    [
        (0.95, 0.8, ConfidenceBand.HIGH),
        (0.80, 0.8, ConfidenceBand.MEDIUM),
        (0.60, 0.8, ConfidenceBand.LOW),
        (0.95, 0.10, ConfidenceBand.MEDIUM),  # small gap downgrades high
    ],
)
def test_calibrated_band_thresholds(
    score, gap, expected_band, make_interpretation, make_prediction, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
    )
    predictor = stub_predictor(
        make_prediction(Intent.SCHEMA_QUERY, calibrated=score, gap=gap)
    )
    decision = _orchestrator(interpretation, predictor).orchestrate("paraphrase")

    assert decision.band is expected_band
    assert decision.decision is Decision.CLARIFY


@pytest.mark.parametrize(
    ("score", "gap", "expected_band"),
    [
        (0.40, 0.80, ConfidenceBand.LOW),  # inclusive reject boundary: still CLARIFY
        (0.70, 0.80, ConfidenceBand.MEDIUM),
        (0.90, 0.30, ConfidenceBand.HIGH),
    ],
)
def test_calibrated_thresholds_are_inclusive_boundaries(
    score, gap, expected_band, make_interpretation, make_prediction, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
    )
    predictor = stub_predictor(
        make_prediction(Intent.SCHEMA_QUERY, calibrated=score, gap=gap)
    )
    decision = _orchestrator(interpretation, predictor).orchestrate("boundary query")

    assert decision.band is expected_band
    assert decision.decision is Decision.CLARIFY
    assert decision.source is ConfidenceSource.SEMANTIC
    assert decision.model_prediction is not None


def test_low_confidence_below_reject_threshold_is_rejected(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
        query="something entirely vague",
    )
    predictor = stub_predictor(
        make_prediction(Intent.AGGREGATE, calibrated=0.30, gap=0.10)
    )
    decision = _orchestrator(interpretation, predictor).orchestrate(
        "something entirely vague"
    )

    assert decision.decision is Decision.REJECT
    assert decision.band is ConfidenceBand.LOW
    assert decision.clarification_kind is None
    assert any("below the reject threshold" in reason for reason in decision.reasons)

    response = to_assistant_response(decision)
    assert response.error is not None
    assert response.error.code == "low_confidence"


def test_medium_confidence_requests_confirmation(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
    )
    predictor = stub_predictor(
        make_prediction(Intent.FILTER_ROWS, calibrated=0.80, gap=0.6)
    )
    decision = _orchestrator(interpretation, predictor).orchestrate("paraphrase")

    assert decision.band is ConfidenceBand.MEDIUM
    assert decision.decision is Decision.CLARIFY
    assert decision.clarification_kind is ClarificationKind.CONFIRM_INTERPRETATION


# --- Step 3 evidence preservation -------------------------------------------


def test_ambiguous_filter_field_is_preserved_and_blocks_execution(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    warning = (
        "unresolved-filter-field: 'region' matches multiple workbook columns"
    )
    interpretation = make_interpretation(
        Intent.FILTER_ROWS,
        confidence=0.96,
        warnings=(warning,),
        query="filter by region",
    )
    predictor = stub_predictor(
        make_prediction(Intent.FILTER_ROWS, calibrated=0.99, gap=0.9)
    )
    decision = _orchestrator(interpretation, predictor).orchestrate("filter by region")

    assert decision.decision is Decision.CLARIFY
    assert warning in decision.result.warnings
    assert any("preserved-warning" in note for note in decision.confidence.notes)
    assert any("step3-evidence" in reason for reason in decision.reasons)
    assert decision.confidence.entity_resolution == 0.0


def test_negated_operation_requires_confirmation_and_skips_model(
    make_interpretation, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.FILTER_ROWS,
        confidence=0.96,
        warnings=("operation-negated: the request asks to negate a filter.",),
        query="not the IT rows",
    )
    predictor = stub_predictor()
    decision = _orchestrator(interpretation, predictor).orchestrate("not the IT rows")

    assert decision.decision is Decision.CLARIFY
    assert decision.clarification_kind is ClarificationKind.CONFIRM_INTERPRETATION
    assert predictor.calls == []
    assert "operation-negated" in decision.reasons[0]


def test_unsupported_aggregate_is_rejected_without_model(
    make_interpretation, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.AGGREGATE,
        confidence=0.96,
        warnings=("unsupported-aggregate: median is not approved for Phase 1.",),
        query="median salary",
    )
    predictor = stub_predictor()
    decision = _orchestrator(interpretation, predictor).orchestrate("median salary")

    assert decision.decision is Decision.REJECT
    assert decision.band is ConfidenceBand.UNSUPPORTED
    assert predictor.calls == []
    assert decision.result.aggregate_function is None


# --- unsupported and phase-gated intents ------------------------------------


def test_future_phase_rules_intent_is_rejected(make_interpretation, stub_predictor) -> None:
    interpretation = make_interpretation(Intent.CREATE_CHART, confidence=0.99)
    predictor = stub_predictor()
    decision = _orchestrator(interpretation, predictor).orchestrate("draw a chart")

    assert decision.decision is Decision.REJECT
    assert decision.band is ConfidenceBand.UNSUPPORTED
    assert "phase-gated" in decision.reasons[0]
    assert predictor.calls == []


def test_future_phase_model_prediction_cannot_unlock_phase(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
    )
    predictor = stub_predictor(make_prediction(Intent.PIVOT_SUMMARY, calibrated=0.99))
    decision = _orchestrator(interpretation, predictor).orchestrate("make a pivot")

    assert decision.decision is Decision.REJECT
    assert decision.band is ConfidenceBand.UNSUPPORTED
    assert decision.source is ConfidenceSource.SEMANTIC
    assert "cannot enable a future phase" in decision.reasons[0]


def test_model_unknown_intent_is_rejected(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
    )
    predictor = stub_predictor(make_prediction(Intent.UNKNOWN, calibrated=0.95))
    decision = _orchestrator(interpretation, predictor).orchestrate("paraphrase")

    assert decision.decision is Decision.REJECT
    assert decision.band is ConfidenceBand.UNSUPPORTED
    assert "model-unknown" in decision.reasons[0]


# --- missing / unavailable models -------------------------------------------


def test_missing_model_degrades_to_rules_clarification(
    make_interpretation, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
        query="oddly worded request",
    )
    predictor = stub_predictor(error=ModelUnavailableError("intent-model", "tfidf"))
    decision = _orchestrator(interpretation, predictor).orchestrate(
        "oddly worded request"
    )

    assert decision.decision is Decision.CLARIFY
    assert decision.band is ConfidenceBand.LOW
    assert decision.source is ConfidenceSource.RULES
    assert decision.clarification_kind is ClarificationKind.REPHRASE
    assert "semantic-unavailable" in decision.reasons[0]


def test_corrupt_model_artifact_degrades_without_raising(
    make_interpretation, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
    )
    predictor = stub_predictor(error=ModelArtifactError("bad artefact"))
    decision = _orchestrator(interpretation, predictor).orchestrate("paraphrase")

    assert decision.decision is Decision.CLARIFY
    assert "semantic-unavailable" in decision.reasons[0]


def test_semantic_disabled_skips_model_entirely(
    make_interpretation, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
    )
    predictor = stub_predictor()
    decision = _orchestrator(
        interpretation,
        predictor,
        orchestration={"semantic_enabled": False},
    ).orchestrate("paraphrase")

    assert predictor.calls == []
    assert decision.decision is Decision.CLARIFY
    assert "semantic-unavailable" in decision.reasons[0]


def test_unexpected_semantic_error_propagates(
    make_interpretation, stub_predictor
) -> None:
    """Only typed model errors are absorbed; bugs must not be hidden."""

    class _Boom:
        def predict(self, query: str):  # noqa: ARG002
            raise RuntimeError("programmer error")

    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
    )
    with pytest.raises(RuntimeError, match="programmer error"):
        _orchestrator(interpretation, _Boom()).orchestrate("paraphrase")


# --- determinism and contract fidelity --------------------------------------


def test_repeated_orchestration_is_deterministic(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
        query="kindly total the amounts",
    )
    predictor = stub_predictor(
        make_prediction(Intent.AGGREGATE, calibrated=0.88, gap=0.7)
    )
    orchestrator = _orchestrator(interpretation, predictor)

    first = orchestrator.orchestrate("kindly total the amounts")
    second = orchestrator.orchestrate("kindly total the amounts")

    assert first == second
    assert predictor.calls == ["kindly total the amounts"] * 2


def test_only_rules_can_produce_proceed(
    make_interpretation, make_prediction, stub_predictor
) -> None:
    """A PROCEED decision must never carry a semantic model prediction."""

    resolved = make_interpretation(
        Intent.SCHEMA_QUERY, confidence=0.98, query="list the columns"
    )
    unresolved = make_interpretation(
        Intent.UNKNOWN,
        confidence=0.0,
        warnings=("intent-not-recognized: no supported intent rule matched.",),
    )
    predictor = stub_predictor(
        make_prediction(Intent.SCHEMA_QUERY, calibrated=0.99, gap=0.95)
    )

    from_rules = _orchestrator(resolved, predictor).orchestrate("list the columns")
    from_model = _orchestrator(unresolved, predictor).orchestrate("list the columns")

    assert from_rules.decision is Decision.PROCEED
    assert from_rules.model_prediction is None
    assert from_model.decision is Decision.CLARIFY
    assert from_model.model_prediction is not None


def test_weak_rules_resolution_does_not_consult_model(
    make_interpretation, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.SCHEMA_QUERY, confidence=0.70, query="show columns"
    )
    predictor = stub_predictor()
    decision = _orchestrator(interpretation, predictor).orchestrate("show columns")

    assert decision.decision is Decision.CLARIFY
    assert decision.band is ConfidenceBand.LOW
    assert predictor.calls == []


def test_rules_at_acceptance_threshold_proceed_without_model(
    make_interpretation, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.SCHEMA_QUERY, confidence=0.90, query="show me the columns"
    )
    predictor = stub_predictor()
    decision = _orchestrator(interpretation, predictor).orchestrate("show me the columns")

    assert decision.decision is Decision.PROCEED
    assert decision.band is ConfidenceBand.MEDIUM
    assert decision.source is ConfidenceSource.RULES
    assert predictor.calls == []


def test_phase_can_be_raised_for_blocked_future_intent(
    make_interpretation, stub_predictor
) -> None:
    """Raising the phase removes the veto; missing parameters still clarify."""

    interpretation = make_interpretation(Intent.PIVOT_SUMMARY, confidence=0.99)
    decision = _orchestrator(
        interpretation, stub_predictor(), phase={"current_phase": 4}
    ).orchestrate("make a pivot")

    assert decision.decision is Decision.CLARIFY
    assert decision.band is ConfidenceBand.LOW
    assert decision.band is not ConfidenceBand.UNSUPPORTED
    assert "phase-gated" not in decision.reasons[0]


def test_complete_pivot_evidence_proceeds_without_semantic_fallback(
    make_interpretation, stub_predictor
) -> None:
    interpretation = make_interpretation(
        Intent.PIVOT_SUMMARY,
        confidence=0.99,
        pivot=make_pivot_result().pivot,
        query="sum of salary by department",
    )
    predictor = stub_predictor()
    decision = _orchestrator(
        interpretation, predictor, phase={"current_phase": 4}
    ).orchestrate("sum of salary by department")

    assert decision.decision is Decision.PROCEED
    assert decision.source is ConfidenceSource.RULES
    assert predictor.calls == []


def test_pivot_without_explicit_aggregate_still_clarifies(
    make_interpretation, stub_predictor
) -> None:
    pivot = make_pivot_result(
        values=(("salary", None),)
    ).pivot
    interpretation = make_interpretation(
        Intent.PIVOT_SUMMARY,
        confidence=0.99,
        pivot=pivot,
        warnings=pivot.warnings,
    )
    decision = _orchestrator(
        interpretation, stub_predictor(), phase={"current_phase": 4}
    ).orchestrate("pivot salary by department")

    assert decision.decision is Decision.CLARIFY
    assert decision.result.pivot is not None
    assert all(item.function is None for item in decision.result.pivot.values)


def test_recipe_only_pivot_is_rejected_as_unsupported(
    make_interpretation, stub_predictor
) -> None:
    pivot = make_pivot_result(
        warnings=(
            "unsupported-pivot-output-mode: recipe-only pivots are not supported; "
            "only summary_table output is available. No output mode was selected.",
        )
    ).pivot
    interpretation = make_interpretation(
        Intent.PIVOT_SUMMARY,
        confidence=0.99,
        pivot=pivot,
        warnings=pivot.warnings,
    )
    predictor = stub_predictor()
    decision = _orchestrator(
        interpretation, predictor, phase={"current_phase": 4}
    ).orchestrate("recipe-only pivot of salary by department")

    assert decision.decision is Decision.REJECT
    assert decision.band is ConfidenceBand.UNSUPPORTED
    assert any("unsupported-pivot-output-mode" in reason for reason in decision.reasons)
    assert predictor.calls == []
