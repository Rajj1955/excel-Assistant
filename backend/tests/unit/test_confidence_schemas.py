"""Step 5 confidence contract tests."""

from __future__ import annotations

from datetime import datetime, timezone

import pytest
from pydantic import ValidationError

from excel_assistant.config import OrchestrationConfig
from excel_assistant.enums import Decision
from excel_assistant.schemas.confidence import (
    CalibrationBundle,
    CalibrationMethod,
    CalibrationProfile,
    ConfidenceBand,
    ConfidenceDecision,
    ConfidenceSource,
    ModelPrediction,
    ReliabilityMetrics,
)
from excel_assistant.schemas.dialogue import ClarificationKind, QuickReply
from excel_assistant.schemas.nlu import ConfidenceReport, Intent, NLUResult
from excel_assistant.schemas.training import ModelKind

pytestmark = pytest.mark.unit

_ECE = 0.1
_HASH = "a" * 64


def _reliability(slice_name: str) -> ReliabilityMetrics:
    from excel_assistant.schemas.confidence import ReliabilityBin

    return ReliabilityMetrics(
        slice_name=slice_name,
        example_count=10,
        accuracy=0.9,
        mean_confidence=0.8,
        ece=_ECE,
        mce=0.2,
        brier=0.1,
        bins=(
            ReliabilityBin(
                lower=0.8, upper=0.9, count=10, mean_confidence=0.8, accuracy=0.9
            ),
        ),
    )


def _profile() -> CalibrationProfile:
    return CalibrationProfile(
        model_kind=ModelKind.TFIDF_LOGISTIC_REGRESSION,
        method=CalibrationMethod.TEMPERATURE,
        temperature=0.44,
        model_file="models/intent_tfidf.joblib",
        model_sha256=_HASH,
        dataset_hash=_HASH,
        config_hash=_HASH,
        seed=42,
        fitted_at=datetime.now(timezone.utc).isoformat(),
        raw_holdout=_reliability("holdout"),
        raw_probe=_reliability("probe"),
        calibrated_holdout=_reliability("holdout"),
        calibrated_probe=_reliability("probe"),
        high_band_probe_accuracy=1.0,
        high_band_probe_coverage=0.5,
    )


def _confidence() -> ConfidenceReport:
    return ConfidenceReport(
        intent=0.97,
        entity_resolution=1.0,
        schema_validity=1.0,
        required_parameters=1.0,
        ambiguity=0.0,
    )


def _decision(**overrides: object) -> ConfidenceDecision:
    payload: dict[str, object] = {
        "raw_query": "show the columns",
        "result": NLUResult(raw_query="show the columns", intent=Intent.SCHEMA_QUERY),
        "confidence": _confidence(),
        "decision": Decision.PROCEED,
        "band": ConfidenceBand.HIGH,
        "source": ConfidenceSource.RULES,
        "reasons": ("rules-resolved",),
    }
    payload.update(overrides)
    return ConfidenceDecision.model_validate(payload)


def test_calibration_profile_round_trips() -> None:
    profile = _profile()
    restored = CalibrationProfile.model_validate(
        profile.model_dump(mode="json")
    )
    assert restored == profile


def test_calibration_bundle_round_trips() -> None:
    bundle = CalibrationBundle(
        profiles={ModelKind.TFIDF_LOGISTIC_REGRESSION: _profile()}
    )
    restored = CalibrationBundle.model_validate(bundle.model_dump(mode="json"))
    assert restored == bundle


def test_calibration_profile_rejects_mismatched_slice_counts() -> None:
    profile = _profile()
    payload = profile.model_dump(mode="json")
    payload["calibrated_probe"] = _reliability("probe").model_copy(
        update={"example_count": 11}
    ).model_dump(mode="json")
    with pytest.raises(ValidationError):
        CalibrationProfile.model_validate(payload)


def test_decision_rejects_unsourced_conflict() -> None:
    with pytest.raises(ValidationError):
        _decision(band=ConfidenceBand.CONFLICT)


def test_decision_rejects_proceed_with_conflicts() -> None:
    with pytest.raises(ValidationError):
        _decision(conflicts=("model-conflict",))


def test_decision_requires_clarification_payload() -> None:
    with pytest.raises(ValidationError):
        _decision(decision=Decision.CLARIFY)


def test_decision_round_trips_with_prediction() -> None:
    prediction = ModelPrediction(
        intent=Intent.AGGREGATE,
        raw_probability=0.7,
        calibrated_confidence=0.95,
        top_two_gap=0.6,
        runner_up=Intent.FILTER_ROWS,
        model_kind=ModelKind.TFIDF_LOGISTIC_REGRESSION,
        temperature=0.44,
    )
    decision = _decision(
        source=ConfidenceSource.SEMANTIC,
        model_prediction=prediction,
        clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
        clarification_options=(QuickReply(label="Yes", value="yes"),),
    )
    restored = ConfidenceDecision.model_validate(decision.model_dump(mode="json"))
    assert restored == decision
    assert restored.model_prediction is not None
    assert restored.model_prediction.advisory is True


def test_orchestration_config_enforces_band_ordering() -> None:
    assert OrchestrationConfig().high_threshold == 0.90
    with pytest.raises(ValidationError):
        OrchestrationConfig(medium_threshold=0.95)
