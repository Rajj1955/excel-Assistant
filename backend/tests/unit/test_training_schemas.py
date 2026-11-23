"""Validation tests for training and evaluation contracts."""

from __future__ import annotations

import copy

import pytest
from pydantic import ValidationError

from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.training import (
    CrossValidationMetrics,
    IntentEvaluationReport,
    IntentModelMetadata,
    ModelKind,
    ProbeEvaluation,
)

pytestmark = pytest.mark.unit

HASH = "a" * 64
LABELS = ("aggregate", "filter_rows", "sort_rows")


def _per_class(support: int = 1) -> list[dict[str, object]]:
    return [
        {
            "intent": label,
            "precision": 1.0,
            "recall": 1.0,
            "f1": 1.0,
            "support": support,
        }
        for label in LABELS
    ]


def _report_payload() -> dict[str, object]:
    return {
        "model_kind": ModelKind.TFIDF_LOGISTIC_REGRESSION.value,
        "dataset_hash": HASH,
        "config_hash": "b" * 64,
        "seed": 42,
        "generated_at": "2026-01-01T00:00:00Z",
        "labels": list(LABELS),
        "example_count": 6,
        "train_examples": 3,
        "test_examples": 3,
        "label_distribution": {label: 2 for label in LABELS},
        "accuracy": 1.0,
        "macro_f1": 1.0,
        "weighted_f1": 1.0,
        "per_class": _per_class(),
        "confusion_matrix": [[1, 0, 0], [0, 1, 0], [0, 0, 1]],
    }


def _probe_payload() -> dict[str, object]:
    return {
        "dataset_hash": HASH,
        "labels": list(LABELS),
        "example_count": 3,
        "accuracy": 1.0,
        "macro_f1": 1.0,
        "weighted_f1": 1.0,
        "per_class": _per_class(),
        "confusion_matrix": [[1, 0, 0], [0, 1, 0], [0, 0, 1]],
    }


def test_valid_report_round_trips_through_json() -> None:
    report = IntentEvaluationReport.model_validate(_report_payload())
    restored = IntentEvaluationReport.model_validate(
        report.model_dump(mode="json")
    )

    assert restored == report
    assert restored.labels == tuple(Intent(label) for label in LABELS)


def test_report_rejects_count_mismatch() -> None:
    payload = _report_payload()
    payload["test_examples"] = 4

    with pytest.raises(ValidationError, match="train_examples \\+ test_examples"):
        IntentEvaluationReport.model_validate(payload)


def test_report_rejects_distribution_mismatch() -> None:
    payload = _report_payload()
    payload["label_distribution"] = {"aggregate": 3, "filter_rows": 1, "sort_rows": 1}

    with pytest.raises(ValidationError, match="sum to example_count"):
        IntentEvaluationReport.model_validate(payload)


def test_report_rejects_missing_per_class_label() -> None:
    payload = _report_payload()
    payload["per_class"] = _per_class()[:2]

    with pytest.raises(ValidationError, match="cover every declared label"):
        IntentEvaluationReport.model_validate(payload)


def test_report_rejects_confusion_matrix_sum() -> None:
    payload = _report_payload()
    payload["confusion_matrix"] = [[1, 0, 0], [0, 1, 0], [0, 0, 0]]

    with pytest.raises(ValidationError, match="sum to test_examples"):
        IntentEvaluationReport.model_validate(payload)


def test_report_rejects_confusion_row_support_mismatch() -> None:
    payload = _report_payload()
    payload["confusion_matrix"] = [[2, 0, 0], [0, 1, 0], [0, 0, 0]]

    with pytest.raises(ValidationError, match="row totals"):
        IntentEvaluationReport.model_validate(payload)


def test_probe_rejects_example_count_mismatch() -> None:
    payload = _probe_payload()
    payload["example_count"] = 4

    with pytest.raises(ValidationError, match="sum to example_count"):
        ProbeEvaluation.model_validate(payload)


def test_report_accepts_probe_slice() -> None:
    payload = _report_payload()
    payload["probe"] = _probe_payload()

    report = IntentEvaluationReport.model_validate(payload)

    assert report.probe is not None
    assert report.probe.example_count == 3


def test_cross_validation_requires_consecutive_folds() -> None:
    payload = {
        "folds": 2,
        "seed": 42,
        "accuracy_mean": 0.9,
        "accuracy_std": 0.01,
        "macro_f1_mean": 0.9,
        "macro_f1_std": 0.01,
        "per_fold": [
            {"fold": 1, "accuracy": 0.9, "macro_f1": 0.9, "test_examples": 10},
            {"fold": 1, "accuracy": 0.9, "macro_f1": 0.9, "test_examples": 10},
        ],
    }

    with pytest.raises(ValidationError, match="consecutive"):
        CrossValidationMetrics.model_validate(payload)


def test_cross_validation_fold_count_must_match() -> None:
    payload = {
        "folds": 3,
        "seed": 42,
        "accuracy_mean": 0.9,
        "accuracy_std": 0.0,
        "macro_f1_mean": 0.9,
        "macro_f1_std": 0.0,
        "per_fold": [
            {"fold": 1, "accuracy": 0.9, "macro_f1": 0.9, "test_examples": 10},
            {"fold": 2, "accuracy": 0.9, "macro_f1": 0.9, "test_examples": 10},
        ],
    }

    with pytest.raises(ValidationError, match="exactly `folds` entries"):
        CrossValidationMetrics.model_validate(payload)


def _metadata_payload() -> dict[str, object]:
    return {
        "model_kind": ModelKind.TFIDF_LOGISTIC_REGRESSION.value,
        "dataset_hash": HASH,
        "config_hash": "c" * 64,
        "seed": 42,
        "trained_at": "2026-01-01T00:00:00Z",
        "labels": list(LABELS),
        "training_examples": 6,
        "label_distribution": {label: 2 for label in LABELS},
    }


def test_metadata_round_trips() -> None:
    metadata = IntentModelMetadata.model_validate(_metadata_payload())
    assert metadata.model_kind is ModelKind.TFIDF_LOGISTIC_REGRESSION
    assert metadata.label_distribution == {label: 2 for label in LABELS}


def test_metadata_rejects_distribution_sum() -> None:
    payload = _metadata_payload()
    payload["label_distribution"] = {"aggregate": 3, "filter_rows": 2, "sort_rows": 2}

    with pytest.raises(ValidationError, match="sum to training_examples"):
        IntentModelMetadata.model_validate(payload)


def test_metadata_rejects_duplicate_labels() -> None:
    payload = copy.deepcopy(_metadata_payload())
    payload["labels"] = ["aggregate", "aggregate", "filter_rows"]

    with pytest.raises(ValidationError, match="labels must be unique"):
        IntentModelMetadata.model_validate(payload)


def test_metadata_rejects_non_hex_hash() -> None:
    payload = _metadata_payload()
    payload["dataset_hash"] = "not-a-hash"

    with pytest.raises(ValidationError):
        IntentModelMetadata.model_validate(payload)
