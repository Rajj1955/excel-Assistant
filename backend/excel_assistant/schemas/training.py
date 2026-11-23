"""Training and semantic-evaluation contracts.

Artifacts and reports are versioned, serialisable and self-describing. They
record the dataset hash, configuration hash, seed and library versions so an
evaluation can be reproduced or rejected when it no longer matches the data.
"""

from __future__ import annotations

from enum import StrEnum

from pydantic import BaseModel, ConfigDict, Field, model_validator

from excel_assistant.schemas.nlu import Intent

_HEX64 = r"^[0-9a-f]{64}$"


class ModelKind(StrEnum):
    TFIDF_LOGISTIC_REGRESSION = "tfidf_logistic_regression"
    EMBEDDING_LOGISTIC_REGRESSION = "embedding_logistic_regression"


class IntentClassMetrics(BaseModel):
    """Precision/recall/F1 for one intent label."""

    model_config = ConfigDict(frozen=True)

    intent: Intent
    precision: float = Field(ge=0.0, le=1.0)
    recall: float = Field(ge=0.0, le=1.0)
    f1: float = Field(ge=0.0, le=1.0)
    support: int = Field(ge=0)


class FoldMetrics(BaseModel):
    """One cross-validation fold."""

    model_config = ConfigDict(frozen=True)

    fold: int = Field(ge=1)
    accuracy: float = Field(ge=0.0, le=1.0)
    macro_f1: float = Field(ge=0.0, le=1.0)
    test_examples: int = Field(ge=1)


class CrossValidationMetrics(BaseModel):
    """Aggregate stratified cross-validation metrics."""

    model_config = ConfigDict(frozen=True)

    folds: int = Field(ge=2)
    seed: int
    accuracy_mean: float = Field(ge=0.0, le=1.0)
    accuracy_std: float = Field(ge=0.0)
    macro_f1_mean: float = Field(ge=0.0, le=1.0)
    macro_f1_std: float = Field(ge=0.0)
    per_fold: tuple[FoldMetrics, ...] = Field(min_length=2)

    @model_validator(mode="after")
    def _check_folds(self) -> "CrossValidationMetrics":
        if len(self.per_fold) != self.folds:
            raise ValueError("per_fold must contain exactly `folds` entries")
        if [fold.fold for fold in self.per_fold] != list(
            range(1, self.folds + 1)
        ):
            raise ValueError("fold numbers must be consecutive starting at 1")
        return self


class IntentModelMetadata(BaseModel):
    """Metadata stored next to the joblib estimator."""

    model_config = ConfigDict(frozen=True)

    artifact_version: int = Field(default=1, ge=1)
    model_kind: ModelKind
    dataset_hash: str = Field(pattern=_HEX64)
    config_hash: str = Field(pattern=_HEX64)
    seed: int
    trained_at: str = Field(min_length=1)
    labels: tuple[Intent, ...] = Field(min_length=1)
    training_examples: int = Field(ge=1)
    label_distribution: dict[str, int]
    library_versions: dict[str, str] = Field(default_factory=dict)
    feature_config: dict[str, str | int | float | bool] = Field(
        default_factory=dict
    )
    notes: tuple[str, ...] = ()

    @model_validator(mode="after")
    def _check_metadata(self) -> "IntentModelMetadata":
        if len(self.labels) != len(set(self.labels)):
            raise ValueError("labels must be unique")
        label_values = {label.value for label in self.labels}
        if set(self.label_distribution) != label_values:
            raise ValueError(
                "label_distribution keys must match the declared labels"
            )
        if sum(self.label_distribution.values()) != self.training_examples:
            raise ValueError(
                "label_distribution must sum to training_examples"
            )
        return self


class ProbeEvaluation(BaseModel):
    """Metrics on a handcrafted probe set that is disjoint from training."""

    model_config = ConfigDict(frozen=True)

    dataset_hash: str = Field(pattern=_HEX64)
    labels: tuple[Intent, ...] = Field(min_length=1)
    example_count: int = Field(ge=1)
    accuracy: float = Field(ge=0.0, le=1.0)
    macro_f1: float = Field(ge=0.0, le=1.0)
    weighted_f1: float = Field(ge=0.0, le=1.0)
    per_class: tuple[IntentClassMetrics, ...] = Field(min_length=1)
    confusion_matrix: tuple[tuple[int, ...], ...] = Field(min_length=1)
    notes: tuple[str, ...] = ()

    @model_validator(mode="after")
    def _check_probe(self) -> "ProbeEvaluation":
        _check_classification_shape(
            labels=self.labels,
            per_class=self.per_class,
            confusion_matrix=self.confusion_matrix,
            example_count=self.example_count,
            count_name="example_count",
        )
        return self


class IntentEvaluationReport(BaseModel):
    """Reproducible held-out and cross-validation evaluation report."""

    model_config = ConfigDict(frozen=True)

    report_version: int = Field(default=1, ge=1)
    model_kind: ModelKind
    dataset_hash: str = Field(pattern=_HEX64)
    config_hash: str = Field(pattern=_HEX64)
    seed: int
    generated_at: str = Field(min_length=1)
    labels: tuple[Intent, ...] = Field(min_length=1)
    example_count: int = Field(ge=1)
    train_examples: int = Field(ge=1)
    test_examples: int = Field(ge=1)
    label_distribution: dict[str, int]
    accuracy: float = Field(ge=0.0, le=1.0)
    macro_f1: float = Field(ge=0.0, le=1.0)
    weighted_f1: float = Field(ge=0.0, le=1.0)
    per_class: tuple[IntentClassMetrics, ...] = Field(min_length=1)
    confusion_matrix: tuple[tuple[int, ...], ...] = Field(min_length=1)
    cross_validation: CrossValidationMetrics | None = None
    probe: ProbeEvaluation | None = None
    notes: tuple[str, ...] = ()

    @model_validator(mode="after")
    def _check_report(self) -> "IntentEvaluationReport":
        if self.example_count != self.train_examples + self.test_examples:
            raise ValueError(
                "example_count must equal train_examples + test_examples"
            )
        if len(self.labels) != len(set(self.labels)):
            raise ValueError("labels must be unique")
        label_values = {label.value for label in self.labels}
        if set(self.label_distribution) != label_values:
            raise ValueError(
                "label_distribution keys must match the declared labels"
            )
        if sum(self.label_distribution.values()) != self.example_count:
            raise ValueError(
                "label_distribution must sum to example_count"
            )
        _check_classification_shape(
            labels=self.labels,
            per_class=self.per_class,
            confusion_matrix=self.confusion_matrix,
            example_count=self.test_examples,
            count_name="test_examples",
        )
        return self


def _check_classification_shape(
    *,
    labels: tuple[Intent, ...],
    per_class: tuple[IntentClassMetrics, ...],
    confusion_matrix: tuple[tuple[int, ...], ...],
    example_count: int,
    count_name: str,
) -> None:
    if len(labels) != len(set(labels)):
        raise ValueError("labels must be unique")
    if {metric.intent for metric in per_class} != set(labels):
        raise ValueError("per_class must cover every declared label")
    if len(confusion_matrix) != len(labels):
        raise ValueError(
            "confusion_matrix rows must match the number of labels"
        )
    if any(len(row) != len(labels) for row in confusion_matrix):
        raise ValueError(
            "confusion_matrix columns must match the number of labels"
        )
    if sum(sum(row) for row in confusion_matrix) != example_count:
        raise ValueError(
            f"confusion_matrix must sum to {count_name}"
        )
    supports = {metric.intent: metric.support for metric in per_class}
    for intent, row in zip(labels, confusion_matrix):
        if sum(row) != supports[intent]:
            raise ValueError(
                "confusion_matrix row totals must match per-class support"
            )
    if sum(supports.values()) != example_count:
        raise ValueError(f"per-class support must sum to {count_name}")
