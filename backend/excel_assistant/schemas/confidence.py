"""Confidence orchestration contracts (Step 5).

The semantic model is *advisory*: a :class:`ModelPrediction` never overwrites
rules evidence, never supplies a missing parameter and never executes an
operation. These contracts make the source, calibration and decision band of
every result explicit so a caller can audit why a query proceeded or stopped.
"""

from __future__ import annotations

from enum import StrEnum
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, model_validator

from excel_assistant.enums import Decision
from excel_assistant.schemas.dialogue import ClarificationKind, QuickReply
from excel_assistant.schemas.nlu import ConfidenceReport, Intent, NLUResult
from excel_assistant.schemas.training import ModelKind

_HEX64 = r"^[0-9a-f]{64}$"


class ConfidenceBand(StrEnum):
    """Calibrated confidence band assigned to an interpretation."""

    HIGH = "high"
    MEDIUM = "medium"
    LOW = "low"
    CONFLICT = "conflict"
    UNSUPPORTED = "unsupported"


class ConfidenceSource(StrEnum):
    """Which layer supplied the winning interpretation."""

    RULES = "rules"
    SEMANTIC = "semantic"


class CalibrationMethod(StrEnum):
    """Calibration technique applied to logistic-regression scores."""

    TEMPERATURE = "temperature"


class ReliabilityBin(BaseModel):
    """One equal-width slice of a reliability diagram."""

    model_config = ConfigDict(frozen=True)

    lower: float = Field(ge=0.0, le=1.0)
    upper: float = Field(ge=0.0, le=1.0)
    count: int = Field(ge=0)
    mean_confidence: float = Field(ge=0.0, le=1.0)
    accuracy: float = Field(ge=0.0, le=1.0)


class ReliabilityMetrics(BaseModel):
    """Calibration quality of one score mapping on one evaluation slice."""

    model_config = ConfigDict(frozen=True)

    slice_name: str = Field(min_length=1)
    example_count: int = Field(ge=1)
    accuracy: float = Field(ge=0.0, le=1.0)
    mean_confidence: float = Field(ge=0.0, le=1.0)
    ece: float = Field(ge=0.0, le=1.0)
    mce: float = Field(ge=0.0, le=1.0)
    brier: float = Field(ge=0.0, le=2.0)
    bins: tuple[ReliabilityBin, ...] = Field(min_length=1)


class ModelPrediction(BaseModel):
    """Advisory semantic prediction for one query.

    ``calibrated_confidence`` is a temperature-scaled score, not a raw
    logistic-regression probability. ``advisory`` is always true: the field
    exists so downstream code cannot mistake a prediction for an executable
    plan.
    """

    model_config = ConfigDict(frozen=True)

    intent: Intent
    raw_probability: float = Field(ge=0.0, le=1.0)
    calibrated_confidence: float = Field(ge=0.0, le=1.0)
    top_two_gap: float = Field(ge=0.0, le=1.0)
    runner_up: Intent | None = None
    model_kind: ModelKind
    temperature: float = Field(gt=0.0)
    advisory: Literal[True] = True
    notes: tuple[str, ...] = ()


class CalibrationProfile(BaseModel):
    """Fitted calibration and its evidence for one persisted model."""

    model_config = ConfigDict(frozen=True)

    version: int = Field(default=1, ge=1)
    model_kind: ModelKind
    method: CalibrationMethod
    temperature: float = Field(gt=0.0)
    model_file: str = Field(min_length=1)
    model_sha256: str = Field(pattern=_HEX64)
    dataset_hash: str = Field(pattern=_HEX64)
    config_hash: str = Field(pattern=_HEX64)
    seed: int
    fitted_at: str = Field(min_length=1)
    raw_holdout: ReliabilityMetrics
    raw_probe: ReliabilityMetrics
    calibrated_holdout: ReliabilityMetrics
    calibrated_probe: ReliabilityMetrics
    high_band_probe_accuracy: float = Field(ge=0.0, le=1.0)
    high_band_probe_coverage: float = Field(ge=0.0, le=1.0)
    notes: tuple[str, ...] = ()

    @model_validator(mode="after")
    def _check_slice_counts(self) -> "CalibrationProfile":
        counts = {
            self.raw_holdout.example_count,
            self.calibrated_holdout.example_count,
        }
        if len(counts) != 1:
            raise ValueError("hold-out slices must have matching counts")
        counts = {self.raw_probe.example_count, self.calibrated_probe.example_count}
        if len(counts) != 1:
            raise ValueError("probe slices must have matching counts")
        return self


class CalibrationBundle(BaseModel):
    """Versioned collection of calibration profiles, keyed by model kind."""

    model_config = ConfigDict(frozen=True)

    bundle_version: int = Field(default=1, ge=1)
    profiles: dict[ModelKind, CalibrationProfile] = Field(min_length=1)
    notes: tuple[str, ...] = ()


class ConfidenceDecision(BaseModel):
    """One deterministic orchestration outcome.

    The original :class:`~excel_assistant.schemas.nlu.NLUResult` is carried
    through unchanged, so ambiguity, negation and unresolved-filter evidence
    from Step 3 survives every decision.
    """

    model_config = ConfigDict(frozen=True)

    raw_query: str = Field(min_length=1)
    result: NLUResult
    confidence: ConfidenceReport
    decision: Decision
    band: ConfidenceBand
    source: ConfidenceSource
    reasons: tuple[str, ...] = Field(min_length=1)
    model_prediction: ModelPrediction | None = None
    conflicts: tuple[str, ...] = ()
    clarification_kind: ClarificationKind | None = None
    clarification_options: tuple[QuickReply, ...] = ()

    @model_validator(mode="after")
    def _check_outcome(self) -> "ConfidenceDecision":
        if self.decision is Decision.PROCEED and self.conflicts:
            raise ValueError("a conflicting interpretation cannot proceed")
        if self.band is ConfidenceBand.CONFLICT and not self.conflicts:
            raise ValueError("the conflict band requires conflict evidence")
        if self.decision is Decision.CLARIFY and (
            self.clarification_kind is None and not self.clarification_options
        ):
            raise ValueError("clarification needs a kind or quick replies")
        return self


__all__ = [
    "CalibrationBundle",
    "CalibrationMethod",
    "CalibrationProfile",
    "ConfidenceBand",
    "ConfidenceDecision",
    "ConfidenceSource",
    "ModelPrediction",
    "ReliabilityBin",
    "ReliabilityMetrics",
]
