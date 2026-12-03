"""Confidence orchestration contracts (Step 5).

The semantic model is *advisory*: a :class:`ModelPrediction` never overwrites
rules evidence, never supplies a missing parameter and never executes an
operation. These contracts make the source, calibration and decision band of
every result explicit so a caller can audit why a query proceeded or stopped.
"""

from __future__ import annotations

import hmac
import re
from dataclasses import dataclass, field
from enum import StrEnum
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field, PrivateAttr, model_validator

from excel_assistant.enums import Decision
from excel_assistant.schemas.dialogue import ClarificationKind, QuickReply
from excel_assistant.schemas.nlu import ConfidenceReport, Intent, NLUResult
from excel_assistant.schemas.plan import canonical_digest
from excel_assistant.schemas.resume import (
    CONFIRMABLE_OPERATION_NEGATION_WARNING,
    ConfirmationEligibility,
    ResumeProof,
    resume_proof_is_sealed,
)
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


_CONFIRMATION_GRANT_TOKEN: object = object()


@dataclass(frozen=True, slots=True)
class ConfirmationGrant:
    """Private authority to waive one exact blocker warning.

    This is an architectural capability token. It is intentionally not exported
    from any public package namespace and cannot be created by a public pipeline
    argument.
    """

    proof: ResumeProof
    eligibility: ConfirmationEligibility
    waived_warning: str | None
    decision_fingerprint: str
    _grant: object = field(
        default=_CONFIRMATION_GRANT_TOKEN,
        repr=False,
        compare=False,
    )


def _confirmation_grant_is_valid(grant: object) -> bool:
    if not isinstance(grant, ConfirmationGrant):
        return False
    if grant._grant is not _CONFIRMATION_GRANT_TOKEN:
        return False
    proof = grant.proof
    if not isinstance(proof, ResumeProof):
        return False
    if not isinstance(proof.decision_fingerprint, str) or not isinstance(
        grant.decision_fingerprint, str
    ):
        return False
    if re.fullmatch(_HEX64, proof.decision_fingerprint) is None:
        return False
    if re.fullmatch(_HEX64, grant.decision_fingerprint) is None:
        return False
    if proof.waived_warning is not None and not isinstance(proof.waived_warning, str):
        return False
    if not resume_proof_is_sealed(proof):
        return False
    if not hmac.compare_digest(grant.decision_fingerprint, proof.decision_fingerprint):
        return False
    if grant.waived_warning != proof.waived_warning:
        return False
    if grant.eligibility is ConfirmationEligibility.OPERATION_NEGATION:
        return grant.waived_warning == CONFIRMABLE_OPERATION_NEGATION_WARNING
    return grant.waived_warning is None


def _issue_confirmation_grant(
    proof: ResumeProof,
    *,
    eligibility: ConfirmationEligibility,
) -> ConfirmationGrant:
    """Issue a grant whose waiver is derived from the sealed proof.

    Callers cannot supply or override the waiver; that prevents a proof without
    a warning from being promoted into a P1 planner waiver.
    """

    grant = ConfirmationGrant(
        proof=proof,
        eligibility=eligibility,
        waived_warning=proof.waived_warning,
        decision_fingerprint=proof.decision_fingerprint,
    )
    if not _confirmation_grant_is_valid(grant):
        raise ValueError("confirmation grant failed issuance validation")
    return grant


def _confirmation_fingerprint(decision: ConfidenceDecision) -> str:
    """Fingerprint the complete decision evidence without promotion metadata."""

    return canonical_digest(decision.model_dump(mode="json"), ensure_ascii=False)


class ConfirmedDecision(ConfidenceDecision):
    """Decision carrying private confirmation authority for planner waiver.

    The private binding fields are set only by :func:`_issue_confirmed_decision`
    and copied only by :func:`_confirmed_decision_with_updates`. They let the
    runtime waiver check reject manually constructed objects, stale fingerprints
    and proof/grant cross-use without exposing any authority in serialized data.
    """

    _confirmation_grant: ConfirmationGrant | None = PrivateAttr(default=None)
    _confirmation_source_fingerprint: str | None = PrivateAttr(default=None)
    _confirmation_decision_fingerprint: str | None = PrivateAttr(default=None)
    _confirmation_store_id: str | None = PrivateAttr(default=None)
    _confirmation_session_id: str | None = PrivateAttr(default=None)
    _confirmation_pending_id: str | None = PrivateAttr(default=None)
    _confirmation_epoch: int | None = PrivateAttr(default=None)


def _issue_confirmed_decision(
    decision: ConfidenceDecision,
    *,
    grant: ConfirmationGrant,
    expected_fingerprint: str,
) -> ConfirmedDecision:
    """Bind a validated grant to a decision using the snapshot fingerprint."""

    if not isinstance(decision, ConfidenceDecision):
        raise ValueError("decision must be validated evidence")
    if not _confirmation_grant_is_valid(grant):
        raise ValueError("confirmation grant is not valid")
    if (
        not isinstance(expected_fingerprint, str)
        or re.fullmatch(_HEX64, expected_fingerprint) is None
    ):
        raise ValueError("expected fingerprint is malformed")
    if not hmac.compare_digest(expected_fingerprint, grant.decision_fingerprint):
        raise ValueError("confirmation grant does not match expected evidence")

    confirmed = ConfirmedDecision.model_validate(decision.model_dump(mode="json"))
    confirmed._confirmation_grant = grant
    confirmed._confirmation_source_fingerprint = expected_fingerprint
    confirmed._confirmation_decision_fingerprint = _confirmation_fingerprint(confirmed)
    confirmed._confirmation_store_id = grant.proof.store_id
    confirmed._confirmation_session_id = grant.proof.session_id
    confirmed._confirmation_pending_id = grant.proof.pending_id
    confirmed._confirmation_epoch = grant.proof.epoch
    return confirmed


def _confirmed_decision_with_updates(
    decision: ConfirmedDecision,
    *,
    outcome: Decision | None = None,
    reasons: tuple[str, ...] | None = None,
) -> ConfirmedDecision:
    """Clone an issued confirmation with narrowly allowed evidence updates."""

    if type(decision) is not ConfirmedDecision:
        raise ValueError("decision is not an issued confirmation")
    grant = decision._confirmation_grant
    if not _confirmation_grant_is_valid(grant):
        raise ValueError("confirmed decision has no valid grant")

    payload = decision.model_dump(mode="json")
    if outcome is not None:
        if not isinstance(outcome, Decision):
            raise ValueError("outcome must be a validated decision enum")
        payload["decision"] = outcome.value
    if reasons is not None:
        if not reasons or any(not isinstance(item, str) or not item for item in reasons):
            raise ValueError("reasons must be non-empty strings")
        payload["reasons"] = list(reasons)

    clone = ConfirmedDecision.model_validate(payload)
    clone._confirmation_grant = grant
    clone._confirmation_source_fingerprint = decision._confirmation_source_fingerprint
    clone._confirmation_decision_fingerprint = _confirmation_fingerprint(clone)
    clone._confirmation_store_id = decision._confirmation_store_id
    clone._confirmation_session_id = decision._confirmation_session_id
    clone._confirmation_pending_id = decision._confirmation_pending_id
    clone._confirmation_epoch = decision._confirmation_epoch
    return clone


def _waived_confirmation_warning(decision: ConfidenceDecision) -> str | None:
    """Return the exact waived warning only for an issued P1 confirmation."""

    if type(decision) is not ConfirmedDecision:
        return None
    grant = decision._confirmation_grant
    if not _confirmation_grant_is_valid(grant):
        return None
    if grant.eligibility is not ConfirmationEligibility.OPERATION_NEGATION:
        return None

    warning = grant.waived_warning
    if warning is None or not hmac.compare_digest(
        warning, CONFIRMABLE_OPERATION_NEGATION_WARNING
    ):
        return None
    proof = grant.proof
    source_fingerprint = decision._confirmation_source_fingerprint
    decision_fingerprint = decision._confirmation_decision_fingerprint
    if (
        not isinstance(source_fingerprint, str)
        or not hmac.compare_digest(source_fingerprint, grant.decision_fingerprint)
        or not isinstance(decision_fingerprint, str)
        or not hmac.compare_digest(
            decision_fingerprint, _confirmation_fingerprint(decision)
        )
        or decision._confirmation_store_id != proof.store_id
        or decision._confirmation_session_id != proof.session_id
        or decision._confirmation_pending_id != proof.pending_id
        or decision._confirmation_epoch != proof.epoch
    ):
        return None
    if not any(
        isinstance(item, str) and hmac.compare_digest(item, warning)
        for item in decision.result.warnings
    ):
        return None
    return warning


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
