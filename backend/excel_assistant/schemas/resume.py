"""Neutral resume, proof, lease and snapshot contracts.

These contracts are deliberately free of NLU, planning, execution, workbook and
pipeline imports. Runtime modules may attach meaning to them, but the objects
themselves are inert data structures. Private object identities below are
architectural guards, not cryptographic security. Snapshot digests are unkeyed
SHA-256 integrity-consistency checks; they detect unexpected mutation, not
hostile re-signing by a caller that can rewrite the whole snapshot.
"""

from __future__ import annotations

import hmac
import json
import math
import re
from collections.abc import Mapping
from dataclasses import dataclass, field
from enum import StrEnum
from typing import Any, Literal, Protocol

from pydantic import BaseModel, ConfigDict, Field, model_validator

from excel_assistant.schemas.dialogue import (
    ClarificationAnswer,
    ClarificationKind,
    ResumeDescriptor,
)
from excel_assistant.schemas.plan import canonical_digest

RESUME_CONTRACT_VERSION = 1
MAX_SNAPSHOT_BYTES = 65_536

CONFIRMABLE_OPERATION_NEGATION_WARNING = (
    "operation-negated: the user negated the requested operation; "
    "it must not be executed without explicit confirmation."
)

_HEX64 = r"^[0-9a-f]{64}$"
_SESSION_ID_PATTERN = r"^[A-Za-z0-9._:-]+$"
_PENDING_ID_PATTERN = r"^[A-Za-z0-9_-]+$"

_DECISION_KEYS = frozenset(
    {
        "raw_query",
        "result",
        "confidence",
        "decision",
        "band",
        "source",
        "reasons",
        "model_prediction",
        "conflicts",
        "clarification_kind",
        "clarification_options",
    }
)


class ConfirmationEligibility(StrEnum):
    """Structured provenance classification for a clarification answer."""

    OPERATION_NEGATION = "operation_negation"
    RULES_WEAKER_THAN_THRESHOLD = "rules_weaker_than_threshold"
    NONE = "none"


class ConfirmationProvenance(BaseModel):
    """Structured, server-owned reason why a pending answer may be trusted."""

    model_config = ConfigDict(frozen=True, extra="forbid")

    eligibility: ConfirmationEligibility
    producer: Literal["confidence.orchestrator"] = "confidence.orchestrator"
    orchestrator_reason: str | None = None
    warning: str | None = None
    option_values: tuple[str, ...] = ()
    config_fingerprint: str = Field(pattern=_HEX64)
    rule_confidence: float | None = Field(default=None, ge=0.0, le=1.0)
    threshold: float | None = Field(default=None, ge=0.0, le=1.0)

    @model_validator(mode="after")
    def _check_provenance(self) -> "ConfirmationProvenance":
        if self.eligibility is ConfirmationEligibility.OPERATION_NEGATION:
            if self.warning != CONFIRMABLE_OPERATION_NEGATION_WARNING:
                raise ValueError("operation negation requires the exact warning")
        elif self.eligibility is ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD:
            if self.orchestrator_reason is None:
                raise ValueError("rules threshold provenance requires a reason")
            if self.rule_confidence is None or self.threshold is None:
                raise ValueError("rules threshold provenance requires parsed values")
        elif self.warning is not None or self.orchestrator_reason is not None:
            raise ValueError("non-confirmable provenance cannot carry evidence")
        return self


class PendingClarificationSnapshot(BaseModel):
    """Versioned, immutable evidence snapshot for one pending clarification."""

    model_config = ConfigDict(frozen=True, extra="forbid")

    contract_version: Literal[1] = 1
    session_id: str = Field(
        min_length=1, max_length=128, pattern=_SESSION_ID_PATTERN
    )
    pending_id: str = Field(
        min_length=1, max_length=64, pattern=_PENDING_ID_PATTERN
    )
    epoch: int = Field(ge=0)
    binding_id: str | None = Field(
        default=None, min_length=1, max_length=128, pattern=_SESSION_ID_PATTERN
    )
    original_query: str = Field(min_length=1)
    decision: dict[str, Any]
    provenance: ConfirmationProvenance
    decision_fingerprint: str = Field(pattern=_HEX64)

    @model_validator(mode="after")
    def _check_snapshot(self) -> "PendingClarificationSnapshot":
        if set(self.decision) != _DECISION_KEYS:
            raise ValueError("decision snapshot must contain complete decision evidence")

        # Local import avoids a module-level cycle: confidence imports resume.
        from excel_assistant.schemas.confidence import ConfidenceDecision

        validated_decision = ConfidenceDecision.model_validate(self.decision)
        canonical_decision = validated_decision.model_dump(mode="json")
        if canonical_decision != self.decision:
            raise ValueError("decision snapshot must be canonical validated evidence")
        if (
            self.original_query != validated_decision.raw_query
            or validated_decision.raw_query != validated_decision.result.raw_query
        ):
            raise ValueError("original query must match decision evidence")
        try:
            json.dumps(self.fingerprint_source(), sort_keys=True, allow_nan=False)
        except (TypeError, ValueError) as exc:
            raise ValueError("snapshot evidence must be finite JSON") from exc
        if not self.verify_fingerprint():
            raise ValueError("decision fingerprint does not match snapshot evidence")
        return self

    def fingerprint_source(self) -> dict[str, Any]:
        """Return the canonical fingerprint input without the fingerprint itself."""

        payload = self.model_dump(mode="json")
        payload.pop("decision_fingerprint", None)
        return payload

    def calculate_fingerprint(self) -> str:
        return canonical_digest(self.fingerprint_source(), ensure_ascii=False)

    def verify_fingerprint(self) -> bool:
        """Check canonical consistency; the digest is not authentication."""

        return hmac.compare_digest(
            self.calculate_fingerprint(), self.decision_fingerprint
        )

    def to_canonical_json(self) -> str:
        return json.dumps(
            self.model_dump(mode="json"),
            sort_keys=True,
            separators=(",", ":"),
            ensure_ascii=False,
            allow_nan=False,
        )

    @classmethod
    def from_canonical_json(cls, payload: str) -> "PendingClarificationSnapshot":
        if len(payload.encode("utf-8")) > MAX_SNAPSHOT_BYTES:
            raise ValueError("snapshot exceeds the maximum serialized size")
        def _reject_constant(value: str) -> None:
            raise ValueError(f"non-finite JSON constant is not allowed: {value}")

        try:
            decoded = json.loads(payload, parse_constant=_reject_constant)
        except (json.JSONDecodeError, ValueError) as exc:
            raise ValueError("snapshot is not valid strict JSON") from exc
        if not isinstance(decoded, dict):
            raise ValueError("snapshot must be a JSON object")
        return cls.model_validate(decoded)


@dataclass(frozen=True, slots=True)
class ExecutionLease:
    """Neutral proof that one answer is the active resume lifecycle."""

    store_id: str
    session_id: str
    pending_id: str
    epoch: int


_RESUME_PROOF_TOKEN: object = object()


@dataclass(frozen=True, slots=True)
class ResumeProof:
    """Proof of one valid token consumption; no confirmation authority."""

    store_id: str
    session_id: str
    pending_id: str
    epoch: int
    decision_fingerprint: str
    waived_warning: str | None
    _proof: object = field(
        default=_RESUME_PROOF_TOKEN,
        repr=False,
        compare=False,
    )


def resume_proof_is_sealed(proof: object) -> bool:
    """Return whether ``proof`` was issued by this module."""

    return (
        isinstance(proof, ResumeProof)
        and proof._proof is _RESUME_PROOF_TOKEN
        and re.fullmatch(_HEX64, proof.decision_fingerprint) is not None
        and (
            proof.waived_warning is None
            or hmac.compare_digest(
                proof.waived_warning, CONFIRMABLE_OPERATION_NEGATION_WARNING
            )
        )
    )


def _issue_resume_proof(
    *,
    store_id: str,
    session_id: str,
    pending_id: str,
    epoch: int,
    decision_fingerprint: str,
    waived_warning: str | None = None,
) -> ResumeProof:
    proof = ResumeProof(
        store_id=store_id,
        session_id=session_id,
        pending_id=pending_id,
        epoch=epoch,
        decision_fingerprint=decision_fingerprint,
        waived_warning=waived_warning,
    )
    if not resume_proof_is_sealed(proof):
        raise ValueError("resume proof failed issuance validation")
    return proof


def resume_proof_matches(
    proof: object,
    *,
    store_id: str,
    session_id: str,
    pending_id: str,
    epoch: int,
    decision_fingerprint: str,
) -> bool:
    return (
        resume_proof_is_sealed(proof)
        and isinstance(proof, ResumeProof)
        and hmac.compare_digest(proof.store_id, store_id)
        and hmac.compare_digest(proof.session_id, session_id)
        and hmac.compare_digest(proof.pending_id, pending_id)
        and proof.epoch == epoch
        and hmac.compare_digest(
            proof.decision_fingerprint, decision_fingerprint
        )
    )


_COMMIT_RESERVATION_TOKEN: object = object()


@dataclass(frozen=True, slots=True)
class CommitReservation:
    """Session-level authorization to enter a writer commit critical section."""

    store_id: str
    session_id: str
    epoch: int
    reservation_id: str = field(repr=False)
    deadline_mono: float | None = None
    _proof: object = field(
        default=_COMMIT_RESERVATION_TOKEN,
        repr=False,
        compare=False,
    )


def commit_reservation_is_sealed(reservation: object) -> bool:
    return (
        isinstance(reservation, CommitReservation)
        and reservation._proof is _COMMIT_RESERVATION_TOKEN
        and bool(reservation.reservation_id)
        and (
            reservation.deadline_mono is None
            or math.isfinite(reservation.deadline_mono)
        )
    )


def _issue_commit_reservation(
    *,
    store_id: str,
    session_id: str,
    epoch: int,
    reservation_id: str,
    deadline_mono: float | None = None,
) -> CommitReservation:
    reservation = CommitReservation(
        store_id=store_id,
        session_id=session_id,
        epoch=epoch,
        reservation_id=reservation_id,
        deadline_mono=deadline_mono,
    )
    if not commit_reservation_is_sealed(reservation):
        raise ValueError("commit reservation failed issuance validation")
    return reservation


class CommitAuthorizer(Protocol):
    """Narrow writer callback that never exposes the store."""

    def validate(
        self,
        stage: Literal["pre_backup", "pre_replace", "post_replace"],
    ) -> None: ...

    def release(
        self,
        outcome: Literal[
            "committed",
            "committed_unverified",
            "rolled_back",
            "failed",
            "aborted",
        ],
    ) -> None: ...


@dataclass(frozen=True, slots=True)
class ConsumedClarification:
    """Atomic output of a successful pending-answer consumption."""

    session_id: str
    pending_id: str
    epoch: int
    binding_id: str | None
    original_query: str
    answer: ClarificationAnswer
    descriptor: ResumeDescriptor
    snapshot: PendingClarificationSnapshot
    decision: Mapping[str, Any]
    provenance: ConfirmationProvenance
    decision_fingerprint: str
    lease: ExecutionLease
    proof: ResumeProof
    effective_query: str | None
    replacement_query: bool

    def __repr__(self) -> str:
        """Redact bearer material from diagnostics; this object is private."""

        return (
            "<ConsumedClarification "
            f"session_id={self.session_id!r} "
            f"pending_id={self.pending_id!r} "
            f"epoch={self.epoch!r}>"
        )


__all__ = [
    "CONFIRMABLE_OPERATION_NEGATION_WARNING",
    "ConfirmationEligibility",
    "ConfirmationProvenance",
    "ConsumedClarification",
    "CommitAuthorizer",
    "CommitReservation",
    "ExecutionLease",
    "MAX_SNAPSHOT_BYTES",
    "PendingClarificationSnapshot",
    "RESUME_CONTRACT_VERSION",
    "ResumeProof",
    "commit_reservation_is_sealed",
    "resume_proof_is_sealed",
    "resume_proof_matches",
]
