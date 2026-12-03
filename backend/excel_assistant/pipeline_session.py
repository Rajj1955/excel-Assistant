"""Checkpoint 3 confirmation authority for consumed clarification evidence.

This module is the only runtime issuer of private confirmation grants. It does
not dispatch queries, inspect workbooks, create plans or write files. It turns
already-consumed, sealed resume evidence into a narrowly promoted
``ConfirmedDecision`` whose private grant can authorize one exact planner
warning waiver.
"""

from __future__ import annotations

import hmac
import math
import re
from collections.abc import Mapping
from decimal import Decimal
from threading import Lock
from weakref import WeakKeyDictionary

from pydantic import ValidationError

from excel_assistant.enums import Decision
from excel_assistant.errors import ExcelAssistantError
from excel_assistant.resume_store import ResumeStore, ResumeTokenError, _freeze_json
from excel_assistant.schemas import confidence as _confidence
from excel_assistant.schemas.confidence import (
    ConfidenceBand,
    ConfidenceDecision,
    ConfidenceSource,
)
from excel_assistant.schemas.dialogue import (
    ClarificationAnswer,
    ClarificationKind,
    QuickReply,
    ResumeDescriptor,
)
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.resume import (
    CONFIRMABLE_OPERATION_NEGATION_WARNING,
    ConfirmationEligibility,
    ConfirmationProvenance,
    ConsumedClarification,
    ExecutionLease,
    PendingClarificationSnapshot,
    ResumeProof,
    resume_proof_is_sealed,
    resume_proof_matches,
)

_HEX64 = r"^[0-9a-f]{64}$"
_P1_REASON = (
    "operation-negated: the requested operation is negated and "
    "must not be executed without explicit confirmation"
)
_P2_REASON_RE = re.compile(
    r"^rules-weaker-than-threshold: confidence (\d+\.\d{2}) < (\d+\.\d{2})$"
)

_P1_OPTIONS: tuple[QuickReply, ...] = (
    QuickReply(label="Yes, run it", value="confirm"),
    QuickReply(label="No, cancel", value="cancel"),
)
_P1_OPTION_VALUES = tuple(option.value for option in _P1_OPTIONS)

_SUPPORTED_P2_INTENTS = frozenset(
    {
        Intent.AGGREGATE,
        Intent.FILTER_ROWS,
        Intent.SORT_ROWS,
        Intent.FORMULA_WRITE,
        Intent.SCHEMA_QUERY,
        Intent.LOOKUP,
        Intent.JOIN,
        Intent.CREATE_CHART,
        Intent.PIVOT_SUMMARY,
    }
)

# P2 is a resolved-rules confirmation. It cannot promote evidence that still
# carries any planner-recognized hard blocker.
_NON_CONFIRMABLE_WARNING_PREFIXES: tuple[str, ...] = (
    "unresolved-filter-field:",
    "missing-value-filter:",
    "multiple-aggregate-functions:",
    "operation-negated:",
    "intent-not-recognized:",
    "unsupported-aggregate:",
    "unsupported-pivot-output-mode:",
    "unsupported-pivot-aggregate:",
    "ambiguous-pivot-evidence:",
    "missing-pivot-row:",
    "missing-pivot-value:",
    "intent-ambiguity:",
    "ambiguous-exclusion-field:",
    "aggregate-comparison:",
    "negation-without-predicate:",
    "ambiguous-lookup-evidence:",
    "missing-lookup-method:",
    "missing-lookup-value:",
    "missing-lookup-key:",
    "missing-lookup-return-field:",
    "unsupported-lookup-value:",
    "unsupported-lookup-approximate:",
    "ambiguous-join-evidence:",
    "missing-join-type:",
    "missing-join-left-sheet:",
    "missing-join-right-sheet:",
    "missing-join-left-key:",
    "missing-join-right-key:",
    "missing-join-projection:",
    "unsupported-join-evidence:",
    "ambiguous-chart-evidence:",
    "missing-chart-type:",
    "unsupported-chart-type:",
    "missing-chart-category:",
    "missing-chart-value:",
)


class ConfirmationError(ExcelAssistantError):
    """Base error for confirmation authority failures."""

    code = "confirmation_error"


class ConfirmationEvidenceError(ConfirmationError):
    """Consumed evidence failed validation or identity binding."""

    code = "confirmation_evidence_error"


class ConfirmationEligibilityError(ConfirmationError):
    """The clarification is not one of the exact confirmable cases."""

    code = "confirmation_eligibility_error"


class ConfirmationReplayError(ConfirmationError):
    """The same confirmation evidence was already issued."""

    code = "confirmation_replay_error"


_LEDGER_LOCK = Lock()
_LEDGER: WeakKeyDictionary[ResumeStore, set[tuple[str, str, str, str]]] = (
    WeakKeyDictionary()
)


def _snapshot_is_canonical(snapshot: object) -> bool:
    if type(snapshot) is not PendingClarificationSnapshot:
        return False
    try:
        canonical = snapshot.to_canonical_json()
        restored = PendingClarificationSnapshot.from_canonical_json(canonical)
    except (TypeError, ValueError):
        return False
    return restored == snapshot and restored.to_canonical_json() == canonical


def _load_decision(value: object) -> ConfidenceDecision:
    try:
        return ConfidenceDecision.model_validate(value)
    except (TypeError, ValueError, ValidationError) as exc:
        raise ConfirmationEvidenceError("decision evidence is not canonical") from exc


def _dec(value: object) -> Decimal:
    if (
        not isinstance(value, (int, float))
        or isinstance(value, bool)
        or not math.isfinite(float(value))
    ):
        raise ConfirmationEvidenceError("provenance evidence is not finite")
    return Decimal(str(value))


def _option_values(options: tuple[QuickReply, ...]) -> tuple[str, ...]:
    return tuple(option.value for option in options)


def _pending_confirmation_provenance(
    decision: object,
    *,
    config_fingerprint: object,
) -> ConfirmationProvenance | None:
    """Derive server-owned provenance for an exact P1/P2 pending decision.

    This classifies orchestrator evidence only. It does not consume a token,
    grant authority, inspect a workbook or create a plan. Any decision that is
    not one of the two exact confirmable cases returns ``None``.
    """

    if type(decision) is not ConfidenceDecision:
        raise ConfirmationEvidenceError("decision evidence is not canonical")
    if (
        not isinstance(config_fingerprint, str)
        or re.fullmatch(_HEX64, config_fingerprint) is None
    ):
        raise ConfirmationEvidenceError("config fingerprint is malformed")
    if decision.decision is not Decision.CLARIFY or len(decision.reasons) != 1:
        return None

    reason = decision.reasons[0]
    if reason == _P1_REASON:
        if (
            decision.band is not ConfidenceBand.MEDIUM
            or decision.source is not ConfidenceSource.RULES
            or decision.model_prediction is not None
            or decision.conflicts
            or decision.clarification_kind is not ClarificationKind.CONFIRM_INTERPRETATION
            or decision.clarification_options != _P1_OPTIONS
            or decision.result.warnings != (CONFIRMABLE_OPERATION_NEGATION_WARNING,)
        ):
            return None
        return ConfirmationProvenance(
            eligibility=ConfirmationEligibility.OPERATION_NEGATION,
            option_values=_P1_OPTION_VALUES,
            config_fingerprint=config_fingerprint,
            warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        )

    match = _P2_REASON_RE.fullmatch(reason)
    if match is None:
        return None
    confidence = float(match.group(1))
    threshold = float(match.group(2))
    if confidence >= threshold or confidence != decision.confidence.intent:
        return None
    if (
        decision.band is not ConfidenceBand.LOW
        or decision.source is not ConfidenceSource.RULES
        or decision.model_prediction is not None
        or decision.conflicts
        or decision.clarification_kind is not ClarificationKind.CONFIRM_INTERPRETATION
        or decision.result.intent not in _SUPPORTED_P2_INTENTS
        or decision.confidence.required_parameters != 1.0
        or decision.confidence.entity_resolution != 1.0
        or decision.confidence.schema_validity != 1.0
        or decision.confidence.ambiguity != 0.0
    ):
        return None
    if any(
        warning.startswith(_NON_CONFIRMABLE_WARNING_PREFIXES)
        for warning in decision.result.warnings
    ):
        return None
    expected_options = (
        QuickReply(
            label=f"Use '{decision.result.intent.value}'",
            value=decision.result.intent.value,
        ),
        QuickReply(label="Rephrase the request", value="rephrase"),
    )
    if decision.clarification_options != expected_options:
        return None
    return ConfirmationProvenance(
        eligibility=ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD,
        orchestrator_reason=reason,
        option_values=_option_values(expected_options),
        config_fingerprint=config_fingerprint,
        rule_confidence=confidence,
        threshold=threshold,
    )


def confirmation_eligibility(consumed: object) -> ConfirmationEligibility:
    """Classify consumed evidence without granting any authority."""

    if type(consumed) is not ConsumedClarification:
        raise ConfirmationEvidenceError("consumed evidence is not a validated result")
    if not _snapshot_is_canonical(consumed.snapshot):
        raise ConfirmationEvidenceError("snapshot evidence failed canonical validation")
    if not isinstance(consumed.provenance, ConfirmationProvenance):
        raise ConfirmationEvidenceError("provenance evidence is not validated")
    return consumed.provenance.eligibility


def _validate_consumed_evidence(
    consumed: object,
    store: ResumeStore,
) -> ConsumedClarification:
    if type(consumed) is not ConsumedClarification:
        raise ConfirmationEvidenceError("consumed evidence is not a validated result")
    if not _snapshot_is_canonical(consumed.snapshot):
        raise ConfirmationEvidenceError("snapshot evidence failed canonical validation")

    snapshot = consumed.snapshot
    proof = consumed.proof
    if (
        type(consumed.answer) is not ClarificationAnswer
        or type(consumed.descriptor) is not ResumeDescriptor
        or type(consumed.provenance) is not ConfirmationProvenance
        or type(consumed.lease) is not ExecutionLease
    ):
        raise ConfirmationEvidenceError("consumed evidence contains unvalidated objects")
    if not isinstance(proof, ResumeProof):
        raise ConfirmationEvidenceError("resume proof is not a validated object")
    if (
        not isinstance(proof.decision_fingerprint, str)
        or re.fullmatch(_HEX64, proof.decision_fingerprint) is None
        or (
            proof.waived_warning is not None
            and not isinstance(proof.waived_warning, str)
        )
    ):
        raise ConfirmationEvidenceError("resume proof fields are malformed")
    if not resume_proof_is_sealed(proof):
        raise ConfirmationEvidenceError("resume proof is not sealed")
    if not resume_proof_matches(
        proof,
        store_id=store.store_id,
        session_id=snapshot.session_id,
        pending_id=snapshot.pending_id,
        epoch=snapshot.epoch,
        decision_fingerprint=snapshot.decision_fingerprint,
    ):
        raise ConfirmationEvidenceError("resume proof does not bind this snapshot")
    if proof.waived_warning != snapshot.provenance.warning:
        raise ConfirmationEvidenceError("proof waiver does not match provenance")
    lease = consumed.lease
    if (
        lease.store_id != proof.store_id
        or lease.session_id != proof.session_id
        or lease.pending_id != proof.pending_id
        or lease.epoch != proof.epoch
    ):
        raise ConfirmationEvidenceError("resume lease does not match the proof")

    if (
        consumed.session_id != snapshot.session_id
        or consumed.pending_id != snapshot.pending_id
        or consumed.epoch != snapshot.epoch
        or consumed.binding_id != snapshot.binding_id
        or consumed.original_query != snapshot.original_query
        or consumed.decision_fingerprint != snapshot.decision_fingerprint
        or consumed.provenance != snapshot.provenance
    ):
        raise ConfirmationEvidenceError("consumed evidence identity does not match")
    if not isinstance(consumed.decision, Mapping) or consumed.decision != _freeze_json(
        snapshot.decision
    ):
        raise ConfirmationEvidenceError("decision evidence does not match the snapshot")

    descriptor = consumed.descriptor
    answer = consumed.answer
    if (
        descriptor.session_id != snapshot.session_id
        or descriptor.pending_id != snapshot.pending_id
        or descriptor.original_query != snapshot.original_query
        or descriptor.binding_id != snapshot.binding_id
    ):
        raise ConfirmationEvidenceError("descriptor does not match the snapshot")
    if (
        answer.session_id != snapshot.session_id
        or answer.pending_id != snapshot.pending_id
        or answer.binding_id != snapshot.binding_id
    ):
        raise ConfirmationEvidenceError("answer does not match the snapshot")
    if answer.source == "quick_reply":
        if consumed.effective_query is not None or consumed.replacement_query:
            raise ConfirmationEvidenceError("quick reply cannot replace the query")
    elif answer.source == "free_text":
        if (
            consumed.effective_query != answer.value
            or not consumed.replacement_query
        ):
            raise ConfirmationEvidenceError("free-text replacement evidence is inconsistent")
    else:
        raise ConfirmationEvidenceError("answer source is not validated")

    try:
        current_epoch = store.session_epoch(snapshot.session_id)
    except ResumeTokenError as exc:
        raise ConfirmationEvidenceError("session identity is invalid") from exc
    if current_epoch != snapshot.epoch:
        raise ConfirmationEvidenceError("clarification evidence belongs to a stale epoch")
    return consumed


def _validate_p1(consumed: ConsumedClarification) -> str:
    decision = _load_decision(consumed.decision)
    provenance = consumed.provenance
    if provenance.eligibility is not ConfirmationEligibility.OPERATION_NEGATION:
        raise ConfirmationEligibilityError("P1 eligibility is required")
    if provenance.warning != CONFIRMABLE_OPERATION_NEGATION_WARNING:
        raise ConfirmationEligibilityError("P1 warning identity is not exact")
    if (
        provenance.orchestrator_reason is not None
        or provenance.rule_confidence is not None
        or provenance.threshold is not None
    ):
        raise ConfirmationEligibilityError("P1 provenance contains P2 evidence")
    if (
        decision.decision is not Decision.CLARIFY
        or decision.band is not ConfidenceBand.MEDIUM
        or decision.source is not ConfidenceSource.RULES
        or decision.model_prediction is not None
        or decision.conflicts
        or decision.clarification_kind is not ClarificationKind.CONFIRM_INTERPRETATION
    ):
        raise ConfirmationEligibilityError("P1 decision evidence is not confirmable")
    if decision.reasons != (_P1_REASON,):
        raise ConfirmationEligibilityError("P1 reason is not the exact orchestrator reason")
    if decision.result.warnings != (CONFIRMABLE_OPERATION_NEGATION_WARNING,):
        raise ConfirmationEligibilityError("P1 warning set is not exact")
    if (
        decision.clarification_options != _P1_OPTIONS
        or provenance.option_values != _P1_OPTION_VALUES
    ):
        raise ConfirmationEligibilityError("P1 clarification options are not exact")
    if not any(
        hmac.compare_digest(warning, CONFIRMABLE_OPERATION_NEGATION_WARNING)
        for warning in decision.result.warnings
    ):
        raise ConfirmationEligibilityError("P1 warning is absent from decision evidence")
    if (
        consumed.answer.source != "quick_reply"
        or consumed.answer.value != "confirm"
    ):
        raise ConfirmationEligibilityError("P1 confirmation option was not selected")
    return CONFIRMABLE_OPERATION_NEGATION_WARNING


def _validate_p2(consumed: ConsumedClarification) -> None:
    decision = _load_decision(consumed.decision)
    provenance = consumed.provenance
    if provenance.eligibility is not ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD:
        raise ConfirmationEligibilityError("P2 eligibility is required")
    if provenance.warning is not None or consumed.proof.waived_warning is not None:
        raise ConfirmationEligibilityError("P2 cannot carry a waiver warning")

    reason = provenance.orchestrator_reason
    if reason is None:
        raise ConfirmationEligibilityError("P2 reason is missing")
    match = _P2_REASON_RE.fullmatch(reason)
    if match is None:
        raise ConfirmationEligibilityError("P2 reason is not in the exact orchestrator form")
    parsed_confidence = Decimal(match.group(1))
    parsed_threshold = Decimal(match.group(2))
    if (
        parsed_confidence != _dec(provenance.rule_confidence)
        or parsed_threshold != _dec(provenance.threshold)
        or parsed_confidence >= parsed_threshold
    ):
        raise ConfirmationEligibilityError("P2 reason values do not match provenance")
    if decision.reasons != (reason,):
        raise ConfirmationEligibilityError("P2 reason is not the sole decision reason")
    if decision.confidence.intent != provenance.rule_confidence:
        raise ConfirmationEligibilityError("P2 decision score does not match provenance")

    if (
        decision.decision is not Decision.CLARIFY
        or decision.band is not ConfidenceBand.LOW
        or decision.source is not ConfidenceSource.RULES
        or decision.model_prediction is not None
        or decision.conflicts
        or decision.clarification_kind is not ClarificationKind.CONFIRM_INTERPRETATION
    ):
        raise ConfirmationEligibilityError("P2 decision evidence is not confirmable")
    if (
        decision.confidence.required_parameters != 1.0
        or decision.confidence.entity_resolution != 1.0
        or decision.confidence.schema_validity != 1.0
        or decision.confidence.ambiguity != 0.0
    ):
        raise ConfirmationEligibilityError("P2 decision has unresolved evidence")
    if any(
        warning.startswith(_NON_CONFIRMABLE_WARNING_PREFIXES)
        for warning in decision.result.warnings
    ):
        raise ConfirmationEligibilityError("P2 cannot waive a hard blocker")

    intent = decision.result.intent
    if intent not in _SUPPORTED_P2_INTENTS:
        raise ConfirmationEligibilityError("P2 intent is not confirmable")
    expected_options = (
        QuickReply(label=f"Use '{intent.value}'", value=intent.value),
        QuickReply(label="Rephrase the request", value="rephrase"),
    )
    if (
        decision.clarification_options != expected_options
        or provenance.option_values != _option_values(expected_options)
    ):
        raise ConfirmationEligibilityError("P2 clarification options are not exact")
    if (
        consumed.answer.source != "quick_reply"
        or consumed.answer.value != intent.value
    ):
        raise ConfirmationEligibilityError("P2 confirmation option was not selected")


class ConfirmationAuthority:
    """Issue confirmation authority from one bound resume store."""

    def __init__(self, store: ResumeStore) -> None:
        if not isinstance(store, ResumeStore):
            raise ConfirmationEvidenceError("confirmation requires a resume store")
        self._store = store

    def issue(self, consumed: ConsumedClarification) -> ConfirmedDecision:
        """Promote exact consumed evidence into a single-use confirmed decision."""

        evidence = _validate_consumed_evidence(consumed, self._store)
        eligibility = evidence.provenance.eligibility
        if eligibility is ConfirmationEligibility.OPERATION_NEGATION:
            expected_warning: str | None = _validate_p1(evidence)
            confirmation_reason = (
                "confirmed-operation-negation: exact warning waived after "
                "explicit confirmation"
            )
        elif eligibility is ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD:
            expected_warning = None
            _validate_p2(evidence)
            confirmation_reason = (
                "confirmed-rules-threshold: rules interpretation explicitly confirmed"
            )
        else:
            raise ConfirmationEligibilityError("clarification evidence is not confirmable")

        if evidence.proof.waived_warning != expected_warning:
            raise ConfirmationEvidenceError("proof waiver is inconsistent with eligibility")
        grant = _confidence._issue_confirmation_grant(
            evidence.proof,
            eligibility=eligibility,
        )
        if grant.waived_warning != expected_warning:
            raise ConfirmationEvidenceError("grant waiver is inconsistent with eligibility")

        confirmed = _confidence._issue_confirmed_decision(
            _load_decision(evidence.decision),
            grant=grant,
            expected_fingerprint=evidence.snapshot.decision_fingerprint,
        )
        promoted = _confidence._confirmed_decision_with_updates(
            confirmed,
            outcome=Decision.PROCEED,
            reasons=(*confirmed.reasons, confirmation_reason),
        )
        if _confidence._waived_confirmation_warning(promoted) != expected_warning:
            raise ConfirmationEvidenceError("confirmed decision failed authority validation")

        key = (
            grant.proof.store_id,
            grant.proof.session_id,
            grant.proof.pending_id,
            grant.decision_fingerprint,
        )
        with _LEDGER_LOCK:
            ledger = _LEDGER.get(self._store)
            if ledger is None:
                ledger = set()
                _LEDGER[self._store] = ledger
            if key in ledger:
                raise ConfirmationReplayError("confirmation evidence was already issued")
            ledger.add(key)
        return promoted


__all__ = [
    "ConfirmationAuthority",
    "ConfirmationError",
    "ConfirmationEligibilityError",
    "ConfirmationEvidenceError",
    "ConfirmationReplayError",
    "confirmation_eligibility",
]
