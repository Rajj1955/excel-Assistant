"""Checkpoint 3 unit tests for confirmation eligibility and issuance."""

from __future__ import annotations

from dataclasses import replace
from typing import Any

import pytest

from excel_assistant.enums import Decision
from excel_assistant.pipeline_session import (
    ConfirmationAuthority,
    ConfirmationEligibilityError,
    ConfirmationEvidenceError,
    ConfirmationReplayError,
    confirmation_eligibility,
)
from excel_assistant.resume_store import ResumeStore
from excel_assistant.schemas.confidence import (
    ConfirmedDecision,
    ConfidenceBand,
    ConfidenceDecision,
    ConfidenceSource,
    _waived_confirmation_warning,
)
from excel_assistant.schemas.dialogue import (
    ClarificationAnswer,
    ClarificationKind,
    QuickReply,
)
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ConfidenceReport,
    Intent,
    NLUResult,
)
from excel_assistant.schemas.plan import canonical_digest
from excel_assistant.schemas.resume import (
    CONFIRMABLE_OPERATION_NEGATION_WARNING,
    ConfirmationEligibility,
    ConfirmationProvenance,
    ConsumedClarification,
    ExecutionLease,
    PendingClarificationSnapshot,
    ResumeProof,
)
from tests.planning_helpers import make_entity

pytestmark = pytest.mark.unit

_FINGERPRINT = "a" * 64
_P2_REASON = "rules-weaker-than-threshold: confidence 0.65 < 0.70"


class FakeClock:
    def __init__(self, value: float = 100.0) -> None:
        self.value = value

    def __call__(self) -> float:
        return self.value


def _p1_decision(*, warnings: tuple[str, ...] | None = None) -> ConfidenceDecision:
    return ConfidenceDecision(
        raw_query="do not sum salary",
        result=NLUResult(
            raw_query="do not sum salary",
            intent=Intent.AGGREGATE,
            aggregate_function=AggregateFunction.SUM,
            entities=(make_entity("salary"),),
            warnings=(
                (CONFIRMABLE_OPERATION_NEGATION_WARNING,)
                if warnings is None
                else warnings
            ),
        ),
        confidence=ConfidenceReport(
            intent=0.70,
            entity_resolution=0.0,
            schema_validity=1.0,
            required_parameters=0.0,
            ambiguity=0.0,
        ),
        decision=Decision.CLARIFY,
        band=ConfidenceBand.MEDIUM,
        source=ConfidenceSource.RULES,
        reasons=(
            "operation-negated: the requested operation is negated and "
            "must not be executed without explicit confirmation",
        ),
        model_prediction=None,
        conflicts=(),
        clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
        clarification_options=(
            QuickReply(label="Yes, run it", value="confirm"),
            QuickReply(label="No, cancel", value="cancel"),
        ),
    )


def _p1_provenance() -> ConfirmationProvenance:
    return ConfirmationProvenance(
        eligibility=ConfirmationEligibility.OPERATION_NEGATION,
        warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        option_values=("confirm", "cancel"),
        config_fingerprint=_FINGERPRINT,
    )


def _p2_decision(
    *,
    reason: str = _P2_REASON,
    reasons: tuple[str, ...] | None = None,
    warnings: tuple[str, ...] = (),
    options: tuple[QuickReply, ...] | None = None,
) -> ConfidenceDecision:
    return ConfidenceDecision(
        raw_query="sum salary",
        result=NLUResult(
            raw_query="sum salary",
            intent=Intent.AGGREGATE,
            aggregate_function=AggregateFunction.SUM,
            entities=(make_entity("salary"),),
            warnings=warnings,
        ),
        confidence=ConfidenceReport(
            intent=0.65,
            entity_resolution=1.0,
            schema_validity=1.0,
            required_parameters=1.0,
            ambiguity=0.0,
        ),
        decision=Decision.CLARIFY,
        band=ConfidenceBand.LOW,
        source=ConfidenceSource.RULES,
        reasons=(reason,) if reasons is None else reasons,
        model_prediction=None,
        conflicts=(),
        clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
        clarification_options=(
            options
            if options is not None
            else (
                QuickReply(label="Use 'aggregate'", value="aggregate"),
                QuickReply(label="Rephrase the request", value="rephrase"),
            )
        ),
    )


def _p2_provenance(
    *,
    reason: str = _P2_REASON,
    rule_confidence: float = 0.65,
    threshold: float = 0.70,
    option_values: tuple[str, ...] = ("aggregate", "rephrase"),
    warning: str | None = None,
) -> ConfirmationProvenance:
    return ConfirmationProvenance(
        eligibility=ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD,
        orchestrator_reason=reason,
        warning=warning,
        option_values=option_values,
        config_fingerprint=_FINGERPRINT,
        rule_confidence=rule_confidence,
        threshold=threshold,
    )


def _payload(
    decision: ConfidenceDecision,
    provenance: ConfirmationProvenance,
    *,
    session_id: str = "lib-ab12",
    pending_id: str = "pc_01",
    epoch: int = 17,
    binding_id: str | None = "upload-7",
) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "contract_version": 1,
        "session_id": session_id,
        "pending_id": pending_id,
        "epoch": epoch,
        "binding_id": binding_id,
        "original_query": decision.raw_query,
        "decision": decision.model_dump(mode="json"),
        "provenance": provenance.model_dump(mode="json"),
    }
    payload["decision_fingerprint"] = canonical_digest(payload, ensure_ascii=False)
    return payload


def _snapshot(
    decision: ConfidenceDecision,
    provenance: ConfirmationProvenance,
    **identity: Any,
) -> PendingClarificationSnapshot:
    return PendingClarificationSnapshot.model_validate(
        _payload(decision, provenance, **identity)
    )


def _consume(
    snapshot: PendingClarificationSnapshot,
    *,
    value: str,
    store: ResumeStore | None = None,
    clock: FakeClock | None = None,
) -> tuple[ResumeStore, ConsumedClarification]:
    if store is None:
        store = ResumeStore(
            store_id="store-1",
            ttl_seconds=10.0,
            max_entries=8,
            clock=clock or FakeClock(),
        )
    descriptor = store.create(snapshot)
    answer = ClarificationAnswer(
        session_id=descriptor.session_id,
        pending_id=descriptor.pending_id,
        token=descriptor.token,
        value=value,
        source="quick_reply",
        binding_id=descriptor.binding_id,
    )
    return store, store.consume(answer)


def _p1_consumed() -> tuple[ResumeStore, ConsumedClarification]:
    return _consume(_snapshot(_p1_decision(), _p1_provenance()), value="confirm")


def _p2_consumed() -> tuple[ResumeStore, ConsumedClarification]:
    return _consume(_snapshot(_p2_decision(), _p2_provenance()), value="aggregate")


def test_valid_p1_confirmation_is_issued_and_waives_exact_warning() -> None:
    store, consumed = _p1_consumed()
    confirmed = ConfirmationAuthority(store).issue(consumed)

    assert confirmed.decision is Decision.PROCEED
    assert _waived_confirmation_warning(confirmed) == (
        CONFIRMABLE_OPERATION_NEGATION_WARNING
    )
    assert store.pending_count() == 0
    assert store.session_epoch("lib-ab12") == 17


def test_valid_p2_confirmation_is_issued_without_warning_waiver() -> None:
    store, consumed = _p2_consumed()
    confirmed = ConfirmationAuthority(store).issue(consumed)

    assert confirmed.decision is Decision.PROCEED
    assert confirmed.band is ConfidenceBand.LOW
    assert _waived_confirmation_warning(confirmed) is None


def test_confirmation_eligibility_classifies_without_granting_authority() -> None:
    _, p1 = _p1_consumed()
    _, p2 = _p2_consumed()

    assert confirmation_eligibility(p1) is ConfirmationEligibility.OPERATION_NEGATION
    assert (
        confirmation_eligibility(p2)
        is ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD
    )
    assert _waived_confirmation_warning(p1.proof) is None  # type: ignore[arg-type]


def test_none_eligibility_is_rejected() -> None:
    provenance = ConfirmationProvenance(
        eligibility=ConfirmationEligibility.NONE,
        config_fingerprint=_FINGERPRINT,
    )
    snapshot = _snapshot(_p1_decision(), provenance)
    store, consumed = _consume(snapshot, value="confirm")

    assert confirmation_eligibility(consumed) is ConfirmationEligibility.NONE
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_p1_rejects_p2_style_answer_and_extra_provenance() -> None:
    store, consumed = _consume(_snapshot(_p1_decision(), _p1_provenance()), value="cancel")
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)

    extra = _p1_provenance().model_copy(update={"threshold": 0.70})
    store, consumed = _consume(_snapshot(_p1_decision(), extra), value="confirm")
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_p2_rejects_p1_warning_and_answer() -> None:
    store, consumed = _consume(
        _snapshot(_p2_decision(), _p2_provenance(warning=CONFIRMABLE_OPERATION_NEGATION_WARNING)),
        value="aggregate",
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)

    store, consumed = _consume(_snapshot(_p2_decision(), _p2_provenance()), value="confirm")
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


@pytest.mark.parametrize(
    "reason",
    [
        "rules-weaker-than-threshold: confidence 0.65 < 0.7",
        "rules-weaker-than-threshold: confidence 0.65<0.70",
        "rules-weaker-than-threshold: confidence 0.65  <  0.70",
        "RULES-WEAKER-THAN-THRESHOLD: confidence 0.65 < 0.70",
        "confidence 0.65 < 0.70",
        "rules-weaker-than-threshold: confidence 0.65 < 0.70 extra",
    ],
)
def test_p2_reason_requires_exact_form(reason: str) -> None:
    store, consumed = _consume(
        _snapshot(_p2_decision(reason=reason), _p2_provenance(reason=reason)),
        value="aggregate",
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


@pytest.mark.parametrize(
    ("rule_confidence", "threshold"),
    [(0.66, 0.70), (0.65, 0.71), (0.70, 0.65), (0.65, 0.65)],
)
def test_p2_reason_values_must_match_provenance(
    rule_confidence: float, threshold: float
) -> None:
    store, consumed = _consume(
        _snapshot(
            _p2_decision(),
            _p2_provenance(rule_confidence=rule_confidence, threshold=threshold),
        ),
        value="aggregate",
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_p2_reason_must_be_the_sole_decision_reason() -> None:
    store, consumed = _consume(
        _snapshot(
            _p2_decision(reasons=(_P2_REASON, "extra")),
            _p2_provenance(),
        ),
        value="aggregate",
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_option_identity_mismatch_is_rejected() -> None:
    bad_options = (
        QuickReply(label="Yes", value="confirm"),
        QuickReply(label="No, cancel", value="cancel"),
    )
    store, consumed = _consume(
        _snapshot(
            _p1_decision().model_copy(update={"clarification_options": bad_options}),
            _p1_provenance(),
        ),
        value="confirm",
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)

    extra_values = _p1_provenance().model_copy(
        update={"option_values": ("confirm", "cancel", "other")}
    )
    store, consumed = _consume(
        _snapshot(_p1_decision(), extra_values), value="confirm"
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)

    bad_p2_options = (
        QuickReply(label="Use 'aggregate'", value="aggregate"),
        QuickReply(label="Try again", value="rephrase"),
    )
    store, consumed = _consume(
        _snapshot(_p2_decision(options=bad_p2_options), _p2_provenance()),
        value="aggregate",
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_warning_identity_mismatch_is_rejected() -> None:
    decision = _p1_decision(
        warnings=("operation-negated: not the exact warning",)
    )
    store, consumed = _consume(_snapshot(decision, _p1_provenance()), value="confirm")

    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_p1_rejects_additional_hard_blocker_warning() -> None:
    decision = _p1_decision(
        warnings=(
            CONFIRMABLE_OPERATION_NEGATION_WARNING,
            "unsupported-aggregate: no approved aggregate was requested",
        )
    )
    store, consumed = _consume(_snapshot(decision, _p1_provenance()), value="confirm")

    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_p1_rejects_non_exact_reason() -> None:
    decision = _p1_decision().model_copy(
        update={"reasons": ("operation-negated: approximate",)}
    )
    store, consumed = _consume(_snapshot(decision, _p1_provenance()), value="confirm")

    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_fingerprint_mismatch_rejects_confirmation() -> None:
    store, consumed = _p1_consumed()
    tampered = replace(consumed, decision_fingerprint="b" * 64)
    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(store).issue(tampered)


def test_lease_identity_mismatch_is_rejected() -> None:
    store, consumed = _p1_consumed()
    tampered = replace(
        consumed,
        lease=ExecutionLease(
            store_id=consumed.lease.store_id,
            session_id=consumed.lease.session_id,
            pending_id="pc_02",
            epoch=consumed.lease.epoch,
        ),
    )
    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(store).issue(tampered)


def test_modified_snapshot_evidence_is_rejected() -> None:
    store, consumed = _p1_consumed()
    modified_snapshot = consumed.snapshot.model_copy(
        update={"original_query": "do not sum salary now"}
    )
    tampered = replace(consumed, snapshot=modified_snapshot)
    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(store).issue(tampered)


def test_stale_snapshot_after_epoch_change_is_rejected() -> None:
    store, consumed = _p1_consumed()
    new_epoch = store.invalidate_session("lib-ab12")
    _consume(_snapshot(_p1_decision(), _p1_provenance(), epoch=new_epoch), value="confirm", store=store)

    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(store).issue(consumed)


def test_confirmed_decision_serialization_drops_private_authority() -> None:
    store, consumed = _p1_consumed()
    confirmed = ConfirmationAuthority(store).issue(consumed)
    payload = confirmed.model_dump(mode="json")

    assert not any("confirmation" in key for key in payload)
    restored = ConfirmedDecision.model_validate(payload)
    assert _waived_confirmation_warning(restored) is None


def test_manually_constructed_confirmed_decision_has_no_waiver() -> None:
    manual = ConfirmedDecision.model_validate(_p1_decision().model_dump(mode="json"))
    object.__setattr__(manual, "_confirmation_grant", object())
    assert _waived_confirmation_warning(manual) is None


def test_forged_proof_is_rejected() -> None:
    store, consumed = _p1_consumed()
    forged_proof = ResumeProof(
        store_id="store-1",
        session_id="lib-ab12",
        pending_id="pc_01",
        epoch=17,
        decision_fingerprint=consumed.decision_fingerprint,
        waived_warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        _proof=object(),
    )
    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(store).issue(replace(consumed, proof=forged_proof))


def test_malformed_proof_fields_are_rejected() -> None:
    store, consumed = _p1_consumed()
    malformed = ResumeProof(
        store_id="store-1",
        session_id="lib-ab12",
        pending_id="pc_01",
        epoch=17,
        decision_fingerprint=object(),  # type: ignore[arg-type]
        waived_warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
    )
    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(store).issue(replace(consumed, proof=malformed))


def test_forged_grant_is_rejected_by_waiver_check() -> None:
    store, consumed = _p1_consumed()
    confirmed = ConfirmationAuthority(store).issue(consumed)
    grant = confirmed._confirmation_grant
    assert grant is not None
    object.__setattr__(grant, "_grant", object())
    assert _waived_confirmation_warning(confirmed) is None


def test_malformed_grant_fingerprint_is_rejected_by_waiver_check() -> None:
    store, consumed = _p1_consumed()
    confirmed = ConfirmationAuthority(store).issue(consumed)
    grant = confirmed._confirmation_grant
    assert grant is not None
    object.__setattr__(grant, "decision_fingerprint", object())
    assert _waived_confirmation_warning(confirmed) is None


def test_confirmation_replay_is_rejected() -> None:
    store, consumed = _p1_consumed()
    authority = ConfirmationAuthority(store)
    authority.issue(consumed)
    with pytest.raises(ConfirmationReplayError):
        authority.issue(consumed)
    with pytest.raises(ConfirmationReplayError):
        ConfirmationAuthority(store).issue(consumed)


def test_cross_pending_reuse_is_rejected() -> None:
    store, consumed = _p1_consumed()
    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(store).issue(replace(consumed, pending_id="pc_02"))


def test_cross_session_reuse_is_rejected() -> None:
    store, consumed = _p1_consumed()
    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(store).issue(replace(consumed, session_id="other"))

    other_store = ResumeStore(store_id="store-2", clock=FakeClock())
    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(other_store).issue(consumed)


def test_epoch_mismatch_after_invalidation_is_rejected() -> None:
    store, consumed = _p1_consumed()
    store.invalidate_session("lib-ab12")
    with pytest.raises(ConfirmationEvidenceError):
        ConfirmationAuthority(store).issue(consumed)


def test_stale_fingerprint_private_binding_is_rejected() -> None:
    store, consumed = _p1_consumed()
    confirmed = ConfirmationAuthority(store).issue(consumed)
    object.__setattr__(confirmed, "_confirmation_source_fingerprint", "c" * 64)
    assert _waived_confirmation_warning(confirmed) is None


def test_stale_decision_fingerprint_private_binding_is_rejected() -> None:
    store, consumed = _p1_consumed()
    confirmed = ConfirmationAuthority(store).issue(consumed)
    object.__setattr__(confirmed, "_confirmation_decision_fingerprint", "d" * 64)
    assert _waived_confirmation_warning(confirmed) is None


def test_post_issuance_decision_mutation_invalidates_waiver() -> None:
    store, consumed = _p1_consumed()
    confirmed = ConfirmationAuthority(store).issue(consumed)
    mutated = confirmed.model_copy(
        update={
            "result": confirmed.result.model_copy(
                update={"warnings": ("operation-negated: not the exact warning",)}
            )
        }
    )
    assert _waived_confirmation_warning(mutated) is None


def test_p2_cannot_promote_hard_blocker_warning() -> None:
    store, consumed = _consume(
        _snapshot(_p2_decision(warnings=("unsupported-aggregate:",)), _p2_provenance()),
        value="aggregate",
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_p1_requires_exact_clarification_kind() -> None:
    decision = _p1_decision().model_copy(
        update={"clarification_kind": ClarificationKind.REPHRASE}
    )
    store, consumed = _consume(_snapshot(decision, _p1_provenance()), value="confirm")
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)
