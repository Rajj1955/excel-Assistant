"""Checkpoint 1 contract tests for Phase 5C clarification/resume."""

from __future__ import annotations

import json
from typing import Any

import pytest
from pydantic import ValidationError

from excel_assistant.enums import Decision
from excel_assistant.schemas.confidence import (
    ConfidenceBand,
    ConfidenceDecision,
    ConfidenceSource,
    _confirmation_fingerprint,
    _confirmation_grant_is_valid,
    _issue_confirmation_grant,
    _issue_confirmed_decision,
    _waived_confirmation_warning,
    ConfirmationGrant,
)
from excel_assistant.schemas.dialogue import (
    ClarificationAnswer,
    ClarificationKind,
    PendingClarification,
    QuickReply,
    ResumeDescriptor,
)
from excel_assistant.schemas.nlu import (
    ConfidenceReport,
    Intent,
    ModifierSpec,
    NLUResult,
    NegationScope,
)
from excel_assistant.schemas.plan import canonical_digest
from excel_assistant.schemas.resume import (
    CONFIRMABLE_OPERATION_NEGATION_WARNING,
    MAX_SNAPSHOT_BYTES,
    CommitReservation,
    ConfirmationEligibility,
    ConfirmationProvenance,
    PendingClarificationSnapshot,
    ResumeProof,
    _issue_commit_reservation,
    _issue_resume_proof,
    commit_reservation_is_sealed,
    resume_proof_is_sealed,
    resume_proof_matches,
)

pytestmark = pytest.mark.unit

_FINGERPRINT = "a" * 64


def _decision() -> ConfidenceDecision:
    result = NLUResult(
        raw_query="do not sum salary",
        intent=Intent.AGGREGATE,
        modifiers=ModifierSpec(
            negated=True,
            negation_scope=NegationScope.OPERATION,
        ),
        warnings=(CONFIRMABLE_OPERATION_NEGATION_WARNING,),
    )
    return ConfidenceDecision(
        raw_query="do not sum salary",
        result=result,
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
        reasons=("operation-negated: the requested operation is negated",),
        model_prediction=None,
        conflicts=(),
        clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
        clarification_options=(
            QuickReply(label="Yes, run it", value="confirm"),
            QuickReply(label="No, cancel", value="cancel"),
        ),
    )


def _provenance() -> ConfirmationProvenance:
    return ConfirmationProvenance(
        eligibility=ConfirmationEligibility.OPERATION_NEGATION,
        warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        option_values=("confirm", "cancel"),
        config_fingerprint=_FINGERPRINT,
    )


def _snapshot_payload(
    decision: ConfidenceDecision,
    provenance: ConfirmationProvenance,
) -> dict[str, object]:
    payload: dict[str, object] = {
        "contract_version": 1,
        "session_id": "lib-ab12",
        "pending_id": "pc_01",
        "epoch": 17,
        "binding_id": "upload-7",
        "original_query": decision.raw_query,
        "decision": decision.model_dump(mode="json"),
        "provenance": provenance.model_dump(mode="json"),
    }
    payload["decision_fingerprint"] = canonical_digest(
        payload, ensure_ascii=False
    )
    return payload


def _snapshot() -> PendingClarificationSnapshot:
    decision = _decision()
    return PendingClarificationSnapshot.model_validate(
        _snapshot_payload(decision, _provenance())
    )


def _set_path(payload: dict[str, Any], path: tuple[Any, ...], value: object) -> None:
    node: Any = payload
    for part in path[:-1]:
        node = node[part]
    node[path[-1]] = value


def test_clarification_answer_and_descriptor_validate_and_round_trip() -> None:
    descriptor = ResumeDescriptor(
        session_id="lib-ab12",
        pending_id="pc_01",
        token="opaque.token-1",
        original_query="do not sum salary",
        kind=ClarificationKind.CONFIRM_INTERPRETATION,
        binding_id="upload-7",
    )
    assert ResumeDescriptor.model_validate_json(
        descriptor.model_dump_json()
    ) == descriptor

    answer = ClarificationAnswer(
        session_id="lib-ab12",
        pending_id="pc_01",
        token="opaque.token-1",
        value="confirm",
        source="quick_reply",
        binding_id="upload-7",
    )
    assert ClarificationAnswer.model_validate_json(
        answer.model_dump_json()
    ) == answer


def test_answer_rejects_invalid_identity_and_source() -> None:
    with pytest.raises(ValidationError):
        ClarificationAnswer(
            session_id="bad session",
            pending_id="pc_01",
            token="t",
            value="confirm",
            source="quick_reply",
        )
    with pytest.raises(ValidationError):
        ClarificationAnswer(
            session_id="s-1",
            pending_id="pc_01",
            token="t",
            value="confirm",
            source="confirm",  # type: ignore[arg-type]
        )
    with pytest.raises(ValidationError):
        ClarificationAnswer(
            session_id="s-1",
            pending_id="pc_01",
            token="t",
            value="",
            source="quick_reply",
        )


def test_pending_clarification_defaults_allow_free_text() -> None:
    pending = PendingClarification(
        kind=ClarificationKind.REPHRASE,
        original_query="do something",
    )
    assert pending.allow_free_text is True


def test_provenance_is_strict_and_requires_exact_p1_warning() -> None:
    payload = _provenance().model_dump(mode="json")
    with pytest.raises(ValidationError):
        ConfirmationProvenance.model_validate({**payload, "extra": 1})
    with pytest.raises(ValidationError):
        ConfirmationProvenance.model_validate(
            {**payload, "warning": "operation-negated: other"}
        )

    none_provenance = ConfirmationProvenance(
        eligibility=ConfirmationEligibility.NONE,
        option_values=(),
        config_fingerprint=_FINGERPRINT,
    )
    assert none_provenance.warning is None


def test_snapshot_full_decision_round_trip_and_fingerprint() -> None:
    snapshot = _snapshot()
    assert snapshot.verify_fingerprint() is True
    assert PendingClarificationSnapshot.model_validate_json(
        snapshot.to_canonical_json()
    ) == snapshot
    assert PendingClarificationSnapshot.from_canonical_json(
        snapshot.to_canonical_json()
    ) == snapshot
    assert snapshot.decision["result"]["modifiers"]["negation_scope"] == "operation"


def test_snapshot_rejects_mutation_missing_version_extra_and_corruption() -> None:
    snapshot = _snapshot()
    payload = json.loads(snapshot.to_canonical_json())

    mutated = json.loads(json.dumps(payload))
    mutated["decision"]["raw_query"] = "different"
    with pytest.raises(ValidationError):
        PendingClarificationSnapshot.model_validate(mutated)

    wrong_version = json.loads(json.dumps(payload))
    wrong_version["contract_version"] = 2
    with pytest.raises(ValidationError):
        PendingClarificationSnapshot.model_validate(wrong_version)

    missing_field = json.loads(json.dumps(payload))
    missing_field["decision"].pop("conflicts")
    with pytest.raises(ValidationError):
        PendingClarificationSnapshot.model_validate(missing_field)

    extra_decision_field = json.loads(json.dumps(payload))
    extra_decision_field["decision"]["injected"] = True
    with pytest.raises(ValidationError):
        PendingClarificationSnapshot.model_validate(extra_decision_field)

    with pytest.raises(ValueError, match="strict JSON"):
        PendingClarificationSnapshot.from_canonical_json(
            '{"contract_version": NaN}'
        )


def test_snapshot_rejects_oversized_payload() -> None:
    oversized = json.dumps(
        {"decision": {"payload": "x" * (MAX_SNAPSHOT_BYTES + 1)}},
        allow_nan=False,
    )
    with pytest.raises(ValueError, match="maximum serialized size"):
        PendingClarificationSnapshot.from_canonical_json(oversized)


@pytest.mark.parametrize(
    ("path", "value"),
    [
        (("decision", "result", "intent"), "bogus"),
        (("decision", "confidence", "intent"), "high"),
        (("decision", "result", "modifiers", "negation_scope"), "bogus"),
        (("decision", "result", "warnings"), [1]),
        (
            ("decision", "clarification_options"),
            [{"label": "Yes", "value": "confirm", "injected": 1}],
        ),
        (("decision", "result", "injected"), True),
    ],
)
def test_snapshot_rejects_malformed_nested_decision_evidence(
    path: tuple[Any, ...], value: object
) -> None:
    payload = json.loads(_snapshot().to_canonical_json())
    _set_path(payload, path, value)
    with pytest.raises(ValidationError):
        PendingClarificationSnapshot.model_validate(payload)


@pytest.mark.parametrize("bad_value", [float("nan"), float("inf"), -float("inf")])
def test_snapshot_rejects_non_finite_nested_numbers(bad_value: float) -> None:
    payload = json.loads(_snapshot().to_canonical_json())
    payload["decision"]["confidence"]["intent"] = bad_value
    with pytest.raises(ValidationError):
        PendingClarificationSnapshot.model_validate(payload)


@pytest.mark.parametrize("token", ["NaN", "Infinity", "-Infinity"])
def test_snapshot_rejects_non_finite_json_constants(token: str) -> None:
    with pytest.raises(ValueError, match="strict JSON"):
        PendingClarificationSnapshot.from_canonical_json(
            '{"contract_version": ' + token + "}"
        )


def test_snapshot_rejects_top_level_extra_field() -> None:
    payload = json.loads(_snapshot().to_canonical_json())
    payload["injected"] = True
    with pytest.raises(ValidationError):
        PendingClarificationSnapshot.model_validate(payload)


@pytest.mark.parametrize(
    ("path", "value"),
    [
        (("session_id",), "lib-ab13"),
        (("pending_id",), "pc_02"),
        (("epoch",), 18),
        (("binding_id",), "upload-8"),
        (("original_query",), "do not sum salary now"),
        (("provenance", "option_values"), ["confirm", "cancel", "other"]),
        (("decision", "clarification_options", 0, "label"), "Yes, run it!"),
        (("decision", "confidence", "intent"), 0.71),
    ],
)
def test_fingerprint_changes_for_every_material_snapshot_field(
    path: tuple[Any, ...], value: object
) -> None:
    payload = json.loads(_snapshot().to_canonical_json())
    if path == ("original_query",):
        payload["original_query"] = value
        payload["decision"]["raw_query"] = value
        payload["decision"]["result"]["raw_query"] = value
    else:
        _set_path(payload, path, value)
    with pytest.raises(ValidationError, match="fingerprint"):
        PendingClarificationSnapshot.model_validate(payload)


def test_resume_proof_issuance_binding_and_forgery_rejection() -> None:
    snapshot = _snapshot()
    proof = _issue_resume_proof(
        store_id="store-1",
        session_id="lib-ab12",
        pending_id="pc_01",
        epoch=17,
        decision_fingerprint=snapshot.decision_fingerprint,
        waived_warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
    )
    assert resume_proof_is_sealed(proof)
    assert resume_proof_matches(
        proof,
        store_id="store-1",
        session_id="lib-ab12",
        pending_id="pc_01",
        epoch=17,
        decision_fingerprint=snapshot.decision_fingerprint,
    )
    assert not resume_proof_matches(
        proof,
        store_id="store-2",
        session_id="lib-ab12",
        pending_id="pc_01",
        epoch=17,
        decision_fingerprint=snapshot.decision_fingerprint,
    )

    forged = ResumeProof(
        store_id="store-1",
        session_id="lib-ab12",
        pending_id="pc_01",
        epoch=17,
        decision_fingerprint=snapshot.decision_fingerprint,
        waived_warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        _proof=object(),
    )
    assert not resume_proof_is_sealed(forged)

    with pytest.raises(ValueError):
        _issue_resume_proof(
            store_id="store-1",
            session_id="lib-ab12",
            pending_id="pc_01",
            epoch=17,
            decision_fingerprint=snapshot.decision_fingerprint,
            waived_warning="operation-negated: other",
        )


def test_commit_reservation_is_sealed() -> None:
    reservation = _issue_commit_reservation(
        store_id="store-1",
        session_id="lib-ab12",
        epoch=17,
        reservation_id="res-1",
        deadline_mono=100.0,
    )
    assert commit_reservation_is_sealed(reservation)

    forged = CommitReservation(
        store_id="store-1",
        session_id="lib-ab12",
        epoch=17,
        reservation_id="res-1",
        deadline_mono=100.0,
        _proof=object(),
    )
    assert not commit_reservation_is_sealed(forged)


def test_confirmation_grant_and_confirmed_decision_boundaries() -> None:
    decision = _decision()
    snapshot = _snapshot()
    proof = _issue_resume_proof(
        store_id="store-1",
        session_id="lib-ab12",
        pending_id="pc_01",
        epoch=17,
        decision_fingerprint=snapshot.decision_fingerprint,
        waived_warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
    )
    grant = _issue_confirmation_grant(
        proof,
        eligibility=ConfirmationEligibility.OPERATION_NEGATION,
    )
    assert grant.waived_warning == proof.waived_warning
    confirmed = _issue_confirmed_decision(
        decision,
        grant=grant,
        expected_fingerprint=snapshot.decision_fingerprint,
    )
    assert _waived_confirmation_warning(confirmed) == (
        CONFIRMABLE_OPERATION_NEGATION_WARNING
    )
    assert _waived_confirmation_warning(decision) is None

    assert _confirmation_fingerprint(decision) == _confirmation_fingerprint(
        _round_trip_decision(decision)
    )

    forged = ConfirmationGrant(
        proof=proof,
        eligibility=ConfirmationEligibility.OPERATION_NEGATION,
        waived_warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        decision_fingerprint=snapshot.decision_fingerprint,
        _grant=object(),
    )
    with pytest.raises(ValueError):
        _issue_confirmed_decision(
            decision,
            grant=forged,
            expected_fingerprint=snapshot.decision_fingerprint,
        )


@pytest.mark.parametrize(
    ("proof_warning", "eligibility", "expected_valid"),
    [
        (
            CONFIRMABLE_OPERATION_NEGATION_WARNING,
            ConfirmationEligibility.OPERATION_NEGATION,
            True,
        ),
        (
            CONFIRMABLE_OPERATION_NEGATION_WARNING,
            ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD,
            False,
        ),
        (CONFIRMABLE_OPERATION_NEGATION_WARNING, ConfirmationEligibility.NONE, False),
        (None, ConfirmationEligibility.OPERATION_NEGATION, False),
        (None, ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD, True),
        (None, ConfirmationEligibility.NONE, True),
    ],
)
def test_confirmation_grant_waiver_is_bound_to_sealed_proof(
    proof_warning: str | None,
    eligibility: ConfirmationEligibility,
    expected_valid: bool,
) -> None:
    snapshot = _snapshot()
    proof = _issue_resume_proof(
        store_id="store-1",
        session_id="lib-ab12",
        pending_id="pc_01",
        epoch=17,
        decision_fingerprint=snapshot.decision_fingerprint,
        waived_warning=proof_warning,
    )
    if expected_valid:
        grant = _issue_confirmation_grant(proof, eligibility=eligibility)
        assert _confirmation_grant_is_valid(grant)
        assert grant.waived_warning == proof.waived_warning
    else:
        with pytest.raises(ValueError):
            _issue_confirmation_grant(proof, eligibility=eligibility)


@pytest.mark.parametrize(
    ("proof_warning", "grant_waiver"),
    [
        (CONFIRMABLE_OPERATION_NEGATION_WARNING, None),
        (None, CONFIRMABLE_OPERATION_NEGATION_WARNING),
    ],
)
def test_confirmation_grant_rejects_waiver_mismatch_with_valid_proof(
    proof_warning: str | None, grant_waiver: str | None
) -> None:
    snapshot = _snapshot()
    proof = _issue_resume_proof(
        store_id="store-1",
        session_id="lib-ab12",
        pending_id="pc_01",
        epoch=17,
        decision_fingerprint=snapshot.decision_fingerprint,
        waived_warning=proof_warning,
    )
    mismatched = ConfirmationGrant(
        proof=proof,
        eligibility=ConfirmationEligibility.OPERATION_NEGATION,
        waived_warning=grant_waiver,
        decision_fingerprint=snapshot.decision_fingerprint,
    )
    assert not _confirmation_grant_is_valid(mismatched)
    with pytest.raises(ValueError):
        _issue_confirmed_decision(
            _decision(),
            grant=mismatched,
            expected_fingerprint=snapshot.decision_fingerprint,
        )


def _round_trip_decision(decision: ConfidenceDecision) -> ConfidenceDecision:
    return ConfidenceDecision.model_validate(decision.model_dump(mode="json"))
