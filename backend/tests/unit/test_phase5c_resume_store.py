"""Checkpoint 2 unit tests for the in-memory resume store."""

from __future__ import annotations

import hashlib
import json
import logging
from types import MappingProxyType
from typing import Any

import pytest

from excel_assistant.enums import Decision
from excel_assistant.resume_store import (
    MAX_PENDING_ENTRIES_LIMIT,
    ResumeCapacityError,
    ResumeClockError,
    ResumeConflictError,
    ResumeConfigurationError,
    ResumeEpochError,
    ResumeSnapshotError,
    ResumeStore,
    ResumeTokenError,
)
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
    ConfirmationEligibility,
    ConfirmationProvenance,
    PendingClarificationSnapshot,
    resume_proof_is_sealed,
    resume_proof_matches,
)

pytestmark = pytest.mark.unit

_FINGERPRINT = "a" * 64


class FakeClock:
    def __init__(self, value: float = 100.0) -> None:
        self.value = value

    def __call__(self) -> float:
        return self.value

    def advance(self, seconds: float) -> None:
        self.value += seconds

    def rewind(self, seconds: float) -> None:
        self.value -= seconds


def _snapshot_payload(
    *,
    session_id: str = "lib-ab12",
    pending_id: str = "pc_01",
    epoch: int = 17,
    binding_id: str | None = "upload-7",
    query: str = "do not sum salary",
) -> dict[str, Any]:
    result = NLUResult(
        raw_query=query,
        intent=Intent.AGGREGATE,
        modifiers=ModifierSpec(
            negated=True,
            negation_scope=NegationScope.OPERATION,
        ),
        warnings=(CONFIRMABLE_OPERATION_NEGATION_WARNING,),
    )
    decision = ConfidenceDecision(
        raw_query=query,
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
    provenance = ConfirmationProvenance(
        eligibility=ConfirmationEligibility.OPERATION_NEGATION,
        warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        option_values=("confirm", "cancel"),
        config_fingerprint=_FINGERPRINT,
    )
    payload: dict[str, Any] = {
        "contract_version": 1,
        "session_id": session_id,
        "pending_id": pending_id,
        "epoch": epoch,
        "binding_id": binding_id,
        "original_query": query,
        "decision": decision.model_dump(mode="json"),
        "provenance": provenance.model_dump(mode="json"),
    }
    payload["decision_fingerprint"] = canonical_digest(payload, ensure_ascii=False)
    return payload


def _snapshot(**overrides: Any) -> PendingClarificationSnapshot:
    return PendingClarificationSnapshot.model_validate(_snapshot_payload(**overrides))


def _answer(
    descriptor: ResumeDescriptor,
    *,
    value: str = "confirm",
    source: str = "quick_reply",
) -> ClarificationAnswer:
    return ClarificationAnswer(
        session_id=descriptor.session_id,
        pending_id=descriptor.pending_id,
        token=descriptor.token,
        value=value,
        source=source,  # type: ignore[arg-type]
        binding_id=descriptor.binding_id,
    )


def _store(clock: FakeClock, *, ttl: float = 10.0, max_entries: int = 8) -> ResumeStore:
    return ResumeStore(
        store_id="store-1",
        ttl_seconds=ttl,
        max_entries=max_entries,
        clock=clock,
    )


def test_create_consume_success_and_single_use_lifecycle() -> None:
    clock = FakeClock()
    store = _store(clock)
    snapshot = _snapshot()
    descriptor = store.create(snapshot)

    assert descriptor.session_id == snapshot.session_id
    assert descriptor.pending_id == snapshot.pending_id
    assert descriptor.original_query == snapshot.original_query
    assert descriptor.kind is ClarificationKind.CONFIRM_INTERPRETATION
    assert descriptor.binding_id == snapshot.binding_id
    assert store.pending_count() == 1

    consumed = store.consume(_answer(descriptor))
    assert consumed.session_id == snapshot.session_id
    assert consumed.pending_id == snapshot.pending_id
    assert consumed.epoch == snapshot.epoch
    assert consumed.original_query == snapshot.original_query
    assert consumed.snapshot == snapshot
    assert consumed.decision_fingerprint == snapshot.decision_fingerprint
    assert consumed.provenance == snapshot.provenance
    assert consumed.lease.store_id == store.store_id
    assert resume_proof_is_sealed(consumed.proof)
    assert resume_proof_matches(
        consumed.proof,
        store_id=store.store_id,
        session_id=snapshot.session_id,
        pending_id=snapshot.pending_id,
        epoch=snapshot.epoch,
        decision_fingerprint=snapshot.decision_fingerprint,
    )
    assert consumed.proof.waived_warning == CONFIRMABLE_OPERATION_NEGATION_WARNING
    assert consumed.effective_query is None
    assert consumed.replacement_query is False
    assert store.pending_count() == 0

    with pytest.raises(ResumeTokenError):
        store.consume(_answer(descriptor))


def test_free_text_answer_is_marked_as_replacement_without_execution() -> None:
    store = _store(FakeClock())
    descriptor = store.create(_snapshot())
    answer = _answer(
        descriptor,
        value="sum salary by department",
        source="free_text",
    )
    consumed = store.consume(answer)
    assert consumed.effective_query == "sum salary by department"
    assert consumed.replacement_query is True
    assert consumed.answer is answer


def test_invalid_create_inputs_and_duplicate_pending_are_rejected() -> None:
    store = _store(FakeClock())
    snapshot = _snapshot()

    with pytest.raises(ResumeSnapshotError):
        store.create({"decision": {}})  # type: ignore[arg-type]
    with pytest.raises(ResumeSnapshotError):
        store.create(snapshot, allow_free_text=1)  # type: ignore[arg-type]

    descriptor = store.create(snapshot)
    with pytest.raises(ResumeConflictError):
        store.create(snapshot)
    assert store.pending_count() == 1
    assert store.consume(_answer(descriptor)).pending_id == snapshot.pending_id


@pytest.mark.parametrize(
    "mutation",
    [
        lambda payload: payload["decision"].__setitem__("decision", "bogus"),
        lambda payload: payload["decision"].__setitem__(
            "confidence", {"intent": float("nan")}
        ),
        lambda payload: payload.__setitem__("decision_fingerprint", "b" * 64),
        lambda payload: payload.__setitem__("original_query", "a different query"),
    ],
)
def test_create_rejects_malformed_snapshot_evidence(mutation: Any) -> None:
    store = _store(FakeClock())
    payload = json.loads(_snapshot().to_canonical_json())
    mutation(payload)
    payload["provenance"] = ConfirmationProvenance.model_validate(payload["provenance"])
    forged = PendingClarificationSnapshot.model_construct(**payload)
    with pytest.raises(ResumeSnapshotError):
        store.create(forged)
    assert store.pending_count() == 0


def test_token_digest_lookup_avoids_retaining_raw_token() -> None:
    store = _store(FakeClock())
    descriptor = store.create(_snapshot())
    expected_digest = hashlib.sha256(descriptor.token.encode("utf-8")).hexdigest()
    entry = next(iter(store._entries.values()))
    assert entry.token_digest == expected_digest
    assert descriptor.token not in repr(entry)
    assert descriptor.token not in repr(store.__dict__)


def test_tokens_are_structurally_strong_and_unique() -> None:
    store = _store(FakeClock(), max_entries=16)
    descriptors = [
        store.create(_snapshot(pending_id=f"pc_{index:02d}")) for index in range(16)
    ]
    tokens = [descriptor.token for descriptor in descriptors]
    assert len(set(tokens)) == 16
    assert all(len(token) >= 43 for token in tokens)
    assert all(
        character.isascii()
        and (
            character.isalnum() or character in {"-", "_"}
        )
        for token in tokens
        for character in token
    )
    assert not any(token in descriptor.pending_id for token, descriptor in zip(tokens, descriptors))


def test_token_errors_never_expose_token(caplog: pytest.LogCaptureFixture) -> None:
    store = _store(FakeClock())
    descriptor = store.create(_snapshot())
    bad_answer = _answer(descriptor).model_copy(update={"token": "definitely-wrong"})
    with caplog.at_level(logging.DEBUG):
        with pytest.raises(ResumeTokenError) as exc_info:
            store.consume(bad_answer)
    text = f"{exc_info.value};{exc_info.value.details};{caplog.text}"
    assert "definitely-wrong" not in text
    assert descriptor.token not in text


def test_token_is_valid_before_expiration_and_rejected_at_boundary() -> None:
    clock = FakeClock()
    store = _store(clock, ttl=10.0)
    before = store.create(_snapshot(pending_id="pc_before"))
    clock.advance(9.999)
    assert store.consume(_answer(before)).pending_id == "pc_before"

    at_boundary = store.create(_snapshot(pending_id="pc_boundary"))
    clock.advance(10.0)
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(at_boundary))

    after = store.create(_snapshot(pending_id="pc_after"))
    clock.advance(10.001)
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(after))
    assert store.pending_count() == 0


def test_expired_entries_are_reclaimed_and_capacity_recovers() -> None:
    clock = FakeClock()
    store = _store(clock, ttl=5.0, max_entries=1)
    first = store.create(_snapshot(pending_id="pc_01"))
    clock.advance(5.0)
    second = store.create(_snapshot(pending_id="pc_02"))
    assert store.consume(_answer(second)).pending_id == "pc_02"
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(first))

    third = store.create(_snapshot(pending_id="pc_03"))
    clock.advance(5.0)
    assert store.purge_expired() == 1
    assert store.pending_count() == 0
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(third))


def test_clock_rollback_cannot_resurrect_expired_entries() -> None:
    clock = FakeClock()
    store = _store(clock, ttl=10.0)
    descriptor = store.create(_snapshot())
    clock.advance(10.0)
    assert store.session_epoch("lib-ab12") == 17
    clock.rewind(1.0)
    with pytest.raises(ResumeClockError):
        store.pending_count()
    clock.advance(2.0)
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(descriptor))
    assert store.pending_count() == 0


def test_capacity_does_not_evict_valid_entries() -> None:
    store = _store(FakeClock(), max_entries=1)
    first = store.create(_snapshot(pending_id="pc_01"))
    with pytest.raises(ResumeCapacityError):
        store.create(_snapshot(pending_id="pc_02"))
    assert store.pending_count() == 1
    consumed = store.consume(_answer(first))
    assert consumed.pending_id == "pc_01"
    assert store.pending_count() == 0


def test_session_registry_is_bounded() -> None:
    store = _store(FakeClock(), max_entries=1)
    assert store.max_sessions == 4
    for index in range(store.max_sessions):
        store.invalidate_session(f"session-{index}")
    with pytest.raises(ResumeCapacityError):
        store.invalidate_session("session-extra")
    with pytest.raises(ResumeCapacityError):
        store.create(_snapshot(session_id="session-extra", pending_id="pc_01"))


@pytest.mark.parametrize("ttl", [0, -1, float("nan"), float("inf"), 86_401.0])
def test_invalid_ttl_configuration_is_rejected(ttl: float) -> None:
    with pytest.raises(ResumeConfigurationError):
        ResumeStore(ttl_seconds=ttl, clock=FakeClock())


@pytest.mark.parametrize(
    "max_entries", [0, -1, True, MAX_PENDING_ENTRIES_LIMIT + 1, 1.5]
)
def test_invalid_capacity_configuration_is_rejected(max_entries: Any) -> None:
    with pytest.raises(ResumeConfigurationError):
        ResumeStore(max_entries=max_entries, clock=FakeClock())


def test_invalid_clock_and_store_configuration_are_rejected() -> None:
    with pytest.raises(ResumeConfigurationError):
        ResumeStore(clock=None)  # type: ignore[arg-type]
    with pytest.raises(ResumeConfigurationError):
        ResumeStore(store_id="bad id", clock=FakeClock())


def test_session_invalidation_rejects_stale_tokens_and_isolates_sessions() -> None:
    store = _store(FakeClock())
    left = store.create(_snapshot(session_id="session-a", pending_id="pc_01"))
    right = store.create(_snapshot(session_id="session-b", pending_id="pc_01"))

    next_epoch = store.invalidate_session("session-a")
    assert next_epoch == 18
    assert store.session_epoch("session-a") == 18
    assert store.session_epoch("session-b") == 17
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(left))
    assert store.consume(_answer(right)).session_id == "session-b"


def test_creation_requires_the_current_epoch() -> None:
    store = _store(FakeClock())
    store.create(_snapshot(pending_id="pc_01"))
    new_epoch = store.invalidate_session("lib-ab12")
    with pytest.raises(ResumeEpochError):
        store.create(_snapshot(pending_id="pc_01", epoch=17))
    descriptor = store.create(_snapshot(pending_id="pc_01", epoch=new_epoch))
    assert store.consume(_answer(descriptor)).epoch == new_epoch


def test_stale_in_memory_epoch_is_rejected_during_consume() -> None:
    store = _store(FakeClock())
    descriptor = store.create(_snapshot())
    store._session_epochs["lib-ab12"] = 18
    with pytest.raises(ResumeEpochError):
        store.consume(_answer(descriptor))
    assert store.pending_count() == 0


def test_pending_invalidation_is_scoped_to_one_pending() -> None:
    store = _store(FakeClock())
    first = store.create(_snapshot(pending_id="pc_01"))
    second = store.create(_snapshot(pending_id="pc_02"))
    assert store.invalidate_pending("lib-ab12", "pc_01") is True
    assert store.invalidate_pending("lib-ab12", "pc_01") is False
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(first))
    assert store.consume(_answer(second)).pending_id == "pc_02"


def test_answer_identity_and_binding_mismatches_do_not_consume_the_token() -> None:
    store = _store(FakeClock())
    descriptor = store.create(_snapshot())
    good_answer = _answer(descriptor)
    with pytest.raises(ResumeTokenError):
        store.consume(good_answer.model_copy(update={"session_id": "other"}))
    with pytest.raises(ResumeTokenError):
        store.consume(good_answer.model_copy(update={"pending_id": "pc_99"}))
    with pytest.raises(ResumeTokenError):
        store.consume(good_answer.model_copy(update={"binding_id": "other"}))
    assert store.pending_count() == 1
    assert store.consume(good_answer).pending_id == descriptor.pending_id


def test_consumed_evidence_is_detached_and_read_only() -> None:
    store = _store(FakeClock())
    descriptor = store.create(_snapshot())
    consumed = store.consume(_answer(descriptor))
    assert isinstance(consumed.decision, MappingProxyType)
    assert consumed.decision["result"]["raw_query"] == "do not sum salary"
    with pytest.raises(TypeError):
        consumed.decision["injected"] = True  # type: ignore[index]
    consumed.snapshot.decision["raw_query"] = "mutated outside store"
    assert consumed.decision["raw_query"] == "do not sum salary"
    assert store.pending_count() == 0
    assert not store._entries


def test_store_does_not_expose_grant_or_plan_authority() -> None:
    import excel_assistant.resume_store as module

    for name in (
        "ConfirmationGrant",
        "_issue_confirmation_grant",
        "_issue_confirmed_decision",
        "ValidatedPlan",
    ):
        assert not hasattr(module, name), name
