"""Checkpoint 2 concurrency integration tests for the resume store."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from threading import Barrier
from typing import Any

import pytest

from excel_assistant.enums import Decision
from excel_assistant.resume_store import ResumeCapacityError, ResumeStore, ResumeTokenError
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
)

pytestmark = pytest.mark.integration

_FINGERPRINT = "a" * 64


class FakeClock:
    def __init__(self, value: float = 100.0) -> None:
        self.value = value

    def __call__(self) -> float:
        return self.value


def _snapshot(pending_id: str) -> PendingClarificationSnapshot:
    query = "do not sum salary"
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
        "session_id": "lib-ab12",
        "pending_id": pending_id,
        "epoch": 17,
        "binding_id": "upload-7",
        "original_query": query,
        "decision": decision.model_dump(mode="json"),
        "provenance": provenance.model_dump(mode="json"),
    }
    payload["decision_fingerprint"] = canonical_digest(payload, ensure_ascii=False)
    return PendingClarificationSnapshot.model_validate(payload)


def _answer(descriptor: ResumeDescriptor) -> ClarificationAnswer:
    return ClarificationAnswer(
        session_id=descriptor.session_id,
        pending_id=descriptor.pending_id,
        token=descriptor.token,
        value="confirm",
        source="quick_reply",
        binding_id=descriptor.binding_id,
    )


def test_concurrent_consumption_has_exactly_one_winner() -> None:
    store = ResumeStore(
        store_id="store-1",
        ttl_seconds=10.0,
        max_entries=1,
        clock=FakeClock(),
    )
    descriptor = store.create(_snapshot("pc_01"))
    answer = _answer(descriptor)
    barrier = Barrier(12)

    def redeem(_: int) -> tuple[bool, BaseException | None]:
        barrier.wait()
        try:
            store.consume(answer)
        except ResumeTokenError as exc:
            return False, exc
        return True, None

    with ThreadPoolExecutor(max_workers=12) as pool:
        results = list(pool.map(redeem, range(12)))

    winners = [result for result in results if result[0]]
    losers = [result for result in results if not result[0]]
    assert len(winners) == 1
    assert len(losers) == 11
    assert all(isinstance(error, ResumeTokenError) for _, error in losers)
    assert store.pending_count() == 0


def test_concurrent_insertion_at_capacity_never_evicts_valid_entries() -> None:
    store = ResumeStore(
        store_id="store-1",
        ttl_seconds=10.0,
        max_entries=4,
        clock=FakeClock(),
    )
    snapshots = [_snapshot(f"pc_{index:02d}") for index in range(16)]
    barrier = Barrier(len(snapshots))

    def insert(snapshot: PendingClarificationSnapshot) -> tuple[bool, BaseException | None]:
        barrier.wait()
        try:
            store.create(snapshot)
        except ResumeCapacityError as exc:
            return False, exc
        return True, None

    with ThreadPoolExecutor(max_workers=len(snapshots)) as pool:
        results = list(pool.map(insert, snapshots))

    winners = [result for result in results if result[0]]
    losers = [result for result in results if not result[0]]
    assert len(winners) == 4
    assert len(losers) == 12
    assert all(isinstance(error, ResumeCapacityError) for _, error in losers)
    assert store.pending_count() == 4


def test_concurrent_consumption_at_exact_expiration_has_no_winner() -> None:
    clock = FakeClock()
    store = ResumeStore(
        store_id="store-1",
        ttl_seconds=5.0,
        max_entries=1,
        clock=clock,
    )
    descriptor = store.create(_snapshot("pc_01"))
    answer = _answer(descriptor)
    clock.value = 105.0
    barrier = Barrier(8)

    def redeem(_: int) -> tuple[bool, BaseException | None]:
        barrier.wait()
        try:
            store.consume(answer)
        except ResumeTokenError as exc:
            return False, exc
        return True, None

    with ThreadPoolExecutor(max_workers=8) as pool:
        results = list(pool.map(redeem, range(8)))

    assert not any(result[0] for result in results)
    assert all(isinstance(error, ResumeTokenError) for _, error in results)
    assert store.pending_count() == 0
