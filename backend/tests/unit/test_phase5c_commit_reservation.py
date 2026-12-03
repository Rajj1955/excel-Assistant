"""Checkpoint 4 unit tests for private commit reservations."""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path

import pytest

from excel_assistant.commit_authority import CommitAuthority
from excel_assistant.errors import ExecutionError
from excel_assistant.pipeline_session import ConfirmationAuthority
from excel_assistant.resume_store import ResumeStore
from excel_assistant.schemas.confidence import ConfirmedDecision
from excel_assistant.schemas.resume import (
    CommitReservation,
    ConsumedClarification,
    commit_reservation_is_sealed,
)
from tests.unit.test_phase5c_confirmation_authority import (
    FakeClock,
    _consume,
    _p1_decision,
    _p1_provenance,
    _snapshot,
)

pytestmark = pytest.mark.unit

_WORKBOOK_HASH = "b" * 64
_PLAN_HASH = "c" * 64


def _workbook_id(workbook_hash: str = _WORKBOOK_HASH) -> str:
    return f"wb_{workbook_hash[:32]}"


def _evidence(
    *,
    clock: FakeClock | None = None,
    store: ResumeStore | None = None,
    session_id: str = "lib-ab12",
    pending_id: str = "pc_01",
) -> tuple[ResumeStore, ConsumedClarification, ConfirmedDecision]:
    clock = clock or FakeClock()
    if store is None:
        store = ResumeStore(
            store_id="store-1",
            ttl_seconds=10.0,
            max_entries=8,
            clock=clock,
        )
    snapshot = _snapshot(
        _p1_decision(),
        _p1_provenance(),
        session_id=session_id,
        pending_id=pending_id,
    )
    _, consumed = _consume(snapshot, value="confirm", store=store, clock=clock)
    confirmed = ConfirmationAuthority(store).issue(consumed)
    return store, consumed, confirmed


def _authority_and_authorizer(
    tmp_path: Path,
    *,
    clock: FakeClock | None = None,
    store: ResumeStore | None = None,
) -> tuple[
    ResumeStore,
    CommitAuthority,
    object,
    ConsumedClarification,
    ConfirmedDecision,
]:
    clock = clock or FakeClock()
    store, consumed, confirmed = _evidence(clock=clock, store=store)
    authority = CommitAuthority(store, clock=clock, ttl_seconds=10.0)
    authorizer = authority.reserve(
        consumed=consumed,
        confirmed=confirmed,
        workbook_hash=_WORKBOOK_HASH,
        workbook_id=_workbook_id(),
        plan_hash=_PLAN_HASH,
        output_path=tmp_path / "book_assistant.xlsx",
    )
    return store, authority, authorizer, consumed, confirmed


def test_reservation_authority_is_opaque_and_single_use(tmp_path: Path) -> None:
    _, authority, authorizer, _, _ = _authority_and_authorizer(tmp_path)

    assert "reservation" not in repr(authorizer).lower()
    assert not hasattr(authorizer, "__dict__")
    assert authority.active_reservation_count() == 1

    authorizer.validate("pre_backup")
    authorizer.validate("pre_replace")
    authorizer.validate("post_replace")
    authorizer.release("committed")

    assert authority.active_reservation_count() == 0
    with pytest.raises(ExecutionError, match="already released"):
        authorizer.release("committed")


def test_stage_order_and_release_outcomes_are_strict(tmp_path: Path) -> None:
    _, _, authorizer, _, _ = _authority_and_authorizer(tmp_path)

    with pytest.raises(ExecutionError, match="pre_backup, pre_replace, post_replace"):
        authorizer.validate("pre_replace")

    authorizer.validate("pre_backup")
    with pytest.raises(ExecutionError, match="pre_backup, pre_replace, post_replace"):
        authorizer.validate("pre_backup")

    authorizer.validate("pre_replace")
    with pytest.raises(ExecutionError, match="invalid commit release outcome"):
        authorizer.release("not-an-outcome")
    with pytest.raises(ExecutionError, match="already released"):
        authorizer.release("aborted")


def test_expired_reservation_cannot_be_validated(tmp_path: Path) -> None:
    clock = FakeClock()
    _, authority, authorizer, _, _ = _authority_and_authorizer(tmp_path, clock=clock)

    clock.value += 11.0

    with pytest.raises(ExecutionError, match="not active"):
        authorizer.validate("pre_backup")
    assert authority.active_reservation_count() == 0
    authorizer.release("failed")
    with pytest.raises(ExecutionError, match="already released"):
        authorizer.release("failed")


def test_invalidate_session_retires_active_reservation(tmp_path: Path) -> None:
    store, authority, authorizer, _, _ = _authority_and_authorizer(tmp_path)

    epoch = authority.invalidate_session("lib-ab12")

    assert epoch == store.session_epoch("lib-ab12") == 18
    assert authority.active_reservation_count() == 0
    with pytest.raises(ExecutionError, match="not active"):
        authorizer.validate("pre_backup")


def test_cross_session_and_cross_pending_evidence_is_rejected(
    tmp_path: Path,
) -> None:
    clock = FakeClock()
    store, _, confirmed = _evidence(clock=clock)
    authority = CommitAuthority(store, clock=clock, ttl_seconds=10.0)

    _, _, other_confirmed = _evidence(
        clock=clock,
        session_id="lib-cd34",
        pending_id="pc_02",
    )
    with pytest.raises(ExecutionError, match="confirmation grant belongs to other"):
        authority.reserve(
            consumed=_consume_second(store, clock, "pc_01")[1],
            confirmed=other_confirmed,
            workbook_hash=_WORKBOOK_HASH,
            workbook_id=_workbook_id(),
            plan_hash=_PLAN_HASH,
            output_path=tmp_path / "book_assistant.xlsx",
        )

    second_consumed = _consume_second(store, clock, "pc_02")[1]
    with pytest.raises(ExecutionError, match="confirmation grant belongs to other"):
        authority.reserve(
            consumed=second_consumed,
            confirmed=confirmed,
            workbook_hash=_WORKBOOK_HASH,
            workbook_id=_workbook_id(),
            plan_hash=_PLAN_HASH,
            output_path=tmp_path / "book_assistant.xlsx",
        )


def _consume_second(
    store: ResumeStore, clock: FakeClock, pending_id: str
) -> tuple[ResumeStore, ConsumedClarification]:
    snapshot = _snapshot(
        _p1_decision(),
        _p1_provenance(),
        pending_id=pending_id,
    )
    return _consume(snapshot, value="confirm", store=store, clock=clock)


def test_forged_and_mismatched_reservation_inputs_are_rejected(
    tmp_path: Path,
) -> None:
    clock = FakeClock()
    store, consumed, confirmed = _evidence(clock=clock)
    authority = CommitAuthority(store, clock=clock, ttl_seconds=10.0)

    forged_proof = replace(consumed.proof, _proof=object())
    with pytest.raises(ExecutionError, match="resume proof is not sealed"):
        authority.reserve(
            consumed=replace(consumed, proof=forged_proof),
            confirmed=confirmed,
            workbook_hash=_WORKBOOK_HASH,
            workbook_id=_workbook_id(),
            plan_hash=_PLAN_HASH,
            output_path=tmp_path / "book_assistant.xlsx",
        )

    forged_lease = replace(consumed.lease, session_id="other-session")
    with pytest.raises(ExecutionError, match="execution lease does not match"):
        authority.reserve(
            consumed=replace(consumed, lease=forged_lease),
            confirmed=confirmed,
            workbook_hash=_WORKBOOK_HASH,
            workbook_id=_workbook_id(),
            plan_hash=_PLAN_HASH,
            output_path=tmp_path / "book_assistant.xlsx",
        )

    with pytest.raises(ExecutionError, match="workbook identity does not match"):
        authority.reserve(
            consumed=consumed,
            confirmed=confirmed,
            workbook_hash=_WORKBOOK_HASH,
            workbook_id="wb_" + "f" * 32,
            plan_hash=_PLAN_HASH,
            output_path=tmp_path / "book_assistant.xlsx",
        )

    with pytest.raises(ExecutionError, match="plan hash is malformed"):
        authority.reserve(
            consumed=consumed,
            confirmed=confirmed,
            workbook_hash=_WORKBOOK_HASH,
            workbook_id=_workbook_id(),
            plan_hash="not-a-hash",
            output_path=tmp_path / "book_assistant.xlsx",
        )

    forged = CommitReservation(
        store_id="store-1",
        session_id="lib-ab12",
        epoch=17,
        reservation_id="forged",
        _proof=object(),
    )
    assert not commit_reservation_is_sealed(forged)


def test_private_context_binding_rejects_unrelated_writes(tmp_path: Path) -> None:
    _, _, authorizer, _, _ = _authority_and_authorizer(tmp_path)
    matcher = getattr(authorizer, "_matches_context")
    context = {
        "workbook_hash": _WORKBOOK_HASH,
        "workbook_id": _workbook_id(),
        "plan_hash": _PLAN_HASH,
        "output_path": str(tmp_path / "book_assistant.xlsx"),
    }

    assert matcher(**context) is True
    assert matcher(**{**context, "plan_hash": "d" * 64}) is False
    assert matcher(**{**context, "output_path": str(tmp_path / "other.xlsx")}) is False


def test_commit_evidence_cannot_be_replayed_after_release(tmp_path: Path) -> None:
    _, authority, authorizer, consumed, confirmed = _authority_and_authorizer(tmp_path)

    authorizer.validate("pre_backup")
    authorizer.release("committed")

    with pytest.raises(ExecutionError, match="already reserved"):
        authority.reserve(
            consumed=consumed,
            confirmed=confirmed,
            workbook_hash=_WORKBOOK_HASH,
            workbook_id=_workbook_id(),
            plan_hash=_PLAN_HASH,
            output_path=tmp_path / "book_assistant.xlsx",
        )
    assert authority.active_reservation_count() == 0


def test_tampered_authorizer_key_is_rejected(tmp_path: Path) -> None:
    _, authority, authorizer, _, _ = _authority_and_authorizer(tmp_path)

    authorizer._key = "f" * 64

    with pytest.raises(ExecutionError, match="not active"):
        authorizer.validate("pre_backup")
    assert authority.active_reservation_count() == 1
