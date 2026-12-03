"""Checkpoint 4 private commit reservation authority.

This module owns the write-side commit lifecycle. It issues sealed, single-use
:class:`~excel_assistant.schemas.resume.CommitReservation` objects, binds them
to confirmed resume evidence and workbook identity, and exposes only the narrow
:class:`~excel_assistant.schemas.resume.CommitAuthorizer` callback protocol to
writers. Reservation state is process-local and is never serialized. Restart
persistence and multi-process coordination are explicitly out of scope.
"""

from __future__ import annotations

import hashlib
import hmac
import math
import re
import secrets
import time
from dataclasses import dataclass, replace
from pathlib import Path
from threading import Lock
from typing import Literal

from excel_assistant.errors import ExecutionError
from excel_assistant.resume_store import ResumeClockError, ResumeStore, ResumeTokenError
from excel_assistant.schemas.confidence import (
    ConfirmedDecision,
    _confirmation_fingerprint,
    _confirmation_grant_is_valid,
)
from excel_assistant.schemas.plan import canonical_digest
from excel_assistant.schemas.resume import (
    CommitAuthorizer,
    CommitReservation,
    ConsumedClarification,
    ExecutionLease,
    _issue_commit_reservation,
    commit_reservation_is_sealed,
    resume_proof_is_sealed,
    resume_proof_matches,
)

_HEX64_RE = re.compile(r"^[0-9a-f]{64}$")
_WORKBOOK_ID_RE = re.compile(r"^wb_[0-9a-f]{32}$")
_RESERVATION_ID_BYTES = 32
_MAX_ID_ATTEMPTS = 8
_DEFAULT_TTL_SECONDS = 60.0
# Bounded replay history. Entries are retained while their session epoch is
# current, so a released but still replayable reservation can never be evicted.
# Stale-epoch entries are pruned; a current-epoch session that reaches the cap
# fails closed instead of dropping replay protection.
_MAX_RETAINED_PER_SESSION = 4096

_STAGES: tuple[str, ...] = ("pre_backup", "pre_replace", "post_replace")
_OUTCOMES: tuple[str, ...] = (
    "committed",
    "committed_unverified",
    "rolled_back",
    "failed",
    "aborted",
)


def _commit_error(
    reason: str,
    message: str,
    details: dict[str, object] | None = None,
) -> ExecutionError:
    """Return a typed writer error without exposing authority material."""

    return ExecutionError(
        message,
        details={"commit_reason": reason, **(details or {})},
    )


@dataclass(frozen=True, slots=True)
class _SpentRecord:
    """Private replay-history entry; never returned to callers."""

    session_id: str
    epoch: int


@dataclass(frozen=True, slots=True)
class _CommitState:
    """Private immutable reservation record; never returned to callers."""

    key: str
    reservation: CommitReservation
    store_id: str
    session_id: str
    pending_id: str
    epoch: int
    decision_fingerprint: str
    confirmed_fingerprint: str
    evidence_fingerprint: str
    workbook_hash: str
    workbook_id: str
    plan_hash: str
    output_path: str
    deadline_mono: float
    stage: str | None = None


def _validated_evidence(
    consumed: object,
    confirmed: object,
    store: ResumeStore,
) -> tuple[ConsumedClarification, ConfirmedDecision]:
    """Validate all resume evidence before any reservation is issued."""

    if type(consumed) is not ConsumedClarification:
        raise _commit_error("invalid_evidence", "commit requires consumed resume evidence")
    if not resume_proof_is_sealed(consumed.proof):
        raise _commit_error("invalid_evidence", "resume proof is not sealed")
    if not resume_proof_matches(
        consumed.proof,
        store_id=store.store_id,
        session_id=consumed.session_id,
        pending_id=consumed.pending_id,
        epoch=consumed.epoch,
        decision_fingerprint=consumed.decision_fingerprint,
    ):
        raise _commit_error("invalid_evidence", "resume proof does not bind this evidence")

    lease = consumed.lease
    if type(lease) is not ExecutionLease:
        raise _commit_error("invalid_evidence", "execution lease is not validated")
    if (
        lease.store_id != store.store_id
        or lease.session_id != consumed.session_id
        or lease.pending_id != consumed.pending_id
        or lease.epoch != consumed.epoch
    ):
        raise _commit_error("invalid_evidence", "execution lease does not match the proof")

    if type(confirmed) is not ConfirmedDecision:
        raise _commit_error("invalid_evidence", "commit requires a confirmed decision")
    grant = confirmed._confirmation_grant
    if not _confirmation_grant_is_valid(grant) or grant is None:
        raise _commit_error("invalid_evidence", "confirmed decision has no valid grant")
    proof = grant.proof
    if not resume_proof_matches(
        proof,
        store_id=store.store_id,
        session_id=consumed.session_id,
        pending_id=consumed.pending_id,
        epoch=consumed.epoch,
        decision_fingerprint=consumed.decision_fingerprint,
    ):
        raise _commit_error("invalid_evidence", "confirmation grant belongs to other evidence")
    if not hmac.compare_digest(grant.decision_fingerprint, consumed.decision_fingerprint):
        raise _commit_error("invalid_evidence", "grant fingerprint does not match the decision")

    source_fingerprint = confirmed._confirmation_source_fingerprint
    decision_fingerprint = confirmed._confirmation_decision_fingerprint
    if (
        not isinstance(source_fingerprint, str)
        or not isinstance(decision_fingerprint, str)
        or _HEX64_RE.fullmatch(source_fingerprint) is None
        or _HEX64_RE.fullmatch(decision_fingerprint) is None
    ):
        raise _commit_error("invalid_evidence", "confirmed decision fingerprint is malformed")
    if not hmac.compare_digest(source_fingerprint, consumed.decision_fingerprint):
        raise _commit_error("invalid_evidence", "confirmed decision belongs to stale evidence")
    if not hmac.compare_digest(
        decision_fingerprint, _confirmation_fingerprint(confirmed)
    ):
        raise _commit_error("invalid_evidence", "confirmed decision fingerprint is inconsistent")
    if (
        confirmed._confirmation_store_id != proof.store_id
        or confirmed._confirmation_session_id != proof.session_id
        or confirmed._confirmation_pending_id != proof.pending_id
        or confirmed._confirmation_epoch != proof.epoch
    ):
        raise _commit_error("invalid_evidence", "confirmed decision identity does not match")

    try:
        current_epoch = store.session_epoch(consumed.session_id)
    except (ResumeTokenError, ResumeClockError) as exc:
        raise _commit_error("invalid_evidence", "session identity is invalid") from exc
    if current_epoch != consumed.epoch:
        raise _commit_error("stale_evidence", "clarification evidence belongs to a stale epoch")
    return consumed, confirmed


def _validated_workbook_identity(
    workbook_hash: object,
    workbook_id: object,
    plan_hash: object,
    output_path: object,
) -> tuple[str, str, str, str]:
    if (
        not isinstance(workbook_hash, str)
        or _HEX64_RE.fullmatch(workbook_hash) is None
    ):
        raise _commit_error("invalid_workbook", "workbook hash is malformed")
    if (
        not isinstance(workbook_id, str)
        or _WORKBOOK_ID_RE.fullmatch(workbook_id) is None
        or not hmac.compare_digest(workbook_id, f"wb_{workbook_hash[:32]}")
    ):
        raise _commit_error("invalid_workbook", "workbook identity does not match its hash")
    if not isinstance(plan_hash, str) or _HEX64_RE.fullmatch(plan_hash) is None:
        raise _commit_error("invalid_workbook", "plan hash is malformed")
    if isinstance(output_path, Path):
        resolved_output = str(output_path.expanduser().resolve())
    elif isinstance(output_path, str) and output_path:
        resolved_output = str(Path(output_path).expanduser().resolve())
    else:
        raise _commit_error("invalid_workbook", "output path is malformed")
    return workbook_hash, workbook_id, plan_hash, resolved_output


class CommitAuthority:
    """Issue and retire write-side reservations for one resume store."""

    def __init__(
        self,
        store: ResumeStore,
        *,
        ttl_seconds: float = _DEFAULT_TTL_SECONDS,
        clock: object = None,
    ) -> None:
        if not isinstance(store, ResumeStore):
            raise _commit_error("invalid_store", "commit authority requires a resume store")
        if (
            not isinstance(ttl_seconds, (int, float))
            or isinstance(ttl_seconds, bool)
            or not math.isfinite(float(ttl_seconds))
            or float(ttl_seconds) <= 0.0
            or float(ttl_seconds) > store.ttl_seconds
        ):
            raise _commit_error("invalid_ttl", "commit ttl is outside the allowed bound")
        if clock is None:
            clock = time.monotonic
        if not callable(clock):
            raise _commit_error("invalid_clock", "clock must be callable")
        self._store = store
        self._ttl_seconds = float(ttl_seconds)
        self._clock = clock
        self._lock = Lock()
        self._active: dict[str, _CommitState] = {}
        self._spent: dict[str, _SpentRecord] = {}
        self._spent_evidence: dict[str, _SpentRecord] = {}
        self._spent_counts: dict[tuple[str, int], int] = {}
        self._session_reservations: dict[str, str] = {}
        self._clock_high_water = self._read_clock()

    def _read_clock(self) -> float:
        value = self._clock()
        if (
            not isinstance(value, (int, float))
            or isinstance(value, bool)
            or not math.isfinite(float(value))
        ):
            raise _commit_error("invalid_clock", "clock must return a finite number")
        return float(value)

    def _now_locked(self) -> float:
        now = self._read_clock()
        if now < self._clock_high_water:
            raise _commit_error("invalid_clock", "monotonic clock moved backwards")
        self._clock_high_water = now
        return now

    def _session_epoch_locked(self, session_id: str) -> int | None:
        try:
            return self._store.session_epoch(session_id)
        except ResumeTokenError:
            return None
        # ResumeClockError is deliberately not swallowed: a backwards clock
        # must never prune replay history and make spent evidence reusable.

    def _decrement_spent_count_locked(self, record: _SpentRecord) -> None:
        key = (record.session_id, record.epoch)
        count = self._spent_counts.get(key, 0) - 1
        if count <= 0:
            self._spent_counts.pop(key, None)
        else:
            self._spent_counts[key] = count

    def _record_spent_locked(
        self,
        mapping: dict[str, _SpentRecord],
        key: str,
        record: _SpentRecord,
        *,
        enforce_cap: bool,
    ) -> None:
        if key in mapping:
            return
        count_key = (record.session_id, record.epoch)
        if self._spent_counts.get(count_key, 0) >= _MAX_RETAINED_PER_SESSION:
            if enforce_cap:
                raise _commit_error(
                    "commit_history_full",
                    "session commit history is full; invalidate the session to continue",
                )
            # Reservation ids are random and never accepted as caller evidence.
            # Skipping their id-history entry cannot make replayable evidence
            # reusable; the evidence ledger still enforces single use.
            return
        mapping[key] = record
        self._spent_counts[count_key] = self._spent_counts.get(count_key, 0) + 1

    def _prune_spent_locked(self) -> None:
        epochs: dict[str, int | None] = {}
        for mapping in (self._spent, self._spent_evidence):
            stale: list[str] = []
            for key, record in mapping.items():
                if record.session_id not in epochs:
                    epochs[record.session_id] = self._session_epoch_locked(
                        record.session_id
                    )
                if epochs[record.session_id] != record.epoch:
                    stale.append(key)
            for key in stale:
                record = mapping.pop(key)
                self._decrement_spent_count_locked(record)

    def _forget_locked(self, key: str) -> None:
        state = self._active.pop(key, None)
        if state is None:
            return
        record = _SpentRecord(session_id=state.session_id, epoch=state.epoch)
        self._record_spent_locked(self._spent, key, record, enforce_cap=False)
        if self._session_reservations.get(state.session_id) == key:
            self._session_reservations.pop(state.session_id, None)

    def _purge_locked(self, now: float) -> None:
        expired = [
            key for key, state in self._active.items() if now >= state.deadline_mono
        ]
        for key in expired:
            self._forget_locked(key)
        self._prune_spent_locked()

    def reserve(
        self,
        *,
        consumed: ConsumedClarification,
        confirmed: ConfirmedDecision,
        workbook_hash: str,
        workbook_id: str,
        plan_hash: str,
        output_path: str | Path,
        ttl_seconds: float | None = None,
    ) -> CommitAuthorizer:
        """Issue one private reservation bound to exact commit context."""

        evidence, confirmed_decision = _validated_evidence(consumed, confirmed, self._store)
        identity = _validated_workbook_identity(
            workbook_hash, workbook_id, plan_hash, output_path
        )
        if ttl_seconds is not None and (
            not isinstance(ttl_seconds, (int, float)) or isinstance(ttl_seconds, bool)
        ):
            raise _commit_error("invalid_ttl", "reservation ttl must be a finite number")
        ttl = self._ttl_seconds if ttl_seconds is None else float(ttl_seconds)
        if (
            not math.isfinite(ttl)
            or ttl <= 0.0
            or ttl > self._ttl_seconds
        ):
            raise _commit_error("invalid_ttl", "reservation ttl is outside the allowed bound")

        confirmed_fingerprint = _confirmation_fingerprint(confirmed_decision)
        evidence_fingerprint = canonical_digest(
            {
                "store_id": self._store.store_id,
                "session_id": evidence.session_id,
                "pending_id": evidence.pending_id,
                "epoch": evidence.epoch,
                "decision_fingerprint": evidence.decision_fingerprint,
                "confirmed_fingerprint": confirmed_fingerprint,
                "workbook_hash": identity[0],
                "workbook_id": identity[1],
                "plan_hash": identity[2],
                "output_path": identity[3],
            },
            ensure_ascii=False,
        )

        with self._lock:
            now = self._now_locked()
            self._purge_locked(now)
            if evidence_fingerprint in self._spent_evidence:
                raise _commit_error(
                    "commit_replay", "commit evidence was already reserved"
                )
            if evidence.session_id in self._session_reservations:
                raise _commit_error(
                    "commit_in_progress",
                    "a commit is already reserved for this session",
                    {"session_id": evidence.session_id},
                )

            key: str | None = None
            for _ in range(_MAX_ID_ATTEMPTS):
                reservation_id = secrets.token_urlsafe(_RESERVATION_ID_BYTES)
                candidate = hashlib.sha256(reservation_id.encode("utf-8")).hexdigest()
                if candidate not in self._active and candidate not in self._spent:
                    key = candidate
                    break
            if key is None:
                raise _commit_error("reservation_failed", "could not allocate a reservation id")

            deadline = now + ttl
            if not math.isfinite(deadline):
                raise _commit_error("invalid_clock", "reservation deadline is not finite")
            reservation = _issue_commit_reservation(
                store_id=self._store.store_id,
                session_id=evidence.session_id,
                epoch=evidence.epoch,
                reservation_id=reservation_id,
                deadline_mono=deadline,
            )
            state = _CommitState(
                key=key,
                reservation=reservation,
                store_id=self._store.store_id,
                session_id=evidence.session_id,
                pending_id=evidence.pending_id,
                epoch=evidence.epoch,
                decision_fingerprint=evidence.decision_fingerprint,
                confirmed_fingerprint=confirmed_fingerprint,
                evidence_fingerprint=evidence_fingerprint,
                workbook_hash=identity[0],
                workbook_id=identity[1],
                plan_hash=identity[2],
                output_path=identity[3],
                deadline_mono=deadline,
            )
            replay_record = _SpentRecord(
                session_id=evidence.session_id, epoch=evidence.epoch
            )
            self._record_spent_locked(
                self._spent_evidence,
                evidence_fingerprint,
                replay_record,
                enforce_cap=True,
            )
            self._active[key] = state
            self._session_reservations[evidence.session_id] = key
        return _BoundCommitAuthorizer(self, key)

    def invalidate_session(self, session_id: str) -> int:
        """Advance a session epoch and retire all of its active reservations."""

        epoch = self._store.invalidate_session(session_id)
        with self._lock:
            for key, state in tuple(self._active.items()):
                if state.session_id == session_id:
                    self._forget_locked(key)
        return epoch

    def active_reservation_count(self) -> int:
        """Return the active count for diagnostics; never expose reservation ids."""

        with self._lock:
            now = self._now_locked()
            self._purge_locked(now)
            return len(self._active)

    def retained_history_count(self) -> int:
        """Return retained replay records after pruning; never expose their keys."""

        with self._lock:
            self._now_locked()
            self._prune_spent_locked()
            return len(self._spent) + len(self._spent_evidence)

    def _context_matches(
        self,
        key: object,
        *,
        workbook_hash: object,
        workbook_id: object,
        plan_hash: object,
        output_path: object,
    ) -> bool:
        """Compare writer context with a private reservation without exposing it."""

        if not isinstance(key, str):
            return False
        with self._lock:
            now = self._now_locked()
            self._purge_locked(now)
            state = self._active.get(key)
            if state is None or not commit_reservation_is_sealed(state.reservation):
                return False
            if not all(
                isinstance(value, str)
                for value in (
                    workbook_hash,
                    workbook_id,
                    plan_hash,
                    output_path,
                )
            ):
                return False
            assert isinstance(workbook_hash, str)
            assert isinstance(workbook_id, str)
            assert isinstance(plan_hash, str)
            assert isinstance(output_path, str)
            resolved = str(Path(output_path).expanduser().resolve())
            return (
                hmac.compare_digest(state.workbook_hash, workbook_hash)
                and hmac.compare_digest(state.workbook_id, workbook_id)
                and hmac.compare_digest(state.plan_hash, plan_hash)
                and hmac.compare_digest(state.output_path, resolved)
            )

    def _validate(self, key: object, stage: object) -> None:
        if not isinstance(key, str) or stage not in _STAGES:
            raise _commit_error("invalid_stage", "invalid commit checkpoint")
        with self._lock:
            now = self._now_locked()
            self._purge_locked(now)
            state = self._active.get(key)
            if state is None:
                raise _commit_error("inactive_reservation", "commit reservation is not active")
            if (
                not commit_reservation_is_sealed(state.reservation)
                or state.reservation.store_id != self._store.store_id
                or state.reservation.session_id != state.session_id
                or state.reservation.epoch != state.epoch
                or state.reservation.deadline_mono != state.deadline_mono
            ):
                self._forget_locked(key)
                raise _commit_error("invalid_reservation", "commit reservation is malformed")
            try:
                current_epoch = self._store.session_epoch(state.session_id)
            except (ResumeTokenError, ResumeClockError) as exc:
                self._forget_locked(key)
                raise _commit_error("invalid_evidence", "session identity is invalid") from exc
            if current_epoch != state.epoch:
                self._forget_locked(key)
                raise _commit_error("stale_reservation", "commit reservation belongs to a stale epoch")

            if state.stage is None:
                expected_stage: str | None = _STAGES[0]
            elif state.stage == _STAGES[-1]:
                expected_stage = None
            else:
                expected_stage = _STAGES[_STAGES.index(state.stage) + 1]
            if expected_stage is None or stage != expected_stage:
                raise _commit_error(
                    "invalid_stage",
                    "commit checkpoints must run in pre_backup, pre_replace, post_replace order",
                    {"expected": expected_stage, "actual": stage},
                )
            self._active[key] = replace(state, stage=stage)

    def _release(
        self,
        key: object,
        outcome: object,
    ) -> None:
        if not isinstance(key, str) or outcome not in _OUTCOMES:
            raise _commit_error("invalid_outcome", "invalid commit release outcome")
        with self._lock:
            state = self._active.pop(key, None)
            if state is not None and self._session_reservations.get(state.session_id) == key:
                self._session_reservations.pop(state.session_id, None)
            record = (
                _SpentRecord(session_id=state.session_id, epoch=state.epoch)
                if state is not None
                else None
            )
            if record is not None:
                self._record_spent_locked(self._spent, key, record, enforce_cap=False)
            self._prune_spent_locked()


class _BoundCommitAuthorizer:
    """Opaque writer callback; exposes no reservation or store material."""

    __slots__ = ("_authority", "_key", "_released")

    def __init__(self, authority: CommitAuthority, key: str) -> None:
        self._authority = authority
        self._key = key
        self._released = False

    def __repr__(self) -> str:  # pragma: no cover - diagnostic only
        return f"<CommitAuthorizer released={self._released}>"

    def _matches_context(self, **context: object) -> bool:
        """Private writer-side context check; never exposed by the protocol."""

        return self._authority._context_matches(self._key, **context)

    def validate(
        self,
        stage: Literal["pre_backup", "pre_replace", "post_replace"],
    ) -> None:
        self._authority._validate(self._key, stage)

    def release(
        self,
        outcome: Literal[
            "committed",
            "committed_unverified",
            "rolled_back",
            "failed",
            "aborted",
        ],
    ) -> None:
        if self._released:
            raise _commit_error("inactive_reservation", "commit reservation was already released")
        self._released = True
        self._authority._release(self._key, outcome)


__all__ = ["CommitAuthority"]
