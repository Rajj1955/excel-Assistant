"""Bounded, process-local resume lifecycle infrastructure.

The store owns only immutable evidence and opaque bearer handles. It never
creates a plan, waives a warning, or authorizes execution. Snapshots are kept
internally as canonical JSON text and revalidated on restore; the SHA-256
fingerprint inside a snapshot is an unkeyed consistency check, not
authentication. Token digests are used for lookup so the store does not retain
the raw bearer token.
"""

from __future__ import annotations

import hashlib
import hmac
import math
import re
import secrets
import time
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from threading import Lock
from types import MappingProxyType
from typing import Any

from excel_assistant.errors import ExcelAssistantError
from excel_assistant.schemas.dialogue import (
    ClarificationAnswer,
    ClarificationKind,
    ResumeDescriptor,
)
from excel_assistant.schemas.resume import (
    ConsumedClarification,
    ExecutionLease,
    PendingClarificationSnapshot,
    ResumeProof,
    _issue_resume_proof,
)

_SESSION_ID_PATTERN = re.compile(r"^[A-Za-z0-9._:-]+$")
_PENDING_ID_PATTERN = re.compile(r"^[A-Za-z0-9_-]+$")
_TOKEN_BYTES = 32
_STORE_ID_BYTES = 8
_TOKEN_GENERATION_ATTEMPTS = 8

DEFAULT_TTL_SECONDS = 900.0
MAX_TTL_SECONDS = 86_400.0
DEFAULT_MAX_PENDING_ENTRIES = 256
MAX_PENDING_ENTRIES_LIMIT = 4_096
MAX_SESSION_RECORDS_LIMIT = 4_096


class ResumeStoreError(ExcelAssistantError):
    """Base error for resume lifecycle failures."""

    code = "resume_store_error"


class ResumeConfigurationError(ResumeStoreError):
    """The store was configured with an invalid bound or clock."""

    code = "resume_configuration_error"


class ResumeSnapshotError(ResumeStoreError):
    """A snapshot failed canonical validation or identity checking."""

    code = "resume_snapshot_error"


class ResumeCapacityError(ResumeStoreError):
    """No capacity is available without evicting a valid pending entry."""

    code = "resume_capacity_error"


class ResumeTokenError(ResumeStoreError):
    """A bearer token is unknown, mismatched, expired, or already consumed."""

    code = "resume_token_error"


class ResumeConflictError(ResumeStoreError):
    """A live pending entry already owns the requested identity."""

    code = "resume_conflict_error"


class ResumeEpochError(ResumeStoreError):
    """A pending entry belongs to a stale session epoch."""

    code = "resume_epoch_error"


class ResumeClockError(ResumeStoreError):
    """The monotonic clock moved backwards or produced a non-finite value."""

    code = "resume_clock_error"


@dataclass(frozen=True, slots=True)
class _PendingEntry:
    """Internal immutable record; never returned to callers."""

    token_digest: str
    session_id: str
    pending_id: str
    epoch: int
    binding_id: str | None
    original_query: str
    kind: ClarificationKind
    allow_free_text: bool
    snapshot_json: str
    created_at_mono: float
    expires_at_mono: float


def _canonicalize_snapshot(
    snapshot: PendingClarificationSnapshot,
) -> tuple[PendingClarificationSnapshot, str]:
    """Validate and return a detached canonical snapshot and its JSON text."""

    if not isinstance(snapshot, PendingClarificationSnapshot):
        raise ResumeSnapshotError("snapshot must be a validated snapshot object")
    try:
        canonical_json = snapshot.to_canonical_json()
        validated = PendingClarificationSnapshot.from_canonical_json(canonical_json)
        if validated.to_canonical_json() != canonical_json:
            raise ValueError("snapshot is not in canonical form")
    except (TypeError, ValueError) as exc:
        raise ResumeSnapshotError("snapshot failed canonical validation") from exc
    return validated, canonical_json


def _freeze_json(value: object) -> object:
    """Return a read-only deep copy of a JSON-compatible value."""

    if isinstance(value, Mapping):
        return MappingProxyType({key: _freeze_json(item) for key, item in value.items()})
    if isinstance(value, (list, tuple)):
        return tuple(_freeze_json(item) for item in value)
    return value


def _same_optional_text(left: str | None, right: str | None) -> bool:
    if left is None or right is None:
        return left is None and right is None
    return hmac.compare_digest(left, right)


class ResumeStore:
    """Thread-safe, bounded, single-use resume lifecycle for one process.

    ``clock`` must be monotonic. It is injectable only for deterministic tests;
    the production default is :func:`time.monotonic`. A backwards clock move is
    rejected so an expired entry cannot be resurrected by clock rollback.
    """

    def __init__(
        self,
        *,
        store_id: str | None = None,
        ttl_seconds: float = DEFAULT_TTL_SECONDS,
        max_entries: int = DEFAULT_MAX_PENDING_ENTRIES,
        clock: Callable[[], float] = time.monotonic,
    ) -> None:
        if not isinstance(ttl_seconds, (int, float)) or isinstance(ttl_seconds, bool):
            raise ResumeConfigurationError("ttl_seconds must be a finite number")
        ttl = float(ttl_seconds)
        if not math.isfinite(ttl) or ttl <= 0.0 or ttl > MAX_TTL_SECONDS:
            raise ResumeConfigurationError("ttl_seconds is outside the allowed bound")
        if not isinstance(max_entries, int) or isinstance(max_entries, bool):
            raise ResumeConfigurationError("max_entries must be an integer")
        if max_entries < 1 or max_entries > MAX_PENDING_ENTRIES_LIMIT:
            raise ResumeConfigurationError("max_entries is outside the allowed bound")
        if not callable(clock):
            raise ResumeConfigurationError("clock must be callable")
        if store_id is None:
            store_id = secrets.token_hex(_STORE_ID_BYTES)
        if (
            not isinstance(store_id, str)
            or _SESSION_ID_PATTERN.fullmatch(store_id) is None
        ):
            raise ResumeConfigurationError("store_id is invalid")

        self._store_id = store_id
        self._ttl_seconds = ttl
        self._max_entries = max_entries
        self._max_sessions = min(MAX_SESSION_RECORDS_LIMIT, max_entries * 4)
        self._clock = clock
        self._lock = Lock()
        self._entries: dict[str, _PendingEntry] = {}
        self._pending_keys: dict[tuple[str, str], str] = {}
        self._session_epochs: dict[str, int] = {}
        self._clock_high_water = self._read_clock()

    @property
    def store_id(self) -> str:
        return self._store_id

    @property
    def ttl_seconds(self) -> float:
        return self._ttl_seconds

    @property
    def max_entries(self) -> int:
        return self._max_entries

    @property
    def max_sessions(self) -> int:
        return self._max_sessions

    def _read_clock(self) -> float:
        value = self._clock()
        if not isinstance(value, (int, float)) or isinstance(value, bool):
            raise ResumeClockError("clock must return a finite number")
        now = float(value)
        if not math.isfinite(now):
            raise ResumeClockError("clock must return a finite number")
        return now

    def _now_locked(self) -> float:
        now = self._read_clock()
        if now < self._clock_high_water:
            raise ResumeClockError("monotonic clock moved backwards")
        self._clock_high_water = now
        return now

    def _is_expired(self, entry: _PendingEntry, now: float) -> bool:
        return now >= entry.expires_at_mono or now < entry.created_at_mono

    def _remove_locked(self, digest: str) -> None:
        entry = self._entries.pop(digest, None)
        if entry is None:
            return
        key = (entry.session_id, entry.pending_id)
        if self._pending_keys.get(key) == digest:
            self._pending_keys.pop(key, None)

    def _purge_expired_locked(self, now: float) -> int:
        expired = [
            digest
            for digest, entry in self._entries.items()
            if self._is_expired(entry, now)
        ]
        for digest in expired:
            self._remove_locked(digest)
        return len(expired)

    def _reserve_session_locked(self, session_id: str) -> None:
        if (
            session_id not in self._session_epochs
            and len(self._session_epochs) >= self._max_sessions
        ):
            raise ResumeCapacityError("session registry capacity is exhausted")

    def _allocate_token_locked(self) -> tuple[str, str]:
        for _ in range(_TOKEN_GENERATION_ATTEMPTS):
            token = secrets.token_urlsafe(_TOKEN_BYTES)
            digest = hashlib.sha256(token.encode("utf-8")).hexdigest()
            if digest not in self._entries:
                return token, digest
        raise ResumeTokenError("unable to allocate a unique resume token")

    def _resolve_kind(
        self,
        snapshot: PendingClarificationSnapshot,
        kind: ClarificationKind | None,
    ) -> ClarificationKind:
        raw_kind = snapshot.decision.get("clarification_kind")
        if raw_kind is None:
            if kind is None:
                raise ResumeSnapshotError("snapshot has no clarification kind")
            return kind
        try:
            snapshot_kind = ClarificationKind(raw_kind)
        except ValueError as exc:
            raise ResumeSnapshotError("snapshot clarification kind is invalid") from exc
        if kind is not None and kind is not snapshot_kind:
            raise ResumeSnapshotError("clarification kind does not match snapshot")
        return snapshot_kind

    def create(
        self,
        snapshot: PendingClarificationSnapshot,
        *,
        kind: ClarificationKind | None = None,
        allow_free_text: bool = True,
    ) -> ResumeDescriptor:
        """Validate a snapshot and issue one opaque, single-use resume handle."""

        if type(allow_free_text) is not bool:
            raise ResumeSnapshotError("allow_free_text must be a boolean")
        validated, canonical_json = _canonicalize_snapshot(snapshot)
        resolved_kind = self._resolve_kind(validated, kind)
        session_id = validated.session_id
        pending_id = validated.pending_id

        with self._lock:
            now = self._now_locked()
            self._purge_expired_locked(now)
            current_epoch = self._session_epochs.get(session_id)
            if current_epoch is not None and current_epoch != validated.epoch:
                raise ResumeEpochError("snapshot epoch is not current for the session")
            if (session_id, pending_id) in self._pending_keys:
                raise ResumeConflictError("pending id already has a live resume")
            if len(self._entries) >= self._max_entries:
                raise ResumeCapacityError("resume store capacity is exhausted")
            expires_at = now + self._ttl_seconds
            if not math.isfinite(expires_at):
                raise ResumeClockError("resume expiration is not finite")

            token, digest = self._allocate_token_locked()
            if current_epoch is None:
                self._reserve_session_locked(session_id)
                self._session_epochs[session_id] = validated.epoch
            entry = _PendingEntry(
                token_digest=digest,
                session_id=session_id,
                pending_id=pending_id,
                epoch=validated.epoch,
                binding_id=validated.binding_id,
                original_query=validated.original_query,
                kind=resolved_kind,
                allow_free_text=allow_free_text,
                snapshot_json=canonical_json,
                created_at_mono=now,
                expires_at_mono=expires_at,
            )
            self._entries[digest] = entry
            self._pending_keys[(session_id, pending_id)] = digest

        return ResumeDescriptor(
            session_id=session_id,
            pending_id=pending_id,
            token=token,
            original_query=validated.original_query,
            kind=resolved_kind,
            allow_free_text=allow_free_text,
            binding_id=validated.binding_id,
        )

    def consume(self, answer: ClarificationAnswer) -> ConsumedClarification:
        """Atomically redeem one resume token and return detached evidence."""

        if not isinstance(answer, ClarificationAnswer):
            raise ResumeTokenError("answer must be a validated clarification answer")
        candidate_digest = hashlib.sha256(answer.token.encode("utf-8")).hexdigest()

        with self._lock:
            now = self._now_locked()
            self._purge_expired_locked(now)
            entry = self._entries.get(candidate_digest)
            if entry is None or not hmac.compare_digest(
                entry.token_digest, candidate_digest
            ):
                raise ResumeTokenError("resume token is not valid")

            if not hmac.compare_digest(entry.session_id, answer.session_id):
                raise ResumeTokenError("resume token identity does not match")
            if not hmac.compare_digest(entry.pending_id, answer.pending_id):
                raise ResumeTokenError("resume token identity does not match")
            if not _same_optional_text(entry.binding_id, answer.binding_id):
                raise ResumeTokenError("resume binding does not match")

            current_epoch = self._session_epochs.get(answer.session_id)
            if current_epoch is None or current_epoch != entry.epoch:
                self._remove_locked(candidate_digest)
                raise ResumeEpochError("resume token belongs to a stale epoch")

            try:
                snapshot = PendingClarificationSnapshot.from_canonical_json(
                    entry.snapshot_json
                )
            except (TypeError, ValueError) as exc:
                self._remove_locked(candidate_digest)
                raise ResumeSnapshotError("stored snapshot failed restore") from exc
            if (
                snapshot.to_canonical_json() != entry.snapshot_json
                or snapshot.session_id != entry.session_id
                or snapshot.pending_id != entry.pending_id
                or snapshot.epoch != entry.epoch
                or snapshot.binding_id != entry.binding_id
                or snapshot.original_query != entry.original_query
            ):
                self._remove_locked(candidate_digest)
                raise ResumeSnapshotError("stored snapshot identity does not match")

            self._remove_locked(candidate_digest)

        descriptor = ResumeDescriptor(
            session_id=entry.session_id,
            pending_id=entry.pending_id,
            token=answer.token,
            original_query=entry.original_query,
            kind=entry.kind,
            allow_free_text=entry.allow_free_text,
            binding_id=entry.binding_id,
        )
        proof: ResumeProof = _issue_resume_proof(
            store_id=self._store_id,
            session_id=entry.session_id,
            pending_id=entry.pending_id,
            epoch=entry.epoch,
            decision_fingerprint=snapshot.decision_fingerprint,
            waived_warning=snapshot.provenance.warning,
        )
        lease = ExecutionLease(
            store_id=self._store_id,
            session_id=entry.session_id,
            pending_id=entry.pending_id,
            epoch=entry.epoch,
        )
        replacement_query = answer.source == "free_text"
        return ConsumedClarification(
            session_id=entry.session_id,
            pending_id=entry.pending_id,
            epoch=entry.epoch,
            binding_id=entry.binding_id,
            original_query=entry.original_query,
            answer=answer,
            descriptor=descriptor,
            snapshot=snapshot,
            decision=_freeze_json(snapshot.decision),  # type: ignore[arg-type]
            provenance=snapshot.provenance,
            decision_fingerprint=snapshot.decision_fingerprint,
            lease=lease,
            proof=proof,
            effective_query=answer.value if replacement_query else None,
            replacement_query=replacement_query,
        )

    def invalidate_session(self, session_id: str) -> int:
        """Increment one session's epoch and remove all of its pending tokens."""

        if (
            not isinstance(session_id, str)
            or _SESSION_ID_PATTERN.fullmatch(session_id) is None
        ):
            raise ResumeTokenError("session id is invalid")
        with self._lock:
            now = self._now_locked()
            self._purge_expired_locked(now)
            previous = self._session_epochs.get(session_id)
            next_epoch = 1 if previous is None else previous + 1
            if previous is None:
                self._reserve_session_locked(session_id)
            self._session_epochs[session_id] = next_epoch
            for key, digest in tuple(self._pending_keys.items()):
                if key[0] == session_id:
                    self._remove_locked(digest)
            return next_epoch

    def invalidate_pending(self, session_id: str, pending_id: str) -> bool:
        """Remove one pending entry without changing the session epoch."""

        if (
            not isinstance(session_id, str)
            or _SESSION_ID_PATTERN.fullmatch(session_id) is None
            or not isinstance(pending_id, str)
            or _PENDING_ID_PATTERN.fullmatch(pending_id) is None
        ):
            raise ResumeTokenError("pending identity is invalid")
        with self._lock:
            now = self._now_locked()
            self._purge_expired_locked(now)
            digest = self._pending_keys.pop((session_id, pending_id), None)
            if digest is None:
                return False
            self._remove_locked(digest)
            return True

    def cancel_pending(
        self,
        session_id: str,
        pending_id: str,
        binding_id: str | None,
    ) -> bool:
        """Atomically cancel one pending entry bound to an exact upload identity.

        Cancellation is intentionally keyed by public descriptor identity rather
        than the bearer token. A mismatched, duplicate or stale cancellation is
        a safe no-op and never removes another session's pending clarification.
        """

        if (
            not isinstance(session_id, str)
            or _SESSION_ID_PATTERN.fullmatch(session_id) is None
            or not isinstance(pending_id, str)
            or _PENDING_ID_PATTERN.fullmatch(pending_id) is None
            or (
                binding_id is not None
                and (
                    not isinstance(binding_id, str)
                    or not binding_id.isascii()
                )
            )
        ):
            return False
        with self._lock:
            now = self._now_locked()
            self._purge_expired_locked(now)
            digest = self._pending_keys.get((session_id, pending_id))
            if digest is None:
                return False
            entry = self._entries.get(digest)
            if entry is None or not _same_optional_text(entry.binding_id, binding_id):
                return False
            self._remove_locked(digest)
            return True

    def session_epoch(self, session_id: str) -> int:
        """Return the current epoch without changing session state."""

        if (
            not isinstance(session_id, str)
            or _SESSION_ID_PATTERN.fullmatch(session_id) is None
        ):
            raise ResumeTokenError("session id is invalid")
        with self._lock:
            self._now_locked()
            return self._session_epochs.get(session_id, 0)

    def pending_count(self) -> int:
        """Return the number of live entries after reclaiming expired ones."""

        with self._lock:
            now = self._now_locked()
            self._purge_expired_locked(now)
            return len(self._entries)

    def purge_expired(self) -> int:
        """Reclaim expired entries and return the number removed."""

        with self._lock:
            now = self._now_locked()
            return self._purge_expired_locked(now)


__all__ = [
    "DEFAULT_MAX_PENDING_ENTRIES",
    "DEFAULT_TTL_SECONDS",
    "MAX_PENDING_ENTRIES_LIMIT",
    "MAX_TTL_SECONDS",
    "MAX_SESSION_RECORDS_LIMIT",
    "ResumeCapacityError",
    "ResumeClockError",
    "ResumeConflictError",
    "ResumeConfigurationError",
    "ResumeEpochError",
    "ResumeSnapshotError",
    "ResumeStore",
    "ResumeStoreError",
    "ResumeTokenError",
]
