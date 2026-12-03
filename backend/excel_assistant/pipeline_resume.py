"""Checkpoint 5 backend-only resume integration adapter.

This module is the sole bridge between the public :func:`excel_assistant.pipeline.run_query`
boundary and the private CP2/CP3/CP4 authorities. It translates one caller-supplied
:class:`~excel_assistant.schemas.dialogue.ClarificationAnswer` into consumed evidence,
issues a narrow confirmed decision, and later binds a commit reservation to the
exact validated plan and workbook context. It does not interpret natural language,
plan operations, execute plans, write files, expose bearer material, or create a
second execution authority.
"""

from __future__ import annotations

import hmac
import secrets
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path
from threading import Lock
from typing import Any, Literal
from weakref import WeakKeyDictionary

from pydantic import ValidationError

from excel_assistant.commit_authority import CommitAuthority
from excel_assistant.config import AppConfig
from excel_assistant.enums import Decision
from excel_assistant.errors import ExcelAssistantError
from excel_assistant.execution.writer import resolve_output_path
from excel_assistant.pipeline_session import (
    ConfirmationAuthority,
    ConfirmationEvidenceError,
    _pending_confirmation_provenance,
)
from excel_assistant.resume_store import (
    ResumeSnapshotError,
    ResumeStore,
    ResumeTokenError,
)
from excel_assistant.schemas.api import AssistantResponse
from excel_assistant.schemas.confidence import (
    ConfidenceDecision,
    ConfirmedDecision,
    _waived_confirmation_warning,
)
from excel_assistant.schemas.dialogue import ClarificationAnswer, ResumeDescriptor
from excel_assistant.schemas.plan import canonical_digest
from excel_assistant.schemas.planning import ValidatedPlan
from excel_assistant.schemas.resume import (
    CONFIRMABLE_OPERATION_NEGATION_WARNING,
    CommitAuthorizer,
    ConfirmationEligibility,
    ConsumedClarification,
    PendingClarificationSnapshot,
)
from excel_assistant.workbook.source import WorkbookSource

_AUTHORITY_LOCK = Lock()
_COMMIT_AUTHORITIES: WeakKeyDictionary[ResumeStore, CommitAuthority] = (
    WeakKeyDictionary()
)
_PENDING_ID_BYTES = 8
_SESSION_ID_BYTES = 8


@dataclass(frozen=True, slots=True, repr=False)
class _ResumeContext:
    """Private handoff payload; its repr and serialization expose no authority."""

    store: ResumeStore
    consumed: ConsumedClarification
    confirmed: ConfirmedDecision
    public: dict[str, Any]

    def __repr__(self) -> str:  # pragma: no cover - diagnostic only
        return "<ResumeContext>"


def _config_fingerprint(config: AppConfig) -> str:
    """Match the executor's config binding without including mutable paths."""

    return canonical_digest(config.model_dump(mode="json", exclude={"paths"}))


def _commit_authority_for(store: ResumeStore) -> CommitAuthority:
    """Return the process-local commit authority bound to one resume store."""

    with _AUTHORITY_LOCK:
        authority = _COMMIT_AUTHORITIES.get(store)
        if authority is None:
            authority = CommitAuthority(
                store,
                ttl_seconds=store.ttl_seconds,
                clock=getattr(store, "_clock", None),
            )
            _COMMIT_AUTHORITIES[store] = authority
        return authority


def resolve_session_id(answer: object, session_id: object) -> str:
    """Resolve the facade session id without weakening resume identity checks."""

    if session_id is not None:
        if not isinstance(session_id, str) or not session_id:
            raise ResumeTokenError("session id is invalid")
        if answer is not None:
            if type(answer) is not ClarificationAnswer:
                raise ResumeTokenError("clarification answer is not validated")
            if not hmac.compare_digest(session_id, answer.session_id):
                raise ResumeTokenError("resume session does not match the answer")
        return session_id
    if answer is not None:
        if type(answer) is not ClarificationAnswer:
            raise ResumeTokenError("clarification answer is not validated")
        return answer.session_id
    return f"lib-{secrets.token_hex(_SESSION_ID_BYTES)}"


def prepare_clarification(
    *,
    decision: object,
    session_id: str,
    config: AppConfig,
    store: object,
    binding_id: str | None = None,
) -> ResumeDescriptor | None:
    """Create one CP2 pending entry for an exact P1/P2 CLARIFY decision.

    This is server-side evidence capture only. It never touches a workbook, a
    plan, an executor or a writer. Non-confirmable clarifications are left as
    ordinary responses with no resumable authority.
    """

    if type(decision) is not ConfidenceDecision:
        raise ConfirmationEvidenceError("clarification evidence is not canonical")
    if decision.decision is not Decision.CLARIFY:
        return None
    if not isinstance(store, ResumeStore):
        raise ResumeTokenError("resume requires a resume store")

    fingerprint = _config_fingerprint(config)
    provenance = _pending_confirmation_provenance(
        decision, config_fingerprint=fingerprint
    )
    if provenance is None:
        return None

    epoch = store.session_epoch(session_id)
    pending_id = f"pc_{secrets.token_hex(_PENDING_ID_BYTES)}"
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
    try:
        payload["decision_fingerprint"] = canonical_digest(
            payload, ensure_ascii=False
        )
        snapshot = PendingClarificationSnapshot.model_validate(payload)
    except (TypeError, ValueError) as exc:
        raise ResumeSnapshotError("pending decision evidence is not canonical") from exc

    return store.create(
        snapshot, kind=decision.clarification_kind, allow_free_text=False
    )


def cancel_clarification(
    *,
    descriptor: object,
    store: object,
    binding_id: str | None = None,
) -> bool:
    """Cancel one pending clarification without consuming or exposing authority.

    The descriptor identity and upload binding are authoritative; the bearer
    token is deliberately not used for cancellation. This preserves the public
    CP5 contract while removing the exact server-side pending entry so it cannot
    be replayed during its TTL.
    """

    if type(descriptor) is not ResumeDescriptor:
        raise ResumeTokenError("clarification descriptor is not validated")
    if not isinstance(store, ResumeStore):
        raise ResumeTokenError("cancellation requires a resume store")
    if binding_id is not None:
        if (
            not isinstance(binding_id, str)
            or not binding_id.isascii()
            or descriptor.binding_id is None
            or not descriptor.binding_id.isascii()
            or not hmac.compare_digest(binding_id, descriptor.binding_id)
        ):
            raise ResumeTokenError("cancellation binding does not match the descriptor")
    expected_binding = binding_id if binding_id is not None else descriptor.binding_id
    return store.cancel_pending(
        descriptor.session_id,
        descriptor.pending_id,
        expected_binding,
    )


def begin_resume(
    *,
    query: str,
    decision: object,
    config: AppConfig,
    answer: object,
    store: object,
    session_id: str,
    binding_id: str | None = None,
) -> _ResumeContext:
    """Consume one pending answer and promote only exact P1/P2 evidence."""

    if not isinstance(query, str) or not query:
        raise ResumeTokenError("resume query is invalid")
    if type(answer) is not ClarificationAnswer:
        raise ResumeTokenError("clarification answer is not validated")
    if answer.source != "quick_reply":
        raise ResumeTokenError("resume requires a quick-reply answer")
    if not isinstance(store, ResumeStore):
        raise ResumeTokenError("resume requires a resume store")
    if not isinstance(session_id, str) or not hmac.compare_digest(
        session_id, answer.session_id
    ):
        raise ResumeTokenError("resume session does not match the answer")
    if binding_id is not None:
        if (
            answer.binding_id is None
            or not hmac.compare_digest(binding_id, answer.binding_id)
        ):
            raise ResumeTokenError("resume binding does not match")
    if not isinstance(decision, ConfidenceDecision):
        raise ConfirmationEvidenceError("resume requires current decision evidence")

    consumed = store.consume(answer)
    if not hmac.compare_digest(session_id, consumed.session_id):
        raise ConfirmationEvidenceError("resume session does not match consumed evidence")
    expected_query = consumed.effective_query or consumed.original_query
    if query != expected_query:
        raise ConfirmationEvidenceError(
            "resume query does not match the pending clarification"
        )
    current_fingerprint = _config_fingerprint(config)
    if not hmac.compare_digest(
        consumed.provenance.config_fingerprint, current_fingerprint
    ):
        raise ConfirmationEvidenceError("resume configuration fingerprint has changed")
    try:
        stored_decision = ConfidenceDecision.model_validate(consumed.decision)
    except (TypeError, ValueError, ValidationError) as exc:
        raise ConfirmationEvidenceError("stored decision evidence is invalid") from exc
    if decision != stored_decision:
        raise ConfirmationEvidenceError("resume decision evidence has changed")

    confirmed = ConfirmationAuthority(store).issue(consumed)
    if confirmed.decision is not Decision.PROCEED:
        raise ConfirmationEvidenceError("confirmed resume did not promote to proceed")

    eligibility = consumed.provenance.eligibility
    waived = _waived_confirmation_warning(confirmed)
    if eligibility is ConfirmationEligibility.OPERATION_NEGATION:
        if waived is None or not hmac.compare_digest(
            waived, CONFIRMABLE_OPERATION_NEGATION_WARNING
        ):
            raise ConfirmationEvidenceError("P1 resume did not receive its exact waiver")
    elif eligibility is ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD:
        if waived is not None:
            raise ConfirmationEvidenceError("P2 resume cannot carry a warning waiver")
    else:
        raise ConfirmationEvidenceError("clarification evidence is not confirmable")

    public = {
        "resume": {
            "session_id": consumed.session_id,
            "pending_id": consumed.pending_id,
            "epoch": consumed.epoch,
            "binding_id": consumed.binding_id,
            "eligibility": eligibility.value,
            "waived_warning": waived is not None,
        }
    }
    return _ResumeContext(
        store=store,
        consumed=consumed,
        confirmed=confirmed,
        public=public,
    )


def reserve_commit(
    *,
    context: _ResumeContext,
    validated: ValidatedPlan,
    source: WorkbookSource,
    config: AppConfig,
    policy: object,
) -> CommitAuthorizer:
    """Bind one private reservation to the exact validated workbook write."""

    if type(context) is not _ResumeContext:
        raise ConfirmationEvidenceError("resume context is not validated")
    output_path = resolve_output_path(source.path, config, policy=policy)  # type: ignore[arg-type]
    authorizer = _commit_authority_for(context.store).reserve(
        consumed=context.consumed,
        confirmed=context.confirmed,
        workbook_hash=source.sha256,
        workbook_id=source.workbook_id,
        plan_hash=validated.plan_hash,
        output_path=output_path,
    )
    return authorizer


_COMMIT_OUTCOMES = frozenset({"committed", "committed_unverified", "not_committed"})


def _validated_commit_outcome(value: object) -> Literal[
    "committed", "committed_unverified", "not_committed"
] | None:
    if isinstance(value, str) and value in _COMMIT_OUTCOMES:
        return value  # type: ignore[return-value]
    return None


def commit_status(result: object) -> Literal["committed", "committed_unverified", "not_committed"]:
    """Map an execution result to accurate, non-speculative commit metadata.

    Structured outcomes are authoritative. Text/message inference is intentionally
    not used: commit reporting must not change when wording changes.
    """

    structured = _validated_commit_outcome(getattr(result, "commit_outcome", None))
    if structured is not None:
        return structured
    status = getattr(getattr(result, "status", None), "value", None)
    if status == "ok":
        return "committed"
    return "not_committed"


def commit_status_from_error(
    exc: object,
) -> Literal["committed", "committed_unverified", "not_committed"]:
    """Map a writer/executor exception to structured commit metadata.

    Only explicit structured fields are trusted. Missing/unknown structure fails
    safe to not_committed.
    """

    details = getattr(exc, "details", None)
    if isinstance(details, Mapping):
        structured = _validated_commit_outcome(details.get("commit_outcome"))
        if structured is not None:
            return structured
        reason = details.get("commit_reason")
        if reason in {"post_replacement_failure", "replacement_outcome_indeterminate"}:
            return "committed_unverified"
    return "not_committed"


def release_commit_if_pending(
    authorizer: object | None,
    outcome: Literal[
        "committed",
        "committed_unverified",
        "failed",
        "aborted",
    ],
) -> bool:
    """Release a reservation the writer never reached; report no rollback claim."""

    if authorizer is None or getattr(authorizer, "_released", False):
        return False
    try:
        authorizer.release(outcome)  # type: ignore[attr-defined]
    except ExcelAssistantError:
        return False
    return True


def _with_commit_metadata(response: AssistantResponse, status: str) -> AssistantResponse:
    data = dict(response.data)
    data["commit"] = {"status": status}
    return response.model_copy(update={"data": data})


def attach_pending_metadata(
    response: AssistantResponse,
    descriptor: ResumeDescriptor,
) -> AssistantResponse:
    """Attach the client-visible resume handle and no private authority."""

    data = dict(response.data)
    existing = data.get("context")
    context_data = dict(existing) if isinstance(existing, dict) else {}
    context_data["resume"] = descriptor.model_dump(mode="json")
    data["context"] = context_data
    updated = response.model_copy(update={"data": data})
    return _with_commit_metadata(updated, "not_committed")


def attach_public_metadata(
    response: AssistantResponse,
    context: _ResumeContext | None,
    *,
    status: Literal["reserved", "committed", "committed_unverified", "not_committed"] = "reserved",
) -> AssistantResponse:
    """Attach only non-secret resume/commit metadata to an API envelope."""

    if context is None:
        return response
    data = dict(response.data)
    existing = data.get("context")
    context_data = dict(existing) if isinstance(existing, dict) else {}
    context_data["resume"] = dict(context.public["resume"])
    data["context"] = context_data
    updated = response.model_copy(update={"data": data})
    return _with_commit_metadata(updated, status)


__all__ = [
    "attach_pending_metadata",
    "attach_public_metadata",
    "begin_resume",
    "cancel_clarification",
    "commit_status",
    "commit_status_from_error",
    "prepare_clarification",
    "release_commit_if_pending",
    "reserve_commit",
    "resolve_session_id",
]
