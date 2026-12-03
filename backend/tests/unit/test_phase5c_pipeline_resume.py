"""Checkpoint 5 unit tests for the backend resume integration adapter."""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path
from typing import Any

import pytest
from pydantic import ValidationError

from excel_assistant import commit_authority as commit_authority_module
from excel_assistant import pipeline_resume
from excel_assistant.config import AppConfig, load_config
from excel_assistant.enums import Decision
from excel_assistant.errors import ExecutionError
from excel_assistant.pipeline_session import (
    ConfirmationAuthority,
    ConfirmationEvidenceError,
    _pending_confirmation_provenance,
)
from excel_assistant.resume_store import ResumeStore, ResumeTokenError
from excel_assistant.schemas.confidence import (
    ConfidenceBand,
    ConfidenceDecision,
    ConfidenceSource,
    _waived_confirmation_warning,
)
from excel_assistant.schemas.dialogue import ClarificationAnswer, QuickReply
from excel_assistant.schemas.resume import (
    CONFIRMABLE_OPERATION_NEGATION_WARNING,
    CommitReservation,
    ConfirmationEligibility,
)
from tests.unit.test_phase5c_confirmation_authority import (
    FakeClock,
    _consume,
    _p1_decision,
    _p1_provenance,
    _p2_decision,
    _snapshot,
)

pytestmark = pytest.mark.unit

_FINGERPRINT = "a" * 64


def test_resolve_session_id_is_explicit_or_fresh_or_answer_bound() -> None:
    explicit = pipeline_resume.resolve_session_id(None, "lib-1")
    generated = pipeline_resume.resolve_session_id(None, None)
    answer = ClarificationAnswer(
        session_id="lib-answer",
        pending_id="pc_01",
        token="t",
        value="confirm",
        source="quick_reply",
    )

    assert explicit == "lib-1"
    assert generated.startswith("lib-")
    assert len(generated) > len("lib-")
    assert pipeline_resume.resolve_session_id(answer, None) == "lib-answer"
    with pytest.raises(ResumeTokenError, match="session"):
        pipeline_resume.resolve_session_id(answer, "lib-other")
    with pytest.raises(ResumeTokenError):
        pipeline_resume.resolve_session_id("not-an-answer", None)


def test_pending_provenance_accepts_only_exact_p1_and_p2_evidence() -> None:
    p1 = _pending_confirmation_provenance(
        _p1_decision(), config_fingerprint=_FINGERPRINT
    )
    p2 = _pending_confirmation_provenance(
        _p2_decision(), config_fingerprint=_FINGERPRINT
    )

    assert p1 is not None
    assert p1.eligibility is ConfirmationEligibility.OPERATION_NEGATION
    assert p1.warning == CONFIRMABLE_OPERATION_NEGATION_WARNING
    assert p1.option_values == ("confirm", "cancel")
    assert p2 is not None
    assert p2.eligibility is ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD
    assert p2.rule_confidence == 0.65
    assert p2.threshold == 0.70

    semantic_p1 = _p1_decision().model_copy(
        update={"source": ConfidenceSource.SEMANTIC}
    )
    hard_blocker = _p2_decision(warnings=("unresolved-filter-field: region",))
    ambiguous = _p2_decision().model_copy(
        update={
            "confidence": _p2_decision().confidence.model_copy(
                update={"ambiguity": 1.0}
            )
        }
    )
    bad_reason = _p2_decision(
        reason="rules-weaker-than-threshold: confidence 0.65 < 0.70 extra"
    )
    for decision in (semantic_p1, hard_blocker, ambiguous, bad_reason):
        assert (
            _pending_confirmation_provenance(
                decision, config_fingerprint=_FINGERPRINT
            )
            is None
        )

    with pytest.raises(ConfirmationEvidenceError):
        _pending_confirmation_provenance(_p1_decision(), config_fingerprint="bad")


def test_prepare_clarification_creates_one_pending_entry(
    config: AppConfig,
) -> None:
    store = ResumeStore(store_id="adapter-1", ttl_seconds=60.0)
    descriptor = pipeline_resume.prepare_clarification(
        decision=_p1_decision(),
        session_id="s-1",
        config=config,
        store=store,
        binding_id="upload-1",
    )

    assert descriptor is not None
    assert descriptor.session_id == "s-1"
    assert descriptor.pending_id.startswith("pc_")
    assert descriptor.binding_id == "upload-1"
    assert store.pending_count() == 1
    assert pipeline_resume.prepare_clarification(
        decision=_p1_decision().model_copy(update={"decision": Decision.PROCEED}),
        session_id="s-1",
        config=config,
        store=store,
    ) is None
    with pytest.raises(ResumeTokenError):
        pipeline_resume.prepare_clarification(
            decision=_p1_decision(),
            session_id="s-1",
            config=config,
            store=object(),
        )


def test_begin_resume_promotes_exact_p1_and_p2_evidence(config: AppConfig) -> None:
    for decision, value, warning in (
        (_p1_decision(), "confirm", CONFIRMABLE_OPERATION_NEGATION_WARNING),
        (_p2_decision(), "aggregate", None),
    ):
        store = ResumeStore(store_id="adapter-2", ttl_seconds=60.0)
        descriptor = pipeline_resume.prepare_clarification(
            decision=decision,
            session_id="s-2",
            config=config,
            store=store,
        )
        assert descriptor is not None
        answer = ClarificationAnswer(
            session_id=descriptor.session_id,
            pending_id=descriptor.pending_id,
            token=descriptor.token,
            value=value,
            source="quick_reply",
            binding_id=descriptor.binding_id,
        )
        context = pipeline_resume.begin_resume(
            query=decision.raw_query,
            decision=decision,
            config=config,
            answer=answer,
            store=store,
            session_id="s-2",
        )

        assert context.confirmed.decision is Decision.PROCEED
        assert context.public["resume"]["waived_warning"] is (warning is not None)
        assert _waived_confirmation_warning(context.confirmed) == warning
        assert not any(
            key in context.public["resume"]
            for key in ("token", "proof", "grant", "reservation")
        )


def test_begin_resume_rejects_mismatched_session_and_stored_evidence(
    config: AppConfig,
) -> None:
    decision = _p1_decision()
    store = ResumeStore(store_id="adapter-3", ttl_seconds=60.0)
    descriptor = pipeline_resume.prepare_clarification(
        decision=decision, session_id="s-3", config=config, store=store
    )
    assert descriptor is not None
    answer = ClarificationAnswer(
        session_id="s-3",
        pending_id=descriptor.pending_id,
        token=descriptor.token,
        value="confirm",
        source="quick_reply",
    )

    with pytest.raises(ResumeTokenError, match="session"):
        pipeline_resume.begin_resume(
            query=decision.raw_query,
            decision=decision,
            config=config,
            answer=answer,
            store=store,
            session_id="s-other",
        )
    with pytest.raises(ConfirmationEvidenceError, match="changed"):
        pipeline_resume.begin_resume(
            query=decision.raw_query,
            decision=_p1_decision().model_copy(
                update={"reasons": ("operation-negated: different",)}
            ),
            config=config,
            answer=answer,
            store=store,
            session_id="s-3",
        )


def test_commit_status_maps_results_without_claiming_rollback() -> None:
    class Result:
        def __init__(
            self,
            status: str,
            message: str,
            errors: tuple[str, ...] = (),
            commit_outcome: str | None = None,
        ) -> None:
            class Status:
                value = status

            self.status = Status()
            self.message = message
            self.errors = errors
            self.commit_outcome = commit_outcome

    assert pipeline_resume.commit_status(Result("ok", "done")) == "committed"
    assert pipeline_resume.commit_status(Result("failed", "bad")) == "not_committed"
    assert (
        pipeline_resume.commit_status(
            Result("failed", "arbitrary wording", commit_outcome="committed_unverified")
        )
        == "committed_unverified"
    )
    assert (
        pipeline_resume.commit_status(
            Result(
                "failed",
                "commit_reason: post_replacement_failure may already have changed",
                ("commit_reason: post_replacement_failure",),
            )
        )
        == "not_committed"
    )


def test_commit_status_from_error_uses_structured_outcome_only() -> None:
    from excel_assistant.errors import ExecutionError

    assert (
        pipeline_resume.commit_status_from_error(
            ExecutionError("arbitrary wording", details={"commit_outcome": "committed_unverified"})
        )
        == "committed_unverified"
    )
    assert (
        pipeline_resume.commit_status_from_error(
            ExecutionError(
                "wording changed",
                details={
                    "commit_reason": "replacement_outcome_indeterminate",
                    "commit_outcome": "committed_unverified",
                },
            )
        )
        == "committed_unverified"
    )
    assert (
        pipeline_resume.commit_status_from_error(
            ExecutionError("arbitrary wording", details={"commit_reason": "other"})
        )
        == "not_committed"
    )


def test_private_contexts_do_not_expose_authority_material() -> None:
    store = ResumeStore(store_id="adapter-4", ttl_seconds=60.0)
    decision = _p1_decision()
    descriptor = pipeline_resume.prepare_clarification(
        decision=decision, session_id="s-4", config=load_config(), store=store
    )
    assert descriptor is not None
    answer = ClarificationAnswer(
        session_id="s-4",
        pending_id=descriptor.pending_id,
        token=descriptor.token,
        value="confirm",
        source="quick_reply",
    )
    context = pipeline_resume.begin_resume(
        query=decision.raw_query,
        decision=decision,
        config=load_config(),
        answer=answer,
        store=store,
        session_id="s-4",
    )

    assert repr(context) == "<ResumeContext>"
    assert descriptor.token not in repr(context)
    assert not any(
        key in context.public["resume"]
        for key in ("token", "proof", "grant", "reservation")
    )
    reservation = CommitReservation(
        store_id="store-1",
        session_id="s-4",
        epoch=1,
        reservation_id="super-secret-id",
    )
    assert "super-secret-id" not in repr(reservation)


def test_consumed_evidence_repr_redacts_bearer_material() -> None:
    _, consumed = _consume(
        _snapshot(
            _p1_decision(),
            _p1_provenance(),
            session_id="s-repr",
            pending_id="pc_01",
        ),
        value="confirm",
    )

    text = repr(consumed)
    assert "ConsumedClarification" in text
    assert consumed.answer.token not in text
    assert "ResumeProof" not in text
    assert "proof=" not in text


def test_commit_replay_history_is_bounded_and_fails_closed(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(commit_authority_module, "_MAX_RETAINED_PER_SESSION", 2)
    clock = FakeClock()
    store = ResumeStore(store_id="adapter-5", ttl_seconds=10.0, clock=clock)
    authority = commit_authority_module.CommitAuthority(
        store, ttl_seconds=10.0, clock=clock
    )

    _, consumed = _consume(
        _snapshot(
            _p1_decision(),
            _p1_provenance(),
            session_id="s-5",
            pending_id="pc_01",
        ),
        value="confirm",
        store=store,
        clock=clock,
    )
    confirmed = ConfirmationAuthority(store).issue(consumed)
    authorizer = authority.reserve(
        consumed=consumed,
        confirmed=confirmed,
        workbook_hash="b" * 64,
        workbook_id="wb_" + "b" * 32,
        plan_hash="c" * 64,
        output_path=tmp_path / "out.xlsx",
    )
    authorizer.release("committed")

    _, consumed = _consume(
        _snapshot(
            _p1_decision(),
            _p1_provenance(),
            session_id="s-5",
            pending_id="pc_02",
        ),
        value="confirm",
        store=store,
        clock=clock,
    )
    confirmed = ConfirmationAuthority(store).issue(consumed)
    with pytest.raises(ExecutionError) as exc_info:
        authority.reserve(
            consumed=consumed,
            confirmed=confirmed,
            workbook_hash="b" * 64,
            workbook_id="wb_" + "b" * 32,
            plan_hash="d" * 64,
            output_path=tmp_path / "out.xlsx",
        )
    assert exc_info.value.details["commit_reason"] == "commit_history_full"
    assert authority.retained_history_count() == 2


def test_stored_decision_is_validated_not_compared_as_frozen_json(
    config: AppConfig,
) -> None:
    decision = _p1_decision()
    store = ResumeStore(store_id="adapter-6", ttl_seconds=60.0)
    descriptor = pipeline_resume.prepare_clarification(
        decision=decision, session_id="s-6", config=config, store=store
    )
    assert descriptor is not None
    answer = ClarificationAnswer(
        session_id="s-6",
        pending_id=descriptor.pending_id,
        token=descriptor.token,
        value="confirm",
        source="quick_reply",
    )

    context = pipeline_resume.begin_resume(
        query=decision.raw_query,
        decision=decision,
        config=config,
        answer=answer,
        store=store,
        session_id="s-6",
    )
    assert context.confirmed.decision is Decision.PROCEED
