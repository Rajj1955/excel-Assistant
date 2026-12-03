"""Checkpoint 7B unit coverage for server-side cancellation invalidation."""

from __future__ import annotations

import pytest

from excel_assistant import pipeline, pipeline_resume
from excel_assistant.config import AppConfig
from excel_assistant.resume_store import ResumeStore, ResumeTokenError
from excel_assistant.schemas.dialogue import ClarificationAnswer
from tests.unit.test_phase5c_confirmation_authority import _p1_decision

pytestmark = pytest.mark.unit


def _descriptor(
    config: AppConfig,
    store: ResumeStore,
    session_id: str,
    binding_id: str,
):
    descriptor = pipeline_resume.prepare_clarification(
        decision=_p1_decision(),
        session_id=session_id,
        config=config,
        store=store,
        binding_id=binding_id,
    )
    assert descriptor is not None
    return descriptor


def _answer(descriptor, value: str = "confirm") -> ClarificationAnswer:
    return ClarificationAnswer(
        session_id=descriptor.session_id,
        pending_id=descriptor.pending_id,
        token=descriptor.token,
        value=value,
        source="quick_reply",
        binding_id=descriptor.binding_id,
    )


def test_store_cancel_pending_invalidates_only_the_exact_token(config: AppConfig) -> None:
    store = ResumeStore()
    cancelled = _descriptor(config, store, "session-1", "binding-1")
    untouched = _descriptor(config, store, "session-2", "binding-2")

    assert store.cancel_pending(
        cancelled.session_id, cancelled.pending_id, cancelled.binding_id
    )
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(cancelled))

    live = store.consume(_answer(untouched))
    assert live.session_id == "session-2"
    assert live.pending_id == untouched.pending_id


def test_store_cancel_pending_requires_the_exact_binding(config: AppConfig) -> None:
    store = ResumeStore()
    descriptor = _descriptor(config, store, "session-1", "binding-1")

    assert not store.cancel_pending(
        descriptor.session_id, descriptor.pending_id, "binding-other"
    )
    live = store.consume(_answer(descriptor))
    assert live.binding_id == "binding-1"


def test_store_cancel_pending_rejects_non_ascii_binding_without_removal(
    config: AppConfig,
) -> None:
    store = ResumeStore()
    descriptor = _descriptor(config, store, "session-1", "binding-1")

    assert not store.cancel_pending(
        descriptor.session_id, descriptor.pending_id, "bind\u00e9"
    )
    assert store.pending_count() == 1
    assert store.consume(_answer(descriptor)).binding_id == "binding-1"


def test_store_cancel_pending_duplicate_and_stale_attempts_fail_safely(
    config: AppConfig,
) -> None:
    store = ResumeStore()
    old = _descriptor(config, store, "session-1", "binding-old")

    assert store.cancel_pending(old.session_id, old.pending_id, old.binding_id)
    assert not store.cancel_pending(old.session_id, old.pending_id, old.binding_id)

    newer = _descriptor(config, store, "session-1", "binding-new")
    assert not store.cancel_pending(old.session_id, old.pending_id, "binding-new")
    live = store.consume(_answer(newer))
    assert live.pending_id == newer.pending_id


def test_pipeline_cancel_clarification_binds_descriptor_session_and_binding(
    config: AppConfig,
) -> None:
    store = ResumeStore()
    descriptor = _descriptor(config, store, "session-1", "binding-1")

    assert pipeline_resume.cancel_clarification(
        descriptor=descriptor,
        store=store,
        binding_id="binding-1",
    )
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(descriptor))


def test_pipeline_cancel_clarification_rejects_binding_mismatch_without_removal(
    config: AppConfig,
) -> None:
    store = ResumeStore()
    descriptor = _descriptor(config, store, "session-1", "binding-1")

    with pytest.raises(ResumeTokenError) as caught:
        pipeline_resume.cancel_clarification(
            descriptor=descriptor,
            store=store,
            binding_id="binding-other",
        )
    assert "binding" in str(caught.value)
    assert descriptor.token not in str(caught.value)
    assert store.pending_count() == 1

    assert pipeline_resume.cancel_clarification(
        descriptor=descriptor,
        store=store,
        binding_id=descriptor.binding_id,
    )


def test_pipeline_cancel_clarification_rejects_non_ascii_binding_safely(
    config: AppConfig,
) -> None:
    store = ResumeStore()
    descriptor = _descriptor(config, store, "session-1", "binding-1")

    with pytest.raises(ResumeTokenError) as caught:
        pipeline_resume.cancel_clarification(
            descriptor=descriptor,
            store=store,
            binding_id="bind\u00e9",
        )
    assert "binding" in str(caught.value)
    assert descriptor.token not in str(caught.value)
    assert store.pending_count() == 1


def test_pipeline_cancel_clarification_rejects_unvalidated_descriptor() -> None:
    store = ResumeStore()
    with pytest.raises(ResumeTokenError):
        pipeline_resume.cancel_clarification(
            descriptor={"session_id": "session-1", "pending_id": "pc_01"},
            store=store,
        )


def test_public_pipeline_facade_invalidates_only_the_exact_pending(
    config: AppConfig,
) -> None:
    store = ResumeStore()
    cancelled = _descriptor(config, store, "session-1", "binding-1")
    untouched = _descriptor(config, store, "session-2", "binding-2")

    assert pipeline.cancel_clarification(
        descriptor=cancelled,
        resume_store=store,
        binding_id="binding-1",
    )
    with pytest.raises(ResumeTokenError):
        store.consume(_answer(cancelled))

    assert store.pending_count() == 1
    assert store.consume(_answer(untouched)).session_id == "session-2"


def test_public_pipeline_facade_rejects_unvalidated_descriptor_without_leaking() -> None:
    store = ResumeStore()
    with pytest.raises(ResumeTokenError) as caught:
        pipeline.cancel_clarification(
            descriptor={"token": "secret-token-value"},
            resume_store=store,
        )

    assert "secret-token-value" not in str(caught.value)
    assert store.pending_count() == 0
