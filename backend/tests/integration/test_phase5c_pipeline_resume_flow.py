"""Checkpoint 5 end-to-end tests for opt-in clarification resume."""

from __future__ import annotations

import hashlib
import threading
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any, Callable

import pytest
from openpyxl import Workbook, load_workbook

from excel_assistant import pipeline as pipeline_module
from excel_assistant import pipeline_resume
from excel_assistant.config import AppConfig, OrchestrationConfig
from excel_assistant.enums import WritePolicy
from excel_assistant.errors import ExecutionError
from excel_assistant.pipeline import run_query
from excel_assistant.resume_store import ResumeStore
from excel_assistant.schemas.dialogue import ClarificationAnswer
from tests.unit.test_phase5c_confirmation_authority import FakeClock

pytestmark = pytest.mark.integration

_P1_QUERY = "do not sum salary"
_P2_QUERY = "sum salary"
_FORBIDDEN_KEYS = frozenset(
    {
        "proof",
        "grant",
        "reservation",
        "reservation_id",
        "_proof",
        "_confirmation_grant",
        "confirmation_grant",
    }
)


def _workbook(tmp_path: Path, name: str = "book.xlsx") -> Path:
    path = tmp_path / name
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["salary", "region"])
    sheet.append([100, "West"])
    sheet.append([70, "East"])
    sheet.append([50, "West"])
    workbook.save(path)
    workbook.close()
    return path


def _config(base: AppConfig, *, threshold: float | None = None) -> AppConfig:
    update: dict[str, Any] = {
        "orchestration": OrchestrationConfig(semantic_enabled=False)
    }
    if threshold is not None:
        update["confidence"] = base.confidence.model_copy(
            update={"intent_threshold": threshold}
        )
    return base.model_copy(update=update)


def _resume_config(base: AppConfig) -> AppConfig:
    """Change the bound configuration without changing query interpretation."""

    config = _config(base)
    return config.model_copy(
        update={
            "write": config.write.model_copy(update={"output_suffix": "_resumed.xlsx"})
        }
    )


def _initial(
    query: str,
    source: Path,
    config: AppConfig,
    store: ResumeStore,
    *,
    session_id: str = "lib-1",
    binding_id: str | None = None,
) -> Any:
    return run_query(
        query,
        source,
        session_id=session_id,
        config=config,
        write_policy=WritePolicy.COPY_ONLY,
        resume_store=store,
        binding_id=binding_id,
    )


def _descriptor(response: Any) -> dict[str, Any]:
    return dict(response.data["context"]["resume"])


def _answer(
    descriptor: dict[str, Any],
    value: str,
    *,
    source: str = "quick_reply",
    **overrides: Any,
) -> ClarificationAnswer:
    payload: dict[str, Any] = {
        "session_id": descriptor["session_id"],
        "pending_id": descriptor["pending_id"],
        "token": descriptor["token"],
        "value": value,
        "source": source,
        "binding_id": descriptor.get("binding_id"),
    }
    payload.update(overrides)
    return ClarificationAnswer.model_validate(payload)


def _resume(
    query: str,
    source: Path,
    config: AppConfig,
    store: ResumeStore,
    answer: ClarificationAnswer,
    *,
    session_id: str | None = "lib-1",
    binding_id: str | None = None,
) -> Any:
    return run_query(
        query,
        source,
        session_id=session_id,
        config=config,
        write_policy=WritePolicy.COPY_ONLY,
        resume_store=store,
        clarification_answer=answer,
        binding_id=binding_id,
    )


def _walk(value: Any) -> Any:
    if isinstance(value, dict):
        for key, item in value.items():
            yield str(key)
            yield from _walk(item)
    elif isinstance(value, (list, tuple)):
        for item in value:
            yield from _walk(item)


def _assert_no_authority_material(payload: Any, *, token: bool = False) -> None:
    forbidden = set(_FORBIDDEN_KEYS)
    if not token:
        forbidden.add("token")
    for key in _walk(payload):
        assert key not in forbidden
    text = repr(payload)
    for marker in ("ResumeProof", "CommitReservation", "confirmation_grant"):
        assert marker not in text


def _shasum(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class _StagedAuthorizer:
    """Protocol-preserving spy that can fail a writer checkpoint."""

    def __init__(
        self,
        inner: Any,
        *,
        fail_stage: str | None = None,
        break_context: bool = False,
        outcomes: list[str] | None = None,
    ) -> None:
        self._inner = inner
        self._fail_stage = fail_stage
        self._break_context = break_context
        self._outcomes = outcomes if outcomes is not None else []
        self._released = False

    def _matches_context(self, **context: object) -> bool:
        if self._break_context:
            return False
        return bool(self._inner._matches_context(**context))

    def validate(self, stage: str) -> None:
        if stage == self._fail_stage:
            raise ExecutionError(
                "simulated checkpoint failure",
                details={"commit_reason": "simulated_checkpoint_failure"},
            )
        self._inner.validate(stage)

    def release(self, outcome: str) -> None:
        if self._released:
            raise ExecutionError("reservation was already released")
        self._released = True
        self._outcomes.append(outcome)
        self._inner.release(outcome)


def _patch_reserve(
    monkeypatch: pytest.MonkeyPatch,
    **options: Any,
) -> list[str]:
    original = pipeline_resume.reserve_commit
    outcomes: list[str] = []

    def reserve(**kwargs: Any) -> Any:
        inner = original(**kwargs)
        return _StagedAuthorizer(inner, outcomes=outcomes, **options)

    monkeypatch.setattr(pipeline_resume, "reserve_commit", reserve)
    return outcomes


def test_normal_query_is_unchanged_without_resume_store(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    before = _shasum(source)

    response = run_query(
        _P2_QUERY,
        source,
        session_id="lib-normal",
        config=_config(config),
        write_policy=WritePolicy.COPY_ONLY,
    )

    assert response.status.value == "ok"
    assert response.session_id == "lib-normal"
    assert response.data["execution"]["status"] == "ok"
    assert "resume" not in response.data.get("context", {})
    assert "commit" not in response.data
    assert _shasum(source) == before


def test_initial_clarify_has_no_workbook_access(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    calls: list[str] = []

    def forbidden(*args: Any, **kwargs: Any) -> Any:
        calls.append("workbook")
        raise AssertionError("initial clarification must not access the workbook")

    monkeypatch.setattr(pipeline_module, "load_workbook_schema", forbidden)
    monkeypatch.setattr(pipeline_module, "open_workbook_source", forbidden)

    response = _initial(_P1_QUERY, source, _config(config), ResumeStore())

    assert response.status.value == "clarification_required"
    assert not calls
    descriptor = _descriptor(response)
    assert descriptor["binding_id"] is None
    assert descriptor["allow_free_text"] is False
    assert descriptor["kind"] == "confirm_interpretation"
    assert response.data["commit"] == {"status": "not_committed"}
    _assert_no_authority_material(response.model_dump(mode="json"), token=True)


def test_p1_resume_executes_with_exact_waiver(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config)
    store = ResumeStore(store_id="p1-store")
    initial = _initial(_P1_QUERY, source, active_config, store)
    descriptor = _descriptor(initial)

    response = _resume(
        _P1_QUERY, source, active_config, store, _answer(descriptor, "confirm")
    )

    assert response.status.value == "ok"
    assert response.data["execution"]["status"] == "ok"
    assert response.data["commit"]["status"] == "committed"
    assert response.data["context"]["resume"]["eligibility"] == "operation_negation"
    assert response.data["context"]["resume"]["waived_warning"] is True
    assert "token" not in response.data["context"]["resume"]
    _assert_no_authority_material(response.model_dump(mode="json"))


def test_p2_resume_executes_without_waiver(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config, threshold=0.99)
    store = ResumeStore(store_id="p2-store")
    initial = _initial(_P2_QUERY, source, active_config, store)
    descriptor = _descriptor(initial)
    assert [reply.value for reply in initial.quick_replies] == [
        "aggregate",
        "rephrase",
    ]

    response = _resume(
        _P2_QUERY, source, active_config, store, _answer(descriptor, "aggregate")
    )

    assert response.status.value == "ok"
    assert response.data["execution"]["status"] == "ok"
    assert response.data["commit"]["status"] == "committed"
    assert (
        response.data["context"]["resume"]["eligibility"]
        == "rules_weaker_than_threshold"
    )
    assert response.data["context"]["resume"]["waived_warning"] is False
    _assert_no_authority_material(response.model_dump(mode="json"))


def test_non_confirmable_decisions_emit_no_resume_handle(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    store = ResumeStore(store_id="non-confirmable")
    queries = (
        "filter rows",
        "pivot salary by region",
        "show me a chart of salary",
    )
    for query in queries:
        response = _initial(query, source, _config(config), store)
        assert "resume" not in response.data.get("context", {})
        assert "commit" not in response.data
        if response.status.value == "clarification_required":
            assert response.data.get("execution") is None


def test_wrong_option_and_free_text_answers_are_rejected(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config)
    cases = (
        ("wrong-option", "cancel", "confirmation_eligibility_error", "quick_reply"),
        ("free-text", _P1_QUERY, "resume_token_error", "free_text"),
    )
    for store_id, value, expected_code, source_kind in cases:
        store = ResumeStore(store_id=store_id)
        descriptor = _descriptor(_initial(_P1_QUERY, source, active_config, store))
        answer = _answer(descriptor, value, source=source_kind)
        response = _resume(_P1_QUERY, source, active_config, store, answer)
        assert response.status.value == "error"
        assert response.error is not None
        assert response.error.code == expected_code


def test_replay_forged_modified_and_expired_evidence_is_rejected(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config)
    clock = FakeClock()
    store = ResumeStore(store_id="replay-store", ttl_seconds=10.0, clock=clock)
    descriptor = _descriptor(_initial(_P1_QUERY, source, active_config, store))

    ok = _resume(
        _P1_QUERY, source, active_config, store, _answer(descriptor, "confirm")
    )
    assert ok.status.value == "ok"

    replay = _resume(
        _P1_QUERY,
        source,
        active_config,
        store,
        _answer(descriptor, "confirm"),
    )
    assert replay.status.value == "error"
    assert replay.error is not None
    assert replay.error.code == "resume_token_error"

    forged_store = ResumeStore(store_id="forged-store")
    forged_descriptor = _descriptor(
        _initial(_P1_QUERY, source, active_config, forged_store)
    )
    forged = _resume(
        _P1_QUERY,
        source,
        active_config,
        forged_store,
        _answer(forged_descriptor, "confirm", token="forged-token"),
    )
    assert forged.error is not None
    assert forged.error.code == "resume_token_error"

    modified_store = ResumeStore(store_id="modified-store")
    modified_descriptor = _descriptor(
        _initial(_P1_QUERY, source, active_config, modified_store)
    )
    modified = _resume(
        _P1_QUERY,
        source,
        active_config,
        modified_store,
        _answer(modified_descriptor, "confirm", pending_id="pc_modified"),
    )
    assert modified.error is not None
    assert modified.error.code == "resume_token_error"

    expired_store = ResumeStore(store_id="expired-store", ttl_seconds=1.0, clock=clock)
    expired_descriptor = _descriptor(
        _initial(_P1_QUERY, source, active_config, expired_store)
    )
    clock.value += 2.0
    expired = _resume(
        _P1_QUERY,
        source,
        active_config,
        expired_store,
        _answer(expired_descriptor, "confirm"),
    )
    assert expired.error is not None
    assert expired.error.code == "resume_token_error"


def test_mismatched_session_binding_epoch_query_and_config_are_rejected(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config)

    store = ResumeStore(store_id="identity-store")
    descriptor = _descriptor(
        _initial(
            _P1_QUERY,
            source,
            active_config,
            store,
            session_id="lib-session",
            binding_id="upload-1",
        )
    )
    answer = _answer(descriptor, "confirm")
    for label, kwargs in (
        ("session", {"session_id": "lib-other"}),
        ("binding", {"binding_id": "upload-other"}),
        ("query", {"query": "sum salary"}),
        ("config", {"config": _resume_config(config)}),
    ):
        response = _resume(
            kwargs.pop("query", _P1_QUERY),
            source,
            kwargs.pop("config", active_config),
            store,
            answer,
            **kwargs,
        )
        assert response.status.value == "error"
        assert response.error is not None
        assert response.error.code in {
            "resume_token_error",
            "confirmation_evidence_error",
        }

    epoch_store = ResumeStore(store_id="epoch-store")
    epoch_descriptor = _descriptor(
        _initial(_P1_QUERY, source, active_config, epoch_store, session_id="lib-epoch")
    )
    # Simulate an epoch advanced elsewhere while the bearer token is still held.
    epoch_store._session_epochs["lib-epoch"] += 1
    stale = _resume(
        _P1_QUERY,
        source,
        active_config,
        epoch_store,
        _answer(epoch_descriptor, "confirm"),
        session_id="lib-epoch",
    )
    assert stale.error is not None
    assert stale.error.code == "resume_epoch_error"


def test_duplicate_and_concurrent_resumes_consume_once(
    tmp_path: Path, config: AppConfig
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config)
    store = ResumeStore(store_id="race-store")
    descriptor = _descriptor(_initial(_P1_QUERY, source, active_config, store))
    answer = _answer(descriptor, "confirm")
    barrier = threading.Barrier(2)

    def attempt() -> Any:
        barrier.wait()
        return _resume(_P1_QUERY, source, active_config, store, answer)

    with ThreadPoolExecutor(max_workers=2) as executor:
        futures = [executor.submit(attempt) for _ in range(2)]
        responses = [future.result() for future in futures]

    statuses = sorted(response.status.value for response in responses)
    assert statuses == ["error", "ok"]
    assert store.pending_count() == 0


def test_executor_receives_reservation_only_for_resume(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config)
    original = pipeline_module.execute_validated_plan_detailed
    received: list[Any] = []

    def spy(*args: Any, **kwargs: Any) -> Any:
        received.append(kwargs.get("commit_authorizer"))
        return original(*args, **kwargs)

    monkeypatch.setattr(pipeline_module, "execute_validated_plan_detailed", spy)

    assert run_query(
        _P2_QUERY,
        source,
        session_id="lib-normal",
        config=active_config,
        write_policy=WritePolicy.COPY_ONLY,
    ).status.value == "ok"

    store = ResumeStore(store_id="handoff-store")
    descriptor = _descriptor(_initial(_P1_QUERY, source, active_config, store))
    assert _resume(
        _P1_QUERY, source, active_config, store, _answer(descriptor, "confirm")
    ).status.value == "ok"

    assert received[0] is None
    assert received[1] is not None
    assert "super-secret" not in repr(received[1])
    assert hasattr(received[1], "_matches_context")


def test_writer_rejects_missing_or_mismatched_authorization(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config)

    class IncompleteAuthorizer:
        def validate(self, stage: str) -> None:
            return None

        def release(self, outcome: str) -> None:
            return None

    store = ResumeStore(store_id="bad-authorizer")
    descriptor = _descriptor(_initial(_P1_QUERY, source, active_config, store))

    monkeypatch.setattr(
        pipeline_resume, "reserve_commit", lambda **kwargs: IncompleteAuthorizer()
    )
    invalid = _resume(
        _P1_QUERY, source, active_config, store, _answer(descriptor, "confirm")
    )
    assert invalid.status.value == "error"
    assert invalid.error is not None
    errors = " ".join(str(item) for item in invalid.error.details["errors"])
    assert "does not implement the writer checkpoint protocol" in errors

    mismatch_store = ResumeStore(store_id="mismatch-store")
    mismatch_descriptor = _descriptor(
        _initial(_P1_QUERY, source, active_config, mismatch_store)
    )
    outcomes = _patch_reserve(monkeypatch, break_context=True)
    mismatch = _resume(
        _P1_QUERY,
        source,
        active_config,
        mismatch_store,
        _answer(mismatch_descriptor, "confirm"),
    )
    assert mismatch.status.value == "error"
    assert mismatch.error is not None
    errors = " ".join(str(item) for item in mismatch.error.details["errors"])
    assert "commit reservation does not match this workbook write" in errors
    assert mismatch.data["commit"]["status"] == "not_committed"
    assert outcomes == ["failed"]


def test_failure_before_replacement_reports_not_committed(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    before = _shasum(source)
    active_config = _config(config)
    store = ResumeStore(store_id="pre-replace-store")
    descriptor = _descriptor(_initial(_P1_QUERY, source, active_config, store))
    outcomes = _patch_reserve(monkeypatch, fail_stage="pre_replace")

    response = _resume(
        _P1_QUERY, source, active_config, store, _answer(descriptor, "confirm")
    )

    assert response.status.value == "error"
    assert response.error is not None
    assert response.error.code == "execution_failed"
    assert response.data["commit"]["status"] == "not_committed"
    assert outcomes == ["failed"]
    assert _shasum(source) == before


def test_failure_after_replacement_reports_unverified_commit(
    tmp_path: Path, config: AppConfig, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _workbook(tmp_path)
    active_config = _config(config)
    store = ResumeStore(store_id="post-replace-store")
    descriptor = _descriptor(_initial(_P1_QUERY, source, active_config, store))
    outcomes = _patch_reserve(monkeypatch, fail_stage="post_replace")

    response = _resume(
        _P1_QUERY, source, active_config, store, _answer(descriptor, "confirm")
    )

    assert response.status.value == "error"
    assert response.error is not None
    assert response.error.code == "execution_failed"
    errors = " ".join(str(item) for item in response.error.details["errors"])
    assert "may already have changed; no rollback is claimed" in errors
    assert response.data["commit"]["status"] == "committed_unverified"
    assert outcomes == ["committed_unverified"]
    _assert_no_authority_material(response.model_dump(mode="json"))
