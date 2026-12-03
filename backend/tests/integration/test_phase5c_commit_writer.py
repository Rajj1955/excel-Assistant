"""Checkpoint 4 integration tests for reserved writer commits."""

from __future__ import annotations

import hashlib
import threading
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook, load_workbook

from excel_assistant.commit_authority import CommitAuthority
from excel_assistant.config import AppConfig
from excel_assistant.enums import WritePolicy
from excel_assistant.errors import ExecutionError
from excel_assistant.execution import writer as writer_module
from excel_assistant.execution.executor import execute_validated_plan
from excel_assistant.execution.writer import (
    WriteOutcome,
    resolve_output_path,
    resolve_pivot_recipe_path,
    write_execution_result,
)
from excel_assistant.pipeline_session import ConfirmationAuthority
from excel_assistant.schemas.execution import AuditEntry, FormulaSpec, IndependentValue
from excel_assistant.workbook import load_workbook_schema
from excel_assistant.workbook.source import open_workbook_source
from tests.unit.test_phase5c_confirmation_authority import (
    FakeClock,
    _consume,
    _p1_decision,
    _p1_provenance,
    _snapshot,
)
from tests.unit.test_execution_executor import _make_workbook, _planned
from tests.unit.test_execution_pivot_writer import (
    _artifact as pivot_artifact,
)
from tests.unit.test_execution_pivot_writer import (
    _data as pivot_data,
)
from tests.unit.test_execution_pivot_writer import (
    _source as pivot_source,
)

pytestmark = pytest.mark.integration

_PLAN_HASH = "c" * 64


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _source(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet["A1"] = "salary"
    sheet["A2"] = 10
    sheet["A3"] = 20
    workbook.save(path)
    return path.resolve()


def _audit() -> AuditEntry:
    return AuditEntry(
        query="sum salary",
        plan_id="plan-commit",
        ast_hash=_PLAN_HASH,
        source_path="source.xlsx",
    )


def _pivot_audit() -> AuditEntry:
    return AuditEntry(
        query="sum of salary by department",
        plan_id="plan-commit-pivot",
        ast_hash="a" * 64,
        source_path="source.xlsx",
    )


def _formula() -> FormulaSpec:
    return FormulaSpec(
        formula="=SUM(A2:A3)",
        target_sheet="Employees",
        target_cell="B2",
        explanation="sum salary",
        functions_used=("SUM",),
    )


class RecordingAuthorizer:
    """Thin protocol-preserving spy around a real private authorizer."""

    def __init__(self, inner: object, *, fail_stage: str | None = None) -> None:
        self._inner = inner
        self._fail_stage = fail_stage
        self.stages: list[str] = []
        self.outcomes: list[str] = []

    def _matches_context(self, **context: object) -> bool:
        matcher = getattr(self._inner, "_matches_context")
        return bool(matcher(**context))

    def validate(self, stage: str) -> None:
        self.stages.append(stage)
        if stage == self._fail_stage:
            raise ExecutionError(
                "simulated post-replace checkpoint failure",
                details={"commit_reason": "simulated_checkpoint_failure"},
            )
        getattr(self._inner, "validate")(stage)

    def release(self, outcome: str) -> None:
        self.outcomes.append(outcome)
        getattr(self._inner, "release")(outcome)


def _reserved_authorizer(
    source_path: Path,
    output_path: Path,
    *,
    clock: FakeClock | None = None,
    fail_stage: str | None = None,
    plan_hash: str = _PLAN_HASH,
) -> tuple[CommitAuthority, RecordingAuthorizer]:
    clock = clock or FakeClock()
    store, consumed = _consume(
        _snapshot(_p1_decision(), _p1_provenance()),
        value="confirm",
        clock=clock,
    )
    confirmed = ConfirmationAuthority(store).issue(consumed)
    authority = CommitAuthority(store, clock=clock, ttl_seconds=10.0)
    workbook_hash = _sha256(source_path)
    inner = authority.reserve(
        consumed=consumed,
        confirmed=confirmed,
        workbook_hash=workbook_hash,
        workbook_id=f"wb_{workbook_hash[:32]}",
        plan_hash=plan_hash,
        output_path=output_path,
    )
    return authority, RecordingAuthorizer(inner, fail_stage=fail_stage)


def test_validated_plan_execution_releases_a_committed_reservation(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _make_workbook(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    plan = _planned(config, schema)
    with open_workbook_source(source_path, config=config) as source:
        output_path = resolve_output_path(source.path, config)
        authority, recording = _reserved_authorizer(
            source.path,
            output_path,
            fail_stage=None,
            plan_hash=plan.plan_hash,
        )
        result = execute_validated_plan(
            plan,
            source,
            schema,
            config,
            commit_authorizer=recording,
        )

    assert result.status.value == "ok"
    assert result.output_path is not None
    assert Path(result.output_path).exists()
    assert recording.stages == ["pre_backup", "pre_replace", "post_replace"]
    assert recording.outcomes == ["committed"]
    assert authority.active_reservation_count() == 0


def test_writer_rejects_a_reservation_bound_to_another_workbook(
    config: AppConfig, tmp_path: Path
) -> None:
    reserved_source = _source(tmp_path / "reserved.xlsx")
    reserved_output = resolve_output_path(reserved_source, config)
    authority, recording = _reserved_authorizer(reserved_source, reserved_output)

    other_source = _source(tmp_path / "other.xlsx")
    before = other_source.read_bytes()

    with pytest.raises(ExecutionError, match="context_mismatch|does not match"):
        write_execution_result(
            other_source,
            _audit(),
            config=config,
            formula=_formula(),
            value=IndependentValue(value=30),
            commit_authorizer=recording,
        )

    assert other_source.read_bytes() == before
    assert recording.outcomes == ["failed"]
    assert authority.active_reservation_count() == 0


def test_failure_before_replacement_releases_failed_without_uncertainty_claim(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = _source(tmp_path / "book.xlsx")
    destination = resolve_output_path(source, config)
    authority, recording = _reserved_authorizer(source, destination)

    def fail_replace(source_path: Path, destination_path: Path) -> None:
        raise ExecutionError("simulated replacement failure")

    monkeypatch.setattr(writer_module, "_atomic_replace", fail_replace)

    with pytest.raises(ExecutionError) as caught:
        write_execution_result(
            source,
            _audit(),
            config=config,
            formula=_formula(),
            value=IndependentValue(value=30),
            commit_authorizer=recording,
        )

    assert caught.value.details.get("commit_outcome") in (None, "not_committed")
    assert caught.value.details.get("commit_reason") != "post_replacement_failure"
    assert recording.outcomes == ["failed"]
    assert authority.active_reservation_count() == 0
    assert not destination.exists()


def test_pre_replacement_validation_failure_reports_not_committed(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    destination = resolve_output_path(source, config)
    authority, recording = _reserved_authorizer(source, destination)
    before = source.read_bytes()

    with pytest.raises(ExecutionError) as caught:
        write_execution_result(
            source,
            AuditEntry(
                query="sum salary",
                plan_id="plan-commit",
                ast_hash="different-plan-hash",
                source_path=str(source),
                workbook_hash=_sha256(source),
                output_path=str(destination),
                write_policy=config.write.default_policy,
            ),
            config=config,
            formula=_formula(),
            value=IndependentValue(value=30),
            commit_authorizer=recording,
        )

    assert caught.value.details.get("commit_outcome") in (None, "not_committed")
    assert recording.outcomes == ["failed"]
    assert authority.active_reservation_count() == 0
    assert source.read_bytes() == before
    assert not destination.exists()


def test_indeterminate_replacement_outcome_fails_safe_without_message_inference(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    destination = resolve_output_path(source, config)
    authority, recording = _reserved_authorizer(source, destination)

    class IndeterminatePostReplace:
        def __init__(self, inner: Any) -> None:
            self._inner = inner

        def validate(self, stage: str) -> None:
            self._inner.validate(stage)
            if stage == "post_replace":
                raise ExecutionError(
                    "arbitrary wording should not matter",
                    details={
                        "commit_reason": "replacement_outcome_indeterminate",
                        "commit_outcome": "committed_unverified",
                    },
                )

        def release(self, outcome: str) -> None:
            self._inner.release(outcome)

        def _matches_context(self, **kwargs: Any) -> bool:
            return bool(self._inner._matches_context(**kwargs))

    with pytest.raises(ExecutionError) as caught:
        write_execution_result(
            source,
            _audit(),
            config=config,
            formula=_formula(),
            value=IndependentValue(value=30),
            commit_authorizer=IndeterminatePostReplace(recording),
        )

    assert caught.value.details["commit_reason"] == "replacement_outcome_indeterminate"
    assert caught.value.details["commit_outcome"] == "committed_unverified"
    assert caught.value.details["rollback_claimed"] is False
    assert recording.outcomes == ["committed_unverified"]
    assert authority.active_reservation_count() == 0
    assert destination.exists()


def test_post_replace_checkpoint_failure_reports_committed_unverified_state(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    destination = resolve_output_path(source, config)
    authority, recording = _reserved_authorizer(
        source, destination, fail_stage="post_replace"
    )

    with pytest.raises(ExecutionError) as caught:
        write_execution_result(
            source,
            _audit(),
            config=config,
            formula=_formula(),
            value=IndependentValue(value=30),
            commit_authorizer=recording,
        )

    assert caught.value.details["commit_reason"] == "post_replacement_failure"
    assert caught.value.details["commit_outcome"] == "committed_unverified"
    assert caught.value.details["rollback_claimed"] is False
    assert "arbitrary wording cannot change this" not in str(caught.value.details)
    assert recording.stages == ["pre_backup", "pre_replace", "post_replace"]
    assert recording.outcomes == ["committed_unverified"]
    assert authority.active_reservation_count() == 0

    written = load_workbook(destination)
    try:
        assert written["Employees"]["B2"].value == "=SUM(A2:A3)"
    finally:
        written.close()


def test_all_writers_share_one_process_local_critical_section(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    entered = threading.Event()
    release = threading.Event()
    counter_lock = threading.Lock()
    active = 0
    maximum = 0
    errors: list[str] = []

    def fake_impl(
        source_path: str | Path,
        audit: AuditEntry,
        **kwargs: Any,
    ) -> WriteOutcome:
        nonlocal active, maximum
        with counter_lock:
            active += 1
            maximum = max(maximum, active)
        entered.set()
        if not release.wait(timeout=5.0):
            errors.append("timed out waiting for release")
        with counter_lock:
            active -= 1
        return WriteOutcome(
            output_path=tmp_path / "unused.xlsx",
            write_policy=config.write.default_policy,
            backup_path=None,
            formula_written=False,
            table_written=False,
            chart_written=False,
            pivot_written=False,
            recipe_written=False,
            warnings=(),
        )

    monkeypatch.setattr(writer_module, "_write_execution_result_impl", fake_impl)

    source = _source(tmp_path / "book.xlsx")

    def run() -> None:
        try:
            write_execution_result(source, _audit(), config=config)
        except BaseException as exc:  # record worker failure without masking it
            errors.append(type(exc).__name__)

    threads = [threading.Thread(target=run) for _ in range(4)]
    for thread in threads:
        thread.start()
    assert entered.wait(timeout=5.0)
    release.set()
    for thread in threads:
        thread.join(timeout=5.0)

    assert not any(thread.is_alive() for thread in threads)
    assert errors == []
    assert maximum == 1


def test_in_place_policy_still_requires_explicit_authorization(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    before = source.read_bytes()

    result = write_execution_result(
        source,
        _audit(),
        config=config,
        formula=_formula(),
        value=IndependentValue(value=30),
    )

    assert result.write_policy is WritePolicy.COPY_ONLY
    assert source.read_bytes() == before


def test_pivot_write_uses_the_same_reserved_critical_section(
    config: AppConfig, tmp_path: Path
) -> None:
    source = pivot_source(tmp_path / "pivot.xlsx")
    destination = resolve_output_path(source, config)
    data = pivot_data()
    artifact = pivot_artifact(data, config, destination, _sha256(source))
    authority, recording = _reserved_authorizer(
        source, destination, plan_hash=_pivot_audit().ast_hash
    )

    outcome = write_execution_result(
        source,
        _pivot_audit(),
        config=config,
        pivot_data=data,
        pivot_artifact=artifact,
        commit_authorizer=recording,
    )

    assert outcome.pivot_written is True
    assert outcome.recipe_written is True
    assert resolve_pivot_recipe_path(destination, config).exists()
    assert recording.stages == ["pre_backup", "pre_replace", "post_replace"]
    assert recording.outcomes == ["committed"]
    assert authority.active_reservation_count() == 0
