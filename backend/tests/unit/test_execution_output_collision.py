"""Output collision protection for every write policy."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_assistant.config import AppConfig
from excel_assistant.enums import OutputCollisionPolicy, WritePolicy
from excel_assistant.errors import (
    ExecutionError,
    OutputCollisionError,
    WorkbookLockedError,
)
from excel_assistant.execution.writer import (
    _OUTPUT_COLLISION_BACKUP_WARNING,
    _OUTPUT_COLLISION_REPLACED_WARNING,
    resolve_output_path,
    write_execution_result,
)
from excel_assistant.schemas.execution import AuditEntry, FormulaSpec, IndependentValue

pytestmark = pytest.mark.unit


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


def _user_destination(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Notes"
    sheet["A1"] = "keep me"
    workbook.save(path)
    return path.resolve()


def _audit() -> AuditEntry:
    return AuditEntry(
        query="sum salary",
        plan_id="plan-collision",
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


def _config_with_policy(
    config: AppConfig, policy: OutputCollisionPolicy
) -> AppConfig:
    write = config.write.model_copy(update={"output_collision_policy": policy})
    return config.model_copy(update={"write": write})


def test_copy_only_backs_up_user_edited_destination(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    destination = resolve_output_path(source, config)
    _user_destination(destination)
    destination_hash = _sha256(destination)
    source_hash = _sha256(source)

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        formula=_formula(),
        value=IndependentValue(value=30),
    )

    assert outcome.output_path == destination
    assert outcome.backup_path is not None
    assert outcome.backup_path.exists()
    assert _sha256(outcome.backup_path) == destination_hash
    assert _OUTPUT_COLLISION_BACKUP_WARNING in outcome.warnings
    assert _OUTPUT_COLLISION_REPLACED_WARNING in outcome.warnings
    assert _sha256(source) == source_hash

    with outcome.backup_path.open("rb") as handle:
        backup = load_workbook(handle)
        try:
            assert backup["Notes"]["A1"].value == "keep me"
        finally:
            backup.close()
    written = load_workbook(destination)
    try:
        assert written["Employees"]["B2"].value == "=SUM(A2:A3)"
    finally:
        written.close()


def test_copy_only_reject_policy_preserves_existing_destination(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    destination = resolve_output_path(source, config)
    _user_destination(destination)
    destination_hash = _sha256(destination)
    source_hash = _sha256(source)
    strict = _config_with_policy(config, OutputCollisionPolicy.REJECT)

    with pytest.raises(OutputCollisionError, match="already exists") as raised:
        write_execution_result(
            source,
            _audit(),
            config=strict,
            formula=_formula(),
            value=IndependentValue(value=30),
        )
    assert raised.value.code == "output_collision"

    assert _sha256(destination) == destination_hash
    assert _sha256(source) == source_hash
    assert not list(tmp_path.glob("*.bak"))


def test_in_place_with_backup_keeps_existing_backup_semantics(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")
    original_hash = _sha256(source)
    strict = _config_with_policy(config, OutputCollisionPolicy.REJECT)

    outcome = write_execution_result(
        source,
        _audit(),
        config=strict,
        policy=WritePolicy.IN_PLACE_WITH_BACKUP,
        formula=_formula(),
        value=IndependentValue(value=30),
    )

    assert outcome.write_policy is WritePolicy.IN_PLACE_WITH_BACKUP
    assert outcome.backup_path is not None
    assert _sha256(outcome.backup_path) == original_hash
    assert _OUTPUT_COLLISION_REPLACED_WARNING in outcome.warnings
    assert _OUTPUT_COLLISION_BACKUP_WARNING not in outcome.warnings
    written = load_workbook(source)
    try:
        assert written["Employees"]["B2"].value == "=SUM(A2:A3)"
    finally:
        written.close()


def test_in_place_without_backup_keeps_explicit_policy(
    config: AppConfig, tmp_path: Path
) -> None:
    source = _source(tmp_path / "book.xlsx")

    outcome = write_execution_result(
        source,
        _audit(),
        config=config,
        policy=WritePolicy.IN_PLACE,
        formula=_formula(),
        value=IndependentValue(value=30),
    )

    assert outcome.write_policy is WritePolicy.IN_PLACE
    assert outcome.backup_path is None
    assert _OUTPUT_COLLISION_REPLACED_WARNING in outcome.warnings
    assert not list(tmp_path.glob("*.bak"))
    written = load_workbook(source)
    try:
        assert written["Employees"]["B2"].value == "=SUM(A2:A3)"
    finally:
        written.close()


def test_partial_backup_is_removed_on_copy_failure(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from excel_assistant.execution import writer as writer_module

    source = _source(tmp_path / "book.xlsx")

    def failing_copy(source_path: Path, destination: Path) -> None:
        Path(destination).write_bytes(b"partial backup")
        raise OSError("simulated copy failure")

    monkeypatch.setattr(writer_module.shutil, "copy2", failing_copy)
    with pytest.raises(ExecutionError, match="could not be backed up"):
        writer_module._create_backup(  # type: ignore[attr-defined]
            source, label="existing output workbook"
        )

    assert not list(tmp_path.glob("*.bak"))


def test_collision_backup_failure_closes_source_workbook(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from excel_assistant.execution import writer as writer_module

    source = _source(tmp_path / "book.xlsx")
    destination = resolve_output_path(source, config)
    _user_destination(destination)
    real_load = writer_module._load_writable_workbook  # type: ignore[attr-defined]
    closed: list[str] = []

    class _TrackingWorkbook:
        def __init__(self, inner: object, label: str) -> None:
            self._inner = inner
            self._label = label

        def __getattr__(self, name: str) -> object:
            return getattr(self._inner, name)

        def close(self) -> None:
            closed.append(self._label)
            self._inner.close()  # type: ignore[attr-defined]

    def tracking_load(path: Path, is_macro_enabled: bool) -> _TrackingWorkbook:
        return _TrackingWorkbook(real_load(path, is_macro_enabled), path.name)

    def fail_backup(*args: object, **kwargs: object) -> None:
        raise WorkbookLockedError("simulated collision backup lock")

    monkeypatch.setattr(writer_module, "_load_writable_workbook", tracking_load)
    monkeypatch.setattr(
        writer_module, "_apply_output_collision_policy", fail_backup
    )

    with pytest.raises(WorkbookLockedError, match="simulated collision backup lock"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            formula=_formula(),
            value=IndependentValue(value=30),
        )

    assert closed.count(source.name) == 1
    assert not list(tmp_path.glob("*.bak"))


@pytest.mark.parametrize("destination_present", [True, False])
def test_stale_destination_is_rejected_before_replacement(
    config: AppConfig,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    destination_present: bool,
) -> None:
    from excel_assistant.execution import writer as writer_module

    source = _source(tmp_path / "book.xlsx")
    destination = resolve_output_path(source, config)
    original_hash: str | None = None
    if destination_present:
        _user_destination(destination)
        original_hash = _sha256(destination)

    real_snapshot = writer_module._snapshot_destination  # type: ignore[attr-defined]
    responses = [original_hash, original_hash, "changed-during-write"]
    calls: list[Path] = []

    def changing_snapshot(path: Path) -> str | None:
        if path == destination:
            calls.append(path)
            return responses.pop(0)
        return real_snapshot(path)

    monkeypatch.setattr(writer_module, "_snapshot_destination", changing_snapshot)

    with pytest.raises(OutputCollisionError, match="changed while the write"):
        write_execution_result(
            source,
            _audit(),
            config=config,
            formula=_formula(),
            value=IndependentValue(value=30),
        )

    assert len(calls) == 3
    if original_hash is None:
        assert not destination.exists()
    else:
        assert _sha256(destination) == original_hash
    assert not list(tmp_path.glob("*.bak"))
