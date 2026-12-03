"""Mandatory regression tests for the Step 7 blocking audit findings."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_assistant.config import AppConfig
from excel_assistant.errors import PlanningError, StaleWorkbookError
from excel_assistant.execution.evaluator import evaluate_plan, evaluate_plan_from_path
from excel_assistant.execution.executor import (
    execute_planned_outcome,
    execute_validated_plan,
    execute_validated_plan_detailed,
    execute_validated_plan_from_path,
    preflight_validated_plan,
)
from excel_assistant.execution.writer import write_execution_result
from excel_assistant.formula.generator import generate_formula
from excel_assistant.planning import plan_operation
from excel_assistant.schemas.execution import AuditEntry
from excel_assistant.schemas.nlu import AggregateFunction, EntityKind, Intent
from excel_assistant.schemas.planning import (
    PlanStatus,
    ValidatedPlan,
    require_validation_issued_plan,
)
from excel_assistant.workbook import load_workbook_schema
from excel_assistant.workbook.source import open_workbook_source
from tests.planning_helpers import make_decision, make_entity, make_result


def _book(path: Path, salary: int = 10) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["salary", "region"])
    for row in range(1, 6):
        sheet.append([salary * row, "West"])
    workbook.save(path)
    workbook.close()
    return path.resolve()


def _plan_outcome(config: AppConfig, schema: object) -> object:
    result = make_result(
        Intent.FORMULA_WRITE,
        raw_query="write formula to sum salary into E2",
        aggregate_function=AggregateFunction.SUM,
        entities=(
            make_entity("sum", kind=EntityKind.FUNCTION, value="sum"),
            make_entity("salary"),
            make_entity("Employees!E2", kind=EntityKind.RANGE),
        ),
    )
    outcome = plan_operation(make_decision(result), schema, config)
    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    return outcome


def _plan(config: AppConfig, schema: object) -> object:
    return _plan_outcome(config, schema).plan


def _output_for(path: Path, config: AppConfig) -> Path:
    return path.with_name(f"{path.stem}{config.write.output_suffix}{path.suffix}")


def test_unproven_token_is_rejected_by_every_execution_gate(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _book(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    valid = _plan(config, schema)
    assert isinstance(valid, ValidatedPlan)
    unproven = ValidatedPlan.issue(valid.plan, config=config, schema=schema)
    assert not unproven.is_validation_issued

    assert require_validation_issued_plan(valid) is valid

    def assert_rejected(label: str, call: Callable[[], object]) -> None:
        with pytest.raises(PlanningError) as info:
            call()
        assert info.value.details["reason"] == "unvalidated-token", label

    assert_rejected(
        "require_validation_issued_plan",
        lambda: require_validation_issued_plan(unproven),
    )
    forged_outcome = _plan_outcome(config, schema).model_copy(
        update={"plan": unproven}
    )

    with open_workbook_source(source_path) as source:
        assert_rejected(
            "preflight_validated_plan",
            lambda: preflight_validated_plan(unproven, source, config),
        )
        assert_rejected(
            "execute_validated_plan_detailed",
            lambda: execute_validated_plan_detailed(
                unproven, source, schema, config
            ),
        )
        assert_rejected(
            "execute_validated_plan",
            lambda: execute_validated_plan(unproven, source, schema, config),
        )
        assert_rejected(
            "execute_planned_outcome",
            lambda: execute_planned_outcome(forged_outcome, source, schema, config),
        )
        assert_rejected(
            "evaluate_plan",
            lambda: evaluate_plan(unproven, source, schema, config),
        )

    assert_rejected(
        "execute_validated_plan_from_path",
        lambda: execute_validated_plan_from_path(
            unproven, source_path, schema, config
        ),
    )
    assert_rejected(
        "evaluate_plan_from_path",
        lambda: evaluate_plan_from_path(unproven, source_path, schema, config),
    )
    assert_rejected(
        "generate_formula",
        lambda: generate_formula(unproven, schema, config),
    )


def test_stale_workbook_is_rejected_before_write(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _book(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    plan = _plan(config, schema)

    workbook = load_workbook(source_path)
    workbook["Employees"]["A2"] = 99999
    workbook.save(source_path)
    workbook.close()

    output = _output_for(source_path, config)
    with open_workbook_source(source_path) as source:
        result = execute_validated_plan(plan, source, schema, config)

    assert result.status.value == "failed"
    assert any("stale_workbook" in error for error in result.errors)
    assert result.output_path is None
    assert not output.exists()


def test_mismatched_workbook_identity_is_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    first = _book(tmp_path / "first.xlsx", salary=10)
    second = _book(tmp_path / "second.xlsx", salary=100)
    first_schema = load_workbook_schema(str(first))
    second_schema = load_workbook_schema(str(second))
    plan = _plan(config, first_schema)

    with open_workbook_source(second) as source:
        result = execute_validated_plan(plan, source, second_schema, config)

    assert result.status.value == "failed"
    assert any("stale_workbook" in error for error in result.errors)
    assert result.output_path is None
    assert not _output_for(second, config).exists()


def test_config_fingerprint_drift_is_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _book(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    plan = _plan(config, schema)
    drifted_validation = config.validation.model_copy(
        update={"numeric_rtol": 1e-12}
    )
    drifted = config.model_copy(update={"validation": drifted_validation})

    with open_workbook_source(source_path) as source:
        result = execute_validated_plan(plan, source, schema, drifted)

    assert result.status.value == "failed"
    assert any("stale_workbook" in error for error in result.errors)
    assert result.output_path is None


def test_missing_workbook_hash_is_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _book(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path)).model_copy(
        update={"workbook_hash": None}
    )
    plan = _plan(config, schema)

    with open_workbook_source(source_path) as source:
        result = execute_validated_plan(plan, source, schema, config)

    assert result.status.value == "failed"
    assert any("stale_workbook" in error for error in result.errors)
    assert result.output_path is None
    assert not _output_for(source_path, config).exists()


def test_schema_fingerprint_drift_is_rejected(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _book(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    plan = _plan(config, schema)
    drifted = schema.model_copy(update={"schema_version": schema.schema_version + 1})

    with open_workbook_source(source_path) as source:
        result = execute_validated_plan(plan, source, drifted, config)

    assert result.status.value == "failed"
    assert any("stale_workbook" in error for error in result.errors)
    assert result.output_path is None
    assert not _output_for(source_path, config).exists()


def test_actual_mutation_before_writer_open_is_rejected(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source_path = _book(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    plan = _plan(config, schema)
    original_open = open_workbook_source

    def mutate_then_open(path: Path, *, config=None):  # type: ignore[no-untyped-def]
        workbook = load_workbook(path)
        workbook["Employees"]["A2"] = 123456
        workbook.save(path)
        workbook.close()
        return original_open(path, config=config)

    monkeypatch.setattr(
        "excel_assistant.execution.writer.open_workbook_source", mutate_then_open
    )
    with open_workbook_source(source_path) as source:
        result = execute_validated_plan(plan, source, schema, config)

    assert result.status.value == "failed"
    assert any("stale_workbook" in error for error in result.errors)
    assert result.output_path is None
    assert not _output_for(source_path, config).exists()


def test_audit_records_source_workbook_hash(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _book(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    plan = _plan(config, schema)
    with open_workbook_source(source_path) as source:
        expected_hash = source.sha256
        result = execute_validated_plan(plan, source, schema, config)

    assert result.status.value == "ok"
    assert result.output_path is not None
    output = load_workbook(result.output_path)
    sheet = output[config.write.results_sheet_name]
    assert sheet["L1"].value == "workbook_hash"
    assert sheet["L2"].value == expected_hash
    output.close()


def test_writer_rejects_stale_expected_hash_without_mutating_source(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _book(tmp_path / "book.xlsx")
    before = source_path.read_bytes()
    audit = AuditEntry(
        query="probe",
        plan_id="plan-audit",
        ast_hash="a" * 64,
        source_path=str(source_path),
        workbook_hash="0" * 64,
    )

    with pytest.raises(StaleWorkbookError):
        write_execution_result(
            source_path,
            audit,
            config=config,
            expected_workbook_hash="0" * 64,
        )

    assert source_path.read_bytes() == before
    assert not _output_for(source_path, config).exists()


def test_writer_rechecks_identity_before_replacement(
    config: AppConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    source_path = _book(tmp_path / "book.xlsx")
    with open_workbook_source(source_path) as source:
        expected_hash = source.sha256
    before = source_path.read_bytes()
    audit = AuditEntry(
        query="probe",
        plan_id="plan-audit",
        ast_hash="a" * 64,
        source_path=str(source_path),
        workbook_hash=expected_hash,
    )
    monkeypatch.setattr(
        "excel_assistant.execution.writer._file_sha256",
        lambda path: "0" * 64,
    )

    with pytest.raises(StaleWorkbookError):
        write_execution_result(
            source_path,
            audit,
            config=config,
            expected_workbook_hash=expected_hash,
        )

    assert source_path.read_bytes() == before
    assert not _output_for(source_path, config).exists()
    assert not list(tmp_path.glob(".*"))
