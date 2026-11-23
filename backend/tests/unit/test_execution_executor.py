"""Validated-plan-only execution orchestration tests."""

from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import Workbook

from excel_assistant.config import AppConfig
from excel_assistant.enums import RecalcState
from excel_assistant.errors import PlanningError
from excel_assistant.execution.executor import (
    _table_cell,
    execute_planned_outcome,
    execute_validated_plan,
    execute_validated_plan_detailed,
    execute_validated_plan_from_path,
    preflight_validated_plan,
)
from excel_assistant.planning import plan_operation
from excel_assistant.schemas.nlu import AggregateFunction, EntityKind, Intent
from excel_assistant.schemas.plan import EmitNode, OperationPlan, ScanNode
from excel_assistant.schemas.execution import TableResult
from excel_assistant.schemas.planning import PlanStatus, ValidatedPlan
from excel_assistant.workbook.source import open_workbook_source
from tests.planning_helpers import (
    make_decision,
    make_entity,
    make_result,
    make_schema,
)
from excel_assistant.workbook import load_workbook_schema


def _make_workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Employees"
    sheet.append(["salary", "region", "department"])
    for row in range(1, 11):
        sheet.append([row, "West", "Engineering"])
    workbook.save(path)
    return path.resolve()


def _planned(config: AppConfig, schema: object) -> ValidatedPlan:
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
    return outcome.plan


def test_table_cells_are_strict_json_safe() -> None:
    cells = (
        _table_cell(pd.NaT),
        _table_cell(float("inf")),
        _table_cell(float("-inf")),
        _table_cell(float("nan")),
    )
    assert cells == (None, None, None, None)

    table = TableResult(columns=("value",), rows=tuple((cell,) for cell in cells))
    json.dumps(table.model_dump(mode="json"), allow_nan=False)


def test_execute_validated_plan_writes_formula_and_reports_independent_value(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _make_workbook(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    plan = _planned(config, schema)

    with open_workbook_source(source_path) as source:
        result = execute_validated_plan(plan, source, schema, config)

    assert result.status.value == "ok"
    assert result.formula is not None
    assert result.formula.target_cell == "E2"
    assert result.value is not None
    assert result.value.value == 55
    assert result.recalc_state is RecalcState.PENDING
    assert result.audit is not None
    assert result.audit.plan_id == plan.plan_id
    assert result.audit.ast_hash == plan.plan_hash
    assert result.output_path is not None
    assert Path(result.output_path).exists()


def test_detailed_execution_returns_preflight_and_validation_reports(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _make_workbook(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    plan = _planned(config, schema)

    with open_workbook_source(source_path) as source:
        bundle = execute_validated_plan_detailed(plan, source, schema, config)

    assert bundle.result.status.value == "ok"
    assert bundle.fidelity.path == str(source_path)
    assert bundle.source_integrity.path == str(source_path)
    assert bundle.validation is not None
    assert bundle.validation.passed is True
    assert "SUM" in bundle.validation.functions_checked


def test_execute_planned_outcome_uses_validated_token(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _make_workbook(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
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

    with open_workbook_source(source_path) as source:
        final = execute_planned_outcome(outcome, source, schema, config)

    assert final.status.value == "ok"


def test_execute_validated_plan_from_path_opens_and_closes_source(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _make_workbook(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    result = execute_validated_plan_from_path(
        _planned(config, schema), source_path, schema, config
    )
    assert result.status.value == "ok"


def test_raw_operation_plan_is_rejected_before_execution(config: AppConfig) -> None:
    raw = OperationPlan(
        plan_id="plan-raw",
        query="sum salary",
        nodes=(
            ScanNode(id="scan1", sheet="Employees"),
            EmitNode(id="emit1", source_node="scan1"),
        ),
    )
    with pytest.raises(PlanningError) as info:
        execute_validated_plan(raw, None, make_schema(), config)  # type: ignore[arg-type]
    assert info.value.details["reason"] == "invalid-plan"


def test_preflight_rejects_raw_plan(config: AppConfig) -> None:
    raw = OperationPlan(
        plan_id="plan-raw",
        query="sum salary",
        nodes=(
            ScanNode(id="scan1", sheet="Employees"),
            EmitNode(id="emit1", source_node="scan1"),
        ),
    )
    with pytest.raises(PlanningError):
        preflight_validated_plan(raw, None, config)  # type: ignore[arg-type]


def test_failed_validation_returns_typed_failure_without_writing(
    config: AppConfig, tmp_path: Path
) -> None:
    source_path = _make_workbook(tmp_path / "book.xlsx")
    schema = load_workbook_schema(str(source_path))
    plan = _planned(config, schema)

    with open_workbook_source(source_path) as source:
        result = execute_validated_plan(
            plan,
            source,
            schema,
            config,
            expected_value=999,
        )

    assert result.status.value == "failed"
    assert result.output_path is None
    assert result.errors and any("differs" in error for error in result.errors)
    assert not (tmp_path / "book_assistant.xlsx").exists()
