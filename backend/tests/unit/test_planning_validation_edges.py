"""Additional independent-validation branch coverage after the Step 6 audit."""

from __future__ import annotations

from typing import Any

import pytest

from excel_assistant.config import AppConfig
from excel_assistant.errors import PlanningError
from excel_assistant.planning import validate_plan
from excel_assistant.schemas.nlu import ComparisonOperator
from excel_assistant.schemas.plan import (
    AggregateFunction,
    AggregateNode,
    Condition,
    EmitKind,
    LogicalCombine,
    EmitNode,
    FieldRef,
    FilterGroup,
    FilterNode,
    OperationPlan,
    ScanNode,
    SortKey,
    SortNode,
    WriteContent,
    WriteNode,
    plan_id_from_ast,
)
from excel_assistant.schemas.planning import PlanRejectionReason
from excel_assistant.schemas.workbook import ColumnType
from tests.planning_helpers import make_column, make_schema

pytestmark = pytest.mark.unit


def _field(header: str = "salary", letter: str = "A") -> FieldRef:
    return FieldRef(key=f"Employees!{letter}", sheet="Employees", header=header)


def _plan(*nodes: Any, schema_version: int = 1) -> OperationPlan:
    return OperationPlan.from_nodes(
        nodes, query="test", schema_version=schema_version
    )


def _failure(plan: OperationPlan, config: AppConfig, schema: Any) -> PlanningError:
    with pytest.raises(PlanningError) as info:
        validate_plan(plan, config, schema)
    return info.value


def _emit(source: str = "scan1", kind: EmitKind = EmitKind.VALUE) -> EmitNode:
    return EmitNode(id="emit1", kind=kind, source_node=source)


def test_rejects_multiple_scan_nodes(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        ScanNode(id="scan2", sheet="Employees"),
        _emit(),
    )
    error = _failure(plan, config, make_schema())
    assert "exactly one scan" in error.message


def test_rejects_unknown_scan_sheet(config: AppConfig) -> None:
    plan = _plan(ScanNode(id="scan1", sheet="Missing"), _emit())
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.UNRESOLVED_FIELD.value


def test_rejects_aggregate_without_target_field(config: AppConfig) -> None:
    nodes = (
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode.model_construct(
            id="aggregate1",
            node="aggregate",
            function=AggregateFunction.SUM,
            field=None,
            output_alias=None,
        ),
        _emit("aggregate1"),
    )
    plan = OperationPlan.model_construct(
        plan_id=plan_id_from_ast(nodes),
        query="test",
        schema_version=1,
        nodes=nodes,
    )
    error = _failure(plan, config, make_schema())
    assert "no target field" in error.message


def test_rejects_non_numeric_aggregate_target(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1",
            function=AggregateFunction.SUM,
            field=_field("region", "B"),
        ),
        _emit("aggregate1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_FIELD_TYPE.value


def test_rejects_non_positive_sort_limit(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        SortNode.model_construct(
            id="sort1", node="sort", keys=(SortKey(field=_field()),), limit=0
        ),
        _emit("sort1"),
    )
    error = _failure(plan, config, make_schema())
    assert "non-positive limit" in error.message


def test_rejects_missing_write_sheet(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node="aggregate1"),
        WriteNode(
            id="write1",
            target_sheet="Missing",
            target_cell="B2",
            content=WriteContent.FORMULA,
            source_node="emit1",
        ),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.UNRESOLVED_FIELD.value


def test_rejects_non_canonical_write_cell(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node="aggregate1"),
        WriteNode(
            id="write1",
            target_sheet="Employees",
            target_cell="$b$2",
            content=WriteContent.FORMULA,
            source_node="emit1",
        ),
    )
    error = _failure(plan, config, make_schema())
    assert "canonical A1" in error.message


def test_rejects_terminal_that_is_not_last(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        _emit(kind=EmitKind.TABLE),
        AggregateNode(id="aggregate1", function=AggregateFunction.COUNT, field=None),
    )
    error = _failure(plan, config, make_schema())
    assert "ends with an emit, write, chart or pivot node" in error.message


def test_rejects_write_not_sourced_from_a_formula_emit(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        WriteNode(
            id="write1",
            target_sheet="Employees",
            target_cell="B2",
            content=WriteContent.FORMULA,
            source_node="scan1",
        ),
    )
    error = _failure(plan, config, make_schema())
    assert "formula emit" in error.message


def test_rejects_between_without_both_bounds(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode.model_construct(
            id="filter1",
            node="filter",
            conditions=(
                Condition.model_construct(
                    kind="condition",
                    field=_field(),
                    operator=ComparisonOperator.BETWEEN,
                    value=1,
                    upper_value=None,
                    values=(),
                    reference_node=None,
                ),
            ),
        ),
        _emit("filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert "both bounds" in error.message


def test_rejects_in_with_scalar_payload(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode.model_construct(
            id="filter1",
            node="filter",
            conditions=(
                Condition.model_construct(
                    kind="condition",
                    field=_field("region", "B"),
                    operator=ComparisonOperator.IN,
                    values=("West",),
                    value="West",
                    upper_value=None,
                    reference_node=None,
                ),
            ),
        ),
        _emit("filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert "scalar value" in error.message


def test_rejects_empty_condition_group(config: AppConfig) -> None:
    group = FilterGroup.model_construct(
        kind="group", operator=LogicalCombine.AND, conditions=(), negated=False
    )
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(id="filter1", condition_tree=group),
        _emit("filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert "empty condition group" in error.message


def test_schema_validity_can_be_disabled(config: AppConfig) -> None:
    relaxed = config.model_copy(
        update={
            "confidence": config.confidence.model_copy(
                update={"schema_validity_required": False}
            )
        }
    )
    schema = make_schema().model_copy(update={"is_reliable": False})
    plan = _plan(ScanNode(id="scan1", sheet="Employees"), _emit(kind=EmitKind.TABLE))
    assert validate_plan(plan, relaxed, schema).plan is plan


def test_rejects_unusable_field_type(config: AppConfig) -> None:
    schema = make_schema((make_column("A", "payload", ColumnType.UNKNOWN, index=0),))
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field("payload"),
                    operator=ComparisonOperator.EQ,
                    value=1,
                ),
            ),
        ),
        _emit("filter1"),
    )
    error = _failure(plan, config, schema)
    assert error.details["reason"] == PlanRejectionReason.INVALID_FIELD_TYPE.value
