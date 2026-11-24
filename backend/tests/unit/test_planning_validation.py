"""Independent AST validation gate (Step 6)."""

from __future__ import annotations

from typing import Any, cast

import pytest

from excel_assistant.config import AppConfig
from excel_assistant.errors import PlanningError
from excel_assistant.planning import (
    deserialize_plan,
    serialize_plan,
    validate_plan,
    validation_reasons,
)
from excel_assistant.schemas.nlu import ComparisonOperator
from excel_assistant.schemas.plan import (
    AggregateFunction,
    AggregateNode,
    ChartNode,
    ChartType,
    Condition,
    EmitKind,
    EmitNode,
    FieldRef,
    FilterNode,
    OperationPlan,
    ScanNode,
    SortKey,
    SortNode,
    WriteContent,
    WriteNode,
)
from excel_assistant.schemas.planning import PlanRejectionReason
from tests.planning_helpers import make_schema

pytestmark = pytest.mark.unit


def _field(header: str = "salary", letter: str = "A") -> FieldRef:
    return FieldRef(key=f"Employees!{letter}", sheet="Employees", header=header)


def _plan(*nodes: Any, query: str = "test query") -> OperationPlan:
    return OperationPlan.from_nodes(nodes, query=query)


def _failure(plan: Any, config: AppConfig, schema: Any) -> PlanningError:
    with pytest.raises(PlanningError) as info:
        validate_plan(plan, config, schema)
    return info.value


def test_validate_plan_rejects_forged_plan_id(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        EmitNode(id="emit1", source_node="scan1"),
    )
    forged = plan.model_copy(update={"plan_id": "plan-FORGED"})

    failure = _failure(forged, config, make_schema())

    assert failure.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert failure.details["expected_plan_id"] == plan.plan_id
    assert failure.details["plan_id"] == "plan-FORGED"


def test_validate_plan_accepts_canonical_plan_without_mutation(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field("region", "B"),
                    operator=ComparisonOperator.EQ,
                    value="West",
                ),
            ),
        ),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        SortNode(id="sort1", keys=(SortKey(field=_field()),), limit=5),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="sort1"),
    )
    before = plan.model_dump(mode="json")

    validated = validate_plan(plan, config, make_schema())
    assert validated.plan is plan
    assert plan.model_dump(mode="json") == before


def test_validate_plan_rejects_value_emit_sourced_from_a_sort_node(
    config: AppConfig,
) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        SortNode(id="sort1", keys=(SortKey(field=_field()),)),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="sort1"),
    )

    error = _failure(plan, config, make_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert error.details["source_kind"] == "sort"
    assert error.details["emit_kind"] == "value"
    assert "wrong result kind" in error.message


def test_validate_plan_rejects_value_emit_sourced_from_a_scan_node(
    config: AppConfig,
) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="scan1"),
    )

    error = _failure(plan, config, make_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert error.details["source_kind"] == "scan"


def test_validate_plan_checks_an_implicit_value_emit_source(
    config: AppConfig,
) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        EmitNode(id="emit1", kind=EmitKind.VALUE),
    )

    error = _failure(plan, config, make_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert error.details["source"] == "scan1"


def test_validate_plan_accepts_an_implicit_aggregate_value_emit(
    config: AppConfig,
) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE),
    )

    validated = validate_plan(plan, config, make_schema())

    assert validated.plan is plan


def test_validate_plan_accepts_table_emit_from_a_sort_node(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        SortNode(id="sort1", keys=(SortKey(field=_field()),)),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="sort1"),
    )

    validated = validate_plan(plan, config, make_schema())

    assert validated.plan is plan


def test_validate_plan_accepts_table_emit_from_an_aggregate(
    config: AppConfig,
) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="aggregate1"),
    )

    validated = validate_plan(plan, config, make_schema())

    assert validated.plan is plan


def test_validate_plan_rejects_formula_emit_sourced_from_a_table_node(
    config: AppConfig,
) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node="scan1"),
        WriteNode(
            id="write1",
            target_sheet="Employees",
            target_cell="B2",
            content=WriteContent.FORMULA,
            source_node="emit1",
        ),
    )

    error = _failure(plan, config, make_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert error.details["source_kind"] == "scan"


def test_validate_plan_accepts_formula_emit_from_an_aggregate(
    config: AppConfig,
) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node="aggregate1"),
        WriteNode(
            id="write1",
            target_sheet="Employees",
            target_cell="B2",
            content=WriteContent.FORMULA,
            source_node="emit1",
        ),
    )

    validated = validate_plan(plan, config, make_schema())

    assert validated.plan is plan


def test_deserialize_rejects_an_incompatible_emit_source_kind(
    config: AppConfig,
) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        SortNode(id="sort1", keys=(SortKey(field=_field()),)),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="sort1"),
    )

    with pytest.raises(PlanningError) as info:
        deserialize_plan(serialize_plan(plan), config, make_schema())

    assert info.value.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert info.value.details["source_kind"] == "sort"


def test_validate_plan_rejects_unknown_field(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=FieldRef(key="Employees!Z", sheet="Employees", header="ghost"),
                    operator=ComparisonOperator.EQ,
                    value=1,
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "unknown field" in error.message


def test_validate_plan_rejects_header_mismatch(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1",
            function=AggregateFunction.SUM,
            field=FieldRef(key="Employees!A", sheet="Employees", header="wrong"),
        ),
        EmitNode(id="emit1", source_node="aggregate1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "does not match" in error.message


def test_validate_plan_rejects_ordered_operator_on_text(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field("region", "B"),
                    operator=ComparisonOperator.GT,
                    value="West",
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_OPERATOR.value
    assert error.details["column_type"] == "text"


def test_validate_plan_rejects_non_numeric_literal(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field(),
                    operator=ComparisonOperator.EQ,
                    value="not-a-number",
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_VALUE.value
    assert error.details["field"] == "Employees!A"


def test_validate_plan_rejects_missing_literal(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(field=_field(), operator=ComparisonOperator.EQ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "has no value" in error.message


def test_validate_plan_rejects_raw_dict_without_repair(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field("region", "B"),
                    operator=ComparisonOperator.EQ,
                    value="West",
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    payload = plan.model_dump(mode="json")
    payload["nodes"][1]["conditions"][0]["operator"] = "sum"
    error = _failure(cast(OperationPlan, payload), config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "already-constructed" in error.message.lower()


def test_validate_plan_rejects_future_phase_node(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        ChartNode(
            id="chart1",
            chart_type=ChartType.BAR,
            value_fields=(_field(),),
        ),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.PHASE_GATED.value
    assert error.details["required_phase"] == 3
    assert error.details["current_phase"] == 1


def test_validate_plan_rejects_lookup_node_even_when_phase_is_enabled(
    config: AppConfig,
) -> None:
    from excel_assistant.schemas.plan import LookupMode, LookupNode

    phase_two = config.model_copy(
        update={"phase": config.phase.model_copy(update={"current_phase": 2})}
    )
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        LookupNode(
            id="lookup1",
            mode=LookupMode.VLOOKUP,
            lookup_value="A",
            lookup_field=_field(),
            return_field=_field("region", "B"),
        ),
    )
    error = _failure(plan, phase_two, make_schema())
    assert error.details["reason"] == PlanRejectionReason.PHASE_GATED.value
    assert "not supported by the Step 6" in error.message


def test_validate_plan_rejects_unreliable_schema(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        EmitNode(id="emit1", source_node="scan1"),
    )
    schema = make_schema().model_copy(update={"is_reliable": False})
    error = _failure(plan, config, schema)
    assert error.details["reason"] == PlanRejectionReason.UNRELIABLE_SCHEMA.value


def test_validate_plan_rejects_non_aggregate_reference(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field(),
                    operator=ComparisonOperator.GT,
                    reference_node="scan1",
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "not an aggregate node" in error.message


def test_validate_plan_rejects_literal_with_aggregate_reference(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field(),
                    operator=ComparisonOperator.GT,
                    value=100,
                    reference_node="aggregate1",
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "must not carry a literal" in error.message


def test_validate_plan_rejects_multiple_terminal_nodes(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="scan1"),
        EmitNode(id="emit2", kind=EmitKind.TABLE, source_node="scan1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "exactly one terminal" in error.message


def test_validate_plan_rejects_formula_emit_without_write(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        EmitNode(
            id="emit1", kind=EmitKind.FORMULA, source_node="scan1"
        ),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "followed by a write node" in error.message


def test_validate_plan_rejects_unsupported_write_content(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node="aggregate1"),
        WriteNode(
            id="write1",
            target_sheet="Employees",
            target_cell="B2",
            content=WriteContent.VALUES,
            source_node="emit1",
        ),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "not planned in Step 6" in error.message


def test_validate_plan_rejects_invalid_target_cell(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node="aggregate1"),
        WriteNode(
            id="write1",
            target_sheet="Employees",
            target_cell="B",
            source_node="emit1",
        ),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "not an A1 cell reference" in error.message


def test_validation_reasons_are_stable(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field("region", "B"),
                    operator=ComparisonOperator.GT,
                    value="West",
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, make_schema())
    reasons = validation_reasons(error)
    assert len(reasons) == 1
    assert reasons[0].startswith(f"{PlanRejectionReason.INVALID_OPERATOR.value}: ")
