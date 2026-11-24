"""Regression tests for post-audit Step 6 hardening."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from typing import Any, cast

import pytest

from excel_assistant.config import AppConfig
from excel_assistant.errors import PlanningError
from excel_assistant.planning import (
    OperationPlanner,
    deserialize_plan,
    plan_operation,
    serialize_plan,
    validate_plan,
)
from excel_assistant.schemas.nlu import ComparisonOperator, Intent
from excel_assistant.schemas.plan import (
    AggregateFunction,
    AggregateNode,
    Condition,
    EmitKind,
    EmitNode,
    FieldRef,
    FilterNode,
    LookupMode,
    LookupNode,
    OperationPlan,
    ScanNode,
    WriteContent,
    WriteNode,
)
from excel_assistant.schemas.planning import (
    PlanRejectionReason,
    PlanStatus,
    ValidatedPlan,
    require_validated_plan,
)
from excel_assistant.schemas.workbook import ColumnType, SheetMeta
from tests.planning_helpers import (
    make_column,
    make_condition,
    make_decision,
    make_result,
    make_schema,
)

pytestmark = pytest.mark.unit


def _field(header: str = "salary", letter: str = "A", sheet: str = "Employees") -> FieldRef:
    return FieldRef(
        key=f"{sheet}!{letter}", sheet=sheet, header=header
    )


def _plan(*nodes: Any, query: str = "test query") -> OperationPlan:
    return OperationPlan.from_nodes(nodes, query=query)


def _valid_plan() -> OperationPlan:
    return _plan(
        ScanNode(id="scan1", sheet="Employees"),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="scan1"),
    )


def _failure(plan: Any, config: AppConfig, schema: Any) -> PlanningError:
    with pytest.raises(PlanningError) as info:
        validate_plan(plan, config, schema)
    return info.value


def _two_sheet_schema() -> Any:
    base = make_schema()
    other = make_column("A", "other", ColumnType.NUMERIC, sheet="Other", index=0)
    return base.model_copy(
        update={
            "sheets": (
                *base.sheets,
                SheetMeta(name="Other", index=1, columns=(other,), row_count=10),
            )
        }
    )


def _date_schema() -> Any:
    return make_schema(
        (make_column("A", "when", ColumnType.DATE, index=0),)
    )


def test_validate_plan_returns_validated_plan_wrapper_with_same_ast(
    config: AppConfig,
) -> None:
    raw = _valid_plan()
    validated = validate_plan(raw, config, make_schema())

    assert isinstance(validated, ValidatedPlan)
    assert validated.plan is raw
    assert validated.nodes == raw.nodes
    assert validated.plan_hash == raw.content_hash()
    assert require_validated_plan(validated) is validated


def test_execution_boundary_rejects_a_raw_operation_plan(config: AppConfig) -> None:
    with pytest.raises(PlanningError) as info:
        require_validated_plan(_valid_plan())
    assert info.value.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "validated" in info.value.message.lower()


def test_validated_plan_cannot_be_built_from_a_raw_plan() -> None:
    raw = _valid_plan()
    with pytest.raises((TypeError, ValueError, PlanningError)):
        ValidatedPlan(plan=raw)  # type: ignore[call-arg]


def test_validate_plan_rejects_raw_dictionary_without_coercion(
    config: AppConfig,
) -> None:
    payload = _valid_plan().model_dump(mode="json")
    error = _failure(cast(OperationPlan, payload), config, make_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "already-constructed" in error.message.lower()


def test_validator_rejects_orphan_node(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(id="orphan", function=AggregateFunction.SUM, field=_field()),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="scan1"),
    )
    error = _failure(plan, config, make_schema())
    assert "reachable" in error.message.lower() or "orphan" in error.message.lower()


def test_validator_rejects_cross_sheet_field(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field("other", "A", "Other"),
                    operator=ComparisonOperator.EQ,
                    value=1,
                ),
            ),
        ),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="filter1"),
    )
    error = _failure(plan, config, _two_sheet_schema())
    assert "sheet" in error.message.lower()


def test_validator_rejects_out_of_grid_write_target(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node="aggregate1"),
        WriteNode(
            id="write1",
            target_sheet="Employees",
            target_cell="ZZZ9999999",
            content=WriteContent.FORMULA,
            source_node="emit1",
        ),
    )
    error = _failure(plan, config, make_schema())
    assert "A1" in error.message or "range" in error.message.lower()


def test_validator_rejects_out_of_grid_scan_range(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees", cell_range="A1:XFE1"),
        EmitNode(id="emit1", source_node="scan1"),
    )
    error = _failure(plan, config, make_schema())
    assert "A1" in error.message or "range" in error.message.lower()


def test_validator_rejects_invalid_scan_range(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees", cell_range="NOT_A_RANGE"),
        EmitNode(id="emit1", source_node="scan1"),
    )
    error = _failure(plan, config, make_schema())
    assert "range" in error.message.lower() or "A1" in error.message


def test_validator_rejects_unsupported_schema_version(config: AppConfig) -> None:
    plan = _valid_plan().model_copy(update={"schema_version": 999})
    error = _failure(plan, config, make_schema())
    assert "schema version" in error.message.lower()


def test_validator_rejects_inverted_between_bounds(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field(),
                    operator=ComparisonOperator.BETWEEN,
                    value=200,
                    upper_value=100,
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] in {
        PlanRejectionReason.INVALID_PLAN.value,
        PlanRejectionReason.INVALID_VALUE.value,
    }


def test_validator_rejects_invalid_calendar_date(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field("when"),
                    operator=ComparisonOperator.EQ,
                    value="2026-13-45",
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, _date_schema())
    assert error.details["reason"] == PlanRejectionReason.INVALID_VALUE.value


def test_validator_rejects_text_field_compared_with_aggregate(config: AppConfig) -> None:
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(
            id="aggregate1", function=AggregateFunction.SUM, field=_field()
        ),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field("region", "B"),
                    operator=ComparisonOperator.GT,
                    reference_node="aggregate1",
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    )
    error = _failure(plan, config, make_schema())
    assert error.details["reason"] in {
        PlanRejectionReason.INVALID_FIELD_TYPE.value,
        PlanRejectionReason.INVALID_PLAN.value,
    }


def test_oversized_integer_literal_produces_typed_rejection(config: AppConfig) -> None:
    result = make_result(
        Intent.FILTER_ROWS,
        conditions=(make_condition("salary", ComparisonOperator.GT, 10**400),),
    )
    outcome = plan_operation(make_decision(result), make_schema(), config)
    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.INVALID_VALUE
    assert outcome.plan is None


def test_deserialize_rejects_mixed_and_non_finite_payloads(
    config: AppConfig,
) -> None:
    payload = _valid_plan().model_dump(mode="json")
    mixed = dict(payload)
    mixed[1] = "evil"  # type: ignore[index]
    with pytest.raises(PlanningError) as mixed_info:
        deserialize_plan(mixed, config, make_schema())
    assert mixed_info.value.details["reason"] == PlanRejectionReason.INVALID_PLAN.value

    non_finite = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field(),
                    operator=ComparisonOperator.EQ,
                    value=float("nan"),
                ),
            ),
        ),
        EmitNode(id="emit1", source_node="filter1"),
    ).model_dump(mode="json")
    with pytest.raises(PlanningError) as nan_info:
        deserialize_plan(non_finite, config, make_schema())
    assert nan_info.value.details["reason"] == PlanRejectionReason.INVALID_PLAN.value


def test_deserialize_validates_semantics_before_returning_plan(
    config: AppConfig,
) -> None:
    lookup_plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        LookupNode(
            id="lookup1",
            mode=LookupMode.VLOOKUP,
            lookup_value="x",
            lookup_field=_field(),
            return_field=_field("region", "B"),
        ),
        EmitNode(id="emit1", source_node="lookup1"),
    )
    with pytest.raises(PlanningError) as info:
        deserialize_plan(serialize_plan(lookup_plan), config, make_schema())
    assert info.value.details["reason"] == PlanRejectionReason.PHASE_GATED.value


def test_plan_id_is_content_addressed(config: AppConfig) -> None:
    outcomes = []
    for value in ("West", "East"):
        result = make_result(
            Intent.FILTER_ROWS,
            raw_query="same query",
            conditions=(make_condition("region", ComparisonOperator.EQ, value),),
        )
        outcomes.append(plan_operation(make_decision(result), make_schema(), config))

    assert outcomes[0].plan is not None and outcomes[1].plan is not None
    assert outcomes[0].plan.plan_id != outcomes[1].plan.plan_id
    assert outcomes[0].plan_hash != outcomes[1].plan_hash

    repeated = []
    for raw_query in ("first phrasing", "second phrasing"):
        result = make_result(
            Intent.FILTER_ROWS,
            raw_query=raw_query,
            conditions=(make_condition("region", ComparisonOperator.EQ, "West"),),
        )
        repeated.append(plan_operation(make_decision(result), make_schema(), config))

    assert repeated[0].plan is not None and repeated[1].plan is not None
    assert repeated[0].plan.plan_id == repeated[1].plan.plan_id
    assert repeated[0].plan_hash == repeated[1].plan_hash


def test_shared_planner_keeps_traces_request_local(config: AppConfig) -> None:
    planner = OperationPlanner(config)
    schema = make_schema()
    outcomes = []
    for header, value in (("salary", 1), ("region", "West")):
        result = make_result(
            Intent.FILTER_ROWS,
            conditions=(make_condition(header, ComparisonOperator.EQ, value),),
        )
        outcomes.append(planner.plan(make_decision(result), schema))

    assert all(outcome.plan is not None for outcome in outcomes)
    targets = [trace.target_text for trace in outcomes[0].traces]
    assert "salary" in targets
    assert "region" not in targets
    targets = [trace.target_text for trace in outcomes[1].traces]
    assert "region" in targets
    assert "salary" not in targets


def test_shared_planner_is_safe_under_concurrency(config: AppConfig) -> None:
    planner = OperationPlanner(config)
    schema = make_schema()

    def build(header: str) -> tuple[str, Any]:
        value: Any = 1 if header == "salary" else "West"
        result = make_result(
            Intent.FILTER_ROWS,
            conditions=(make_condition(header, ComparisonOperator.EQ, value),),
        )
        return header, planner.plan(make_decision(result), schema)

    with ThreadPoolExecutor(max_workers=6) as pool:
        results = list(pool.map(build, ["salary", "region"] * 6))

    for header, outcome in results:
        assert outcome.plan is not None
        targets = [trace.target_text for trace in outcome.traces]
        assert header in targets
        assert ("region" if header == "salary" else "salary") not in targets


def test_rejection_preserves_resolver_traces(config: AppConfig) -> None:
    schema = make_schema().model_copy(update={"is_reliable": False})
    result = make_result(
        Intent.FILTER_ROWS,
        conditions=(make_condition("region", ComparisonOperator.EQ, "West"),),
    )
    outcome = plan_operation(make_decision(result), schema, config)

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.UNRELIABLE_SCHEMA
    assert any(trace.target_text == "region" for trace in outcome.traces)
