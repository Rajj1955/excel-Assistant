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
    JoinHow,
    JoinNode,
    LookupMode,
    LookupNode,
    OperationPlan,
    ScanNode,
    SortKey,
    SortNode,
    WriteContent,
    WriteNode,
)
from excel_assistant.schemas.planning import PlanRejectionReason
from excel_assistant.schemas.workbook import ColumnType
from tests.planning_helpers import config_with_phase, make_column, make_schema

pytestmark = pytest.mark.unit


def _field(header: str = "salary", letter: str = "A") -> FieldRef:
    return FieldRef(key=f"Employees!{letter}", sheet="Employees", header=header)


def _lookup_schema() -> Any:
    return make_schema(
        (
            make_column("A", "employee id", ColumnType.NUMERIC, index=0),
            make_column("B", "salary", ColumnType.NUMERIC, index=1),
            make_column("C", "region", ColumnType.TEXT, index=2),
        )
    )


def _cross_sheet_lookup_schema() -> Any:
    context = make_schema(
        (
            make_column("A", "employee id", ColumnType.NUMERIC, index=0),
            make_column("B", "region", ColumnType.TEXT, index=1),
        ),
        sheet_name="Employees",
    )
    source = make_schema(
        (
            make_column("A", "employee id", ColumnType.NUMERIC, index=0),
            make_column("B", "salary", ColumnType.NUMERIC, index=1),
        ),
        sheet_name="Payroll",
    )
    return context.model_copy(update={"sheets": context.sheets + source.sheets})


def _join_schema() -> Any:
    left = make_schema(
        (
            make_column("A", "customer id", ColumnType.NUMERIC, index=0),
            make_column("B", "order id", ColumnType.NUMERIC, index=1),
        ),
        sheet_name="Orders",
    )
    right = make_schema(
        (
            make_column("A", "customer id", ColumnType.NUMERIC, index=0),
            make_column("B", "name", ColumnType.TEXT, index=1),
        ),
        sheet_name="Customers",
    )
    return left.model_copy(update={"sheets": left.sheets + right.sheets})


def _join_field(header: str, letter: str, sheet: str) -> FieldRef:
    return FieldRef(
        key=f"{sheet}!{letter}", sheet=sheet, header=header
    )


def _join_plan(**changes: Any) -> OperationPlan:
    fields = {
        "left_key": _join_field("customer id", "A", "Orders"),
        "right_key": _join_field("customer id", "A", "Customers"),
        "projections": (
            {
                "field": _join_field("order id", "B", "Orders"),
                "alias": "order_id",
                "side": "left",
            },
            {
                "field": _join_field("name", "B", "Customers"),
                "alias": "customer_name",
                "side": "right",
            },
        ),
    }
    fields.update(changes)
    return _plan(
        ScanNode(id="scan1", sheet="Orders"),
        JoinNode(
            id="join1",
            left_sheet="Orders",
            right_sheet="Customers",
            left_key=fields["left_key"],
            right_key=fields["right_key"],
            how=fields.get("how", JoinHow.INNER),
            projections=tuple(
                item if isinstance(item, dict) else item.model_dump()
                for item in fields["projections"]
            ),
        ),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="join1"),
    )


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


def test_validate_plan_accepts_exact_lookup_when_phase_is_enabled(
    config: AppConfig,
) -> None:
    from excel_assistant.schemas.plan import LookupMode, LookupNode

    phase_two = config_with_phase(config, 2)
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        LookupNode(
            id="lookup1",
            mode=LookupMode.VLOOKUP,
            lookup_value=101,
            lookup_field=_field("employee id", "A"),
            return_field=_field("salary", "B"),
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup1"),
    )
    schema = make_schema(
        (
            make_column("A", "employee id", ColumnType.NUMERIC, index=0),
            make_column("B", "salary", ColumnType.NUMERIC, index=1),
        )
    )

    validated = validate_plan(plan, phase_two, schema)

    assert validated.plan is plan
    assert validated.node_kinds() == ("scan", "lookup", "emit")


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


def _lookup_plan(
    *,
    mode: LookupMode = LookupMode.VLOOKUP,
    value: object = 101,
    lookup_field: FieldRef | None = None,
    return_field: FieldRef | None = None,
    emit_source: str = "lookup1",
    scan_sheet: str = "Employees",
    extra_before_lookup: tuple[Any, ...] = (),
    extra_nodes: tuple[Any, ...] = (),
) -> OperationPlan:
    lookup_field = lookup_field or _field("employee id", "A")
    return_field = return_field or _field("salary", "B")
    lookup = LookupNode(
        id="lookup1",
        mode=mode,
        lookup_value=value,  # type: ignore[arg-type]
        lookup_field=lookup_field,
        return_field=return_field,
    )
    nodes: tuple[Any, ...] = (
        ScanNode(id="scan1", sheet=scan_sheet),
        *extra_before_lookup,
        lookup,
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node=emit_source),
        *extra_nodes,
    )
    return _plan(*nodes)


def test_validation_rejects_lookup_at_phase_one(config: AppConfig) -> None:
    error = _failure(_lookup_plan(), config, _lookup_schema())

    assert error.details["reason"] == PlanRejectionReason.PHASE_GATED.value
    assert error.details["required_phase"] == 2
    assert error.details["current_phase"] == 1


@pytest.mark.parametrize(
    ("mode", "value", "reason"),
    [
        (LookupMode.VLOOKUP, None, PlanRejectionReason.MISSING_PARAMETER),
        (LookupMode.XLOOKUP, "not-a-number", PlanRejectionReason.INVALID_VALUE),
        (LookupMode.INDEX_MATCH, 1.5e308 * 1.5e308, PlanRejectionReason.INVALID_VALUE),
    ],
)
def test_validation_rejects_unsafe_lookup_values(
    config: AppConfig,
    mode: LookupMode,
    value: object,
    reason: PlanRejectionReason,
) -> None:
    phase_two = config_with_phase(config, 2)

    error = _failure(_lookup_plan(mode=mode, value=value), phase_two, _lookup_schema())

    assert error.details["reason"] == reason.value


def test_validation_rejects_approximate_lookup(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        LookupNode(
            id="lookup1",
            mode=LookupMode.XLOOKUP,
            lookup_value=101,
            lookup_field=_field("employee id", "A"),
            return_field=_field("salary", "B"),
            approximate=True,
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup1"),
    )

    error = _failure(plan, phase_two, _lookup_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_VALUE.value
    assert error.details["parameter"] == "approximate"


def test_validation_rejects_vlookup_return_column_left_of_key(
    config: AppConfig,
) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _lookup_plan(
        mode=LookupMode.VLOOKUP,
        lookup_field=_field("salary", "B"),
        return_field=_field("employee id", "A"),
    )

    error = _failure(plan, phase_two, _lookup_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_VALUE.value
    assert "left of" in error.message


def test_validation_allows_left_return_column_for_xlookup(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _lookup_plan(
        mode=LookupMode.XLOOKUP,
        lookup_field=_field("salary", "B"),
        return_field=_field("employee id", "A"),
    )

    validated = validate_plan(plan, phase_two, _lookup_schema())

    assert validated.plan is plan


def test_validation_accepts_lookup_fields_on_a_secondary_worksheet(
    config: AppConfig,
) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _lookup_plan(
        scan_sheet="Employees",
        lookup_field=FieldRef(
            key="Payroll!A", sheet="Payroll", header="employee id"
        ),
        return_field=FieldRef(key="Payroll!B", sheet="Payroll", header="salary"),
    )

    validated = validate_plan(plan, phase_two, _cross_sheet_lookup_schema())

    assert validated.plan is plan


def test_validation_rejects_split_sheet_lookup_fields(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _lookup_plan(
        scan_sheet="Employees",
        lookup_field=FieldRef(
            key="Payroll!A", sheet="Payroll", header="employee id"
        ),
        return_field=FieldRef(key="Employees!B", sheet="Employees", header="region"),
    )

    error = _failure(plan, phase_two, _cross_sheet_lookup_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "one lookup source worksheet" in error.message


def test_validation_keeps_cross_sheet_filter_fields_rejected(
    config: AppConfig,
) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=FieldRef(
                        key="Payroll!B", sheet="Payroll", header="salary"
                    ),
                    operator=ComparisonOperator.EQ,
                    value=100,
                ),
            ),
        ),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="filter1"),
    )

    error = _failure(plan, phase_two, _cross_sheet_lookup_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "outside the permitted scope" in error.message


@pytest.mark.parametrize(
    "extra_before_lookup",
    [
        (
            FilterNode(
                id="filter1",
                conditions=(
                    Condition(
                        field=_field("region", "C"),
                        operator=ComparisonOperator.EQ,
                        value="West",
                    ),
                ),
            ),
        ),
        (SortNode(id="sort1", keys=(SortKey(field=_field("employee id", "A")),)),),
        (
            AggregateNode(
                id="aggregate1",
                function=AggregateFunction.SUM,
                field=_field("employee id", "A"),
            ),
        ),
    ],
    ids=["filter", "sort", "aggregate"],
)
def test_validation_rejects_non_scalar_nodes_with_lookup(
    config: AppConfig,
    extra_before_lookup: tuple[Any, ...],
) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _lookup_plan(
        emit_source="lookup1",
        extra_before_lookup=extra_before_lookup,
    )

    error = _failure(plan, phase_two, _lookup_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "cannot include" in error.message


def test_validation_rejects_write_node_with_lookup(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _lookup_plan(
        extra_nodes=(
            WriteNode(
                id="write1",
                target_sheet="Employees",
                target_cell="D2",
                content=WriteContent.FORMULA,
                source_node="emit1",
            ),
        ),
    )

    error = _failure(plan, phase_two, _lookup_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert "cannot include" in error.message


def test_validation_rejects_multiple_lookup_nodes(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _plan(
        ScanNode(id="scan1", sheet="Employees"),
        LookupNode(
            id="lookup1",
            mode=LookupMode.VLOOKUP,
            lookup_value=101,
            lookup_field=_field("employee id", "A"),
            return_field=_field("salary", "B"),
        ),
        LookupNode(
            id="lookup2",
            mode=LookupMode.XLOOKUP,
            lookup_value=101,
            lookup_field=_field("employee id", "A"),
            return_field=_field("salary", "B"),
        ),
        EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="lookup2"),
    )

    error = _failure(plan, phase_two, _lookup_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert error.details["lookup_node_count"] == 2


def test_validation_rejects_value_emit_not_sourced_from_lookup(
    config: AppConfig,
) -> None:
    phase_two = config_with_phase(config, 2)

    error = _failure(_lookup_plan(emit_source="scan1"), phase_two, _lookup_schema())

    assert error.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert error.details["source"] == "scan1"


def test_validation_unlocks_canonical_join_at_phase_two(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _join_plan()

    validated = validate_plan(plan, phase_two, _join_schema())

    assert validated.plan.plan_id == plan.plan_id
    assert plan.nodes[1].how is JoinHow.INNER
