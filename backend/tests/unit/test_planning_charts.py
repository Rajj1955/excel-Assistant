"""Checkpoint 2: rules-only chart planning evidence and AST construction."""

from __future__ import annotations

import pytest

from excel_assistant.confidence.orchestrator import _params_sufficient
from excel_assistant.config import AppConfig
from excel_assistant.errors import PlanningError
from excel_assistant.planning import OperationPlanner, serialize_plan
from excel_assistant.planning.validation import validate_plan
from excel_assistant.schemas.nlu import AggregateFunction, ChartKind, Intent
from excel_assistant.schemas.plan import (
    ChartNode,
    ChartType,
    EmitKind,
    EmitNode,
    FieldRef,
    NodeKind,
    OperationPlan,
    PivotNode,
    PivotValue,
    ScanNode,
)
from excel_assistant.schemas.planning import PlanRejectionReason
from excel_assistant.schemas.workbook import ColumnType
from tests.planning_helpers import (
    config_with_phase,
    make_chart_result,
    make_column,
    make_decision,
    make_schema,
)

pytestmark = pytest.mark.unit


def _planner(config: AppConfig) -> OperationPlanner:
    return OperationPlanner(config_with_phase(config, 3))


def _build(result, config: AppConfig, schema=None):
    return _planner(config)._build_chart_plan(
        make_decision(result), schema or make_schema()
    )


def _reason(error: PlanningError) -> PlanRejectionReason:
    return PlanRejectionReason(str(error.details["reason"]))


def test_complete_chart_evidence_is_parameter_sufficient() -> None:
    assert _params_sufficient(make_chart_result()) is True


@pytest.mark.parametrize(
    "result",
    [
        make_chart_result(category=None),
        make_chart_result(values=()),
        make_chart_result(chart_type=None),
        make_chart_result(warnings=("unsupported-chart-type: pie",)),
        make_chart_result(warnings=("ambiguous-chart-evidence: two types",)),
    ],
)
def test_incomplete_chart_evidence_is_not_parameter_sufficient(result) -> None:
    assert _params_sufficient(result) is False


def test_chart_decision_without_spec_is_not_parameter_sufficient() -> None:
    from tests.planning_helpers import make_result

    assert _params_sufficient(make_result(Intent.CREATE_CHART)) is False


def test_chart_builder_creates_scan_chart_ast(config: AppConfig) -> None:
    result = make_chart_result(title="Pay by Team")

    plan, traces = _build(result, config)

    assert len(plan.nodes) == 2
    scan, chart = plan.nodes
    assert isinstance(scan, ScanNode)
    assert scan.sheet == "Employees"
    assert isinstance(chart, ChartNode)
    assert chart.node is NodeKind.CHART.value
    assert chart.chart_type is ChartType.BAR
    assert chart.category_field.key == "Employees!C"
    assert [field.key for field in chart.value_fields] == ["Employees!A"]
    assert chart.title == "Pay by Team"
    assert chart.source_node == scan.id
    assert traces
    assert plan.plan_id == f"plan-{plan.content_hash()[:16]}"


def test_chart_builder_is_deterministic(config: AppConfig) -> None:
    first, _ = _build(make_chart_result(), config)
    second, _ = _build(make_chart_result(), config)

    assert first == second
    assert serialize_plan(first) == serialize_plan(second)


def test_chart_builder_accepts_supported_chart_types(config: AppConfig) -> None:
    for kind, expected in (
        (ChartKind.BAR, ChartType.BAR),
        (ChartKind.COLUMN, ChartType.COLUMN),
        (ChartKind.LINE, ChartType.LINE),
    ):
        plan, _ = _build(make_chart_result(chart_type=kind), config)
        chart = plan.nodes[-1]
        assert isinstance(chart, ChartNode)
        assert chart.chart_type is expected


def test_chart_builder_rejects_unsupported_chart_type(config: AppConfig) -> None:
    with pytest.raises(PlanningError) as exc:
        _build(make_chart_result(chart_type=ChartKind.PIE), config)

    assert _reason(exc.value) is PlanRejectionReason.INVALID_VALUE


def test_chart_builder_rejects_non_numeric_value_field(config: AppConfig) -> None:
    with pytest.raises(PlanningError) as exc:
        _build(make_chart_result(values=("region",)), config)

    assert _reason(exc.value) is PlanRejectionReason.INVALID_FIELD_TYPE


def test_chart_builder_rejects_missing_category(config: AppConfig) -> None:
    with pytest.raises(PlanningError) as exc:
        _build(make_chart_result(category=None), config)

    assert _reason(exc.value) is PlanRejectionReason.MISSING_PARAMETER


def test_chart_builder_rejects_cross_sheet_fields(config: AppConfig) -> None:
    schema = make_schema()
    payroll = make_schema(
        (
            make_column("A", "bonus", ColumnType.NUMERIC, sheet="Payroll", index=0),
        ),
        sheet_name="Payroll",
        workbook_id="other-book",
    )
    combined = schema.model_copy(update={"sheets": schema.sheets + payroll.sheets})
    result = make_chart_result(values=("bonus",))

    with pytest.raises(PlanningError):
        _build(result, config, combined)


def test_chart_builder_rejects_combined_operations(config: AppConfig) -> None:
    from excel_assistant.schemas.nlu import AggregateFunction, ComparisonOperator
    from tests.planning_helpers import make_condition

    result = make_chart_result().model_copy(
        update={"conditions": (make_condition("region", ComparisonOperator.EQ, "West"),)}
    )
    with pytest.raises(PlanningError) as exc:
        _build(result, config)
    assert _reason(exc.value) is PlanRejectionReason.INVALID_PLAN

    result = make_chart_result().model_copy(
        update={"aggregate_function": AggregateFunction.SUM}
    )
    with pytest.raises(PlanningError) as exc:
        _build(result, config)
    assert _reason(exc.value) is PlanRejectionReason.INVALID_PLAN


def test_validation_accepts_chart_plan_at_phase_three(config: AppConfig) -> None:
    plan, _ = _build(make_chart_result(), config)
    phase_three = config_with_phase(config, 3)

    validated = validate_plan(plan, phase_three, make_schema())

    assert validated.plan is plan
    assert validated.plan_id == plan.plan_id


def test_validation_phase_gates_chart_before_phase_three(config: AppConfig) -> None:
    plan, _ = _build(make_chart_result(), config)

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, config_with_phase(config, 2), make_schema())

    assert _reason(exc.value) is PlanRejectionReason.PHASE_GATED
    assert exc.value.details["required_phase"] == 3


def test_validation_rejects_unsupported_chart_type_at_phase_three(
    config: AppConfig,
) -> None:
    schema = make_schema()
    nodes = (
        ScanNode(id="scan1", sheet="Employees"),
        ChartNode(
            id="chart1",
            chart_type=ChartType.PIE,
            category_field=FieldRef(key="Employees!C", sheet="Employees", header="department"),
            value_fields=(
                FieldRef(key="Employees!A", sheet="Employees", header="salary"),
            ),
            source_node="scan1",
        ),
    )
    plan = OperationPlan.from_nodes(nodes, query="pie chart of salary by department")

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, config_with_phase(config, 3), schema)

    assert _reason(exc.value) is PlanRejectionReason.INVALID_VALUE


def test_validation_rejects_chart_plan_with_extra_terminal(config: AppConfig) -> None:
    plan, _ = _build(make_chart_result(), config)
    nodes = plan.nodes + (
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="chart1"),
    )
    extended = OperationPlan.from_nodes(nodes, query=plan.query)

    with pytest.raises(PlanningError) as exc:
        validate_plan(extended, config_with_phase(config, 3), make_schema())

    assert _reason(exc.value) is PlanRejectionReason.INVALID_PLAN


def test_validation_keeps_pivot_blocked_at_phase_four(config: AppConfig) -> None:
    nodes = (
        ScanNode(id="scan1", sheet="Employees"),
        PivotNode(
            id="pivot1",
            rows=(FieldRef(key="Employees!C", sheet="Employees", header="department"),),
            values=(
                PivotValue(
                    field=FieldRef(key="Employees!A", sheet="Employees", header="salary"),
                    function=AggregateFunction.SUM,
                ),
            ),
        ),
    )
    plan = OperationPlan.from_nodes(nodes, query="pivot salary by department")

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, config_with_phase(config, 4), make_schema())

    assert _reason(exc.value) is PlanRejectionReason.PHASE_GATED
