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


def _multi_numeric_schema():
    return make_schema(
        (
            make_column("A", "salary", ColumnType.NUMERIC, index=0),
            make_column("B", "bonus", ColumnType.NUMERIC, index=1),
            make_column("C", "department", ColumnType.TEXT, index=2),
        )
    )


def _manual_chart_plan(
    chart_type: ChartType,
    value_fields: tuple[tuple[str, str], ...],
    *,
    field_sheet: str = "Employees",
) -> OperationPlan:
    nodes = (
        ScanNode(id="scan1", sheet="Employees"),
        ChartNode(
            id="chart1",
            chart_type=chart_type,
            category_field=FieldRef(
                key="Employees!C", sheet="Employees", header="department"
            ),
            value_fields=tuple(
                FieldRef(
                    key=f"{field_sheet}!{letter}",
                    sheet=field_sheet,
                    header=header,
                )
                for letter, header in value_fields
            ),
            source_node="scan1",
        ),
    )
    return OperationPlan.from_nodes(nodes, query="manual chart plan")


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
        (ChartKind.PIE, ChartType.PIE),
        (ChartKind.DOUGHNUT, ChartType.DOUGHNUT),
        (ChartKind.AREA, ChartType.AREA),
    ):
        plan, _ = _build(make_chart_result(chart_type=kind), config)
        chart = plan.nodes[-1]
        assert isinstance(chart, ChartNode)
        assert chart.chart_type is expected
        assert len(plan.nodes) == 2
        assert plan.nodes[0].id == chart.source_node


@pytest.mark.parametrize("kind", [ChartKind.PIE, ChartKind.DOUGHNUT])
def test_chart_builder_rejects_multi_value_single_series_charts(
    config: AppConfig, kind: ChartKind
) -> None:
    result = make_chart_result(chart_type=kind, values=("salary", "bonus"))

    with pytest.raises(PlanningError) as exc:
        _build(result, config, _multi_numeric_schema())

    assert _reason(exc.value) is PlanRejectionReason.INVALID_VALUE


def test_chart_builder_accepts_multi_series_area(config: AppConfig) -> None:
    result = make_chart_result(
        chart_type=ChartKind.AREA, values=("salary", "bonus")
    )

    plan, _ = _build(result, config, _multi_numeric_schema())
    chart = plan.nodes[-1]

    assert isinstance(chart, ChartNode)
    assert chart.chart_type is ChartType.AREA
    assert [field.key for field in chart.value_fields] == [
        "Employees!A",
        "Employees!B",
    ]


def test_chart_builder_rejects_unsupported_chart_type(config: AppConfig) -> None:
    with pytest.raises(PlanningError) as exc:
        _build(make_chart_result(chart_type=ChartKind.SCATTER), config)

    assert _reason(exc.value) is PlanRejectionReason.INVALID_VALUE


@pytest.mark.parametrize(
    "warning",
    [
        (
            "unsupported-chart-type: scatter and bubble charts are not supported; "
            "only bar, column, line, pie, doughnut and area charts are supported. "
            "No chart was created or substituted."
        ),
    ],
)
def test_chart_builder_rejects_unsupported_chart_evidence(
    config: AppConfig, warning: str
) -> None:
    with pytest.raises(PlanningError) as exc:
        _build(make_chart_result(warnings=(warning,)), config)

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


@pytest.mark.parametrize(
    ("kind", "expected"),
    [
        (ChartKind.PIE, ChartType.PIE),
        (ChartKind.DOUGHNUT, ChartType.DOUGHNUT),
        (ChartKind.AREA, ChartType.AREA),
    ],
)
def test_validation_accepts_new_chart_types_at_phase_three(
    config: AppConfig, kind: ChartKind, expected: ChartType
) -> None:
    plan, _ = _build(make_chart_result(chart_type=kind), config)

    validated = validate_plan(plan, config_with_phase(config, 3), make_schema())

    assert validated.plan is plan
    chart = plan.nodes[-1]
    assert isinstance(chart, ChartNode)
    assert chart.chart_type is expected


def test_validation_accepts_multi_series_area(config: AppConfig) -> None:
    schema = _multi_numeric_schema()
    plan, _ = _build(
        make_chart_result(chart_type=ChartKind.AREA, values=("salary", "bonus")),
        config,
        schema,
    )

    validated = validate_plan(plan, config_with_phase(config, 3), schema)

    assert validated.plan is plan


@pytest.mark.parametrize("chart_type", [ChartType.PIE, ChartType.DOUGHNUT])
def test_validation_rejects_multi_value_single_series_charts(
    config: AppConfig, chart_type: ChartType
) -> None:
    plan = _manual_chart_plan(chart_type, (("A", "salary"), ("B", "bonus")))

    with pytest.raises(PlanningError) as exc:
        validate_plan(
            plan, config_with_phase(config, 3), _multi_numeric_schema()
        )

    assert _reason(exc.value) is PlanRejectionReason.INVALID_VALUE


@pytest.mark.parametrize(
    ("kind", "phase"),
    [
        (ChartKind.PIE, 1),
        (ChartKind.PIE, 2),
        (ChartKind.DOUGHNUT, 1),
        (ChartKind.DOUGHNUT, 2),
        (ChartKind.AREA, 1),
        (ChartKind.AREA, 2),
    ],
)
def test_validation_phase_gates_new_chart_types_before_phase_three(
    config: AppConfig, kind: ChartKind, phase: int
) -> None:
    plan, _ = _build(make_chart_result(chart_type=kind), config)

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, config_with_phase(config, phase), make_schema())

    assert _reason(exc.value) is PlanRejectionReason.PHASE_GATED
    assert exc.value.details["required_phase"] == 3


def test_validation_rejects_unsupported_chart_type_at_phase_three(
    config: AppConfig,
) -> None:
    plan = _manual_chart_plan(ChartType.SCATTER, (("A", "salary"),))

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, config_with_phase(config, 3), make_schema())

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


@pytest.mark.parametrize(
    "kind", [ChartKind.PIE, ChartKind.DOUGHNUT, ChartKind.AREA]
)
def test_validation_rejects_extra_terminal_for_new_chart_types(
    config: AppConfig, kind: ChartKind
) -> None:
    plan, _ = _build(make_chart_result(chart_type=kind), config)
    extended_nodes = plan.nodes + (
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="chart1"),
    )
    extended = OperationPlan.from_nodes(extended_nodes, query=plan.query)

    with pytest.raises(PlanningError) as exc:
        validate_plan(extended, config_with_phase(config, 3), make_schema())

    assert _reason(exc.value) is PlanRejectionReason.INVALID_PLAN


def test_validation_rejects_cross_sheet_fields_for_new_chart_type(
    config: AppConfig,
) -> None:
    schema = make_schema()
    payroll = make_schema(
        (
            make_column("B", "bonus", ColumnType.NUMERIC, sheet="Payroll", index=1),
        ),
        sheet_name="Payroll",
        workbook_id="other-book",
    )
    combined = schema.model_copy(update={"sheets": schema.sheets + payroll.sheets})
    plan = _manual_chart_plan(
        ChartType.AREA, (("B", "bonus"),), field_sheet="Payroll"
    )

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, config_with_phase(config, 3), combined)

    assert _reason(exc.value) is PlanRejectionReason.INVALID_PLAN


def test_validation_gates_pivot_until_phase_four(config: AppConfig) -> None:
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
    schema = make_schema()

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, config_with_phase(config, 3), schema)

    assert _reason(exc.value) is PlanRejectionReason.PHASE_GATED

    validated = validate_plan(plan, config_with_phase(config, 4), schema)
    assert validated.plan.nodes[-1] == nodes[-1]
