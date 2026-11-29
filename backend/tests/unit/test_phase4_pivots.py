"""Checkpoint 4B: canonical pivot planning, validation and evaluation."""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_assistant.config import AppConfig
from excel_assistant.enums import OutputMode
from excel_assistant.errors import ExecutionError, PlanningError
from excel_assistant.execution.evaluator import evaluate_plan, evaluate_plan_from_path
from excel_assistant.planning import OperationPlanner, serialize_plan
from excel_assistant.planning.validation import validate_plan, validation_reasons
from excel_assistant.schemas.execution import PivotData
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ComparisonOperator,
    PivotTotalsSpec,
)
from excel_assistant.schemas.plan import (
    Condition,
    EmitKind,
    EmitNode,
    FieldRef,
    OperationPlan,
    PivotNode,
    PivotTotals,
    PivotValue,
    ScanNode,
)
from excel_assistant.schemas.planning import (
    PlanRejectionReason,
    PlanStatus,
    ValidatedPlan,
)
from excel_assistant.schemas.workbook import ColumnType, WorkbookSchema
from excel_assistant.workbook import load_workbook_schema, open_workbook_source
from tests.planning_helpers import (
    config_with_phase,
    make_column,
    make_condition,
    make_decision,
    make_pivot_result,
    make_schema,
)

pytestmark = pytest.mark.unit

SHEET = "Employees"
REGION = FieldRef(key="Employees!B", sheet=SHEET, header="region")
DEPARTMENT = FieldRef(key="Employees!C", sheet=SHEET, header="department")
SALARY = FieldRef(key="Employees!D", sheet=SHEET, header="salary")
BONUS = FieldRef(key="Employees!E", sheet=SHEET, header="bonus")
ACTIVE = FieldRef(key="Employees!F", sheet=SHEET, header="active")


def _config(
    config: AppConfig,
    *,
    phase: int = 4,
    cap: int | None = None,
) -> AppConfig:
    result = config_with_phase(config, phase)
    if cap is not None:
        result = result.model_copy(
            update={
                "phase": result.phase.model_copy(update={"pivot_cell_cap": cap})
            }
        )
    return result


def _planner_outcome(result, config: AppConfig, schema: WorkbookSchema):
    return OperationPlanner(config).plan(make_decision(result), schema)


def _schema() -> WorkbookSchema:
    return make_schema(
        (
            make_column("A", "name", ColumnType.TEXT, index=0),
            make_column("B", "region", ColumnType.TEXT, index=1),
            make_column("C", "department", ColumnType.TEXT, index=2),
            make_column("D", "salary", ColumnType.NUMERIC, index=3),
            make_column("E", "bonus", ColumnType.NUMERIC, index=4),
            make_column("F", "active", ColumnType.BOOLEAN, index=5),
        )
    )


def _has_reason(error: PlanningError, reason: PlanRejectionReason) -> bool:
    prefix = f"{reason.value}:"
    return any(item.startswith(prefix) for item in validation_reasons(error))


def _pivot_value(
    field: FieldRef,
    function: AggregateFunction,
    alias: str,
) -> PivotValue:
    return PivotValue(field=field, function=function, alias=alias)


def _validated(
    nodes: tuple[object, ...],
    config: AppConfig,
    schema: WorkbookSchema,
    *,
    query: str = "static pivot test",
) -> ValidatedPlan:
    plan = OperationPlan.from_nodes(nodes, query=query)  # type: ignore[arg-type]
    return validate_plan(plan, config, schema)


def _row_pivot(
    *,
    rows: tuple[FieldRef, ...] = (DEPARTMENT,),
    columns: tuple[FieldRef, ...] = (),
    values: tuple[PivotValue, ...] = (
        _pivot_value(SALARY, AggregateFunction.SUM, "salary_sum"),
    ),
    filters: tuple[Condition, ...] = (),
    totals: PivotTotals = PivotTotals(rows=False, columns=False, grand=True),
    node_id: str = "pivot1",
) -> PivotNode:
    return PivotNode(
        id=node_id,
        rows=rows,
        columns=columns,
        values=values,
        filters=filters,
        totals=totals,
    )


@pytest.fixture
def pivot_workbook(tmp_path: Path) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "pivot.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["name", "region", "department", "salary", "bonus", "active"])
    for row in (
        ("Ann", "West", "Sales", 100, 10, True),
        ("Bob", "East", "Sales", 70, None, False),
        ("Cid", "West", "Support", 50, 5, True),
        ("Dee", "North", "Sales", 90, None, False),
        ("Eve", "West", "Support", None, 7, True),
        ("Fay", "East", "Sales", 60, 3, True),
    ):
        sheet.append(row)
    workbook.save(path)
    return path, load_workbook_schema(str(path))


@pytest.fixture
def pivot_source(pivot_workbook: tuple[Path, WorkbookSchema]):
    path, _ = pivot_workbook
    with open_workbook_source(path) as source:
        yield source


@pytest.fixture
def error_workbook(tmp_path: Path) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "pivot_errors.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["group", "value"])
    for row in (
        ("A", 10),
        ("A", "#DIV/0!"),
        ("B", None),
        ("B", 5),
        (None, 7),
    ):
        sheet.append(row)
    workbook.save(path)
    schema = make_schema(
        (
            make_column("A", "group", ColumnType.TEXT, index=0),
            make_column("B", "value", ColumnType.NUMERIC, index=1),
        )
    )
    return path, schema


# -- planner ------------------------------------------------------------------


def test_planner_builds_canonical_scan_pivot_plan(
    config: AppConfig,
) -> None:
    outcome = _planner_outcome(
        make_pivot_result(), _config(config), _schema()
    )

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.rejection is None
    plan = outcome.plan.plan
    assert len(plan.nodes) == 2
    scan, pivot = plan.nodes
    assert isinstance(scan, ScanNode)
    assert isinstance(pivot, PivotNode)
    assert scan.sheet == SHEET
    assert pivot.rows[0].key == "Employees!C"
    assert pivot.values[0].field.key == "Employees!D"
    assert pivot.values[0].alias == "salary_sum"
    assert pivot.totals.rows is False
    assert pivot.output_mode is OutputMode.SUMMARY_TABLE
    assert plan.plan_id == f"plan-{plan.content_hash()[:16]}"


def test_planner_builds_multi_dimensional_plan_with_distinct_aliases(
    config: AppConfig,
) -> None:
    result = make_pivot_result(
        rows=("region", "department"),
        columns=("active",),
        values=(
            ("salary", AggregateFunction.SUM),
            ("salary", AggregateFunction.COUNT),
            ("bonus", AggregateFunction.MAX),
        ),
    )

    outcome = _planner_outcome(
        result,
        _config(config),
        make_schema(
            (
                make_column("A", "name", ColumnType.TEXT, index=0),
                make_column("B", "region", ColumnType.TEXT, index=1),
                make_column("C", "department", ColumnType.TEXT, index=2),
                make_column("D", "salary", ColumnType.NUMERIC, index=3),
                make_column("E", "bonus", ColumnType.NUMERIC, index=4),
                make_column("F", "active", ColumnType.BOOLEAN, index=5),
            )
        ),
    )

    assert outcome.status is PlanStatus.PLANNED
    pivot = outcome.plan.plan.nodes[-1]
    assert isinstance(pivot, PivotNode)
    assert [field.key for field in pivot.rows] == [
        "Employees!B",
        "Employees!C",
    ]
    assert [field.key for field in pivot.columns] == ["Employees!F"]
    assert [item.alias for item in pivot.values] == [
        "salary_sum",
        "salary_count",
        "bonus_max",
    ]


def test_planner_preserves_filter_evidence(config: AppConfig) -> None:
    condition = make_condition(
        "active", ComparisonOperator.EQ, True, entity_confidence=0.99
    )
    result = make_pivot_result(filters=(condition,))

    outcome = _planner_outcome(result, _config(config), _schema())

    assert outcome.status is PlanStatus.PLANNED
    pivot = outcome.plan.plan.nodes[-1]
    assert isinstance(pivot, PivotNode)
    assert len(pivot.filters) == 1
    assert pivot.filters[0].operator is ComparisonOperator.EQ
    assert pivot.filters[0].value is True


def test_planner_is_deterministic(config: AppConfig) -> None:
    first = _planner_outcome(make_pivot_result(), _config(config), _schema())
    second = _planner_outcome(make_pivot_result(), _config(config), _schema())

    assert first.plan.plan == second.plan.plan
    assert serialize_plan(first.plan.plan) == serialize_plan(second.plan.plan)


@pytest.mark.parametrize(
    ("result", "reason"),
    [
        (make_pivot_result(rows=()), PlanRejectionReason.MISSING_PARAMETER),
        (make_pivot_result(values=()), PlanRejectionReason.MISSING_PARAMETER),
        (
            make_pivot_result(values=(("salary", None),)),
            PlanRejectionReason.MISSING_PARAMETER,
        ),
        (
            make_pivot_result(output_mode=OutputMode.RECIPE_ONLY),
            PlanRejectionReason.INVALID_VALUE,
        ),
        (
            make_pivot_result(
                warnings=("unsupported-pivot-output-mode: recipe-only",)
            ),
            PlanRejectionReason.INVALID_VALUE,
        ),
        (
            make_pivot_result(
                warnings=("unsupported-pivot-aggregate: median is unavailable",)
            ),
            PlanRejectionReason.INVALID_VALUE,
        ),
        (
            make_pivot_result(
                warnings=("ambiguous-pivot-evidence: two row separators",)
            ),
            PlanRejectionReason.AMBIGUOUS_FIELD,
        ),
        (
            make_pivot_result(rows=("department",), columns=("department",)),
            PlanRejectionReason.AMBIGUOUS_FIELD,
        ),
    ],
)
def test_planner_rejects_incomplete_or_ambiguous_pivot_evidence(
    config: AppConfig,
    result,
    reason: PlanRejectionReason,
) -> None:
    outcome = _planner_outcome(result, _config(config), _schema())

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is reason


def test_planner_rejects_unresolved_field(config: AppConfig) -> None:
    outcome = _planner_outcome(
        make_pivot_result(rows=("nonexistent",)),
        _config(config),
        _schema(),
    )

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.UNRESOLVED_FIELD


def test_planner_rejects_non_numeric_value_field(config: AppConfig) -> None:
    outcome = _planner_outcome(
        make_pivot_result(values=(("department", AggregateFunction.SUM),)),
        _config(config),
        _schema(),
    )

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.INVALID_FIELD_TYPE


def test_planner_keeps_pivots_phase_gated_before_four(config: AppConfig) -> None:
    outcome = _planner_outcome(
        make_pivot_result(), _config(config, phase=3), _schema()
    )

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.PHASE_GATED


# -- validator ----------------------------------------------------------------


def test_validator_accepts_canonical_pivot_only_at_phase_four(
    config: AppConfig,
) -> None:
    plan = OperationPlan.from_nodes(
        (ScanNode(id="scan1", sheet=SHEET), _row_pivot()),
        query="pivot salary by department",
    )

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, _config(config, phase=3), _schema())
    assert _has_reason(exc.value, PlanRejectionReason.PHASE_GATED)

    validated = validate_plan(plan, _config(config), _schema())
    assert isinstance(validated.plan.nodes[-1], PivotNode)


@pytest.mark.parametrize(
    "values",
    [
        (_pivot_value(DEPARTMENT, AggregateFunction.SUM, "bad_sum"),),
        (_pivot_value(ACTIVE, AggregateFunction.AVERAGE, "active_avg"),),
    ],
)
def test_validator_checks_numeric_compatibility(
    config: AppConfig,
    values: tuple[PivotValue, ...],
) -> None:
    schema = _schema()
    plan = OperationPlan.from_nodes(
        (ScanNode(id="scan1", sheet=SHEET), _row_pivot(values=values)),
        query="pivot validation",
    )

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, _config(config), schema)

    assert _has_reason(exc.value, PlanRejectionReason.INVALID_FIELD_TYPE)


def test_validator_rejects_duplicate_field_roles(config: AppConfig) -> None:
    plan = OperationPlan.from_nodes(
        (
            ScanNode(id="scan1", sheet=SHEET),
            _row_pivot(rows=(DEPARTMENT,), columns=(DEPARTMENT,)),
        ),
        query="pivot validation",
    )

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, _config(config), _schema())

    assert _has_reason(exc.value, PlanRejectionReason.AMBIGUOUS_FIELD)


def test_validator_rejects_recipe_only_output(config: AppConfig) -> None:
    pivot = _row_pivot().model_copy(update={"output_mode": OutputMode.RECIPE_ONLY})
    plan = OperationPlan.from_nodes(
        (ScanNode(id="scan1", sheet=SHEET), pivot),
        query="pivot validation",
    )

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, _config(config), _schema())

    assert _has_reason(exc.value, PlanRejectionReason.INVALID_VALUE)


@pytest.mark.parametrize(
    "nodes",
    [
        (
            ScanNode(id="scan1", sheet=SHEET),
            _row_pivot(),
            EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="scan1"),
        ),
        (
            ScanNode(id="scan1", sheet=SHEET),
            _row_pivot(),
            _row_pivot(node_id="pivot2"),
        ),
        (
            _row_pivot(),
            ScanNode(id="scan1", sheet=SHEET),
        ),
    ],
)
def test_validator_rejects_malformed_pivot_shapes(
    config: AppConfig,
    nodes: tuple[object, ...],
) -> None:
    plan = OperationPlan.from_nodes(nodes, query="pivot validation")  # type: ignore[arg-type]

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, _config(config), _schema())

    assert _has_reason(exc.value, PlanRejectionReason.INVALID_PLAN)


@pytest.mark.parametrize(
    "nodes",
    [
        (ScanNode(id="scan1", sheet=SHEET),),
        (
            ScanNode(id="scan1", sheet=SHEET),
            EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="scan1"),
            EmitNode(id="emit2", kind=EmitKind.TABLE, source_node="scan1"),
        ),
    ],
)
def test_validator_terminal_diagnostic_mentions_pivot(
    config: AppConfig,
    nodes: tuple[object, ...],
) -> None:
    plan = OperationPlan.from_nodes(
        nodes, query="pivot terminal diagnostic"
    )  # type: ignore[arg-type]

    with pytest.raises(PlanningError) as exc:
        validate_plan(plan, _config(config), _schema())

    reasons = validation_reasons(exc.value)
    assert _has_reason(exc.value, PlanRejectionReason.INVALID_PLAN)
    assert any("terminal" in item and "pivot" in item for item in reasons)


def test_validator_accepts_pivot_as_terminal(config: AppConfig) -> None:
    validated = validate_plan(
        OperationPlan.from_nodes(
            (ScanNode(id="scan1", sheet=SHEET), _row_pivot()),
            query="pivot terminal accepted",
        ),
        _config(config),
        _schema(),
    )

    assert isinstance(validated.plan.nodes[0], ScanNode)
    assert isinstance(validated.plan.nodes[-1], PivotNode)


# -- evaluator ----------------------------------------------------------------


def _evaluate(
    plan: ValidatedPlan,
    source,
    schema: WorkbookSchema,
    config: AppConfig,
) -> PivotData:
    outcome = evaluate_plan(plan, source, schema, config)
    assert outcome.pivot is not None
    return outcome.pivot


def test_evaluator_row_grouping_uses_first_seen_order(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
    pivot_source,
) -> None:
    _, schema = pivot_workbook
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), _row_pivot()),
        _config(config),
        schema,
    )

    pivot = _evaluate(plan, pivot_source, schema, _config(config))

    assert pivot.headers == ("department", "salary_sum")
    assert pivot.cells == (
        ("Sales", 320.0),
        ("Support", 50.0),
        ("(grand total)", 370.0),
    )
    assert pivot.row_count == 3
    assert pivot.column_count == 2
    assert pivot.cell_count == 6
    assert len(pivot.content_hash) == 64


def test_evaluator_multiple_row_fields_emit_ordered_subtotals(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
    pivot_source,
) -> None:
    _, schema = pivot_workbook
    node = _row_pivot(
        rows=(REGION, DEPARTMENT),
        totals=PivotTotals(rows=True, columns=False, grand=True),
    )
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), node),
        _config(config),
        schema,
    )

    pivot = _evaluate(plan, pivot_source, schema, _config(config))

    assert pivot.headers == ("region", "department", "salary_sum")
    assert pivot.cells == (
        ("West", "Sales", 100.0),
        ("West", "Support", 50.0),
        ("West", "(subtotal)", 150.0),
        ("East", "Sales", 130.0),
        ("East", "(subtotal)", 130.0),
        ("North", "Sales", 90.0),
        ("North", "(subtotal)", 90.0),
        ("(grand total)", "(grand total)", 370.0),
    )


def test_evaluator_row_and_column_dimensions_with_empty_combinations(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
    pivot_source,
) -> None:
    _, schema = pivot_workbook
    node = _row_pivot(
        columns=(REGION,),
        totals=PivotTotals(rows=False, columns=True, grand=True),
    )
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), node),
        _config(config),
        schema,
    )

    pivot = _evaluate(plan, pivot_source, schema, _config(config))

    assert pivot.headers == (
        "department",
        "region=West | salary_sum",
        "region=East | salary_sum",
        "region=North | salary_sum",
        "region=(grand total) | salary_sum",
    )
    assert pivot.cells == (
        ("Sales", 100.0, 130.0, 90.0, 320.0),
        ("Support", 50.0, 0.0, 0.0, 50.0),
        ("(grand total)", 150.0, 130.0, 90.0, 370.0),
    )


def test_evaluator_multiple_row_and_column_fields(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
    pivot_source,
) -> None:
    _, schema = pivot_workbook
    node = _row_pivot(
        rows=(DEPARTMENT,),
        columns=(REGION, ACTIVE),
        totals=PivotTotals(rows=False, columns=True, grand=False),
    )
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), node),
        _config(config),
        schema,
    )

    pivot = _evaluate(plan, pivot_source, schema, _config(config))

    assert pivot.headers[0] == "department"
    assert pivot.headers[1] == "region=West | active=True | salary_sum"
    assert pivot.cells[0][0] == "Sales"
    assert pivot.cells[0][1] == 100.0
    assert pivot.cells[-1][0] == "Support"


def test_evaluator_multiple_aggregates_share_phase_one_semantics(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
    pivot_source,
) -> None:
    _, schema = pivot_workbook
    node = _row_pivot(
        values=(
            _pivot_value(SALARY, AggregateFunction.SUM, "salary_sum"),
            _pivot_value(SALARY, AggregateFunction.COUNT, "salary_count"),
            _pivot_value(BONUS, AggregateFunction.MAX, "bonus_max"),
        ),
        totals=PivotTotals(rows=False, columns=False, grand=True),
    )
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), node),
        _config(config),
        schema,
    )

    pivot = _evaluate(plan, pivot_source, schema, _config(config))

    assert pivot.headers == (
        "department",
        "salary_sum",
        "salary_count",
        "bonus_max",
    )
    assert pivot.cells == (
        ("Sales", 320.0, 4, 10.0),
        ("Support", 50.0, 1, 7.0),
        ("(grand total)", 370.0, 5, 10.0),
    )


def test_evaluator_applies_validated_filters(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
    pivot_source,
) -> None:
    _, schema = pivot_workbook
    node = _row_pivot(
        filters=(
            Condition(field=ACTIVE, operator=ComparisonOperator.EQ, value=True),
        ),
        totals=PivotTotals(rows=False, columns=False, grand=True),
    )
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), node),
        _config(config),
        schema,
    )

    pivot = _evaluate(plan, pivot_source, schema, _config(config))

    assert pivot.cells == (
        ("Sales", 160.0),
        ("Support", 50.0),
        ("(grand total)", 210.0),
    )


def test_evaluator_totals_can_be_disabled(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
    pivot_source,
) -> None:
    _, schema = pivot_workbook
    node = _row_pivot(
        totals=PivotTotals(rows=False, columns=False, grand=False)
    )
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), node),
        _config(config),
        schema,
    )

    pivot = _evaluate(plan, pivot_source, schema, _config(config))

    assert pivot.cells == (("Sales", 320.0), ("Support", 50.0))


def test_evaluator_represents_blanks_and_errors_explicitly(
    config: AppConfig,
    error_workbook: tuple[Path, WorkbookSchema],
) -> None:
    path, schema = error_workbook
    group = FieldRef(key="Employees!A", sheet=SHEET, header="group")
    value = FieldRef(key="Employees!B", sheet=SHEET, header="value")
    node = _row_pivot(
        rows=(group,),
        values=(_pivot_value(value, AggregateFunction.SUM, "value_sum"),),
        totals=PivotTotals(rows=False, columns=False, grand=False),
    )
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), node),
        _config(config),
        schema,
    )

    with open_workbook_source(path) as source:
        pivot = _evaluate(plan, source, schema, _config(config))

    assert pivot.cells == (
        ("A", "#DIV/0!"),
        ("B", 5.0),
        ("(blank)", 7.0),
    )


def test_evaluator_cap_boundary_and_over_limit(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
    pivot_source,
) -> None:
    _, schema = pivot_workbook
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), _row_pivot()),
        _config(config),
        schema,
    )

    at_limit = _evaluate(
        plan, pivot_source, schema, _config(config, cap=8)
    )
    assert at_limit.cell_count == 6

    with pytest.raises(ExecutionError) as exc:
        evaluate_plan(
            plan, pivot_source, schema, _config(config, cap=7)
        )
    assert exc.value.code == "pivot-cell-cap-exceeded"
    assert exc.value.details["required_cells"] == 8
    assert exc.value.details["header_cells"] == 2
    assert exc.value.details["data_cells"] == 6


def test_evaluator_is_deterministic_across_independent_evaluations(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
) -> None:
    path, schema = pivot_workbook
    plan = _validated(
        (ScanNode(id="scan1", sheet=SHEET), _row_pivot(columns=(REGION,))),
        _config(config),
        schema,
    )
    cfg = _config(config)

    first = evaluate_plan_from_path(plan, path, schema, cfg)
    second = evaluate_plan_from_path(plan, path, schema, cfg)

    assert first.pivot is not None and second.pivot is not None
    assert first.pivot == second.pivot
    assert first.pivot.headers == second.pivot.headers
    assert first.pivot.cells == second.pivot.cells
    assert first.pivot.content_hash == second.pivot.content_hash


# -- end-to-end checkpoint boundary ------------------------------------------


def test_planner_validator_evaluator_integration(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
) -> None:
    path, schema = pivot_workbook
    cfg = _config(config)
    result = make_pivot_result(
        rows=("department",),
        values=(
            ("salary", AggregateFunction.SUM),
            ("salary", AggregateFunction.COUNT),
        ),
        totals=PivotTotalsSpec(grand=True),
    )
    outcome = _planner_outcome(result, cfg, schema)

    assert outcome.status is PlanStatus.PLANNED
    pivot_data = evaluate_plan_from_path(outcome.plan, path, schema, cfg).pivot

    assert pivot_data is not None
    assert pivot_data.headers == (
        "department",
        "salary_sum",
        "salary_count",
    )
    assert pivot_data.cells == (
        ("Sales", 320.0, 4),
        ("Support", 50.0, 1),
        ("(grand total)", 370.0, 5),
    )
    assert pivot_data.content_hash == PivotData.model_validate(
        pivot_data.model_dump()
    ).content_hash


def test_pivot_planner_does_not_mutate_workbook(
    config: AppConfig,
    pivot_workbook: tuple[Path, WorkbookSchema],
) -> None:
    path, schema = pivot_workbook
    before = path.read_bytes()
    cfg = _config(config)

    outcome = _planner_outcome(make_pivot_result(), cfg, schema)
    evaluate_plan_from_path(outcome.plan, path, schema, cfg)

    assert path.read_bytes() == before
