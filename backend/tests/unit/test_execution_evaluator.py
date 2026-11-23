"""Focused tests for Step 7 independent plan evaluation."""

from __future__ import annotations

import re
from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_assistant.config import AppConfig
from excel_assistant.errors import ExecutionError, FormulaValidationError, PlanningError
from excel_assistant.execution.evaluator import evaluate_plan, evaluate_plan_from_path
from excel_assistant.formula.generator import generate_formula
from excel_assistant.planning.validation import validate_plan
from excel_assistant.schemas.execution import IndependentValue
from excel_assistant.schemas.nlu import AggregateFunction, ComparisonOperator, LogicalOperator
from excel_assistant.schemas.plan import (
    AggregateNode,
    Condition,
    EmitKind,
    EmitNode,
    FieldRef,
    FilterGroup,
    FilterNode,
    OperationPlan,
    ScanNode,
    SortKey,
    SortNode,
)
from excel_assistant.schemas.planning import ValidatedPlan
from excel_assistant.schemas.workbook import ColumnType, WorkbookSchema
from excel_assistant.workbook import load_workbook_schema, open_workbook_source

SHEET = "Employees"
SALARY = FieldRef(key="Employees!C", sheet=SHEET, header="salary")
REGION = FieldRef(key="Employees!B", sheet=SHEET, header="region")
START_DATE = FieldRef(key="Employees!D", sheet=SHEET, header="start_date")
ACTIVE = FieldRef(key="Employees!E", sheet=SHEET, header="active")


@pytest.fixture
def people_workbook(tmp_path: Path) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "people.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["name", "region", "salary", "start_date", "active"])
    for row in (
        ("Ann", "West", 100, date(2024, 1, 5), True),
        ("Bob", "East", 70, date(2024, 1, 10), False),
        ("Cid", "West", 50, date(2024, 2, 1), True),
        ("Dee", "North", 90, date(2024, 2, 15), False),
    ):
        sheet.append(row)
    workbook.save(path)
    return path, load_workbook_schema(str(path))


@pytest.fixture
def people_source(people_workbook: tuple[Path, WorkbookSchema]):
    path, _ = people_workbook
    with open_workbook_source(path) as source:
        yield source


def _validate(
    nodes: tuple[object, ...],
    config: AppConfig,
    schema: WorkbookSchema,
    *,
    query: str = "independent evaluation test",
) -> ValidatedPlan:
    plan = OperationPlan.from_nodes(nodes, query=query)  # type: ignore[arg-type]
    return validate_plan(plan, config, schema)


def _scan(cell_range: str | None = None) -> ScanNode:
    return ScanNode(id="scan1", sheet=SHEET, cell_range=cell_range)


def _table_plan(
    node: Condition | FilterGroup,
    config: AppConfig,
    schema: WorkbookSchema,
    *,
    scan: ScanNode | None = None,
) -> ValidatedPlan:
    return _validate(
        (
            scan or _scan(),
            FilterNode(id="filter1", condition_tree=node)
            if isinstance(node, FilterGroup)
            else FilterNode(id="filter1", conditions=(node,)),
            EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="filter1"),
        ),
        config,
        schema,
    )


def test_filter_then_aggregate(config: AppConfig, people_workbook, people_source) -> None:
    _, schema = people_workbook
    plan = _validate(
        (
            _scan(),
            FilterNode(
                id="filter1",
                conditions=(Condition(field=REGION, operator=ComparisonOperator.EQ, value="West"),),
            ),
            AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=SALARY),
            EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="aggregate1"),
        ),
        config,
        schema,
    )
    outcome = evaluate_plan(plan, people_source, schema, config)

    assert outcome.value.value == 150
    assert outcome.frame is None
    assert outcome.node_values["aggregate1"].value == 150
    assert outcome.warnings == ()


@pytest.mark.parametrize(
    ("condition", "expected_rows"),
    [
        (Condition(field=REGION, operator=ComparisonOperator.EQ, value="West"), 2),
        (Condition(field=REGION, operator=ComparisonOperator.NEQ, value="West"), 2),
        (Condition(field=SALARY, operator=ComparisonOperator.GT, value=70), 2),
        (Condition(field=SALARY, operator=ComparisonOperator.GTE, value=70), 3),
        (Condition(field=SALARY, operator=ComparisonOperator.LT, value=70), 1),
        (Condition(field=SALARY, operator=ComparisonOperator.LTE, value=70), 2),
        (
            Condition(
                field=SALARY,
                operator=ComparisonOperator.BETWEEN,
                value=60,
                upper_value=95,
            ),
            2,
        ),
        (
            Condition(
                field=REGION,
                operator=ComparisonOperator.IN,
                values=("West", "North"),
            ),
            3,
        ),
        (
            Condition(
                field=REGION,
                operator=ComparisonOperator.NOT_IN,
                values=("West", "North"),
            ),
            1,
        ),
        (
            Condition(field=START_DATE, operator=ComparisonOperator.GT, value="2024-01-20"),
            2,
        ),
        (Condition(field=ACTIVE, operator=ComparisonOperator.EQ, value=True), 2),
    ],
)
def test_all_comparison_operators(
    condition: Condition,
    expected_rows: int,
    config: AppConfig,
    people_workbook,
    people_source,
) -> None:
    _, schema = people_workbook
    outcome = evaluate_plan(_table_plan(condition, config, schema), people_source, schema, config)

    assert outcome.frame is not None
    assert len(outcome.frame) == expected_rows
    assert outcome.value.value == expected_rows


def test_and_or_and_negated_groups(config: AppConfig, people_workbook, people_source) -> None:
    _, schema = people_workbook
    west = Condition(field=REGION, operator=ComparisonOperator.EQ, value="West")
    rich = Condition(field=SALARY, operator=ComparisonOperator.GT, value=60)

    and_group = FilterGroup(operator=LogicalOperator.AND, conditions=(west, rich))
    or_group = FilterGroup(operator=LogicalOperator.OR, conditions=(west, rich))
    negated = FilterGroup(
        operator=LogicalOperator.AND,
        conditions=(west, rich),
        negated=True,
    )
    results = [
        evaluate_plan(_table_plan(group, config, schema), people_source, schema, config)
        for group in (and_group, or_group, negated)
    ]

    assert [outcome.value.value for outcome in results] == [1, 4, 3]


def test_sort_keys_and_limit_keep_final_table(
    config: AppConfig, people_workbook, people_source
) -> None:
    _, schema = people_workbook
    plan = _validate(
        (
            _scan(),
            SortNode(
                id="sort1",
                keys=(SortKey(field=SALARY, ascending=False),),
                limit=2,
            ),
            EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="sort1"),
        ),
        config,
        schema,
    )
    outcome = evaluate_plan(plan, people_source, schema, config)

    assert outcome.frame is not None
    assert outcome.frame["salary"].tolist() == [100, 90]
    assert outcome.value.value == 2


def test_reference_node_uses_earlier_aggregate(
    config: AppConfig, people_workbook, people_source
) -> None:
    _, schema = people_workbook
    plan = _validate(
        (
            _scan(),
            AggregateNode(id="average1", function=AggregateFunction.AVERAGE, field=SALARY),
            FilterNode(
                id="filter1",
                conditions=(
                    Condition(
                        field=SALARY,
                        operator=ComparisonOperator.GT,
                        reference_node="average1",
                    ),
                ),
            ),
            AggregateNode(id="count1", function=AggregateFunction.COUNT, field=SALARY),
            EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="count1"),
        ),
        config,
        schema,
    )
    outcome = evaluate_plan(plan, people_source, schema, config)

    assert outcome.node_values["average1"].value == 77.5
    assert outcome.value.value == 2


@pytest.mark.parametrize(
    ("function", "expected"),
    [
        (AggregateFunction.SUM, 0),
        (AggregateFunction.COUNT, 0),
        (AggregateFunction.AVERAGE, None),
        (AggregateFunction.MIN, None),
        (AggregateFunction.MAX, None),
    ],
)
def test_empty_data_aggregates(
    function: AggregateFunction,
    expected: int | None,
    config: AppConfig,
    tmp_path: Path,
) -> None:
    path = tmp_path / "empty.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["name", "region", "salary", "start_date", "active"])
    workbook.save(path)
    schema = _numeric_schema(path, row_count=0)
    plan = _validate(
        (
            _scan(),
            AggregateNode(id="aggregate1", function=function, field=SALARY),
            EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="aggregate1"),
        ),
        config,
        schema,
    )
    with open_workbook_source(path) as source:
        outcome = evaluate_plan(plan, source, schema, config)

    if expected is None:
        assert outcome.value.is_nan is True
        assert outcome.value.value is None
    else:
        assert outcome.value.value == expected


def _numeric_schema(path: Path, row_count: int) -> WorkbookSchema:
    schema = load_workbook_schema(str(path))
    sheet = schema.sheets[0].model_copy(
        update={
            "row_count": row_count,
            "columns": tuple(
                column.model_copy(update={"data_type": ColumnType.NUMERIC})
                for column in schema.sheets[0].columns
            ),
        }
    )
    return schema.model_copy(update={"sheets": (sheet,), "path": str(path)})


def _sum_plan(config: AppConfig, schema: WorkbookSchema, field: FieldRef = SALARY) -> ValidatedPlan:
    return _validate(
        (
            _scan(),
            AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=field),
            EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="aggregate1"),
        ),
        config,
        schema,
    )


def test_uncached_formula_is_not_zero(config: AppConfig, tmp_path: Path) -> None:
    path = tmp_path / "uncached.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["salary"])
    sheet["A2"] = 10
    sheet["A3"] = "=1/0"  # no cached value in the data_only view
    sheet["A4"] = 30
    workbook.save(path)
    schema = _numeric_schema(path, row_count=3)
    field = FieldRef(key="Employees!A", sheet=SHEET, header="salary")
    plan = _sum_plan(config, schema, field)

    with open_workbook_source(path) as source:
        outcome = evaluate_plan(plan, source, schema, config)
        assert outcome.value.value == 40
        count_plan = _validate(
            (
                _scan(),
                AggregateNode(id="aggregate1", function=AggregateFunction.COUNT, field=field),
                EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="aggregate1"),
            ),
            config,
            schema,
        )
        assert evaluate_plan(count_plan, source, schema, config).value.value == 2


def test_excel_error_is_reported_not_numeric(config: AppConfig, tmp_path: Path) -> None:
    path = tmp_path / "error.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["salary"])
    sheet["A2"] = 10
    sheet["A3"] = "#DIV/0!"
    workbook.save(path)
    schema = _numeric_schema(path, row_count=2)
    field = FieldRef(key="Employees!A", sheet=SHEET, header="salary")
    plan = _sum_plan(config, schema, field)

    with open_workbook_source(path) as source:
        outcome = evaluate_plan(plan, source, schema, config)

    assert outcome.value == IndependentValue(error="#DIV/0!")


def test_scan_cell_range_is_the_data_rectangle(
    config: AppConfig, people_workbook, people_source
) -> None:
    _, schema = people_workbook
    plan = _validate(
        (
            _scan(cell_range="C2:C4"),
            AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=SALARY),
            EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="aggregate1"),
        ),
        config,
        schema,
    )
    assert evaluate_plan(plan, people_source, schema, config).value.value == 220

    with_header = _validate(
        (
            _scan(cell_range="C1:C4"),
            AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=SALARY),
            EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="aggregate1"),
        ),
        config,
        schema,
    )
    outcome = evaluate_plan(with_header, people_source, schema, config)
    assert outcome.value.value == 220
    assert "header rows excluded" in outcome.warnings[0]


def test_raw_plan_is_rejected(config: AppConfig, people_workbook, people_source) -> None:
    _, schema = people_workbook
    raw = OperationPlan.from_nodes(
        (
            _scan(),
            EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="scan1"),
        )
    )
    with pytest.raises(PlanningError) as info:
        evaluate_plan(raw, people_source, schema, config)
    assert info.value.details["reason"] == "invalid-plan"


def test_evaluate_plan_from_path(config: AppConfig, people_workbook) -> None:
    path, schema = people_workbook
    plan = _sum_plan(config, schema)
    assert evaluate_plan_from_path(plan, path, schema, config).value.value == 310

    # Reuse the same immutable AST for the already-open path.
    assert plan.plan.plan_id


# ---------------------------------------------------------------------------
# Paired formula + independent-value parity (BLK-2)
# ---------------------------------------------------------------------------


def _paired(
    nodes: tuple[object, ...],
    config: AppConfig,
    schema: WorkbookSchema,
    source,
) -> tuple[object, object]:
    plan = _validate(nodes, config, schema)
    return (
        generate_formula(plan, schema, config),
        evaluate_plan(plan, source, schema, config),
    )


def _value_nodes(
    function: AggregateFunction,
    field: FieldRef | None,
    *,
    cell_range: str | None = None,
    condition_tree: FilterGroup | None = None,
    conditions: tuple[Condition, ...] = (),
) -> tuple[object, ...]:
    nodes: list[object] = [_scan(cell_range=cell_range)]
    if condition_tree is not None:
        nodes.append(FilterNode(id="filter1", condition_tree=condition_tree))
    elif conditions:
        nodes.append(FilterNode(id="filter1", conditions=conditions))
    nodes.append(AggregateNode(id="aggregate1", function=function, field=field))
    nodes.append(EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="aggregate1"))
    return tuple(nodes)


def _covered_values(source, sheet: str, formula: str, column: str) -> list[object]:
    match = re.search(rf"'{re.escape(sheet)}'!{column}(\d+):{column}(\d+)", formula)
    assert match is not None, formula
    worksheet = source.workbook_values[sheet]
    return [
        worksheet.cell(row=row, column=ord(column) - ord("A") + 1).value
        for row in range(int(match.group(1)), int(match.group(2)) + 1)
    ]


def test_paired_derived_range_includes_all_data_rows(
    config: AppConfig, people_workbook, people_source
) -> None:
    _, schema = people_workbook
    spec, outcome = _paired(
        _value_nodes(AggregateFunction.SUM, SALARY), config, schema, people_source
    )
    assert spec is not None
    assert spec.formula == "=SUM('Employees'!C2:C5)"
    covered = _covered_values(people_source, SHEET, spec.formula, "C")
    assert covered == [100, 70, 50, 90]
    assert sum(covered) == outcome.value.value == 310


def test_paired_explicit_range_overlapping_header_is_clipped(
    config: AppConfig, people_workbook, people_source
) -> None:
    _, schema = people_workbook
    spec, outcome = _paired(
        _value_nodes(AggregateFunction.SUM, SALARY, cell_range="C1:C4"),
        config,
        schema,
        people_source,
    )
    assert spec is not None
    assert spec.formula == "=SUM('Employees'!C2:C4)"
    covered = _covered_values(people_source, SHEET, spec.formula, "C")
    assert covered == [100, 70, 50]
    assert sum(covered) == outcome.value.value == 220


@pytest.fixture
def mixed_workbook(tmp_path: Path) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "mixed.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["name", "region", "salary", "start_date", "active"])
    sheet.append(["Ann", "West", 100, date(2024, 1, 5), True])
    sheet.append(["Bob", "East", None, date(2024, 1, 10), False])
    sheet.append(["Cid", "west", 50, date(2024, 2, 1), True])
    sheet.append(["Dee", None, 90, date(2024, 2, 15), False])
    sheet.append(["Eve", "North", "N/A", date(2024, 3, 1), True])
    sheet.append(["Fay", "West", "#DIV/0!", date(2024, 3, 5), False])
    workbook.save(path)
    return path, _typed_schema(
        load_workbook_schema(str(path)),
        {
            "A": ColumnType.TEXT,
            "B": ColumnType.TEXT,
            "C": ColumnType.NUMERIC,
            "D": ColumnType.DATE,
            "E": ColumnType.BOOLEAN,
        },
    )


def _typed_schema(
    base: WorkbookSchema, types: dict[str, ColumnType]
) -> WorkbookSchema:
    sheet = base.sheets[0].model_copy(
        update={
            "columns": tuple(
                column.model_copy(
                    update={
                        "data_type": types.get(
                            column.column_letter.upper(), column.data_type
                        )
                    }
                )
                for column in base.sheets[0].columns
            )
        }
    )
    return base.model_copy(update={"sheets": (sheet,), "path": str(base.path)})


@pytest.fixture
def mixed_source(mixed_workbook: tuple[Path, WorkbookSchema]):
    path, _ = mixed_workbook
    with open_workbook_source(path) as source:
        yield source


@pytest.fixture
def blank_salary_workbook(tmp_path: Path) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "blank_salary.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["name", "region", "salary"])
    sheet.append(["Ann", "West", 100])
    sheet.append(["Bob", "East", None])
    sheet.append(["Cid", "West", 50])
    sheet.append(["Dee", "North", 90])
    workbook.save(path)
    return path, _typed_schema(
        load_workbook_schema(str(path)),
        {
            "A": ColumnType.TEXT,
            "B": ColumnType.TEXT,
            "C": ColumnType.NUMERIC,
        },
    )


@pytest.fixture
def blank_salary_source(blank_salary_workbook: tuple[Path, WorkbookSchema]):
    path, _ = blank_salary_workbook
    with open_workbook_source(path) as source:
        yield source


def test_paired_count_counts_only_numeric_cells(
    config: AppConfig, mixed_workbook, mixed_source
) -> None:
    _, schema = mixed_workbook
    field_spec, field_outcome = _paired(
        _value_nodes(AggregateFunction.COUNT, SALARY), config, schema, mixed_source
    )
    assert field_spec is not None
    assert field_spec.formula == "=COUNT('Employees'!C2:C7)"
    # 100, 50 and 90 are numeric; blank, "N/A" and "#DIV/0!" are not.
    assert field_outcome.value.value == 3
    assert sum(
        isinstance(value, (int, float)) and not isinstance(value, bool)
        for value in _covered_values(mixed_source, SHEET, field_spec.formula, "C")
    ) == 3

    span_spec, span_outcome = _paired(
        _value_nodes(AggregateFunction.COUNT, None), config, schema, mixed_source
    )
    assert span_spec is not None
    assert span_spec.formula == "=COUNT('Employees'!A2:E7)"
    # Field-less COUNT also counts Excel date serials but not booleans.
    assert span_outcome.value.value == 9


def test_paired_filtered_count_counts_only_numeric_aggregate_cells(
    config: AppConfig, mixed_workbook, mixed_source
) -> None:
    _, schema = mixed_workbook
    spec, outcome = _paired(
        _value_nodes(
            AggregateFunction.COUNT,
            SALARY,
            conditions=(Condition(field=REGION, operator=ComparisonOperator.EQ, value="west"),),
        ),
        config,
        schema,
        mixed_source,
    )
    assert spec is not None
    # COUNTIFS would count the three matching text cells in the criteria
    # column. The mask formula counts only numeric salary cells.
    assert spec.formula.startswith("=SUMPRODUCT(")
    assert "ISNUMBER('Employees'!C2:C7)" in spec.formula
    assert "COUNTIFS" not in spec.functions_used
    region_values = _covered_values(mixed_source, SHEET, spec.formula, "B")
    assert sum(str(value).upper() == "WEST" for value in region_values) == 3
    assert outcome.value.value == 2


def test_paired_filtered_fieldless_count_uses_numeric_mask(
    config: AppConfig, mixed_workbook, mixed_source
) -> None:
    _, schema = mixed_workbook
    spec, outcome = _paired(
        _value_nodes(
            AggregateFunction.COUNT,
            None,
            conditions=(Condition(field=REGION, operator=ComparisonOperator.EQ, value="west"),),
        ),
        config,
        schema,
        mixed_source,
    )
    assert spec is not None
    assert spec.formula.startswith("=(SUMPRODUCT(")
    assert spec.formula.count("SUMPRODUCT(") == 5
    for column in "ABCDE":
        assert f"ISNUMBER('Employees'!{column}2:{column}7)" in spec.formula
    # West/west rows contain two numeric salaries and three Excel date
    # serials; booleans, text and the "#DIV/0!" error are not countable.
    assert outcome.value.value == 5


def test_paired_criteria_error_is_ignored_by_formula_and_evaluator(
    config: AppConfig, tmp_path: Path
) -> None:
    path = tmp_path / "criteria_error.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["name", "region", "salary"])
    sheet.append(["Ann", "West", 100])
    sheet.append(["Bob", "#DIV/0!", 500])
    sheet.append(["Cid", "east", 50])
    workbook.save(path)
    schema = _typed_schema(
        load_workbook_schema(str(path)),
        {
            "A": ColumnType.TEXT,
            "B": ColumnType.TEXT,
            "C": ColumnType.NUMERIC,
        },
    )
    tree = FilterGroup(
        operator=LogicalOperator.OR,
        conditions=(
            Condition(field=REGION, operator=ComparisonOperator.EQ, value="West"),
            Condition(field=REGION, operator=ComparisonOperator.EQ, value="East"),
        ),
    )

    with open_workbook_source(path) as source:
        spec, outcome = _paired(
            _value_nodes(AggregateFunction.SUM, SALARY, condition_tree=tree),
            config,
            schema,
            source,
        )
        assert spec is not None
        assert "IFERROR(UPPER('Employees'!B2:B4)=\"WEST\",0)" in spec.formula
        assert "IFERROR" in spec.functions_used
        region_values = _covered_values(source, SHEET, spec.formula, "B")
        assert "#DIV/0!" in region_values

    # The errored criteria cell contributes 500 in Excel only if the error is
    # propagated; both paths must ignore it and produce 100 + 50.
    assert outcome.value.value == 150


def test_paired_or_average_and_count_exclude_non_numeric_values(
    config: AppConfig, blank_salary_workbook, blank_salary_source
) -> None:
    _, schema = blank_salary_workbook
    tree = FilterGroup(
        operator=LogicalOperator.OR,
        conditions=(
            Condition(field=REGION, operator=ComparisonOperator.EQ, value="West"),
            Condition(field=REGION, operator=ComparisonOperator.EQ, value="East"),
        ),
    )
    average_spec, average_outcome = _paired(
        _value_nodes(AggregateFunction.AVERAGE, SALARY, condition_tree=tree),
        config,
        schema,
        blank_salary_source,
    )
    assert average_spec is not None
    assert "ISNUMBER('Employees'!C2:C5)" in average_spec.formula
    assert average_outcome.value.value == 75

    count_spec, count_outcome = _paired(
        _value_nodes(AggregateFunction.COUNT, SALARY, condition_tree=tree),
        config,
        schema,
        blank_salary_source,
    )
    assert count_spec is not None
    assert "ISNUMBER('Employees'!C2:C5)" in count_spec.formula
    assert count_outcome.value.value == 2

    negated = FilterGroup(
        operator=LogicalOperator.AND,
        conditions=(
            Condition(field=REGION, operator=ComparisonOperator.EQ, value="West"),
        ),
        negated=True,
    )
    negated_spec, negated_outcome = _paired(
        _value_nodes(AggregateFunction.AVERAGE, SALARY, condition_tree=negated),
        config,
        schema,
        blank_salary_source,
    )
    assert negated_spec is not None
    assert "ISNUMBER('Employees'!C2:C5)" in negated_spec.formula
    # East/blank salary and North/90 remain; the blank is not in the mean.
    assert negated_outcome.value.value == 90


def test_paired_neq_and_not_in_include_blank_cells(
    config: AppConfig, mixed_workbook, mixed_source
) -> None:
    _, schema = mixed_workbook
    neq_spec, neq_outcome = _paired(
        _value_nodes(
            AggregateFunction.COUNT,
            SALARY,
            conditions=(
                Condition(field=REGION, operator=ComparisonOperator.NEQ, value="West"),
            ),
        ),
        config,
        schema,
        mixed_source,
    )
    assert neq_spec is not None
    assert '<>"WEST"' in neq_spec.formula
    # East, blank and North regions qualify; only Dee's 90 is numeric.
    assert neq_outcome.value.value == 1

    not_in_spec, not_in_outcome = _paired(
        _value_nodes(
            AggregateFunction.COUNT,
            SALARY,
            conditions=(
                Condition(
                    field=REGION,
                    operator=ComparisonOperator.NOT_IN,
                    values=("West", "North"),
                ),
            ),
        ),
        config,
        schema,
        mixed_source,
    )
    assert not_in_spec is not None
    assert '<>"WEST"' in not_in_spec.formula
    assert '<>"NORTH"' in not_in_spec.formula
    # Case-insensitive exclusion removes West/west/North; East and blank remain,
    # and only Dee's 90 is numeric.
    assert not_in_outcome.value.value == 1


def test_paired_duplicate_in_values_do_not_double_count(
    config: AppConfig, people_workbook, people_source
) -> None:
    _, schema = people_workbook
    spec, outcome = _paired(
        _value_nodes(
            AggregateFunction.SUM,
            SALARY,
            conditions=(
                Condition(
                    field=REGION,
                    operator=ComparisonOperator.IN,
                    values=("West", "West", "East"),
                ),
            ),
        ),
        config,
        schema,
        people_source,
    )
    assert spec is not None
    assert spec.formula.count('"West"') == 1
    assert outcome.value.value == 220


def test_paired_numeric_equality_is_exact(
    config: AppConfig, people_workbook, people_source
) -> None:
    _, schema = people_workbook
    spec, outcome = _paired(
        _value_nodes(
            AggregateFunction.COUNT,
            SALARY,
            conditions=(
                Condition(field=SALARY, operator=ComparisonOperator.EQ, value=100.0000001),
            ),
        ),
        config,
        schema,
        people_source,
    )
    assert spec is not None
    assert "=100.0000001" in spec.formula
    assert outcome.value.value == 0


@pytest.mark.parametrize(
    ("operator", "values", "expected"),
    [
        (ComparisonOperator.EQ, (), 0),
        (ComparisonOperator.NEQ, (), 4),
        (ComparisonOperator.IN, (100.0000001, 70), 1),
        (ComparisonOperator.NOT_IN, (100.0000001, 70), 3),
    ],
)
def test_paired_numeric_comparisons_use_exact_values(
    operator: ComparisonOperator,
    values: tuple[object, ...],
    expected: int,
    config: AppConfig,
    people_workbook,
    people_source,
) -> None:
    _, schema = people_workbook
    condition = Condition(
        field=SALARY,
        operator=operator,
        value=None if values else 100.0000001,
        values=values,  # type: ignore[arg-type]
    )
    spec, outcome = _paired(
        _value_nodes(
            AggregateFunction.COUNT, SALARY, conditions=(condition,)
        ),
        config,
        schema,
        people_source,
    )
    assert spec is not None
    assert "100.0000001" in spec.formula
    assert outcome.value.value == expected


@pytest.mark.parametrize("text", ["West*", ">=West"])
def test_paired_wildcard_and_operator_like_text_is_rejected(
    text: str, config: AppConfig, people_workbook, people_source
) -> None:
    _, schema = people_workbook
    nodes = _value_nodes(
        AggregateFunction.SUM,
        SALARY,
        conditions=(Condition(field=REGION, operator=ComparisonOperator.EQ, value=text),),
    )
    plan = _validate(nodes, config, schema)
    with pytest.raises(FormulaValidationError) as info:
        generate_formula(plan, schema, config)
    assert info.value.details["reason"] == "unsupported-text-criteria"
    with pytest.raises(ExecutionError):
        evaluate_plan(plan, people_source, schema, config)


def test_paired_iso_date_criteria_are_rejected_by_generator(
    config: AppConfig, people_workbook, people_source
) -> None:
    _, schema = people_workbook
    nodes = _value_nodes(
        AggregateFunction.COUNT,
        SALARY,
        conditions=(
            Condition(field=START_DATE, operator=ComparisonOperator.GT, value="2024-01-20"),
        ),
    )
    plan = _validate(nodes, config, schema)
    with pytest.raises(FormulaValidationError) as info:
        generate_formula(plan, schema, config)
    assert info.value.details["reason"] == "unsupported-date-criteria"
    # The independent evaluator still has a defined ISO parsing semantic.
    assert evaluate_plan(plan, people_source, schema, config).value.value == 2


def test_error_reference_value_fails_with_typed_error(
    config: AppConfig, mixed_workbook, mixed_source
) -> None:
    _, schema = mixed_workbook
    plan = _validate(
        (
            _scan(),
            AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=SALARY),
            FilterNode(
                id="filter1",
                conditions=(
                    Condition(
                        field=SALARY,
                        operator=ComparisonOperator.GT,
                        reference_node="aggregate1",
                    ),
                ),
            ),
            AggregateNode(id="aggregate2", function=AggregateFunction.COUNT, field=SALARY),
            EmitNode(id="emit1", source_node="aggregate2"),
        ),
        config,
        schema,
    )
    with pytest.raises(ExecutionError) as info:
        evaluate_plan(plan, mixed_source, schema, config)
    assert "errored aggregate" in str(info.value)


@pytest.fixture
def nan_reference_workbook(tmp_path: Path) -> tuple[Path, WorkbookSchema]:
    path = tmp_path / "nan_reference.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.append(["name", "score"])
    sheet.append(["Ann", None])
    sheet.append(["Bob", None])
    workbook.save(path)
    schema = load_workbook_schema(str(path))
    data_sheet = schema.sheets[0].model_copy(
        update={
            "columns": tuple(
                column.model_copy(update={"data_type": ColumnType.NUMERIC})
                for column in schema.sheets[0].columns
            )
        }
    )
    return path, schema.model_copy(update={"sheets": (data_sheet,)})


def test_nan_reference_value_fails_with_typed_error(
    config: AppConfig, nan_reference_workbook
) -> None:
    path, schema = nan_reference_workbook
    score = FieldRef(key="Employees!B", sheet=SHEET, header="score")
    plan = _validate(
        (
            _scan(),
            AggregateNode(id="aggregate1", function=AggregateFunction.AVERAGE, field=score),
            FilterNode(
                id="filter1",
                conditions=(
                    Condition(
                        field=score,
                        operator=ComparisonOperator.GT,
                        reference_node="aggregate1",
                    ),
                ),
            ),
            AggregateNode(id="aggregate2", function=AggregateFunction.COUNT, field=score),
            EmitNode(id="emit1", source_node="aggregate2"),
        ),
        config,
        schema,
    )
    with open_workbook_source(path) as source:
        with pytest.raises(ExecutionError) as info:
            evaluate_plan(plan, source, schema, config)
    assert "undefined aggregate" in str(info.value)
