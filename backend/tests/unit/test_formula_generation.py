"""Step 7: deterministic formula generation from validated plans."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

from excel_assistant.config import AppConfig
from excel_assistant.enums import FormulaCompatibility
from excel_assistant.errors import (
    ExecutionError,
    FormulaArityError,
    FormulaValidationError,
    PlanningError,
    UnknownFunctionError,
)
from excel_assistant.formula import (
    FunctionRegistry,
    generate_formula,
    generate_formula_spec,
    lint_formula,
)
from excel_assistant.planning.validation import validate_plan
from excel_assistant.schemas.execution import FormulaSpec
from excel_assistant.schemas.nlu import AggregateFunction, ComparisonOperator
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
    WriteContent,
    WriteNode,
)
from excel_assistant.schemas.planning import ValidatedPlan, _issue_validated_plan
from excel_assistant.schemas.workbook import ColumnType, SheetMeta, WorkbookSchema
from tests.planning_helpers import make_column, make_schema

pytestmark = pytest.mark.unit

LOGICAL_AND = "and"
LOGICAL_OR = "or"


def _field(letter: str, sheet: str = "Employees") -> FieldRef:
    return FieldRef(key=f"{sheet}!{letter}", sheet=sheet, header="")


def _condition(
    letter: str,
    operator: ComparisonOperator,
    value: object = None,
    *,
    values: tuple[object, ...] = (),
    upper_value: object = None,
    reference_node: str | None = None,
    sheet: str = "Employees",
) -> Condition:
    return Condition(
        field=_field(letter, sheet),
        operator=operator,
        value=value,  # type: ignore[arg-type]
        values=values,  # type: ignore[arg-type]
        upper_value=upper_value,  # type: ignore[arg-type]
        reference_node=reference_node,
    )


def _group(
    operator: str,
    conditions: tuple[Condition | FilterGroup, ...],
    *,
    negated: bool = False,
) -> FilterGroup:
    return FilterGroup(operator=operator, conditions=conditions, negated=negated)  # type: ignore[arg-type]


def _validated(
    nodes: tuple[object, ...],
    config: AppConfig,
    schema: WorkbookSchema,
) -> ValidatedPlan:
    plan = OperationPlan.from_nodes(
        nodes,  # type: ignore[arg-type]
        query="test formula generation",
    )
    return validate_plan(plan, config, schema)


def _aggregate_nodes(
    function: AggregateFunction,
    field: FieldRef | None,
    *,
    conditions: tuple[Condition, ...] = (),
    tree: FilterGroup | None = None,
    sheet: str = "Employees",
    cell_range: str | None = None,
    emit_kind: EmitKind = EmitKind.VALUE,
) -> tuple[object, ...]:
    nodes: list[object] = [ScanNode(id="scan1", sheet=sheet, cell_range=cell_range)]
    if tree is not None:
        nodes.append(FilterNode(id="filter1", condition_tree=tree))
    elif conditions:
        nodes.append(FilterNode(id="filter1", conditions=conditions))
    nodes.append(AggregateNode(id="aggregate1", function=function, field=field))
    nodes.append(EmitNode(id="emit1", kind=emit_kind, source_node="aggregate1"))
    return tuple(nodes)


def _generate(
    nodes: tuple[object, ...],
    config: AppConfig,
    schema: WorkbookSchema,
    **kwargs: object,
) -> FormulaSpec | None:
    return generate_formula(_validated(nodes, config, schema), schema, config, **kwargs)  # type: ignore[arg-type]


def _legacy(config: AppConfig) -> AppConfig:
    return config.model_copy(
        update={
            "formula": config.formula.model_copy(
                update={"compatibility": FormulaCompatibility.LEGACY}
            )
        }
    )


# ---------------------------------------------------------------------------
# Simple aggregates and range construction
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("function", "expected"),
    [
        (AggregateFunction.SUM, "=SUM('Employees'!A2:A11)"),
        (AggregateFunction.AVERAGE, "=AVERAGE('Employees'!A2:A11)"),
        (AggregateFunction.COUNT, "=COUNT('Employees'!A2:A11)"),
        (AggregateFunction.MIN, "=MIN('Employees'!A2:A11)"),
        (AggregateFunction.MAX, "=MAX('Employees'!A2:A11)"),
    ],
)
def test_simple_aggregates(
    function: AggregateFunction,
    expected: str,
    config: AppConfig,
) -> None:
    schema = make_schema()
    spec = _generate(
        _aggregate_nodes(function, _field("A")), config, schema
    )
    assert spec is not None
    assert spec.formula == expected
    assert spec.functions_used == (function.value.upper(),)
    assert "compatibility profile: modern" in spec.explanation
    assert spec.compatibility is FormulaCompatibility.MODERN
    assert spec.target_cell is None


def test_count_without_field_uses_full_column_span(config: AppConfig) -> None:
    schema = make_schema()
    spec = _generate(_aggregate_nodes(AggregateFunction.COUNT, None), config, schema)
    assert spec is not None
    assert spec.formula == "=COUNT('Employees'!A2:C11)"


def test_sheet_name_is_quoted_and_internal_quotes_escaped(config: AppConfig) -> None:
    schema = make_schema(sheet_name="O'Brien Sales")
    nodes = _aggregate_nodes(AggregateFunction.SUM, _field("A", "O'Brien Sales"), sheet="O'Brien Sales")
    spec = _generate(nodes, config, schema)
    assert spec is not None
    assert spec.formula == "=SUM('O''Brien Sales'!A2:A11)"


def test_explicit_scan_range_is_used(config: AppConfig) -> None:
    schema = make_schema()
    nodes = _aggregate_nodes(
        AggregateFunction.SUM, _field("A"), cell_range="A3:C50"
    )
    spec = _generate(nodes, config, schema)
    assert spec is not None
    assert spec.formula == "=SUM('Employees'!A3:A50)"


def test_field_key_fallback_resolves_suffix(config: AppConfig) -> None:
    schema = make_schema()
    # Key is absent from the schema, so the generator falls back to the
    # "<sheet>!<letter>" suffix. The token is issued directly because the
    # planner would never resolve an unknown column.
    field = FieldRef(key="Employees!D", sheet="Employees", header="")
    plan = OperationPlan.from_nodes(
        list(_aggregate_nodes(AggregateFunction.SUM, field)),  # type: ignore[arg-type]
        query="fallback field key",
    )
    token = _issue_validated_plan(plan, config=config, schema=schema)
    spec = generate_formula(token, schema, config)
    assert spec is not None
    assert spec.formula == "=SUM('Employees'!D2:D11)"


# ---------------------------------------------------------------------------
# Flat filters (IFS family)
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("condition", "criterion"),
    [
        (_condition("B", ComparisonOperator.EQ, "West"), '"West"'),
        (_condition("B", ComparisonOperator.NEQ, "West"), '"<>West"'),
        (_condition("A", ComparisonOperator.GT, 1000), '">1000"'),
        (_condition("A", ComparisonOperator.GTE, 1000), '">=1000"'),
        (_condition("A", ComparisonOperator.LT, 1000), '"<1000"'),
        (_condition("A", ComparisonOperator.LTE, 1000), '"<=1000"'),
    ],
)
def test_scalar_filter_operators(
    condition: Condition,
    criterion: str,
    config: AppConfig,
) -> None:
    schema = make_schema()
    spec = _generate(
        _aggregate_nodes(
            AggregateFunction.SUM, _field("A"), conditions=(condition,)
        ),
        config,
        schema,
    )
    assert spec is not None
    assert spec.formula == (
        f"=SUMIFS('Employees'!A2:A11,'Employees'!"
        f"{condition.field.key.split('!')[1]}2:{condition.field.key.split('!')[1]}11,"
        f"{criterion})"
    )
    assert spec.functions_used == ("SUMIFS",)


def test_between_filter_emits_two_criteria(config: AppConfig) -> None:
    schema = make_schema()
    condition = _condition("A", ComparisonOperator.BETWEEN, 100, upper_value=200)
    spec = _generate(
        _aggregate_nodes(
            AggregateFunction.SUM, _field("A"), conditions=(condition,)
        ),
        config,
        schema,
    )
    assert spec is not None
    assert spec.formula == (
        "=SUMIFS('Employees'!A2:A11,'Employees'!A2:A11,\">=100\","
        "'Employees'!A2:A11,\"<=200\")"
    )


def test_in_filter_expands_to_summed_ifs_calls(config: AppConfig) -> None:
    schema = make_schema()
    condition = _condition(
        "B", ComparisonOperator.IN, values=("West", "East")
    )
    spec = _generate(
        _aggregate_nodes(
            AggregateFunction.SUM, _field("A"), conditions=(condition,)
        ),
        config,
        schema,
    )
    assert spec is not None
    assert spec.formula == (
        "=(SUMIFS('Employees'!A2:A11,'Employees'!B2:B11,\"West\")+"
        "SUMIFS('Employees'!A2:A11,'Employees'!B2:B11,\"East\"))"
    )
    assert spec.functions_used == ("SUMIFS",)


def test_not_in_filter_uses_multiple_not_equal_criteria(config: AppConfig) -> None:
    schema = make_schema()
    condition = _condition(
        "B", ComparisonOperator.NOT_IN, values=("HR", "Ops")
    )
    spec = _generate(
        _aggregate_nodes(
            AggregateFunction.SUM, _field("A"), conditions=(condition,)
        ),
        config,
        schema,
    )
    assert spec is not None
    assert spec.formula == (
        "=SUMIFS('Employees'!A2:A11,'Employees'!B2:B11,\"<>HR\","
        "'Employees'!B2:B11,\"<>Ops\")"
    )


@pytest.mark.parametrize(
    ("function", "expected_function"),
    [
        (AggregateFunction.AVERAGE, "AVERAGEIFS"),
        (AggregateFunction.MIN, "MINIFS"),
        (AggregateFunction.MAX, "MAXIFS"),
    ],
)
def test_filtered_aggregate_function_family(
    function: AggregateFunction,
    expected_function: str,
    config: AppConfig,
) -> None:
    schema = make_schema()
    spec = _generate(
        _aggregate_nodes(
            function,
            _field("A"),
            conditions=(_condition("B", ComparisonOperator.EQ, "West"),),
        ),
        config,
        schema,
    )
    assert spec is not None
    assert spec.formula.startswith(f"={expected_function}(")
    assert spec.functions_used == (expected_function,)


def test_filtered_count_uses_numeric_mask_for_and_filters(
    config: AppConfig,
) -> None:
    # COUNTIFS would count the criteria-range cells. The evaluator counts
    # numeric cells of the aggregate field, so generation must do the same.
    schema = make_schema()
    spec = _generate(
        _aggregate_nodes(
            AggregateFunction.COUNT,
            _field("A"),
            conditions=(_condition("B", ComparisonOperator.EQ, "West"),),
        ),
        config,
        schema,
    )
    assert spec is not None
    assert spec.formula.startswith("=SUMPRODUCT(")
    assert "ISNUMBER('Employees'!A2:A11)" in spec.formula
    assert "COUNTIFS" not in spec.functions_used


# ---------------------------------------------------------------------------
# Nested groups, OR masks and references
# ---------------------------------------------------------------------------


def test_nested_and_group_uses_ifs(config: AppConfig) -> None:
    schema = make_schema()
    tree = _group(
        LOGICAL_AND,
        (
            _condition("B", ComparisonOperator.EQ, "West"),
            _group(
                LOGICAL_AND,
                (
                    _condition("A", ComparisonOperator.GTE, 100),
                    _condition("C", ComparisonOperator.NEQ, "HR"),
                ),
            ),
        ),
    )
    spec = _generate(
        _aggregate_nodes(AggregateFunction.SUM, _field("A"), tree=tree),
        config,
        schema,
    )
    assert spec is not None
    assert spec.formula == (
        "=SUMIFS('Employees'!A2:A11,'Employees'!B2:B11,\"West\","
        "'Employees'!A2:A11,\">=100\",'Employees'!C2:C11,\"<>HR\")"
    )


def test_or_group_uses_sumproduct_mask(config: AppConfig) -> None:
    schema = make_schema()
    tree = _group(
        LOGICAL_OR,
        (
            _condition("B", ComparisonOperator.EQ, "West"),
            _condition("B", ComparisonOperator.EQ, "East"),
        ),
    )
    spec = _generate(
        _aggregate_nodes(AggregateFunction.SUM, _field("A"), tree=tree),
        config,
        schema,
    )
    assert spec is not None
    assert spec.formula == (
        "=SUMPRODUCT((IFERROR(UPPER('Employees'!B2:B11)=\"WEST\",0)+"
        "IFERROR(UPPER('Employees'!B2:B11)=\"EAST\",0)>0)*'Employees'!A2:A11)"
    )
    assert spec.functions_used == ("SUMPRODUCT", "IFERROR", "UPPER")


def test_or_group_count_and_average(config: AppConfig) -> None:
    schema = make_schema()
    tree = _group(
        LOGICAL_OR,
        (
            _condition("B", ComparisonOperator.EQ, "West"),
            _condition("B", ComparisonOperator.EQ, "East"),
        ),
    )
    count = _generate(
        _aggregate_nodes(AggregateFunction.COUNT, _field("A"), tree=tree),
        config,
        schema,
    )
    average = _generate(
        _aggregate_nodes(AggregateFunction.AVERAGE, _field("A"), tree=tree),
        config,
        schema,
    )
    assert count is not None and average is not None
    # COUNT must ignore non-numeric cells; AVERAGE must exclude them from the
    # denominator in the same way as the independent dropna mean.
    assert "ISNUMBER('Employees'!A2:A11)" in count.formula
    assert "ISNUMBER('Employees'!A2:A11)" in average.formula
    assert average.formula.count("SUMPRODUCT") == 2
    assert "/" in average.formula


def test_negated_group_uses_inverse_mask(config: AppConfig) -> None:
    schema = make_schema()
    tree = _group(
        LOGICAL_AND,
        (_condition("A", ComparisonOperator.GT, 100),),
        negated=True,
    )
    spec = _generate(
        _aggregate_nodes(AggregateFunction.SUM, _field("A"), tree=tree),
        config,
        schema,
    )
    assert spec is not None
    assert "(1-(" in spec.formula
    assert spec.functions_used == ("SUMPRODUCT", "IFERROR")


def test_min_max_with_or_filter_is_typed_rejection(config: AppConfig) -> None:
    schema = make_schema()
    tree = _group(
        LOGICAL_OR,
        (
            _condition("B", ComparisonOperator.EQ, "West"),
            _condition("B", ComparisonOperator.EQ, "East"),
        ),
    )
    for function in (AggregateFunction.MIN, AggregateFunction.MAX):
        with pytest.raises(FormulaValidationError) as info:
            _generate(
                _aggregate_nodes(function, _field("A"), tree=tree),
                config,
                schema,
            )
        assert info.value.details["reason"] == "formula-compatibility"


def _reference_plan() -> tuple[object, ...]:
    return (
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=_field("A")),
        FilterNode(
            id="filter1",
            conditions=(
                Condition(
                    field=_field("A"),
                    operator=ComparisonOperator.GT,
                    reference_node="aggregate1",
                ),
            ),
        ),
        AggregateNode(id="aggregate2", function=AggregateFunction.SUM, field=_field("A")),
        EmitNode(id="emit1", source_node="aggregate2"),
    )


def test_reference_node_requires_reference_values(config: AppConfig) -> None:
    schema = make_schema()
    nodes = _reference_plan()
    with pytest.raises(FormulaValidationError) as info:
        _generate(nodes, config, schema)
    assert info.value.details["reason"] == "missing-reference-value"
    assert info.value.details["reference_node"] == "aggregate1"


def test_reference_node_uses_numeric_value(config: AppConfig) -> None:
    schema = make_schema()
    spec = _generate(
        _reference_plan(),
        config,
        schema,
        reference_values={"aggregate1": 50000},
    )
    assert spec is not None
    assert spec.formula == (
        "=SUMIFS('Employees'!A2:A11,'Employees'!A2:A11,\">50000\")"
    )


def test_reference_value_in_or_mask(config: AppConfig) -> None:
    schema = make_schema()
    nodes: tuple[object, ...] = (
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=_field("A")),
        FilterNode(
            id="filter1",
            condition_tree=_group(
                LOGICAL_OR,
                (
                    Condition(
                        field=_field("A"),
                        operator=ComparisonOperator.GT,
                        reference_node="aggregate1",
                    ),
                    _condition("B", ComparisonOperator.EQ, "West"),
                ),
            ),
        ),
        AggregateNode(id="aggregate2", function=AggregateFunction.SUM, field=_field("A")),
        EmitNode(id="emit1", source_node="aggregate2"),
    )
    spec = _generate(nodes, config, schema, reference_values={"aggregate1": 50000})
    assert spec is not None
    assert "IFERROR('Employees'!A2:A11>50000,0)" in spec.formula
    assert spec.functions_used == ("SUMPRODUCT", "IFERROR", "UPPER")


# ---------------------------------------------------------------------------
# Writes, compatibility and boundary behaviour
# ---------------------------------------------------------------------------


def test_formula_write_propagates_target(config: AppConfig) -> None:
    base = make_schema()
    results = SheetMeta(name="Results", index=1, columns=(), row_count=0)
    schema = base.model_copy(update={"sheets": base.sheets + (results,)})
    nodes: tuple[object, ...] = (
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=_field("A")),
        EmitNode(id="emit1", kind=EmitKind.FORMULA, source_node="aggregate1"),
        WriteNode(
            id="write1",
            target_sheet="Results",
            target_cell="c4",
            content=WriteContent.FORMULA,
            source_node="emit1",
        ),
    )
    spec = _generate(nodes, config, schema)
    assert spec is not None
    assert spec.target_sheet == "Results"
    assert spec.target_cell == "C4"
    assert spec.formula.startswith("=")


def test_legacy_profile_rejects_modern_only_functions(config: AppConfig) -> None:
    schema = make_schema()
    legacy = _legacy(config)
    condition = (_condition("B", ComparisonOperator.EQ, "West"),)
    for function in (AggregateFunction.MIN, AggregateFunction.MAX):
        with pytest.raises(FormulaValidationError) as info:
            _generate(
                _aggregate_nodes(
                    function, _field("A"), conditions=condition
                ),
                legacy,
                schema,
            )
        assert info.value.details["function"] == f"{function.value.upper()}IFS"
        assert info.value.details["compatibility"] == "legacy"
        assert info.value.details["reason"] == "formula-compatibility"
        assert info.value.code == "formula-compatibility"


def test_legacy_profile_allows_plain_functions(config: AppConfig) -> None:
    schema = make_schema()
    legacy = _legacy(config)
    spec = _generate(
        _aggregate_nodes(AggregateFunction.MIN, _field("A")), legacy, schema
    )
    assert spec is not None
    assert spec.formula == "=MIN('Employees'!A2:A11)"
    assert spec.compatibility is FormulaCompatibility.LEGACY
    assert "compatibility profile: legacy" in spec.explanation


def _mask_shape_nodes(shape: str) -> tuple[object, ...]:
    """Build validated-plan nodes that force the SUMPRODUCT mask path."""

    if shape == "or":
        tree = _group(
            LOGICAL_OR,
            (
                _condition("B", ComparisonOperator.EQ, "West"),
                _condition("B", ComparisonOperator.EQ, "East"),
            ),
        )
        return _aggregate_nodes(AggregateFunction.SUM, _field("A"), tree=tree)
    if shape == "in":
        return _aggregate_nodes(
            AggregateFunction.COUNT,
            _field("A"),
            conditions=(
                _condition(
                    "B",
                    ComparisonOperator.IN,
                    values=("West", "East", "South"),
                ),
            ),
        )
    if shape == "not_in":
        return _aggregate_nodes(
            AggregateFunction.COUNT,
            _field("A"),
            conditions=(
                _condition(
                    "B",
                    ComparisonOperator.NOT_IN,
                    values=("West", "East"),
                ),
            ),
        )
    if shape == "negated":
        tree = _group(
            LOGICAL_AND,
            (_condition("A", ComparisonOperator.GT, 100),),
            negated=True,
        )
        return _aggregate_nodes(AggregateFunction.SUM, _field("A"), tree=tree)
    if shape == "between":
        return _aggregate_nodes(
            AggregateFunction.COUNT,
            _field("A"),
            conditions=(
                _condition(
                    "A",
                    ComparisonOperator.BETWEEN,
                    10,
                    upper_value=100,
                ),
            ),
        )
    if shape == "neq":
        return _aggregate_nodes(
            AggregateFunction.COUNT,
            _field("A"),
            conditions=(_condition("B", ComparisonOperator.NEQ, "West"),),
        )
    if shape == "text":
        return _aggregate_nodes(
            AggregateFunction.COUNT,
            _field("A"),
            conditions=(_condition("B", ComparisonOperator.EQ, "west"),),
        )
    raise AssertionError(f"unknown mask shape: {shape}")


@pytest.mark.parametrize(
    "shape",
    ("or", "in", "not_in", "negated", "between", "neq", "text"),
)
def test_legacy_sumproduct_masks_require_array_entry(
    shape: str, config: AppConfig
) -> None:
    spec = _generate(_mask_shape_nodes(shape), _legacy(config), make_schema())
    assert spec is not None
    assert "SUMPRODUCT(" in spec.formula
    assert "IFERROR(" in spec.formula
    assert spec.compatibility is FormulaCompatibility.LEGACY
    assert spec.requires_legacy_array_entry is True


def test_modern_mask_formula_does_not_require_array_entry(config: AppConfig) -> None:
    spec = _generate(_mask_shape_nodes("or"), config, make_schema())
    assert spec is not None
    assert "SUMPRODUCT(" in spec.formula
    assert spec.compatibility is FormulaCompatibility.MODERN
    assert spec.requires_legacy_array_entry is False


def test_legacy_ifs_formula_does_not_require_array_entry(config: AppConfig) -> None:
    spec = _generate(
        _aggregate_nodes(
            AggregateFunction.SUM,
            _field("A"),
            conditions=(_condition("B", ComparisonOperator.EQ, "West"),),
        ),
        _legacy(config),
        make_schema(),
    )
    assert spec is not None
    assert spec.formula.startswith("=SUMIFS(")
    assert spec.compatibility is FormulaCompatibility.LEGACY
    assert spec.requires_legacy_array_entry is False


def test_raw_operation_plan_is_rejected(config: AppConfig) -> None:
    schema = make_schema()
    raw = OperationPlan.from_nodes(
        list(_aggregate_nodes(AggregateFunction.SUM, _field("A"))),  # type: ignore[arg-type]
        query="unvalidated",
    )
    with pytest.raises(PlanningError) as info:
        generate_formula(raw, schema, config)  # type: ignore[arg-type]
    assert info.value.details["reason"] == "invalid-plan"


def test_table_emit_returns_none(config: AppConfig) -> None:
    schema = make_schema()
    nodes: tuple[object, ...] = (
        ScanNode(id="scan1", sheet="Employees"),
        FilterNode(
            id="filter1",
            conditions=(_condition("B", ComparisonOperator.EQ, "West"),),
        ),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="filter1"),
    )
    assert _generate(nodes, config, schema) is None


def test_values_write_returns_none(config: AppConfig) -> None:
    schema = make_schema()
    nodes: tuple[object, ...] = (
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=_field("A")),
        EmitNode(id="emit1", source_node="aggregate1"),
        WriteNode(
            id="write1",
            target_sheet="Employees",
            target_cell="E1",
            content=WriteContent.VALUES,
            source_node="emit1",
        ),
    )
    plan = OperationPlan.from_nodes(nodes)  # type: ignore[arg-type]
    token = _issue_validated_plan(plan, config=config, schema=schema)
    assert generate_formula(token, schema, config) is None


def test_sorted_table_emit_needs_no_formula(config: AppConfig) -> None:
    schema = make_schema()
    nodes: tuple[object, ...] = (
        ScanNode(id="scan1", sheet="Employees"),
        SortNode(
            id="sort1",
            keys=(SortKey(field=_field("A"), ascending=False),),
            limit=10,
        ),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="sort1"),
    )
    plan = OperationPlan.from_nodes(nodes)  # type: ignore[arg-type]
    token = _issue_validated_plan(plan, config=config, schema=schema)

    assert generate_formula(token, schema, config) is None


def test_unsupported_node_sequence_raises_execution_error(config: AppConfig) -> None:
    schema = make_schema()
    nodes: tuple[object, ...] = (
        ScanNode(id="scan1", sheet="Employees"),
        AggregateNode(id="aggregate1", function=AggregateFunction.SUM, field=_field("A")),
        SortNode(
            id="sort1",
            keys=(SortKey(field=_field("A"), ascending=True),),
        ),
        EmitNode(id="emit1", source_node="aggregate1"),
    )
    plan = OperationPlan.from_nodes(nodes)  # type: ignore[arg-type]
    token = _issue_validated_plan(plan, config=config, schema=schema)
    with pytest.raises(ExecutionError) as info:
        generate_formula(token, schema, config)
    assert info.value.details["reason"] == "unsupported-node-sequence"


def test_alias_is_same_callable() -> None:
    assert generate_formula_spec is generate_formula


# ---------------------------------------------------------------------------
# Linting
# ---------------------------------------------------------------------------


def test_lint_accepts_sheet_qualified_ranges_and_order(
    config: AppConfig, registry: FunctionRegistry
) -> None:
    formula = (
        "=SUM('O''Brien'!A2:A10)+AVERAGE(B1:B5)+SUM('Employees'!C2)"
    )
    assert lint_formula(formula, config, registry=registry) == ("SUM", "AVERAGE")


@pytest.mark.parametrize("formula", ["", "   ", "SUM(A1)", None, 42])
def test_lint_rejects_invalid_formula_shape(
    formula: object, config: AppConfig
) -> None:
    with pytest.raises(FormulaValidationError):
        lint_formula(formula, config)  # type: ignore[arg-type]


def test_lint_rejects_control_characters(config: AppConfig) -> None:
    with pytest.raises(FormulaValidationError) as info:
        lint_formula("=SUM(A1)\n", config)
    assert info.value.details["reason"] == "control-characters"


def test_lint_rejects_unknown_function(config: AppConfig, registry: FunctionRegistry) -> None:
    with pytest.raises(UnknownFunctionError):
        lint_formula("=NOTAFUNCTION(A1)", config, registry=registry)


def test_lint_rejects_wrong_arity(config: AppConfig, registry: FunctionRegistry) -> None:
    with pytest.raises(FormulaArityError):
        lint_formula("=SUM()", config, registry=registry)
    with pytest.raises(FormulaArityError):
        lint_formula("=COUNTIF(A1)", config, registry=registry)


@pytest.mark.parametrize(
    "formula",
    ["=SUM(A1", "=SUM(A1))", "=SUM((A1)", "=SUM()("],
)
def test_lint_rejects_unbalanced_parentheses(
    formula: str, config: AppConfig
) -> None:
    with pytest.raises(FormulaValidationError) as info:
        lint_formula(formula, config)
    assert info.value.details["reason"] == "unbalanced-parentheses"


def test_lint_rejects_excessive_nesting(config: AppConfig) -> None:
    shallow = config.model_copy(
        update={
            "formula": config.formula.model_copy(update={"max_nesting_depth": 2})
        }
    )
    with pytest.raises(FormulaValidationError) as info:
        lint_formula("=IF(A1,IF(A2,IF(A3,1,2),3),4)", shallow)
    assert info.value.details["reason"] == "nesting-depth"


@pytest.mark.parametrize(
    "formula",
    ["=SUM(A0)", "=SUM(ZZ99999999)", "=SUM(10A)", "=SUM(A1:)", "=SUM(A1:A)"],
)
def test_lint_rejects_invalid_references(formula: str, config: AppConfig) -> None:
    with pytest.raises(FormulaValidationError) as info:
        lint_formula(formula, config)
    assert info.value.details["reason"] == "invalid-reference"


def test_lint_ignores_parentheses_and_commas_in_strings(config: AppConfig) -> None:
    assert lint_formula('=COUNTIFS(A1:A5,"(x,y)")', config) == ("COUNTIFS",)


def test_generator_does_not_touch_filesystem() -> None:
    """Step 7 is pure: it neither imports nor calls writer/file APIs."""

    source = (
        Path(__file__).resolve().parents[2]
        / "excel_assistant"
        / "formula"
        / "generator.py"
    )
    tree = ast.parse(source.read_text(encoding="utf-8"))
    forbidden_calls = {"open", "save", "write_text", "write_bytes", "load_workbook"}
    forbidden_modules = (
        "excel_assistant.cli",
        "excel_assistant.execution",
        "excel_assistant.workbook",
        "excel_assistant.nlu",
    )
    for node in ast.walk(tree):
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name):
            assert node.func.id not in forbidden_calls
        if isinstance(node, ast.ImportFrom) and node.module:
            assert not node.module.startswith(forbidden_modules)
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith(forbidden_modules)


# ---------------------------------------------------------------------------
# Provenance and unsupported-semantic guards (BLK-2 / BLK-3)
# ---------------------------------------------------------------------------


def test_generator_rejects_token_without_validation_proof(
    config: AppConfig,
) -> None:
    schema = make_schema()
    raw = OperationPlan.from_nodes(
        list(_aggregate_nodes(AggregateFunction.SUM, _field("A"))),  # type: ignore[arg-type]
        query="unproven token",
    )
    token = ValidatedPlan.issue(raw, config=config, schema=schema)
    with pytest.raises(PlanningError) as info:
        generate_formula(token, schema, config)
    assert info.value.details["reason"] == "unvalidated-token"


@pytest.mark.parametrize("reference", [float("nan"), float("inf"), "#DIV/0!"])
def test_non_finite_or_error_reference_is_rejected(
    reference: object, config: AppConfig
) -> None:
    schema = make_schema()
    with pytest.raises(FormulaValidationError) as info:
        _generate(
            _reference_plan(), config, schema, reference_values={"aggregate1": reference}
        )
    assert info.value.details["reason"] == "invalid-reference-value"


def test_explicit_header_only_scan_range_is_rejected(config: AppConfig) -> None:
    schema = make_schema()
    with pytest.raises(ExecutionError) as info:
        _generate(
            _aggregate_nodes(
                AggregateFunction.SUM, _field("A"), cell_range="A1:C1"
            ),
            config,
            schema,
        )
    assert info.value.details["reason"] == "empty-data-range"


@pytest.mark.parametrize("text", ["West*", ">=West"])
def test_wildcard_and_operator_like_text_criteria_are_rejected(
    text: str, config: AppConfig
) -> None:
    schema = make_schema()
    condition = _condition("B", ComparisonOperator.EQ, text)
    with pytest.raises(FormulaValidationError) as info:
        _generate(
            _aggregate_nodes(
                AggregateFunction.SUM, _field("A"), conditions=(condition,)
            ),
            config,
            schema,
        )
    assert info.value.details["reason"] == "unsupported-text-criteria"


def test_iso_date_criteria_are_rejected(config: AppConfig) -> None:
    schema = make_schema(
        columns=(
            make_column("A", "salary", ColumnType.NUMERIC, index=0),
            make_column("B", "region", ColumnType.TEXT, index=1),
            make_column("C", "start_date", ColumnType.DATE, index=2),
        )
    )
    condition = _condition("C", ComparisonOperator.GT, "2024-01-20")
    with pytest.raises(FormulaValidationError) as info:
        _generate(
            _aggregate_nodes(
                AggregateFunction.SUM, _field("A"), conditions=(condition,)
            ),
            config,
            schema,
        )
    assert info.value.details["reason"] == "unsupported-date-criteria"
