"""Operation-plan / AST contract tests."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from excel_assistant.enums import OutputMode
from excel_assistant.errors import UnsupportedOperationError
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ComparisonOperator,
    LogicalOperator,
)
from excel_assistant.schemas.plan import (
    AggregateNode,
    ChartNode,
    ChartType,
    Condition,
    EmitKind,
    EmitNode,
    FieldRef,
    FilterGroup,
    FilterNode,
    JoinHow,
    JoinNode,
    LogicalCombine,
    LookupMode,
    LookupNode,
    NODE_PHASE,
    NodeKind,
    OperationPlan,
    PivotNode,
    PivotValue,
    ScanNode,
    SortKey,
    SortNode,
    WriteContent,
    WriteNode,
    validate_phase,
)

pytestmark = pytest.mark.unit


def field(header: str = "Salary", sheet: str = "Employees", key: str = "Employees!C") -> FieldRef:
    return FieldRef(key=key, sheet=sheet, header=header)


def phase_one_plan() -> OperationPlan:
    scan = ScanNode(id="n1", sheet="Employees")
    filter_node = FilterNode(
        id="n2",
        conditions=(
            Condition(
                field=field("Department", key="Employees!B"),
                operator=ComparisonOperator.EQ,
                value="IT",
            ),
        ),
    )
    aggregate = AggregateNode(
        id="n3",
        function=AggregateFunction.AVERAGE,
        field=field(),
    )
    emit = EmitNode(id="n4", kind=EmitKind.VALUE, source_node="n3")
    return OperationPlan(
        plan_id="plan-1",
        query="average salary in IT",
        nodes=(scan, filter_node, aggregate, emit),
    )


def test_phase_one_plan_is_valid() -> None:
    plan = phase_one_plan()
    assert plan.required_phase() == 1
    validate_phase(plan, current_phase=1)
    assert [node.node for node in plan.nodes] == ["scan", "filter", "aggregate", "emit"]


def test_content_hash_is_deterministic() -> None:
    first = phase_one_plan()
    second = phase_one_plan()
    assert first.content_hash() == second.content_hash()

    changed = OperationPlan(
        plan_id="plan-1",
        query="average salary in IT",
        nodes=(
            ScanNode(id="n1", sheet="Employees"),
            AggregateNode(id="n3", function=AggregateFunction.SUM, field=field()),
        ),
    )
    assert changed.content_hash() != first.content_hash()


def test_lookup_is_rejected_before_phase_two() -> None:
    lookup = LookupNode(
        id="l1",
        mode=LookupMode.VLOOKUP,
        lookup_value="IT",
        lookup_field=field("Department", key="Employees!B"),
        return_field=field(),
    )
    plan = OperationPlan(plan_id="plan-2", query="lookup", nodes=(lookup,))
    with pytest.raises(UnsupportedOperationError) as excinfo:
        validate_phase(plan, current_phase=1)
    assert excinfo.value.details["required_phase"] == 2
    assert excinfo.value.details["operation"] == "lookup"


def test_duplicate_node_ids_rejected() -> None:
    with pytest.raises(ValidationError):
        OperationPlan(
            plan_id="plan-3",
            nodes=(ScanNode(id="same", sheet="A"), ScanNode(id="same", sheet="B")),
        )


def test_dangling_reference_rejected() -> None:
    with pytest.raises(ValidationError):
        OperationPlan(
            plan_id="plan-4",
            nodes=(EmitNode(id="e1", source_node="nope"),),
        )


def test_aggregate_requires_field_except_count() -> None:
    with pytest.raises(ValidationError):
        AggregateNode(id="a1", function=AggregateFunction.AVERAGE)

    node = AggregateNode(id="a2", function=AggregateFunction.COUNT)
    assert node.field is None


def test_condition_between_requires_both_bounds() -> None:
    with pytest.raises(ValidationError):
        Condition(field=field(), operator=ComparisonOperator.BETWEEN, value=1)
    with pytest.raises(ValidationError):
        Condition(
            field=field(),
            operator=ComparisonOperator.BETWEEN,
            upper_value=10,
        )

    bounded = Condition(
        field=field(),
        operator=ComparisonOperator.BETWEEN,
        value=1,
        upper_value=10,
    )
    assert bounded.value == 1
    assert bounded.upper_value == 10


def test_membership_conditions_are_distinct_from_equality() -> None:
    with pytest.raises(ValidationError):
        Condition(field=field(), operator=ComparisonOperator.NOT_IN)
    with pytest.raises(ValidationError):
        Condition(field=field(), operator=ComparisonOperator.IN, value="IT")
    with pytest.raises(ValidationError):
        Condition(field=field(), operator=ComparisonOperator.EQ, values=("IT",))

    exclusion = Condition(
        field=field("Department", key="Employees!B"),
        operator=ComparisonOperator.NOT_IN,
        values=("IT", "HR"),
    )
    payload = exclusion.model_dump(mode="json")
    restored = Condition.model_validate(payload)
    assert restored.operator is ComparisonOperator.NOT_IN
    assert restored.values == ("IT", "HR")
    assert restored.value is None


def test_filter_condition_tree_supports_and_or_and_group_negation() -> None:
    salary = field()
    department = field("Department", key="Employees!B")

    inner = FilterGroup(
        operator=LogicalCombine.OR,
        conditions=(
            Condition(field=salary, operator=ComparisonOperator.GT, value=100_000),
            Condition(field=salary, operator=ComparisonOperator.LT, value=10_000),
        ),
    )
    outer = FilterGroup(
        operator=LogicalCombine.AND,
        negated=True,
        conditions=(
            Condition(field=department, operator=ComparisonOperator.EQ, value="IT"),
            inner,
        ),
    )
    plan = OperationPlan(
        plan_id="plan-tree",
        nodes=(
            ScanNode(id="n1", sheet="Employees"),
            FilterNode(id="n2", condition_tree=outer),
            EmitNode(id="n3", source_node="n2"),
        ),
    )
    restored = OperationPlan.model_validate(plan.model_dump(mode="json"))
    restored_filter = restored.node("n2")
    assert isinstance(restored_filter, FilterNode)
    assert restored_filter.condition_tree is not None
    assert restored_filter.condition_tree.negated is True
    assert restored_filter.condition_tree.operator is LogicalCombine.AND
    nested = restored_filter.condition_tree.conditions[1]
    assert isinstance(nested, FilterGroup)
    assert nested.operator is LogicalCombine.OR
    assert len(nested.conditions) == 2
    assert restored.content_hash() == plan.content_hash()
    assert LogicalCombine is LogicalOperator


def test_not_in_not_equals_and_negated_group_remain_distinct_in_plan() -> None:
    department = field("Department", key="Employees!B")

    not_equals = Condition(
        field=department,
        operator=ComparisonOperator.NEQ,
        value="IT",
    )
    not_in = Condition(
        field=department,
        operator=ComparisonOperator.NOT_IN,
        values=("IT", "HR"),
    )
    negated_group = FilterGroup(
        negated=True,
        conditions=(
            Condition(field=department, operator=ComparisonOperator.EQ, value="IT"),
            Condition(field=department, operator=ComparisonOperator.EQ, value="HR"),
        ),
    )

    assert not_equals.model_dump(mode="json")["operator"] == "neq"
    assert not_in.model_dump(mode="json")["operator"] == "not_in"
    assert negated_group.model_dump(mode="json")["negated"] is True
    assert not_equals.model_dump(mode="json")["kind"] == "condition"
    assert negated_group.model_dump(mode="json")["kind"] == "group"


def test_filter_node_requires_exactly_one_condition_representation() -> None:
    condition = Condition(
        field=field("Department", key="Employees!B"),
        operator=ComparisonOperator.EQ,
        value="IT",
    )
    group = FilterGroup(conditions=(condition,))

    with pytest.raises(ValidationError):
        FilterNode(id="f1")
    with pytest.raises(ValidationError):
        FilterNode(id="f2", conditions=(condition,), condition_tree=group)
    with pytest.raises(ValidationError):
        FilterNode(
            id="f3",
            condition_tree=group,
            combine=LogicalCombine.OR,
        )


def test_dangling_reference_inside_condition_tree_rejected() -> None:
    condition = Condition(
        field=field(),
        operator=ComparisonOperator.EQ,
        value="IT",
        reference_node="missing",
    )
    with pytest.raises(ValidationError):
        OperationPlan(
            plan_id="plan-dangling-tree",
            nodes=(
                ScanNode(id="n1", sheet="Employees"),
                FilterNode(
                    id="n2",
                    condition_tree=FilterGroup(conditions=(condition,)),
                ),
            ),
        )


def test_phase_three_and_four_nodes_parse() -> None:
    chart = ChartNode(
        id="c1",
        chart_type=ChartType.BAR,
        category_field=field("Department", key="Employees!B"),
        value_fields=(field(),),
    )
    pivot = PivotNode(
        id="p1",
        rows=(field("Department", key="Employees!B"),),
        values=(PivotValue(field=field(), function=AggregateFunction.SUM),),
        output_mode=OutputMode.SUMMARY_TABLE,
    )
    plan = OperationPlan(plan_id="plan-5", nodes=(chart, pivot))
    assert plan.required_phase() == 4

    payload = plan.model_dump(mode="json")
    restored = OperationPlan.model_validate(payload)
    assert isinstance(restored.nodes[0], ChartNode)
    assert isinstance(restored.nodes[1], PivotNode)


def test_every_declared_node_kind_parses_and_is_phase_gated() -> None:
    salary = field()
    department = field("Department", key="Employees!B")

    scan = ScanNode(id="n1", sheet="Employees")
    filter_node = FilterNode(
        id="n2",
        conditions=(
            Condition(field=department, operator=ComparisonOperator.EQ, value="IT"),
        ),
    )
    aggregate = AggregateNode(
        id="n3",
        function=AggregateFunction.SUM,
        field=salary,
        output_alias="total_salary",
    )
    sort = SortNode(id="n4", keys=(SortKey(field=salary, ascending=False),), limit=10)
    emit = EmitNode(id="n5", kind=EmitKind.TABLE, source_node="n4")
    write = WriteNode(
        id="n6",
        target_sheet="Assistant Results",
        target_cell="B2",
        content=WriteContent.VALUES,
        source_node="n5",
    )
    lookup = LookupNode(
        id="n7",
        mode=LookupMode.XLOOKUP,
        lookup_value="E001",
        lookup_field=field("Employee ID", key="Employees!A"),
        return_field=salary,
    )
    join = JoinNode(
        id="n8",
        left_sheet="Employees",
        right_sheet="Departments",
        left_key=department,
        right_key=field("Department", sheet="Departments", key="Departments!A"),
        how=JoinHow.LEFT,
    )
    chart = ChartNode(
        id="n9",
        chart_type=ChartType.COLUMN,
        category_field=department,
        value_fields=(salary,),
    )
    pivot = PivotNode(
        id="n10",
        rows=(department,),
        columns=(),
        values=(PivotValue(field=salary, function=AggregateFunction.AVERAGE),),
    )

    plan = OperationPlan(
        plan_id="plan-all-nodes",
        nodes=(scan, filter_node, aggregate, sort, emit, write, lookup, join, chart, pivot),
    )
    assert set(NODE_PHASE) == set(NodeKind)
    assert plan.required_phase() == 4

    with pytest.raises(UnsupportedOperationError) as excinfo:
        validate_phase(plan, current_phase=1)
    assert excinfo.value.details["operation"] == "lookup"
    assert excinfo.value.details["required_phase"] == 2

    validate_phase(plan, current_phase=4)

    restored = OperationPlan.model_validate(plan.model_dump(mode="json"))
    assert [node.node for node in restored.nodes] == [
        "scan",
        "filter",
        "aggregate",
        "sort",
        "emit",
        "write",
        "lookup",
        "join",
        "chart",
        "pivot",
    ]
