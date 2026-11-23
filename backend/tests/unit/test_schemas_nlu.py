"""NLU contract tests."""

from __future__ import annotations

import pytest
from pydantic import ValidationError

from excel_assistant.enums import Decision
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    CandidateMatch,
    ComparisonOperator,
    ComparisonSpec,
    ConditionGroup,
    ConditionSpec,
    ConfidenceReport,
    DetectedEntity,
    EntityKind,
    Intent,
    LogicalOperator,
    ModifierSpec,
    NegationScope,
    NLUOutcome,
    NLUResult,
    ReferenceKind,
    ResolutionStage,
    ResolutionTrace,
    SortDirection,
    SortSpec,
    SuperlativeKind,
    intent_phase,
)

pytestmark = pytest.mark.unit


def test_intent_phases() -> None:
    assert intent_phase(Intent.AGGREGATE) == 1
    assert intent_phase(Intent.FILTER_ROWS) == 1
    assert intent_phase(Intent.SORT_ROWS) == 1
    assert intent_phase(Intent.LOOKUP) == 2
    assert intent_phase(Intent.CREATE_CHART) == 3
    assert intent_phase(Intent.PIVOT_SUMMARY) == 4


def test_confidence_report_bounds() -> None:
    report = ConfidenceReport(
        intent=0.9,
        entity_resolution=0.88,
        schema_validity=1.0,
        required_parameters=1.0,
        ambiguity=0.0,
        intent_top_two_gap=0.4,
    )
    assert report.intent_top_two_gap == 0.4

    with pytest.raises(ValidationError):
        ConfidenceReport(
            intent=1.5,
            entity_resolution=0.5,
            schema_validity=1.0,
            required_parameters=1.0,
            ambiguity=0.0,
        )


def test_negation_requires_scope() -> None:
    with pytest.raises(ValidationError):
        ModifierSpec(negated=True)

    modifier = ModifierSpec(negated=True, negation_scope=NegationScope.PREDICATE)
    assert modifier.negation_scope is NegationScope.PREDICATE

    with pytest.raises(ValidationError):
        ModifierSpec(negated=False, negation_scope=NegationScope.OPERATION)


def test_all_three_negation_scopes_are_independently_representable() -> None:
    scopes = {scope.value for scope in NegationScope}
    assert scopes == {"operation", "predicate", "value"}

    for scope in NegationScope:
        modifier = ModifierSpec(negated=True, negation_scope=scope)
        payload = modifier.model_dump(mode="json")
        assert payload["negation_scope"] == scope.value
        restored = ModifierSpec.model_validate(payload)
        assert restored.negation_scope is scope


def test_every_intent_belongs_to_exactly_one_delivery_phase() -> None:
    phases = {intent: intent_phase(intent) for intent in Intent}
    assert set(phases) == set(Intent)
    assert phases[Intent.UNKNOWN] == 1
    assert phases[Intent.FILTER_ROWS] == 1
    assert all(1 <= phase <= 4 for phase in phases.values())


def test_comparison_requires_consistent_reference() -> None:
    with pytest.raises(ValidationError):
        ComparisonSpec(
            operator=ComparisonOperator.BETWEEN,
            reference_kind=ReferenceKind.LITERAL,
            literal_value=1,
        )

    comparison = ComparisonSpec(
        operator=ComparisonOperator.GT,
        reference_kind=ReferenceKind.AGGREGATE,
        reference_aggregate=AggregateFunction.AVERAGE,
    )
    assert comparison.reference_aggregate is AggregateFunction.AVERAGE


def test_multiple_filter_conditions_are_representable() -> None:
    department = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Department")
    salary = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Salary")

    conditions = (
        ConditionSpec(
            field=department,
            operator=ComparisonOperator.EQ,
            value="IT",
        ),
        ConditionSpec(
            field=salary,
            operator=ComparisonOperator.GT,
            value=50_000,
        ),
        ConditionSpec(
            field=department,
            operator=ComparisonOperator.NOT_IN,
            values=("HR", "Finance"),
        ),
    )
    result = NLUResult(
        raw_query="IT employees earning over 50000, excluding HR and Finance",
        intent=Intent.FILTER_ROWS,
        conditions=conditions,
    )
    restored = NLUResult.model_validate(result.model_dump(mode="json"))
    assert len(restored.conditions) == 3
    assert restored.conditions[2].operator is ComparisonOperator.NOT_IN
    assert restored.conditions[2].negated is False
    assert restored.conditions[2].values == ("HR", "Finance")


def test_not_in_not_equals_and_negated_compound_are_distinct() -> None:
    department = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Department")
    salary = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Salary")

    not_equals = ConditionSpec(
        field=department,
        operator=ComparisonOperator.NEQ,
        value="IT",
    )
    not_in = ConditionSpec(
        field=department,
        operator=ComparisonOperator.NOT_IN,
        values=("IT", "HR"),
    )
    compound = ConditionGroup(
        operator=LogicalOperator.AND,
        negated=True,
        negation_scope=NegationScope.PREDICATE,
        conditions=(
            ConditionSpec(
                field=department,
                operator=ComparisonOperator.EQ,
                value="IT",
            ),
            ConditionSpec(
                field=salary,
                operator=ComparisonOperator.GT,
                value=50_000,
            ),
        ),
    )

    assert not_equals.operator is ComparisonOperator.NEQ
    assert not_equals.value == "IT"
    assert not_in.operator is ComparisonOperator.NOT_IN
    assert not_in.values == ("IT", "HR")
    assert compound.negated is True
    assert compound.operator is LogicalOperator.AND

    result = NLUResult(
        raw_query="not (department = IT and salary > 50000)",
        intent=Intent.FILTER_ROWS,
        condition_group=compound,
    )
    restored = NLUResult.model_validate(result.model_dump(mode="json"))
    assert isinstance(restored.condition_group, ConditionGroup)
    assert restored.condition_group.negated is True
    assert restored.condition_group.operator is LogicalOperator.AND
    assert len(restored.condition_group.conditions) == 2

    # The wire formats stay distinguishable; none collapses into another.
    assert not_equals.model_dump(mode="json")["operator"] == "neq"
    assert not_in.model_dump(mode="json")["operator"] == "not_in"
    compound_payload = compound.model_dump(mode="json")
    assert compound_payload["kind"] == "group"
    assert compound_payload["negated"] is True


def test_nested_and_or_negation_round_trip() -> None:
    department = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Department")
    salary = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Salary")

    inner = ConditionGroup(
        operator=LogicalOperator.OR,
        conditions=(
            ConditionSpec(
                field=salary,
                operator=ComparisonOperator.GT,
                value=100_000,
            ),
            ConditionSpec(
                field=salary,
                operator=ComparisonOperator.LT,
                value=10_000,
            ),
        ),
    )
    outer = ConditionGroup(
        operator=LogicalOperator.AND,
        negated=True,
        negation_scope=NegationScope.PREDICATE,
        conditions=(
            ConditionSpec(
                field=department,
                operator=ComparisonOperator.EQ,
                value="IT",
            ),
            inner,
        ),
    )

    result = NLUResult(
        raw_query="not (department = IT and (salary > 100000 or salary < 10000))",
        intent=Intent.FILTER_ROWS,
        condition_group=outer,
    )
    restored = NLUResult.model_validate(result.model_dump(mode="json"))
    group = restored.condition_group
    assert group is not None
    assert isinstance(group.conditions[1], ConditionGroup)
    assert group.conditions[1].operator is LogicalOperator.OR
    assert len(group.conditions[1].conditions) == 2


def test_condition_group_negation_rules() -> None:
    department = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Department")
    leaf = ConditionSpec(
        field=department,
        operator=ComparisonOperator.EQ,
        value="IT",
    )

    with pytest.raises(ValidationError):
        ConditionGroup(conditions=(leaf,), negated=True)
    with pytest.raises(ValidationError):
        ConditionGroup(
            conditions=(leaf,),
            negated=True,
            negation_scope=NegationScope.VALUE,
        )
    with pytest.raises(ValidationError):
        ConditionGroup(
            conditions=(leaf,),
            negated=False,
            negation_scope=NegationScope.PREDICATE,
        )


def test_leaf_negation_is_canonical() -> None:
    department = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Department")

    bounded = ConditionSpec(
        field=department,
        operator=ComparisonOperator.BETWEEN,
        value="A",
        upper_value="M",
        negated=True,
        negation_scope=NegationScope.PREDICATE,
    )
    assert bounded.negated is True

    with pytest.raises(ValidationError):
        ConditionSpec(
            field=department,
            operator=ComparisonOperator.EQ,
            value="IT",
            negated=True,
            negation_scope=NegationScope.PREDICATE,
        )
    with pytest.raises(ValidationError):
        ConditionSpec(
            field=department,
            operator=ComparisonOperator.NEQ,
            value="IT",
            negated=True,
            negation_scope=NegationScope.PREDICATE,
        )
    with pytest.raises(ValidationError):
        ConditionSpec(
            field=department,
            operator=ComparisonOperator.NOT_IN,
            values=("IT",),
            negated=True,
            negation_scope=NegationScope.PREDICATE,
        )


def test_flat_and_group_condition_representations_are_exclusive() -> None:
    department = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Department")
    leaf = ConditionSpec(
        field=department,
        operator=ComparisonOperator.EQ,
        value="IT",
    )
    group = ConditionGroup(conditions=(leaf,))

    with pytest.raises(ValidationError):
        NLUResult(
            raw_query="conflicting representations",
            intent=Intent.FILTER_ROWS,
            conditions=(leaf,),
            condition_group=group,
        )



def test_condition_spec_validation() -> None:
    department = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Department")

    with pytest.raises(ValidationError):
        ConditionSpec(
            field=department,
            operator=ComparisonOperator.EQ,
            value="IT",
            negated=True,
        )
    with pytest.raises(ValidationError):
        ConditionSpec(field=department, operator=ComparisonOperator.IN)
    with pytest.raises(ValidationError):
        ConditionSpec(
            field=department,
            operator=ComparisonOperator.EQ,
            values=("IT",),
        )
    with pytest.raises(ValidationError):
        ConditionSpec(
            field=department,
            operator=ComparisonOperator.BETWEEN,
            upper_value=10,
        )


def test_sort_specs_support_direction_limit_and_multiple_keys() -> None:
    department = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Department")
    salary = DetectedEntity(kind=EntityKind.COLUMN, raw_text="Salary")

    result = NLUResult(
        raw_query="sort by department, then highest salary, top 10",
        intent=Intent.SORT_ROWS,
        sorts=(
            SortSpec(field=department, direction=SortDirection.ASCENDING),
            SortSpec(
                field=salary,
                direction=SortDirection.DESCENDING,
                limit=10,
            ),
        ),
    )
    restored = NLUResult.model_validate(result.model_dump(mode="json"))
    assert len(restored.sorts) == 2
    assert restored.sorts[1].direction is SortDirection.DESCENDING
    assert restored.sorts[1].limit == 10

    with pytest.raises(ValidationError):
        SortSpec(limit=0)


def test_entity_span_validation() -> None:
    with pytest.raises(ValidationError):
        DetectedEntity(kind=EntityKind.COLUMN, raw_text="salary", span_start=10, span_end=5)

    entity = DetectedEntity(
        kind=EntityKind.COLUMN,
        raw_text="salary",
        span_start=4,
        span_end=10,
    )
    assert entity.confidence == 1.0


def test_modifiers_superlative() -> None:
    modifier = ModifierSpec(superlative=SuperlativeKind.HIGHEST)
    assert modifier.superlative is SuperlativeKind.HIGHEST


def test_outcome_round_trip() -> None:
    trace = ResolutionTrace(
        target_text="salary",
        selected_key="Employees!C",
        stage=ResolutionStage.EXACT,
        candidates=(
            CandidateMatch(
                key="Employees!C",
                qualified_name="Employees.Salary",
                score=1.0,
                stage=ResolutionStage.EXACT,
                accepted=True,
            ),
        ),
    )
    result = NLUResult(
        raw_query="average salary",
        intent=Intent.AGGREGATE,
        aggregate_function=AggregateFunction.AVERAGE,
        entities=(DetectedEntity(kind=EntityKind.COLUMN, raw_text="salary"),),
        traces=(trace,),
    )
    outcome = NLUOutcome(
        result=result,
        confidence=ConfidenceReport(
            intent=0.95,
            entity_resolution=0.9,
            schema_validity=1.0,
            required_parameters=1.0,
            ambiguity=0.0,
        ),
        decision=Decision.PROCEED,
    )
    payload = outcome.model_dump(mode="json")
    restored = NLUOutcome.model_validate(payload)
    assert restored.result.intent is Intent.AGGREGATE
    assert restored.decision is Decision.PROCEED
