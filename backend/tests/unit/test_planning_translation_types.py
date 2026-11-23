"""Predicate translation and literal/operator compatibility (Step 6)."""

from __future__ import annotations

import math

import pytest

from excel_assistant.errors import PlanningError
from excel_assistant.planning.translation import translate_condition, translate_group
from excel_assistant.planning.types import (
    check_literal,
    check_operator,
    comparable_column_type,
    is_finite_number,
    is_ordered_operator,
)
from excel_assistant.schemas.nlu import (
    ComparisonOperator,
    ConditionGroup,
    ConditionSpec,
    LogicalOperator,
    NegationScope,
)
from excel_assistant.schemas.plan import Condition, FilterGroup, LogicalCombine
from excel_assistant.schemas.planning import PlanRejectionReason
from excel_assistant.schemas.workbook import ColumnType
from tests.planning_helpers import make_entity, make_schema
from excel_assistant.planning.resolution import FieldResolver

pytestmark = pytest.mark.unit


def _condition(
    operator: ComparisonOperator,
    *,
    value: object = None,
    values: tuple[object, ...] = (),
    upper_value: object = None,
    negated: bool = False,
) -> ConditionSpec:
    return ConditionSpec(
        field=make_entity("salary"),
        operator=operator,
        value=value,  # type: ignore[arg-type]
        values=values,  # type: ignore[arg-type]
        upper_value=upper_value,  # type: ignore[arg-type]
        negated=negated,
        negation_scope=NegationScope.PREDICATE if negated else None,
    )


def _resolver(config):
    return FieldResolver(config, make_schema())


def test_condition_translation_copies_operator_and_literal(config) -> None:
    spec = _condition(ComparisonOperator.EQ, value="salary")
    translated = translate_condition(spec, _resolver(config))
    assert isinstance(translated, Condition)
    assert translated.operator is ComparisonOperator.EQ
    assert translated.value == "salary"
    assert translated.field.key == "Employees!A"
    assert translated.reference_node is None


def test_between_translation_preserves_both_bounds(config) -> None:
    translated = translate_condition(
        _condition(
            ComparisonOperator.BETWEEN,
            value=100,
            upper_value=200,
        ),
        _resolver(config),
    )
    assert isinstance(translated, Condition)
    assert translated.operator is ComparisonOperator.BETWEEN
    assert translated.value == 100
    assert translated.upper_value == 200


def test_membership_translation_preserves_exclusion_operator(config) -> None:
    translated = translate_condition(
        _condition(ComparisonOperator.NOT_IN, values=(1, 2)),
        _resolver(config),
    )
    assert isinstance(translated, Condition)
    assert translated.operator is ComparisonOperator.NOT_IN
    assert translated.values == (1, 2)
    assert translated.value is None


def test_negated_between_is_carried_by_group_without_operator_rewrite(
    config,
) -> None:
    translated = translate_condition(
        _condition(
            ComparisonOperator.BETWEEN,
            value=100,
            upper_value=200,
            negated=True,
        ),
        _resolver(config),
    )
    assert isinstance(translated, FilterGroup)
    assert translated.negated is True
    assert len(translated.conditions) == 1
    leaf = translated.conditions[0]
    assert isinstance(leaf, Condition)
    assert leaf.operator is ComparisonOperator.BETWEEN
    assert leaf.value == 100
    assert leaf.upper_value == 200


def test_group_translation_preserves_nesting_and_logical_operators(config) -> None:
    group = ConditionGroup(
        operator=LogicalOperator.OR,
        conditions=(
            _condition(ComparisonOperator.EQ, value="salary"),
            ConditionGroup(
                operator=LogicalOperator.AND,
                conditions=(
                    _condition(ComparisonOperator.GT, value=10),
                    _condition(ComparisonOperator.LT, value=100),
                ),
                negated=True,
                negation_scope=NegationScope.PREDICATE,
            ),
        ),
    )
    translated = translate_group(group, _resolver(config))
    assert isinstance(translated, FilterGroup)
    assert translated.operator is LogicalCombine.OR
    assert translated.negated is False
    nested = translated.conditions[1]
    assert isinstance(nested, FilterGroup)
    assert nested.operator is LogicalCombine.AND
    assert nested.negated is True


def test_translation_can_reference_an_earlier_aggregate(config) -> None:
    translated = translate_condition(
        _condition(ComparisonOperator.GTE, value=1),
        _resolver(config),
        aggregate_node_id="aggregate1",
    )
    assert isinstance(translated, Condition)
    assert translated.reference_node == "aggregate1"


def test_translation_rejects_an_unresolved_field(config) -> None:
    spec = ConditionSpec(
        field=make_entity("nonexistent"),
        operator=ComparisonOperator.EQ,
        value="salary",
    )
    with pytest.raises(PlanningError) as info:
        translate_condition(spec, _resolver(config))
    assert info.value.details["reason"] == PlanRejectionReason.UNRESOLVED_FIELD.value


@pytest.mark.parametrize(
    ("value", "valid"),
    [
        (3, True),
        (3.5, True),
        (True, False),
        ("3", False),
        ("", False),
        (math.nan, False),
        (math.inf, False),
    ],
)
def test_numeric_literals_are_checked_without_coercion(value, valid) -> None:
    if valid:
        check_literal(value, ColumnType.NUMERIC, field_name="Employees!A", operator=ComparisonOperator.EQ)
    else:
        with pytest.raises(PlanningError) as info:
            check_literal(
                value,
                ColumnType.NUMERIC,
                field_name="Employees!A",
                operator=ComparisonOperator.EQ,
            )
        assert info.value.details["reason"] == PlanRejectionReason.INVALID_VALUE.value


@pytest.mark.parametrize(
    ("column_type", "value", "valid"),
    [
        (ColumnType.TEXT, "West", True),
        (ColumnType.TEXT, "  ", False),
        (ColumnType.TEXT, 7, False),
        (ColumnType.DATE, "2026-11-22", True),
        (ColumnType.DATE, "22/11/2026", False),
        (ColumnType.BOOLEAN, True, True),
        (ColumnType.BOOLEAN, "true", False),
        (ColumnType.UNKNOWN, "anything", False),
    ],
)
def test_literal_validity_is_type_specific(column_type, value, valid) -> None:
    if valid:
        check_literal(value, column_type, field_name="f", operator=ComparisonOperator.EQ)
    else:
        with pytest.raises(PlanningError):
            check_literal(value, column_type, field_name="f", operator=ComparisonOperator.EQ)


@pytest.mark.parametrize(
    "operator",
    [
        ComparisonOperator.GT,
        ComparisonOperator.GTE,
        ComparisonOperator.LT,
        ComparisonOperator.LTE,
        ComparisonOperator.BETWEEN,
    ],
)
def test_ordered_operators_are_rejected_for_text(operator) -> None:
    assert is_ordered_operator(operator) is True
    with pytest.raises(PlanningError) as info:
        check_operator(operator, ColumnType.TEXT, field_name="Employees!B")
    assert info.value.details["reason"] == PlanRejectionReason.INVALID_OPERATOR.value


def test_equality_is_allowed_for_text_and_booleans() -> None:
    check_operator(ComparisonOperator.EQ, ColumnType.TEXT, field_name="f")
    check_operator(ComparisonOperator.NEQ, ColumnType.BOOLEAN, field_name="f")
    assert is_ordered_operator(ComparisonOperator.EQ) is False


def test_unknown_and_empty_columns_are_not_comparable() -> None:
    assert comparable_column_type(ColumnType.NUMERIC) is True
    assert comparable_column_type(ColumnType.EMPTY) is False
    assert comparable_column_type(ColumnType.UNKNOWN) is False
    with pytest.raises(PlanningError) as info:
        check_operator(ComparisonOperator.EQ, ColumnType.EMPTY, field_name="f")
    assert info.value.details["reason"] == PlanRejectionReason.INVALID_FIELD_TYPE.value


def test_finite_number_helper_is_shared_and_does_not_coerce() -> None:
    assert is_finite_number(1)
    assert is_finite_number(0.5)
    assert not is_finite_number(True)
    assert not is_finite_number("1")
    assert not is_finite_number(math.inf)
