"""Condition parsing tests.

The canonical negation forms are the core contract:

* scalar inequality -> ``neq``
* membership exclusion -> ``not_in``
* negated bounded predicate -> ``between`` with leaf negation
* negated compound -> a negated ``ConditionGroup``
"""

from __future__ import annotations

import pytest

from excel_assistant.nlu.conditions import ConditionParseResult, parse_conditions
from excel_assistant.nlu.preprocessing import preprocess_query
from excel_assistant.schemas.nlu import (
    ComparisonOperator,
    ConditionGroup,
    ConditionSpec,
    LogicalOperator,
    NegationScope,
)

pytestmark = pytest.mark.unit


def parse(query: str) -> ConditionParseResult:
    return parse_conditions(preprocess_query(query))


def single_condition(query: str) -> ConditionSpec:
    result = parse(query)
    assert result.condition_group is None
    assert len(result.conditions) == 1
    return result.conditions[0]


def test_scalar_negation_canonicalises_to_neq() -> None:
    condition = single_condition("department is not IT")

    assert condition.operator is ComparisonOperator.NEQ
    assert condition.value == "IT"
    assert condition.values == ()
    assert condition.negated is False
    assert condition.negation_scope is None


def test_contraction_negation_canonicalises_to_neq() -> None:
    condition = single_condition("department isn't IT")

    assert condition.operator is ComparisonOperator.NEQ
    assert condition.value == "IT"


def test_not_equal_phrase_canonicalises_to_neq() -> None:
    condition = single_condition("department is not equal to IT")

    assert condition.operator is ComparisonOperator.NEQ
    assert condition.value == "IT"


def test_symbol_neq_canonicalises_to_neq() -> None:
    condition = single_condition("department != IT")

    assert condition.operator is ComparisonOperator.NEQ
    assert condition.value == "IT"


def test_membership_negation_canonicalises_to_not_in() -> None:
    condition = single_condition("department not in IT, HR, Finance")

    assert condition.operator is ComparisonOperator.NOT_IN
    assert condition.values == ("IT", "HR", "Finance")
    assert condition.negated is False


def test_parenthesised_membership_list_is_supported() -> None:
    condition = single_condition("department not in (IT, HR)")

    assert condition.operator is ComparisonOperator.NOT_IN
    assert condition.values == ("IT", "HR")


def test_membership_with_or_is_supported() -> None:
    condition = single_condition("department in IT or HR")

    assert condition.operator is ComparisonOperator.IN
    assert condition.values == ("IT", "HR")


@pytest.mark.parametrize(
    ("query", "operator"),
    [
        ("salary is not greater than 50000", ComparisonOperator.LTE),
        ("salary is not less than 50000", ComparisonOperator.GTE),
        ("salary no less than 50000", ComparisonOperator.GTE),
        ("salary not less than 50000", ComparisonOperator.GTE),
        ("salary no more than 50000", ComparisonOperator.LTE),
        ("salary not more than 50000", ComparisonOperator.LTE),
        ("salary at least 50000", ComparisonOperator.GTE),
        ("salary at most 50000", ComparisonOperator.LTE),
        ("salary >= 50000", ComparisonOperator.GTE),
        ("salary < 50000", ComparisonOperator.LT),
    ],
)
def test_comparison_operators_are_canonicalised(
    query: str,
    operator: ComparisonOperator,
) -> None:
    condition = single_condition(query)

    assert condition.operator is operator
    assert condition.value == 50000
    assert condition.negated is False


def test_negated_between_uses_leaf_negation() -> None:
    condition = single_condition("salary not between 10000 and 20000")

    assert condition.operator is ComparisonOperator.BETWEEN
    assert condition.value == 10000
    assert condition.upper_value == 20000
    assert condition.negated is True
    assert condition.negation_scope is NegationScope.PREDICATE


def test_between_accepts_to() -> None:
    condition = single_condition("salary between 10 to 20")

    assert condition.operator is ComparisonOperator.BETWEEN
    assert condition.value == 10
    assert condition.upper_value == 20


def test_neither_nor_membership_canonicalises_to_not_in() -> None:
    condition = single_condition("salary is neither IT nor HR")

    assert condition.operator is ComparisonOperator.NOT_IN
    assert condition.values == ("IT", "HR")
    assert condition.negated is False


def test_negated_compound_becomes_a_negated_group() -> None:
    result = parse("not (department is IT and salary > 50000)")

    assert result.conditions == ()
    group = result.condition_group
    assert isinstance(group, ConditionGroup)
    assert group.operator is LogicalOperator.AND
    assert group.negated is True
    assert group.negation_scope is NegationScope.PREDICATE
    assert len(group.conditions) == 2
    assert all(isinstance(child, ConditionSpec) for child in group.conditions)


def test_neither_nor_group_is_negated_or() -> None:
    result = parse("neither department is IT nor salary > 50000")

    group = result.condition_group
    assert isinstance(group, ConditionGroup)
    assert group.operator is LogicalOperator.OR
    assert group.negated is True
    assert len(group.conditions) == 2


def test_nested_or_inside_and_is_preserved() -> None:
    result = parse(
        "department is IT and (salary > 100000 or salary < 10000)"
    )

    group = result.condition_group
    assert isinstance(group, ConditionGroup)
    assert group.operator is LogicalOperator.AND
    assert group.negated is False
    assert isinstance(group.conditions[0], ConditionSpec)
    nested = group.conditions[1]
    assert isinstance(nested, ConditionGroup)
    assert nested.operator is LogicalOperator.OR
    assert len(nested.conditions) == 2


def test_flat_conjunction_stays_flat() -> None:
    result = parse("department is IT and salary > 50000")

    assert result.condition_group is None
    assert [condition.operator for condition in result.conditions] == [
        ComparisonOperator.EQ,
        ComparisonOperator.GT,
    ]


def test_exclusion_with_one_field_appends_not_in() -> None:
    result = parse("employees where department is IT excluding HR")

    assert result.condition_group is None
    assert len(result.conditions) == 2
    assert result.conditions[0].operator is ComparisonOperator.EQ
    exclusion = result.conditions[1]
    assert exclusion.operator is ComparisonOperator.NOT_IN
    assert exclusion.field.raw_text == "department"
    assert exclusion.values == ("HR",)


def test_exclusion_with_multiple_fields_is_ambiguous() -> None:
    result = parse(
        "show employees where department is IT and salary > 50000 excluding HR"
    )

    assert not any(
        condition.operator is ComparisonOperator.NOT_IN
        for condition in result.conditions
    )
    assert any(
        warning.startswith("ambiguous-exclusion-field")
        for warning in result.warnings
    )
    assert any(entity.raw_text == "HR" for entity in result.value_entities)


def test_sheet_reference_is_not_a_membership_filter() -> None:
    for query in (
        "show salary in the Employees sheet",
        "show salary in the sheet 'Q1 Data'",
    ):
        result = parse(query)
        assert result.conditions == ()
        assert result.condition_group is None


@pytest.mark.parametrize(
    ("query", "operator", "value"),
    [
        ("salary 50k or more", ComparisonOperator.GTE, 50000),
        ("salary 50k+", ComparisonOperator.GTE, 50000),
        ("salary 50k or less", ComparisonOperator.LTE, 50000),
    ],
)
def test_postfix_thresholds_are_parsed(
    query: str,
    operator: ComparisonOperator,
    value: int,
) -> None:
    condition = single_condition(query)

    assert condition.operator is operator
    assert condition.value == value


def test_bare_number_is_not_guessed_as_equality() -> None:
    result = parse("salary 50000")

    assert result.conditions == ()
    assert result.condition_group is None


def test_aggregate_reference_is_not_a_literal() -> None:
    result = parse("employees earning more than the average salary")

    assert result.conditions == ()
    assert result.condition_group is None
    assert result.value_entities == ()


def test_unresolved_membership_field_is_reported() -> None:
    result = parse("show employees in IT")

    assert result.conditions == ()
    assert any(
        entity.kind.value == "value" and entity.value == "IT"
        for entity in result.value_entities
    )
    assert any(
        warning.startswith("unresolved-filter-field")
        for warning in result.warnings
    )


def test_missing_value_predicate_is_preserved_as_evidence() -> None:
    result = parse("staff without a manager")

    assert result.conditions == ()
    assert [entity.raw_text for entity in result.field_entities] == ["manager"]
    assert any(
        warning.startswith("missing-value-filter")
        for warning in result.warnings
    )


def test_threshold_without_a_field_is_reported() -> None:
    result = parse("employees making 50k or more")

    assert result.conditions == ()
    assert any(
        entity.value == 50000 and entity.kind.value == "number"
        for entity in result.value_entities
    )
    assert any(
        warning.startswith("unresolved-filter-field")
        for warning in result.warnings
    )


def test_expression_negation_inverts_the_leaf_operator() -> None:
    result = parse("don't show rows where department is IT")

    condition = result.conditions[0]
    assert condition.operator is ComparisonOperator.NEQ
    assert condition.value == "IT"
    assert any(
        "operator was inverted" in warning for warning in result.warnings
    )


def test_quoted_value_preserves_inner_text() -> None:
    condition = single_condition('department is "Research and Development"')

    assert condition.value == "Research and Development"


def test_value_spans_refer_to_the_original_query() -> None:
    query = "department is IT"
    result = parse(query)
    condition = result.conditions[0]

    assert condition.field.raw_text == "department"
    assert condition.field.span_start is not None
    assert condition.field.span_end is not None
    assert query[
        condition.field.span_start : condition.field.span_end
    ] == "department"
    value = next(
        entity for entity in result.value_entities if entity.value == "IT"
    )
    assert value.raw_text == "IT"


def test_all_conditions_collects_nested_leaves() -> None:
    result = parse(
        "department is IT and (salary > 100000 or salary < 10000)"
    )

    leaves = result.all_conditions
    assert len(leaves) == 3
    assert {leaf.operator for leaf in leaves} == {
        ComparisonOperator.EQ,
        ComparisonOperator.GT,
        ComparisonOperator.LT,
    }


def test_scalar_and_membership_negation_never_use_the_leaf_negated_flag() -> None:
    for query in ("department is not IT", "department not in IT, HR"):
        condition = single_condition(query)
        assert condition.negated is False
        assert condition.negation_scope is None
