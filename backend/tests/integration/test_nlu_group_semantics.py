"""Evaluation-level tests for negated condition groups.

AST shape is already covered by the unit tests. These tests evaluate the parsed
``ConditionGroup`` trees against concrete rows so the logical meaning of group
negation is verified independently of the parser:

* ``not (A and B)`` is ``not (A and B)``, not ``(not A) and (not B)``.
* ``not (A or B)`` is ``not (A or B)``, not ``(not A) or (not B)``.
* ``neither A nor B`` has the same truth table as ``not (A or B)``.
* De Morgan equivalences hold for the canonicalised forms.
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
)

pytestmark = pytest.mark.integration


ROWS: tuple[dict[str, object], ...] = (
    {"department": "IT", "salary": 60000},
    {"department": "IT", "salary": 40000},
    {"department": "HR", "salary": 60000},
    {"department": "HR", "salary": 40000},
)


def parse(query: str) -> ConditionParseResult:
    return parse_conditions(preprocess_query(query))


def _field_name(condition: ConditionSpec) -> str:
    return condition.field.raw_text.casefold()


def _matches(condition: ConditionSpec, row: dict[str, object]) -> bool:
    actual = row[_field_name(condition)]
    operator = condition.operator

    if operator is ComparisonOperator.EQ:
        result = actual == condition.value
    elif operator is ComparisonOperator.NEQ:
        result = actual != condition.value
    elif operator is ComparisonOperator.GT:
        result = actual > condition.value
    elif operator is ComparisonOperator.GTE:
        result = actual >= condition.value
    elif operator is ComparisonOperator.LT:
        result = actual < condition.value
    elif operator is ComparisonOperator.LTE:
        result = actual <= condition.value
    elif operator is ComparisonOperator.BETWEEN:
        assert condition.upper_value is not None
        result = condition.value <= actual <= condition.upper_value
    elif operator is ComparisonOperator.IN:
        result = actual in condition.values
    elif operator is ComparisonOperator.NOT_IN:
        result = actual not in condition.values
    else:  # pragma: no cover - the enum is exhaustive
        raise AssertionError(f"unsupported operator in evaluator: {operator}")

    if condition.negated:
        assert operator is ComparisonOperator.BETWEEN
        result = not result
    return result


def _evaluate_node(node: ConditionSpec | ConditionGroup, row: dict[str, object]) -> bool:
    if isinstance(node, ConditionGroup):
        children = [_evaluate_node(child, row) for child in node.conditions]
        result = (
            all(children)
            if node.operator is LogicalOperator.AND
            else any(children)
        )
        return not result if node.negated else result
    return _matches(node, row)


def _evaluate(result: ConditionParseResult, row: dict[str, object]) -> bool:
    if result.condition_group is not None:
        return _evaluate_node(result.condition_group, row)
    return all(_evaluate_node(condition, row) for condition in result.conditions)


def _included(result: ConditionParseResult) -> tuple[int, ...]:
    return tuple(
        index for index, row in enumerate(ROWS) if _evaluate(result, row)
    )


def test_negated_and_group_uses_not_all_semantics() -> None:
    result = parse("not (department is IT and salary > 50000)")

    group = result.condition_group
    assert isinstance(group, ConditionGroup)
    assert group.operator is LogicalOperator.AND
    assert group.negated is True

    # Excluded only IT/60000. IT/40000 survives because the *conjunction* is
    # negated, not its individual leaves.
    assert _included(result) == (1, 2, 3)


def test_negated_or_group_uses_not_any_semantics() -> None:
    result = parse("not (department is IT or salary > 50000)")

    group = result.condition_group
    assert isinstance(group, ConditionGroup)
    assert group.operator is LogicalOperator.OR
    assert group.negated is True

    assert _included(result) == (3,)


def test_neither_nor_matches_negated_or_exactly() -> None:
    neither = parse("neither department is IT nor salary > 50000")
    negated_or = parse("not (department is IT or salary > 50000)")

    neither_group = neither.condition_group
    assert isinstance(neither_group, ConditionGroup)
    assert neither_group.operator is LogicalOperator.OR
    assert neither_group.negated is True

    assert _included(neither) == _included(negated_or) == (3,)
    for row in ROWS:
        assert _evaluate(neither, row) is _evaluate(negated_or, row)


@pytest.mark.parametrize(
    ("negated_query", "expanded_query"),
    [
        (
            "not (department is IT and salary > 50000)",
            "department is not IT or salary <= 50000",
        ),
        (
            "not (department is IT or salary > 50000)",
            "department is not IT and salary <= 50000",
        ),
    ],
    ids=["de-morgan-and", "de-morgan-or"],
)
def test_de_morgan_equivalences_hold_for_all_rows(
    negated_query: str,
    expanded_query: str,
) -> None:
    negated = parse(negated_query)
    expanded = parse(expanded_query)

    for row in ROWS:
        assert _evaluate(negated, row) is _evaluate(expanded, row), row
    assert _included(negated) == _included(expanded)


@pytest.mark.parametrize(
    ("positive_query", "negated_query"),
    [
        (
            "department is IT and salary > 50000",
            "not (department is IT and salary > 50000)",
        ),
        (
            "department is IT or salary > 50000",
            "not (department is IT or salary > 50000)",
        ),
    ],
    ids=["and", "or"],
)
def test_negated_group_is_the_exact_complement_of_the_positive_group(
    positive_query: str,
    negated_query: str,
) -> None:
    positive = parse(positive_query)
    negated = parse(negated_query)

    for row in ROWS:
        assert _evaluate(negated, row) is not _evaluate(positive, row), row


def test_group_negation_is_not_leaf_negation() -> None:
    group_negated = parse("not (department is IT and salary > 50000)")
    leaf_negated = parse("department is not IT and salary > 50000")

    assert _included(group_negated) == (1, 2, 3)
    assert _included(leaf_negated) == (2,)
    assert _included(group_negated) != _included(leaf_negated)


def test_nested_or_inside_and_group_is_evaluated() -> None:
    result = parse("department is IT and (salary > 100000 or salary < 50000)")

    group = result.condition_group
    assert isinstance(group, ConditionGroup)
    assert group.operator is LogicalOperator.AND
    assert group.negated is False
    nested = group.conditions[1]
    assert isinstance(nested, ConditionGroup)
    assert nested.operator is LogicalOperator.OR

    assert _included(result) == (1,)


def test_negated_between_is_the_complement_of_between() -> None:
    positive = parse("salary between 10000 and 50000")
    negative = parse("salary not between 10000 and 50000")

    condition = negative.conditions[0]
    assert condition.operator is ComparisonOperator.BETWEEN
    assert condition.negated is True

    assert _included(positive) == (1, 3)
    assert _included(negative) == (0, 2)
    for row in ROWS:
        assert _evaluate(negative, row) is not _evaluate(positive, row)
