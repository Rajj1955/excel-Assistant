"""End-to-end tests for the rules-first NLU pipeline.

These tests compose preprocessing, negation detection, condition parsing,
entity extraction and intent classification on natural business queries.
"""

from __future__ import annotations

import pytest

from excel_assistant.nlu import (
    detect_negation,
    interpret_query,
    parse_conditions,
    preprocess_query,
)
from excel_assistant.schemas.nlu import (
    ComparisonOperator,
    ConditionGroup,
    Intent,
    LogicalOperator,
    NegationScope,
    NLUResult,
)

pytestmark = pytest.mark.integration


@pytest.mark.parametrize(
    ("query", "intent"),
    [
        ("show employees where department is IT", Intent.FILTER_ROWS),
        ("salary over 50000", Intent.FILTER_ROWS),
        ("department not in IT, HR", Intent.FILTER_ROWS),
        ("sum salary", Intent.AGGREGATE),
        ("top 10 employees by salary descending", Intent.SORT_ROWS),
        ("write a formula in D2 that sums salary", Intent.FORMULA_WRITE),
        ("which columns are in the sheet", Intent.SCHEMA_QUERY),
        ("create a chart of salary by department", Intent.CREATE_CHART),
        ("pivot table of salary by department", Intent.PIVOT_SUMMARY),
        ("median salary", Intent.UNKNOWN),
    ],
)
def test_natural_language_journeys(query: str, intent: Intent) -> None:
    interpretation = interpret_query(query)
    result = interpretation.result

    assert result.intent is intent
    assert result.raw_query == query
    assert result.preprocessed_query is not None
    assert not (result.conditions and result.condition_group is not None)
    assert len(result.warnings) == len(set(result.warnings))


def test_all_negation_categories_survive_end_to_end() -> None:
    cases = {
        "not": "department is not IT",
        "no": "employees have no manager",
        "without": "staff without a manager",
        "excluding": "employees where department is IT excluding HR",
        "except": "employees except HR",
        "neither": "neither department is IT nor salary > 50000",
        "less than": "salary less than 50000",
        "greater than": "salary greater than 50000",
    }

    for cue, query in cases.items():
        preprocessed = preprocess_query(query)
        assert cue in preprocessed.normalized, query

        analysis = detect_negation(preprocessed)
        conditions = parse_conditions(preprocessed, negation=analysis)
        assert conditions.conditions or conditions.condition_group or (
            conditions.warnings
        ), f"negation evidence disappeared for {query!r}"


def test_scalar_negation_is_neq_end_to_end() -> None:
    result = interpret_query("department is not IT").result

    condition = result.conditions[0]
    assert condition.operator is ComparisonOperator.NEQ
    assert condition.value == "IT"
    assert condition.negated is False


def test_membership_negation_is_not_in_end_to_end() -> None:
    result = interpret_query("department not in IT, HR, Finance").result

    condition = result.conditions[0]
    assert condition.operator is ComparisonOperator.NOT_IN
    assert condition.values == ("IT", "HR", "Finance")


def test_negated_between_is_preserved_end_to_end() -> None:
    result = interpret_query("salary not between 10000 and 20000").result

    condition = result.conditions[0]
    assert condition.operator is ComparisonOperator.BETWEEN
    assert condition.negated is True
    assert condition.negation_scope is NegationScope.PREDICATE


def test_negated_compound_is_preserved_end_to_end() -> None:
    result = interpret_query(
        "not (department is IT and salary > 50000)"
    ).result

    group = result.condition_group
    assert isinstance(group, ConditionGroup)
    assert group.negated is True
    assert group.operator is LogicalOperator.AND
    assert result.conditions == ()


def test_ambiguous_exclusion_requests_clarification() -> None:
    interpretation = interpret_query(
        "show employees where department is IT and salary > 50000 excluding HR"
    )

    assert any(
        warning.startswith("ambiguous-exclusion-field")
        for warning in interpretation.warnings
    )
    assert any(
        entity.value == "HR" for entity in interpretation.result.entities
    )


def test_filter_and_sort_compose_in_one_query() -> None:
    interpretation = interpret_query(
        "show employees where department is IT and salary > 50000 "
        "sorted by salary descending"
    )
    result = interpretation.result

    assert len(result.conditions) == 2
    assert len(result.sorts) == 1
    assert result.sorts[0].direction.value == "descending"
    assert result.sorts[0].field is not None
    assert result.sorts[0].field.raw_text == "salary"


def test_operation_negation_is_never_executable_evidence() -> None:
    interpretation = interpret_query("do not sum salary")

    assert interpretation.result.modifiers.negated is True
    assert (
        interpretation.result.modifiers.negation_scope
        is NegationScope.OPERATION
    )
    assert any(
        warning.startswith("operation-negated")
        for warning in interpretation.warnings
    )


def test_unsupported_aggregate_is_not_silently_substituted() -> None:
    interpretation = interpret_query("median salary")

    assert interpretation.result.aggregate_function is None
    assert interpretation.result.intent is Intent.UNKNOWN
    assert any(
        "median" in warning and "will not be mapped" in warning
        for warning in interpretation.warnings
    )


def test_future_intent_is_recognised_not_substituted() -> None:
    interpretation = interpret_query("create a bar chart of salary")

    assert interpretation.result.intent is Intent.CREATE_CHART
    assert interpretation.result.intent is not Intent.FILTER_ROWS


def test_result_round_trips_through_json() -> None:
    original = interpret_query(
        "not (department is IT and salary > 50000)"
    ).result

    dumped = original.model_dump(mode="json")
    restored = NLUResult.model_validate(dumped)

    assert restored == original


def test_rule_layer_is_deterministic() -> None:
    query = "top 10 employees by salary descending"

    assert interpret_query(query) == interpret_query(query)
