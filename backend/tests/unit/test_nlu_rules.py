"""Rules-first intent classification and NLU orchestration tests."""

from __future__ import annotations

import pytest

from excel_assistant.errors import EmptyQueryError
from excel_assistant.nlu.rules import (
    INTENT_RULES,
    RuleEngine,
    RuleInterpretation,
    interpret_query,
)
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    EntityKind,
    Intent,
    NLULayer,
    NegationScope,
    ReferenceKind,
    SortDirection,
    SuperlativeKind,
)

pytestmark = pytest.mark.unit


def interpret(query: str) -> RuleInterpretation:
    return interpret_query(query)


def test_filter_intent_and_rule_evidence() -> None:
    interpretation = interpret("show employees where department is IT")

    assert interpretation.result.intent is Intent.FILTER_ROWS
    assert "filter-where" in interpretation.matched_rule_ids
    assert interpretation.intent_confidence == pytest.approx(0.9)
    assert interpretation.intent_top_two_gap is None


@pytest.mark.parametrize(
    ("query", "function"),
    [
        ("sum salary", AggregateFunction.SUM),
        ("what is the average salary", AggregateFunction.AVERAGE),
        ("count employees", AggregateFunction.COUNT),
        ("minimum salary", AggregateFunction.MIN),
        ("maximum salary", AggregateFunction.MAX),
    ],
)
def test_aggregate_intents(
    query: str,
    function: AggregateFunction,
) -> None:
    interpretation = interpret(query)

    assert interpretation.result.intent is Intent.AGGREGATE
    assert interpretation.result.aggregate_function is function


def test_minimum_and_maximum_are_not_row_selections() -> None:
    for query in ("minimum salary", "maximum salary"):
        interpretation = interpret(query)
        assert interpretation.result.sorts == ()
        assert interpretation.result.modifiers.superlative is None


def test_sort_intent_and_spec() -> None:
    interpretation = interpret("sort employees by salary descending")

    assert interpretation.result.intent is Intent.SORT_ROWS
    assert len(interpretation.result.sorts) == 1
    sort = interpretation.result.sorts[0]
    assert sort.field is not None
    assert sort.field.raw_text == "salary"
    assert sort.direction is SortDirection.DESCENDING
    assert sort.limit is None


def test_top_limit_is_attached_to_the_sort() -> None:
    interpretation = interpret("top 10 employees by salary descending")

    assert interpretation.result.intent is Intent.SORT_ROWS
    sort = interpretation.result.sorts[0]
    assert sort.field is not None
    assert sort.field.raw_text == "salary"
    assert sort.direction is SortDirection.DESCENDING
    assert sort.limit == 10


def test_superlative_row_selection() -> None:
    interpretation = interpret("employees with the highest salary")

    assert interpretation.result.intent is Intent.SORT_ROWS
    assert interpretation.result.modifiers.superlative is SuperlativeKind.HIGHEST
    sort = interpretation.result.sorts[0]
    assert sort.field is not None
    assert sort.field.raw_text == "salary"
    assert sort.direction is SortDirection.DESCENDING
    assert sort.limit == 1


def test_direction_only_sort_uses_the_aggregate_output() -> None:
    interpretation = interpret("sum salary sorted descending")

    assert interpretation.result.intent is Intent.AGGREGATE
    assert len(interpretation.result.sorts) == 1
    sort = interpretation.result.sorts[0]
    assert sort.field is None
    assert sort.direction is SortDirection.DESCENDING


def test_formula_write_beats_aggregate() -> None:
    interpretation = interpret("write a formula in D2 that sums salary")

    assert interpretation.result.intent is Intent.FORMULA_WRITE
    assert interpretation.result.conditions == ()
    assert interpretation.result.condition_group is None


def test_schema_query_suppresses_condition_evidence() -> None:
    interpretation = interpret("which columns are in the sheet")

    assert interpretation.result.intent is Intent.SCHEMA_QUERY
    assert interpretation.result.conditions == ()
    assert interpretation.result.condition_group is None


@pytest.mark.parametrize(
    ("query", "intent"),
    [
        ("vlookup salary from the Employees sheet", Intent.LOOKUP),
        ("create a bar chart of salary by department", Intent.CREATE_CHART),
        ("pivot table of salary by department", Intent.PIVOT_SUMMARY),
        ("show total salary for each department", Intent.PIVOT_SUMMARY),
    ],
)
def test_future_phase_intents_are_recognised(
    query: str,
    intent: Intent,
) -> None:
    interpretation = interpret(query)

    assert interpretation.result.intent is intent


def test_unsupported_aggregate_is_unknown_and_not_substituted() -> None:
    interpretation = interpret("median salary")

    assert interpretation.result.intent is Intent.UNKNOWN
    assert interpretation.result.aggregate_function is None
    assert any(
        warning.startswith("unsupported-aggregate")
        for warning in interpretation.warnings
    )


def test_operation_negation_sets_the_modifier_and_warns_once() -> None:
    interpretation = interpret("do not sum salary")

    modifiers = interpretation.result.modifiers
    assert modifiers.negated is True
    assert modifiers.negation_scope is NegationScope.OPERATION
    assert interpretation.result.intent is Intent.AGGREGATE
    assert (
        sum(
            warning.startswith("operation-negated")
            for warning in interpretation.warnings
        )
        == 1
    )


def test_aggregate_comparison_selects_filter_rows() -> None:
    interpretation = interpret(
        "employees earning more than the average salary"
    )

    assert interpretation.result.intent is Intent.FILTER_ROWS
    assert interpretation.result.conditions == ()
    comparison = interpretation.result.modifiers.comparison
    assert comparison is not None
    assert comparison.reference_kind is ReferenceKind.AGGREGATE
    assert comparison.reference_aggregate is AggregateFunction.AVERAGE
    assert any(
        warning.startswith("aggregate-comparison")
        for warning in interpretation.warnings
    )


def test_entities_cover_columns_values_and_numbers() -> None:
    interpretation = interpret("department is IT and salary > 50000")

    kinds = {entity.kind for entity in interpretation.result.entities}
    assert EntityKind.COLUMN in kinds
    assert EntityKind.VALUE in kinds
    assert EntityKind.NUMBER in kinds
    assert any(
        entity.kind is EntityKind.COLUMN and entity.raw_text == "department"
        for entity in interpretation.result.entities
    )
    assert any(
        entity.kind is EntityKind.VALUE and entity.value == "IT"
        for entity in interpretation.result.entities
    )


def test_sheet_entity_is_extracted() -> None:
    interpretation = interpret("show salary in the Employees sheet")

    assert any(
        entity.kind is EntityKind.SHEET and entity.raw_text == "Employees"
        for entity in interpretation.result.entities
    )


def test_quoted_sheet_name_entity_is_extracted() -> None:
    interpretation = interpret("which columns are in the sheet 'Q1 Data'")

    assert interpretation.result.intent is Intent.SCHEMA_QUERY
    assert any(
        entity.kind is EntityKind.SHEET
        and entity.raw_text == "Q1 Data"
        and entity.value == "q1 data"
        for entity in interpretation.result.entities
    )


def test_missing_value_query_is_filter_rows() -> None:
    interpretation = interpret("staff with no manager")

    assert interpretation.result.intent is Intent.FILTER_ROWS
    assert any(
        entity.kind is EntityKind.COLUMN and entity.raw_text == "manager"
        for entity in interpretation.result.entities
    )
    assert any(
        warning.startswith("missing-value-filter")
        for warning in interpretation.warnings
    )


def test_threshold_query_is_filter_rows_with_number_evidence() -> None:
    interpretation = interpret("employees making 50k or more")

    assert interpretation.result.intent is Intent.FILTER_ROWS
    assert any(
        entity.kind is EntityKind.NUMBER and entity.value == 50000
        for entity in interpretation.result.entities
    )
    assert any(
        warning.startswith("unresolved-filter-field")
        for warning in interpretation.warnings
    )


@pytest.mark.parametrize(
    "query",
    [
        "what is the average salary",
        "write a formula in D2 that sums salary",
        "which columns are in the sheet",
    ],
)
def test_command_phrases_do_not_create_bogus_conditions(query: str) -> None:
    interpretation = interpret(query)

    assert interpretation.result.conditions == ()
    assert interpretation.result.condition_group is None


def test_rule_engine_returns_a_layer_tagged_result() -> None:
    interpretation = RuleEngine().interpret("sum salary")

    assert interpretation.result.layer is NLULayer.RULES
    assert interpretation.result.raw_query == "sum salary"
    assert interpretation.result.preprocessed_query == "sum salary"


def test_candidates_are_sorted_and_gap_is_bounded() -> None:
    interpretation = interpret("how many rows are there")

    candidates = interpretation.candidates
    assert len(candidates) >= 2
    confidences = [candidate.confidence for candidate in candidates]
    assert confidences == sorted(confidences, reverse=True)
    gap = interpretation.intent_top_two_gap
    assert gap is not None
    assert 0.0 <= gap <= 1.0


def test_intent_rule_ids_are_unique() -> None:
    rule_ids = [rule.rule_id for rule in INTENT_RULES]

    assert len(rule_ids) == len(set(rule_ids))


def test_empty_query_raises() -> None:
    with pytest.raises(EmptyQueryError):
        interpret_query("   ")
