"""Negation detection and scope classification tests.

These tests pin the distinction between operation, predicate and value
negation, and between real negation cues and comparison idioms that merely
contain words such as ``no`` or ``not``.
"""

from __future__ import annotations

import pytest

from excel_assistant.nlu.negation import (
    NegationAnalysis,
    comparison_operator,
    detect_negation,
)
from excel_assistant.nlu.preprocessing import preprocess_query
from excel_assistant.schemas.nlu import ComparisonOperator, NegationScope

pytestmark = pytest.mark.unit


def analyse(query: str) -> NegationAnalysis:
    return detect_negation(preprocess_query(query))


def test_scalar_predicate_negation_scope() -> None:
    analysis = analyse("department is not IT")

    assert analysis.has_negation is True
    assert len(analysis.markers) == 1
    marker = analysis.markers[0]
    assert marker.cue == "is not"
    assert marker.scope is NegationScope.PREDICATE


def test_membership_negation_scope() -> None:
    analysis = analyse("department not in IT, HR")

    marker = next(item for item in analysis.markers if "not in" in item.cue)
    assert marker.scope is NegationScope.VALUE
    assert analysis.operation_negated is False


def test_exclusion_cue_scope() -> None:
    analysis = analyse("employees excluding HR")

    assert [marker.cue for marker in analysis.markers] == ["excluding"]
    assert analysis.markers[0].scope is NegationScope.VALUE


def test_operation_negation_scope() -> None:
    analysis = analyse("do not sum salary")

    assert analysis.operation_negated is True
    marker = analysis.markers_for(NegationScope.OPERATION)[0]
    assert marker.cue == "do not sum"


def test_never_show_is_operation_negation() -> None:
    analysis = analyse("never show salary below 50000")

    marker = analysis.markers_for(NegationScope.OPERATION)[0]
    assert marker.cue == "never show"


@pytest.mark.parametrize(
    ("query", "operator"),
    [
        ("salary no less than 50000", ComparisonOperator.GTE),
        ("salary not less than 50000", ComparisonOperator.GTE),
        ("salary no more than 50000", ComparisonOperator.LTE),
        ("salary not more than 50000", ComparisonOperator.LTE),
        ("salary no greater than 50000", ComparisonOperator.LTE),
        ("salary at least 50000", ComparisonOperator.GTE),
        ("salary at most 50000", ComparisonOperator.LTE),
        ("salary greater than 50000", ComparisonOperator.GT),
        ("salary less than 50000", ComparisonOperator.LT),
    ],
)
def test_comparison_idioms_are_not_treated_as_negation(
    query: str,
    operator: ComparisonOperator,
) -> None:
    analysis = analyse(query)

    assert any(phrase.operator is operator for phrase in analysis.comparison_phrases)
    assert not any(
        marker.cue.startswith(("no", "not")) for marker in analysis.markers
    ), "comparison idioms must not be recorded as negation cues"


def test_not_only_is_not_negation() -> None:
    analysis = analyse("not only salary but also bonus")

    assert analysis.has_negation is False


def test_no_of_phrase_is_not_negation() -> None:
    analysis = analyse("count of no. of items")

    assert analysis.has_negation is False


def test_neither_nor_is_compound_negation() -> None:
    analysis = analyse("neither department is IT nor salary > 50000")

    assert analysis.compound_negation is True
    assert analysis.operation_negated is False
    assert any(marker.cue.startswith("neither") for marker in analysis.markers)


def test_negated_expression_is_detected() -> None:
    analysis = analyse("don't show rows where department is IT")

    assert analysis.compound_negation is True
    predicate_markers = analysis.markers_for(NegationScope.PREDICATE)
    assert any("do not show" in marker.cue for marker in predicate_markers)


def test_have_no_manager_is_negation() -> None:
    analysis = analyse("employees have no manager")

    marker = analysis.markers[0]
    assert marker.cue == "no"
    assert marker.scope is NegationScope.PREDICATE


def test_covers_and_markers_for() -> None:
    analysis = analyse("department is not IT and salary > 50000")
    marker = analysis.markers[0]

    assert analysis.covers(marker.start, marker.end) is True
    assert analysis.covers(0, len("department")) is False
    assert analysis.markers_for(NegationScope.PREDICATE) == (marker,)
    assert analysis.markers_for(NegationScope.OPERATION) == ()


def test_comparison_operator_helper() -> None:
    assert comparison_operator("no less than") is ComparisonOperator.GTE
    assert comparison_operator("not more than") is ComparisonOperator.LTE
    assert comparison_operator("greater than") is ComparisonOperator.GT
    assert comparison_operator("over") is ComparisonOperator.GT
    assert comparison_operator("not a comparison") is None


def test_query_without_negation_has_empty_analysis() -> None:
    analysis = analyse("show salary in the employees sheet")

    assert analysis.has_negation is False
    assert analysis.comparison_phrases == ()
    assert analysis.compound_negation is False
    assert analysis.operation_negated is False


def test_marker_spans_point_into_the_normalized_query() -> None:
    query = "show employees where department is not IT"
    preprocessed = preprocess_query(query)
    analysis = detect_negation(preprocessed)
    marker = analysis.markers[0]

    assert preprocessed.normalized[marker.start : marker.end] == marker.cue
    assert preprocessed.original_text(marker.start, marker.end) == "is not"
