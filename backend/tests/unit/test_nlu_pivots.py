"""Phase 4A: pure pivot-spec evidence extracted by the rules layer."""

from __future__ import annotations

import pytest

from excel_assistant.enums import OutputMode
from excel_assistant.nlu.pivots import parse_pivot_evidence
from excel_assistant.nlu.preprocessing import preprocess_query
from excel_assistant.nlu.rules import interpret_query
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ComparisonOperator,
    ConditionGroup,
    ConditionSpec,
    DetectedEntity,
    EntityKind,
    Intent,
    LogicalOperator,
    NLUResult,
    NegationScope,
)

pytestmark = pytest.mark.unit


def _pivot(query: str):
    result = interpret_query(query).result
    assert result.intent is Intent.PIVOT_SUMMARY
    assert result.pivot is not None
    return result


def test_minimal_pivot_extracts_rows_and_values_without_invented_metadata() -> None:
    result = _pivot("pivot table of salary by department")
    spec = result.pivot

    assert [field.value for field in spec.rows] == ["department"]
    assert spec.columns == ()
    assert [item.field.value for item in spec.values] == ["salary"]
    assert all(item.function is None for item in spec.values)
    assert spec.filters == ()
    assert spec.output_mode is None
    assert spec.totals.rows is None
    assert spec.totals.columns is None
    assert spec.totals.grand is None
    assert spec.warnings == ()
    assert result.warnings == ()


def test_explicit_aggregates_and_summary_output_mode_are_preserved() -> None:
    spec = _pivot(
        "summary table of sum salary and average bonus by department"
    ).pivot

    assert spec.output_mode is OutputMode.SUMMARY_TABLE
    assert [
        (item.field.value, item.function) for item in spec.values
    ] == [
        ("salary", AggregateFunction.SUM),
        ("bonus", AggregateFunction.AVERAGE),
    ]
    assert spec.warnings == ()


def test_column_dimension_and_multiple_row_fields_are_extracted() -> None:
    spec = _pivot(
        "pivot table of salary by department and region columns level"
    ).pivot

    assert [field.value for field in spec.rows] == ["department", "region"]
    assert [field.value for field in spec.columns] == ["level"]
    assert [item.field.value for item in spec.values] == ["salary"]
    assert spec.warnings == ()


def test_flat_filter_evidence_is_preserved_without_absorbing_the_row() -> None:
    spec = _pivot("pivot salary by department where region = IT").pivot

    assert [field.value for field in spec.rows] == ["department"]
    assert len(spec.filters) == 1
    assert spec.filters[0].field.value == "region"
    assert spec.filters[0].operator is ComparisonOperator.EQ
    assert spec.filters[0].value == "IT"
    assert spec.warnings == ()


def test_recipe_only_is_rejected_without_selecting_an_output_mode() -> None:
    spec = _pivot("pivot salary by department with recipe only").pivot

    assert spec.output_mode is None
    assert any(
        warning.startswith("unsupported-pivot-output-mode:")
        for warning in spec.warnings
    )
    assert not any(
        warning.startswith("ambiguous-pivot-evidence:") for warning in spec.warnings
    )


def test_summary_and_recipe_only_together_still_reject_recipe_only() -> None:
    spec = _pivot(
        "summary table of salary by department and recipe only"
    ).pivot

    assert spec.output_mode is None
    assert any(
        warning.startswith("unsupported-pivot-output-mode:")
        for warning in spec.warnings
    )


def test_unsupported_aggregate_is_reported_and_never_substituted() -> None:
    result = interpret_query("pivot table of median salary by department").result

    assert result.intent is Intent.UNKNOWN
    assert result.pivot is not None
    assert [item.field.value for item in result.pivot.values] == ["salary"]
    assert all(item.function is None for item in result.pivot.values)
    assert any(
        warning.startswith("unsupported-pivot-aggregate:")
        for warning in result.pivot.warnings
    )
    # The existing rules-layer rejection remains authoritative.
    assert any(
        warning.startswith("unsupported-aggregate:") for warning in result.warnings
    )


@pytest.mark.parametrize(
    ("query", "warning_prefix"),
    [
        ("pivot table of salary", "missing-pivot-row:"),
        ("pivot table by department", "missing-pivot-value:"),
    ],
)
def test_missing_fields_are_reported_without_guessing(
    query: str, warning_prefix: str
) -> None:
    spec = _pivot(query).pivot

    assert any(warning.startswith(warning_prefix) for warning in spec.warnings)


@pytest.mark.parametrize(
    "query",
    [
        "pivot table of salary by department by region",
        "pivot table of salary by department with grand total "
        "and without grand total",
    ],
)
def test_ambiguous_evidence_is_withheld(query: str) -> None:
    spec = _pivot(query).pivot

    assert any(
        warning.startswith("ambiguous-pivot-evidence:") for warning in spec.warnings
    )


def test_grouped_filter_evidence_is_withheld() -> None:
    condition = ConditionSpec(
        field=DetectedEntity(
            kind=EntityKind.COLUMN,
            raw_text="region",
            value="region",
        ),
        operator=ComparisonOperator.EQ,
        value="IT",
    )
    group = ConditionGroup(
        operator=LogicalOperator.AND,
        conditions=(condition,),
        negated=True,
        negation_scope=NegationScope.PREDICATE,
    )
    parsed = parse_pivot_evidence(
        preprocess_query("pivot salary by department"),
        condition_group=group,
    )

    assert parsed.spec.filters == ()
    assert any(
        warning.startswith("ambiguous-pivot-evidence:") for warning in parsed.warnings
    )


def test_pivot_parsing_is_deterministic_and_json_round_trips() -> None:
    query = "summary table of sum salary and total bonus by department columns region"
    first = interpret_query(query).result
    second = interpret_query(query).result

    assert first == second
    restored = NLUResult.model_validate(first.model_dump(mode="json"))
    assert restored == first
    assert restored.pivot is not None
    assert restored.pivot.output_mode is OutputMode.SUMMARY_TABLE


def test_grouped_aggregate_without_pivot_cue_extracts_evidence() -> None:
    spec = _pivot("sum salary by department").pivot

    assert [field.value for field in spec.rows] == ["department"]
    assert [(item.field.value, item.function) for item in spec.values] == [
        ("salary", AggregateFunction.SUM)
    ]
    assert spec.warnings == ()


def test_chart_and_non_pivot_intents_have_no_pivot_evidence() -> None:
    chart = interpret_query("bar chart of salary by department").result
    schema = interpret_query("which columns are in the sheet").result

    assert chart.pivot is None
    assert chart.chart is not None
    assert schema.pivot is None


def test_negative_totals_never_create_conflicting_positive_evidence() -> None:
    grand = _pivot("pivot sum salary by department without grand totals")
    columns = _pivot("pivot sum salary by department with no column totals")
    all_totals = _pivot("pivot sum salary by department with no totals")

    assert grand.pivot.totals.grand is False
    assert grand.pivot.warnings == ()
    assert columns.pivot.totals.columns is False
    assert columns.pivot.warnings == ()
    assert all_totals.pivot.totals.rows is False
    assert all_totals.pivot.totals.columns is False
    assert all_totals.pivot.totals.grand is False
    assert all_totals.warnings == ()


def test_same_field_distinct_aggregates_are_preserved() -> None:
    result = _pivot("pivot sum salary and count salary by department")

    assert [(item.field.value, item.function) for item in result.pivot.values] == [
        ("salary", AggregateFunction.SUM),
        ("salary", AggregateFunction.COUNT),
    ]
    assert result.warnings == ()


def test_genuine_missing_value_filters_are_still_preserved() -> None:
    first = interpret_query("employees with no manager").result
    second = interpret_query("rows without manager").result
    totals = interpret_query("rows without grand totals").result

    assert any(warning.startswith("missing-value-filter:") for warning in first.warnings)
    assert any(warning.startswith("missing-value-filter:") for warning in second.warnings)
    assert not any(
        warning.startswith("missing-value-filter:") for warning in totals.warnings
    )
