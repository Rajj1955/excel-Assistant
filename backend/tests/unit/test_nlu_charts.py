"""Checkpoint 1: pure chart-spec evidence extracted by the rules layer."""

from __future__ import annotations

import pytest

from excel_assistant.nlu.rules import interpret_query
from excel_assistant.schemas.nlu import (
    ChartKind,
    EntityKind,
    Intent,
    NLUResult,
)

pytestmark = pytest.mark.unit


def _chart(query: str):
    result = interpret_query(query).result
    assert result.intent is Intent.CREATE_CHART
    assert result.chart is not None
    return result


def test_bar_chart_extracts_one_category_and_one_value() -> None:
    result = _chart("create a bar chart of salary by department")
    spec = result.chart

    assert spec.chart_type is ChartKind.BAR
    assert spec.category_field is not None
    assert spec.category_field.kind is EntityKind.COLUMN
    assert spec.category_field.value == "department"
    assert [field.value for field in spec.value_fields] == ["salary"]
    assert spec.title is None
    assert spec.warnings == ()
    assert result.warnings == ()


def test_column_chart_extracts_multiple_values_and_original_title_case() -> None:
    spec = _chart(
        'column chart showing salary and bonus by department with title "Pay by Team"'
    ).chart

    assert spec.chart_type is ChartKind.COLUMN
    assert [field.value for field in spec.value_fields] == ["salary", "bonus"]
    assert spec.category_field is not None
    assert spec.category_field.value == "department"
    assert spec.title == "Pay by Team"
    assert spec.warnings == ()


def test_line_chart_accepts_over_as_a_category_separator() -> None:
    spec = _chart("line chart of revenue over month").chart

    assert spec.chart_type is ChartKind.LINE
    assert [field.value for field in spec.value_fields] == ["revenue"]
    assert spec.category_field is not None
    assert spec.category_field.value == "month"


@pytest.mark.parametrize("query", ["pie", "doughnut", "scatter", "area"])
def test_unsupported_chart_types_are_withheld_not_substituted(query: str) -> None:
    spec = _chart(f"{query} chart of salary by department").chart

    assert spec.chart_type is None
    assert spec.value_fields[0].value == "salary"
    assert spec.category_field is not None
    assert spec.category_field.value == "department"
    assert any(
        warning.startswith("unsupported-chart-type:") for warning in spec.warnings
    )


def test_missing_type_and_category_are_reported_without_guessing() -> None:
    result = _chart("draw a chart of revenue")

    assert result.chart is not None
    assert result.chart.chart_type is None
    assert result.chart.category_field is None
    assert [field.value for field in result.chart.value_fields] == ["revenue"]
    assert any(
        warning.startswith("missing-chart-type:") for warning in result.warnings
    )
    assert any(
        warning.startswith("missing-chart-category:") for warning in result.warnings
    )


def test_multiple_chart_types_are_ambiguous() -> None:
    spec = _chart("bar column chart of salary by department").chart

    assert spec.chart_type is None
    assert any(
        warning.startswith("ambiguous-chart-evidence:") for warning in spec.warnings
    )


def test_chart_spec_round_trips_through_json() -> None:
    original = interpret_query("bar chart of salary by department").result
    restored = NLUResult.model_validate(original.model_dump(mode="json"))

    assert restored == original
    assert restored.chart is not None
    assert restored.chart.chart_type is ChartKind.BAR


def test_non_chart_intent_has_no_chart_evidence() -> None:
    result = interpret_query("sum salary by department").result

    assert result.chart is None
