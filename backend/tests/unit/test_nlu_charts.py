"""Phase 3: pure chart-spec evidence extracted by the rules layer."""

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


@pytest.mark.parametrize(
    "query",
    [
        "scatter chart of salary by department",
        "bubble chart of salary by department",
    ],
)
def test_unsupported_chart_types_are_withheld_not_substituted(query: str) -> None:
    spec = _chart(query).chart

    assert spec.chart_type is None
    assert spec.value_fields[0].value == "salary"
    assert spec.category_field is not None
    assert spec.category_field.value == "department"
    unsupported_warnings = [
        warning
        for warning in spec.warnings
        if warning.startswith("unsupported-chart-type:")
    ]
    assert len(unsupported_warnings) == 1
    assert "scatter and bubble charts are not supported" in unsupported_warnings[0]
    assert (
        "only bar, column, line, pie, doughnut and area charts are supported"
        in unsupported_warnings[0]
    )
    assert "No chart was created or substituted" in unsupported_warnings[0]
    assert not any(
        warning.startswith("missing-chart-type:") for warning in spec.warnings
    )


@pytest.mark.parametrize(
    ("query", "expected_type"),
    [
        ("pie chart of salary by department", ChartKind.PIE),
        ("pie graph of salary by department", ChartKind.PIE),
        ("pie plot of salary by department", ChartKind.PIE),
        ("doughnut chart of salary by department", ChartKind.DOUGHNUT),
        ("donut chart of salary by department", ChartKind.DOUGHNUT),
        ("area chart of salary by department", ChartKind.AREA),
        ("area graph of salary by department", ChartKind.AREA),
        ("area plot of salary by department", ChartKind.AREA),
    ],
)
def test_new_supported_chart_types_extract_field_evidence(
    query: str, expected_type: ChartKind
) -> None:
    result = _chart(query)
    spec = result.chart

    assert spec.chart_type is expected_type
    assert [field.value for field in spec.value_fields] == ["salary"]
    assert spec.category_field is not None
    assert spec.category_field.value == "department"
    assert spec.title is None
    assert spec.warnings == ()
    assert result.warnings == ()


@pytest.mark.parametrize(
    "query",
    [
        "create a chart of area by department",
        "visualize area by department",
        "visualize revenue by area chart",
    ],
)
def test_bare_or_category_area_does_not_select_area_type(query: str) -> None:
    spec = _chart(query).chart

    assert spec.chart_type is None
    assert any(
        warning.startswith("missing-chart-type:") for warning in spec.warnings
    )


def test_unsupported_type_blocks_supported_type_without_substitution() -> None:
    spec = _chart("pie chart and scatter chart of salary by department").chart

    assert spec.chart_type is None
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


@pytest.mark.parametrize(
    "query",
    [
        "bar column chart of salary by department",
        "bar and area chart of salary by department",
        "pie chart and line chart of salary by department",
    ],
)
def test_multiple_chart_types_are_ambiguous(query: str) -> None:
    spec = _chart(query).chart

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


def test_new_chart_type_round_trips_through_json() -> None:
    original = interpret_query("area chart of salary by department").result
    restored = NLUResult.model_validate(original.model_dump(mode="json"))

    assert restored == original
    assert restored.chart is not None
    assert restored.chart.chart_type is ChartKind.AREA


def test_non_chart_intent_has_no_chart_evidence() -> None:
    result = interpret_query("sum salary by department").result

    assert result.chart is None
