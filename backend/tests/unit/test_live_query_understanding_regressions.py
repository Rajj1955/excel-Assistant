"""Regressions for the four live business queries and close paraphrases."""

from __future__ import annotations

import pytest

from excel_assistant.config import AppConfig, OrchestrationConfig
from excel_assistant.confidence import orchestrate_query
from excel_assistant.nlu import interpret_query
from excel_assistant.schemas.nlu import EntityKind, Intent

pytestmark = pytest.mark.unit


def _static_config(config: AppConfig) -> AppConfig:
    return config.model_copy(
        update={"orchestration": OrchestrationConfig(semantic_enabled=False)}
    )


def _values(query: str) -> tuple[str, ...]:
    result = interpret_query(query).result
    return tuple(
        str(entity.value)
        for entity in result.entities
        if entity.kind is EntityKind.VALUE and entity.value is not None
    )


def _fields(query: str) -> tuple[str, ...]:
    result = interpret_query(query).result
    return tuple(
        str(entity.value)
        for entity in result.entities
        if entity.kind is EntityKind.COLUMN and entity.value is not None
    )


def _sorts(query: str) -> tuple[tuple[str | None, str, int | None], ...]:
    result = interpret_query(query).result
    return tuple(
        (sort.field.value if sort.field else None, sort.direction.value, sort.limit)
        for sort in result.sorts
    )


@pytest.mark.parametrize(
    ("query", "intent", "aggregate", "values", "sorts"),
    [
        (
            "Calculate the average salary of employees in the IT department.",
            "aggregate",
            "average",
            ("IT",),
            (),
        ),
        (
            "Show employees in Bangalore sorted by salary in descending order.",
            "sort_rows",
            None,
            ("Bangalore",),
            (("salary", "descending", None),),
        ),
        (
            "Calculate total revenue for Bangalore in January.",
            "aggregate",
            "sum",
            ("Bangalore", "January"),
            (),
        ),
        (
            "Show the five employees with the highest salary.",
            "sort_rows",
            None,
            (),
            (("salary", "descending", 5),),
        ),
    ],
)
def test_exact_live_queries_produce_clean_routable_evidence(
    config: AppConfig,
    query: str,
    intent: str,
    aggregate: str | None,
    values: tuple[str, ...],
    sorts: tuple[tuple[str | None, str, int | None], ...],
) -> None:
    result = interpret_query(query).result

    assert result.intent.value == intent
    assert (result.aggregate_function.value if result.aggregate_function else None) == (
        aggregate
    )
    assert result.conditions == ()
    assert _values(query) == values
    assert _sorts(query) == sorts

    decision = orchestrate_query(query, config=_static_config(config))
    assert decision.decision.value == "proceed"
    assert decision.model_prediction is None


@pytest.mark.parametrize(
    ("query", "values", "sorts"),
    [
        ("average salary of employees in IT", ("IT",), ()),
        ("total revenue for Bangalore in January", ("Bangalore", "January"), ()),
        (
            "Show employees in Bangalore ordered by Salary descending",
            ("Bangalore",),
            (("salary", "descending", None),),
        ),
        ("Show the top five employees by salary", (), (("salary", "descending", 5),)),
        (
            "Show ten employees with the highest salary",
            (),
            (("salary", "descending", 10),),
        ),
    ],
)
def test_paraphrased_value_and_count_queries_route_to_proceed(
    config: AppConfig,
    query: str,
    values: tuple[str, ...],
    sorts: tuple[tuple[str | None, str, int | None], ...],
) -> None:
    result = interpret_query(query).result

    assert result.conditions == ()
    assert _values(query) == values
    assert _sorts(query) == sorts
    decision = orchestrate_query(query, config=_static_config(config))
    assert decision.decision.value == "proceed"


@pytest.mark.parametrize(
    ("query", "expected_fields"),
    [
        (
            "Calculate the average salary of employees in the IT department.",
            ("salary",),
        ),
        (
            "Show employees in Bangalore sorted by salary in descending order.",
            ("salary",),
        ),
        ("Calculate total revenue for Bangalore in January.", ("revenue",)),
        ("Show the five employees with the highest salary.", ("salary",)),
    ],
)
def test_multiword_aggregate_cues_never_become_column_entities(
    query: str, expected_fields: tuple[str, ...]
) -> None:
    assert _fields(query) == expected_fields


def test_one_word_total_field_remains_a_valid_column_reference() -> None:
    result = interpret_query("show rows where total is 5").result

    assert [(condition.field.value, condition.value) for condition in result.conditions] == [
        ("total", 5)
    ]
    assert "total" in _fields("show rows where total is 5")


def test_bare_superlative_keeps_a_single_row_limit() -> None:
    assert _sorts("employee with the highest salary") == (
        ("salary", "descending", 1),
    )


def test_high_confidence_semantic_cannot_clear_unresolved_evidence(
    config: AppConfig, make_prediction, stub_predictor
) -> None:
    query = "show employees in IT"
    semantic_config = config.model_copy(
        update={"orchestration": OrchestrationConfig(semantic_enabled=True)}
    )
    predictor = stub_predictor(
        make_prediction(Intent.FILTER_ROWS, calibrated=0.99, gap=0.95)
    )

    decision = orchestrate_query(
        query, config=semantic_config, predictor=predictor
    )

    assert decision.decision.value == "clarify"
    assert any(
        warning.startswith("unresolved-filter-field:") for warning in decision.result.warnings
    )
    assert any("preserved-warning" in note for note in decision.confidence.notes)


def test_unanchored_value_only_filter_still_clarifies(config: AppConfig) -> None:
    query = "show employees in IT"
    result = interpret_query(query).result

    assert result.conditions == ()
    assert any(
        warning.startswith("unresolved-filter-field:") for warning in result.warnings
    )
    decision = orchestrate_query(query, config=_static_config(config))
    assert decision.decision.value == "clarify"


def test_explicit_filter_fields_stay_explicit_conditions(config: AppConfig) -> None:
    query = "sum revenue where location is Bangalore and month is January"
    result = interpret_query(query).result

    predicates = [
        (condition.field.value, condition.value) for condition in result.conditions
    ]
    assert predicates == [("location", "Bangalore"), ("month", "January")]
    assert not any(
        warning.startswith("unresolved-filter-field:") for warning in result.warnings
    )
    decision = orchestrate_query(query, config=_static_config(config))
    assert decision.decision.value == "proceed"
