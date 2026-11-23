"""Deterministic workbook-aware field resolution."""

from __future__ import annotations

import pytest

from excel_assistant.errors import PlanningError
from excel_assistant.planning import FieldResolver
from excel_assistant.schemas.nlu import DetectedEntity, EntityKind, ResolvedEntity, ResolutionStage
from excel_assistant.schemas.planning import PlanRejectionReason
from tests.planning_helpers import make_column, make_schema

pytestmark = pytest.mark.unit


def _entity(text: str) -> DetectedEntity:
    return DetectedEntity(
        kind=EntityKind.COLUMN,
        raw_text=text,
        value=text,
        confidence=0.95,
    )


def test_exact_structural_key_wins(config) -> None:
    schema = make_schema()
    resolver = FieldResolver(config, schema)
    field = resolver.resolve(
        DetectedEntity(
            kind=EntityKind.COLUMN,
            raw_text="Employees!A",
            value="Employees!A",
            confidence=0.95,
        )
    )
    assert field.key == "Employees!A"
    assert resolver.traces[0].stage is ResolutionStage.EXACT
    assert resolver.traces[0].selected_key == "Employees!A"


def test_alias_resolution_uses_configured_aliases(config) -> None:
    column = make_column("A", "salary", index=0)
    schema = make_schema((column,))
    resolver = FieldResolver(config, schema)
    field = resolver.resolve(_entity("sal"))
    assert field.key == "Employees!A"
    assert resolver.traces[0].stage is ResolutionStage.ALIAS


def test_duplicate_headers_are_ambiguous_not_first_match(config) -> None:
    columns = (
        make_column("A", "amount", index=0),
        make_column("B", "amount", index=1),
    )
    schema = make_schema(columns)
    resolver = FieldResolver(config, schema)
    with pytest.raises(PlanningError) as info:
        resolver.resolve(_entity("amount"))
    details = info.value.details
    assert details["reason"] == PlanRejectionReason.AMBIGUOUS_FIELD.value
    assert details["candidate_count"] == 2
    assert set(details["candidates"]) == {"Employees!A", "Employees!B"}
    assert resolver.traces[0].ambiguity is True


def test_unresolved_field_is_typed_and_traced(config) -> None:
    resolver = FieldResolver(config, make_schema())
    with pytest.raises(PlanningError) as info:
        resolver.resolve(_entity("nonexistent"))
    assert info.value.details["reason"] == PlanRejectionReason.UNRESOLVED_FIELD.value
    assert resolver.traces[0].selected_key is None


def test_low_confidence_entity_is_not_resolved(config) -> None:
    entity = _entity("salary").model_copy(update={"confidence": 0.4})
    with pytest.raises(PlanningError) as info:
        FieldResolver(config, make_schema()).resolve(entity)
    assert info.value.details["reason"] == PlanRejectionReason.UNRESOLVED_FIELD.value


def test_prior_resolution_is_accepted_without_rescoring(config) -> None:
    entity = _entity("salary")
    resolved = ResolvedEntity(
        entity=entity,
        key="Employees!A",
        sheet="Employees",
        header_original="salary",
        qualified_name="Employees.salary",
        stage=ResolutionStage.EXACT,
        score=1.0,
    )
    resolver = FieldResolver(config, make_schema(), resolutions=(resolved,))
    field = resolver.resolve(entity)
    assert field.key == "Employees!A"
    assert resolver.traces[0].notes == ("accepted existing Step 3 resolution",)


def test_prior_resolution_outside_preferred_sheet_is_rejected(config) -> None:
    entity = _entity("salary")
    resolved = ResolvedEntity(
        entity=entity,
        key="Other!A",
        sheet="Other",
        header_original="salary",
        qualified_name="Other.salary",
        stage=ResolutionStage.EXACT,
        score=1.0,
    )
    resolver = FieldResolver(
        config,
        make_schema(),
        preferred_sheet="Employees",
        resolutions=(resolved,),
    )
    with pytest.raises(PlanningError) as info:
        resolver.resolve(entity)
    assert info.value.details["reason"] == PlanRejectionReason.UNRESOLVED_FIELD.value


def test_candidate_details_are_capped(config) -> None:
    config = config.model_copy(update={"planning": config.planning.model_copy(update={"max_candidates": 2})})
    columns = tuple(
        make_column(letter, "amount", index=index)
        for index, letter in enumerate(("A", "B", "C"), start=0)
    )
    resolver = FieldResolver(config, make_schema(columns))
    with pytest.raises(PlanningError) as info:
        resolver.resolve(_entity("amount"))
    assert info.value.details["candidate_count"] == 3
    assert len(info.value.details["candidates"]) == 2
