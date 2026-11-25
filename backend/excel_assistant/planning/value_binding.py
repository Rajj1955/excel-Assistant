"""Deterministic workbook binding for value-only filter evidence (Step 6).

Step 3 emits literal values when a row noun or an aggregate preposition is
used without naming a column. That evidence is not a condition and must never
be guessed in NLU. When the query also names an aggregate or sort column, the
planner knows the worksheet from an explicit, resolved field reference. This
module uses that worksheet scope and the workbook's sampled column values to
bind each literal to a column. Zero or multiple matches are typed planning
rejections; no candidate is selected by sheet order or text similarity alone.
"""

from __future__ import annotations

from dataclasses import dataclass

from excel_assistant.normalization import normalize_header
from excel_assistant.planning.errors import planning_error
from excel_assistant.schemas.nlu import (
    CandidateMatch,
    ComparisonOperator,
    ConditionSpec,
    DetectedEntity,
    EntityKind,
    EntitySource,
    NLUResult,
    ResolutionStage,
    ResolutionTrace,
    ResolvedEntity,
    ScalarLiteral,
)
from excel_assistant.schemas.planning import PlanRejectionReason
from excel_assistant.schemas.workbook import ColumnMeta, WorkbookSchema

VALUE_BINDING_WARNING_PREFIX = "value-filter-evidence:"
_PLANNABLE_INTENTS = frozenset({"aggregate", "filter_rows", "sort_rows"})


@dataclass(frozen=True)
class ValueBinding:
    """Bound conditions plus the resolution evidence that justifies them."""

    conditions: tuple[ConditionSpec, ...] = ()
    resolutions: tuple[ResolvedEntity, ...] = ()
    traces: tuple[ResolutionTrace, ...] = ()


def has_value_binding_evidence(result: NLUResult) -> bool:
    """Whether Step 3 explicitly left literal values for workbook binding."""

    return any(
        warning.startswith(VALUE_BINDING_WARNING_PREFIX)
        for warning in result.warnings
    )


def _literal(entity: DetectedEntity) -> ScalarLiteral:
    value = entity.value
    if isinstance(value, str) and value.strip():
        return value.strip()
    if value is not None:
        return value
    stripped = entity.raw_text.strip()
    return stripped or None


def _same_literal(left: ScalarLiteral, right: ScalarLiteral) -> bool:
    if left is None or right is None:
        return False
    if isinstance(left, str) and isinstance(right, str):
        return left.casefold().strip() == right.casefold().strip()
    return left == right


def _column_matches(column: ColumnMeta, literal: ScalarLiteral) -> bool:
    for sample in column.samples:
        if sample is None:
            continue
        if _same_literal(sample, literal):
            return True
        if (
            isinstance(sample, str)
            and isinstance(literal, str)
            and normalize_header(sample) == normalize_header(literal)
        ):
            return True
    return False


def _column_field_entity(
    column: ColumnMeta,
    *,
    span_start: int | None,
    span_end: int | None,
) -> DetectedEntity:
    text = column.header_original or column.key
    return DetectedEntity(
        kind=EntityKind.COLUMN,
        raw_text=text,
        value=text,
        confidence=1.0,
        source=EntitySource.RULE,
        span_start=span_start,
        span_end=span_end,
    )


def bind_value_evidence(
    result: NLUResult,
    schema: WorkbookSchema,
    *,
    preferred_sheet: str | None,
) -> ValueBinding:
    """Bind unresolved literal values to columns in one worksheet scope."""

    if not has_value_binding_evidence(result):
        return ValueBinding()
    if result.intent.value not in _PLANNABLE_INTENTS:
        return ValueBinding()
    if preferred_sheet is None:
        raise planning_error(
            PlanRejectionReason.MISSING_PARAMETER,
            "value evidence cannot be bound without a resolved worksheet",
        )

    pool = tuple(
        column for column in schema.iter_columns() if column.sheet == preferred_sheet
    )
    consumed_spans = {
        (entity.span_start, entity.span_end)
        for condition in result.conditions
        for entity in (condition.field,)
    }
    explicit_literals: list[ScalarLiteral] = []
    for condition in result.conditions:
        for literal in (condition.value, *condition.values):
            if literal is not None:
                explicit_literals.append(literal)
    grouped: dict[str, tuple[ColumnMeta, list[tuple[DetectedEntity, ScalarLiteral]]]] = {}

    for entity in result.entities:
        if entity.kind is not EntityKind.VALUE:
            continue
        if (entity.span_start, entity.span_end) in consumed_spans:
            continue
        literal = _literal(entity)
        if literal is None:
            continue
        if any(_same_literal(literal, kept) for kept in explicit_literals):
            continue
        matches = tuple(column for column in pool if _column_matches(column, literal))
        if not matches:
            raise planning_error(
                PlanRejectionReason.UNRESOLVED_FIELD,
                f"value {literal!r} did not match any sampled column in "
                f"sheet {preferred_sheet!r}",
                target=literal,
                sheet=preferred_sheet,
            )
        if len(matches) > 1:
            raise planning_error(
                PlanRejectionReason.AMBIGUOUS_FIELD,
                f"value {literal!r} matches multiple columns in "
                f"sheet {preferred_sheet!r}",
                target=literal,
                sheet=preferred_sheet,
                candidates=[column.key for column in matches],
            )
        column = matches[0]
        if column.key not in grouped:
            grouped[column.key] = (column, [])
        grouped[column.key][1].append((entity, literal))

    conditions: list[ConditionSpec] = []
    resolutions: list[ResolvedEntity] = []
    traces: list[ResolutionTrace] = []
    for column, members in grouped.values():
        unique_values: list[ScalarLiteral] = []
        for _, literal in members:
            if not any(_same_literal(literal, kept) for kept in unique_values):
                unique_values.append(literal)
        field_entity = _column_field_entity(
            column,
            span_start=members[0][0].span_start,
            span_end=members[0][0].span_end,
        )
        resolutions.append(
            ResolvedEntity(
                entity=field_entity,
                key=column.key,
                sheet=column.sheet,
                header_original=column.header_original,
                qualified_name=column.qualified_name,
                stage=ResolutionStage.NORMALIZED,
                score=1.0,
            )
        )
        accepted = CandidateMatch(
            key=column.key,
            qualified_name=column.qualified_name,
            score=1.0,
            stage=ResolutionStage.NORMALIZED,
            accepted=True,
            reason="sampled literal value",
        )
        traces.append(
            ResolutionTrace(
                target_text=field_entity.raw_text,
                selected_key=column.key,
                stage=ResolutionStage.NORMALIZED,
                candidates=(accepted,),
                notes=(
                    f"bound {len(unique_values)} literal value(s) in "
                    f"sheet {preferred_sheet}",
                ),
            )
        )
        if len(unique_values) == 1:
            conditions.append(
                ConditionSpec(
                    field=field_entity,
                    operator=ComparisonOperator.EQ,
                    value=unique_values[0],
                )
            )
        else:
            conditions.append(
                ConditionSpec(
                    field=field_entity,
                    operator=ComparisonOperator.IN,
                    values=tuple(unique_values),
                )
            )

    return ValueBinding(
        conditions=tuple(conditions),
        resolutions=tuple(resolutions),
        traces=tuple(traces),
    )


__all__ = [
    "VALUE_BINDING_WARNING_PREFIX",
    "ValueBinding",
    "bind_value_evidence",
    "has_value_binding_evidence",
]
