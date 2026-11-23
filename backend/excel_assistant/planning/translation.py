"""Translate NLU evidence into executable AST predicates.

The translator never sees the raw query. It consumes only already-extracted
:class:`ConditionSpec` / :class:`ConditionGroup` evidence and structural field
references returned by the resolver.
"""

from __future__ import annotations

from excel_assistant.planning.errors import planning_error
from excel_assistant.planning.resolution import FieldResolver
from excel_assistant.schemas.nlu import ConditionGroup, ConditionSpec
from excel_assistant.schemas.plan import Condition, FilterGroup
from excel_assistant.schemas.planning import PlanRejectionReason


def translate_condition(
    spec: ConditionSpec,
    resolver: FieldResolver,
    *,
    aggregate_node_id: str | None = None,
) -> Condition | FilterGroup:
    """Translate one NLU predicate without changing its operator or values."""

    field = resolver.resolve(spec.field)
    condition = Condition(
        field=field,
        operator=spec.operator,
        value=spec.value,
        upper_value=spec.upper_value,
        values=spec.values,
        reference_node=aggregate_node_id,
    )
    if not spec.negated:
        return condition

    # A negated leaf is only produced for bounded predicates. The executable
    # AST has no leaf negation flag, so the group carries it explicitly; the
    # operator and bounds are copied unchanged.
    if spec.negation_scope is None:
        raise planning_error(
            PlanRejectionReason.INVALID_PLAN,
            "a negated predicate has no negation scope",
            field=spec.field.raw_text,
        )
    return FilterGroup(
        conditions=(condition,),
        negated=True,
    )


def translate_group(
    group: ConditionGroup,
    resolver: FieldResolver,
    *,
    aggregate_node_id: str | None = None,
) -> FilterGroup:
    """Translate a nested NLU condition group, preserving its shape."""

    children: list[Condition | FilterGroup] = []
    for child in group.conditions:
        if isinstance(child, ConditionSpec):
            children.append(
                translate_condition(child, resolver, aggregate_node_id=aggregate_node_id)
            )
        else:
            children.append(
                translate_group(child, resolver, aggregate_node_id=aggregate_node_id)
            )
    return FilterGroup(
        operator=group.operator,
        conditions=tuple(children),
        negated=group.negated,
    )


__all__ = ["translate_condition", "translate_group"]
