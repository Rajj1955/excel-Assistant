"""Deterministic, read-only operation planning (Step 6).

The public API is intentionally small: :func:`plan_operation` turns an accepted
``ConfidenceDecision`` and a ``WorkbookSchema`` into a validated
``PlanningOutcome``; :func:`validate_plan` is the independent AST gate; and the
serialization helpers move plans across process boundaries without coercion.
"""

from __future__ import annotations

from excel_assistant.planning.planner import OperationPlanner, plan_operation
from excel_assistant.planning.resolution import FieldResolver, resolve_column
from excel_assistant.planning.serialization import (
    canonical_json,
    deserialize_plan,
    plan_fingerprint,
    plans_equal,
    serialize_plan,
)
from excel_assistant.planning.validation import validate_plan, validation_reasons
from excel_assistant.schemas.planning import (
    ValidatedPlan,
    ValidatedPlanBoundary,
    require_validated_plan,
    validated_plan_from_outcome,
)

__all__ = [
    "FieldResolver",
    "OperationPlanner",
    "canonical_json",
    "deserialize_plan",
    "plan_fingerprint",
    "plan_operation",
    "plans_equal",
    "resolve_column",
    "serialize_plan",
    "validate_plan",
    "validation_reasons",
    "ValidatedPlan",
    "ValidatedPlanBoundary",
    "require_validated_plan",
    "validated_plan_from_outcome",
]
