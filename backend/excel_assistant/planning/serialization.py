"""Canonical JSON serialization for validated operation plans.

Deserialization is a full validation boundary: a payload is accepted only when
it is canonical JSON for an operation plan that also passes the single
validation gate for the supplied config and workbook schema. The result is the
same opaque ``ValidatedPlan`` token issued by ``validate_plan``; there is no
route that returns an unvalidated raw AST.
"""

from __future__ import annotations

import json
import math
from typing import TYPE_CHECKING, TypeAlias

from pydantic import ValidationError

from excel_assistant.errors import PlanningError
from excel_assistant.planning.errors import planning_error, validation_error
from excel_assistant.schemas.plan import OperationPlan, plan_id_from_ast
from excel_assistant.schemas.planning import PlanRejectionReason, ValidatedPlan

if TYPE_CHECKING:  # pragma: no cover - typing only
    from excel_assistant.config import AppConfig
    from excel_assistant.schemas.workbook import WorkbookSchema

PlanPayload: TypeAlias = str | bytes | bytearray | dict[str, object]

_JSON_FAILURES = (TypeError, ValueError, OverflowError, RecursionError)


def _invalid(message: str, **details: object) -> PlanningError:
    return planning_error(PlanRejectionReason.INVALID_PLAN, message, **details)


def canonical_json(value: object) -> str:
    """Deterministic JSON text used for hashes and equality checks.

    Serialization failures (non-finite floats, unsupported objects, cycles) are
    reported as typed planning errors rather than leaking ``ValueError`` or
    ``TypeError`` to callers.
    """

    try:
        return json.dumps(
            value,
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
            allow_nan=False,
        )
    except _JSON_FAILURES as exc:
        raise _invalid(
            "value cannot be serialized as canonical JSON",
            error_type=type(exc).__name__,
            error=str(exc),
        ) from exc


def _raw_plan(plan: OperationPlan | ValidatedPlan) -> OperationPlan:
    """Read the immutable AST out of a raw plan or a validation-issued token."""

    if isinstance(plan, OperationPlan):
        return plan
    if isinstance(plan, ValidatedPlan):
        return plan.plan
    raise _invalid(
        "only an OperationPlan or a ValidatedPlan can be serialized",
        value_type=type(plan).__name__,
    )


def serialize_plan(plan: OperationPlan | ValidatedPlan) -> str:
    """Serialize a plan to canonical JSON without dropping any field."""

    raw = _raw_plan(plan)
    try:
        dumped = raw.model_dump(mode="json")
    except _JSON_FAILURES as exc:
        raise _invalid(
            "plan cannot be serialized as canonical JSON",
            error_type=type(exc).__name__,
            error=str(exc),
        ) from exc
    return canonical_json(dumped)


def _check_json_shapes(value: object, active: set[int]) -> None:
    """Reject Python-only payload shapes before any coercion can happen."""

    if isinstance(value, dict):
        marker = id(value)
        if marker in active:
            raise _invalid("plan payload contains a circular reference")
        active.add(marker)
        try:
            for key, item in value.items():
                if not isinstance(key, str):
                    raise _invalid(
                        "plan payload contains a non-string object key",
                        key=repr(key),
                    )
                _check_json_shapes(item, active)
        finally:
            active.remove(marker)
        return
    if isinstance(value, (list, tuple)):
        marker = id(value)
        if marker in active:
            raise _invalid("plan payload contains a circular reference")
        active.add(marker)
        try:
            for item in value:
                _check_json_shapes(item, active)
        finally:
            active.remove(marker)
        return
    if isinstance(value, float) and not math.isfinite(value):
        raise _invalid(
            "plan payload contains a non-finite number",
            value=repr(value),
        )


def deserialize_plan(
    payload: PlanPayload,
    config: "AppConfig",
    schema: "WorkbookSchema",
) -> ValidatedPlan:
    """Rebuild and validate a canonical operation plan.

    Keys must already be strings and numbers must be finite; no Python object
    is coerced into a dictionary, field or literal. The reconstructed AST is
    then passed through ``validate_plan`` and its ``ValidatedPlan`` token is
    returned.
    """

    if isinstance(payload, (str, bytes, bytearray)):
        try:
            raw: object = json.loads(payload)
        except (ValueError, TypeError, RecursionError) as exc:
            raise _invalid(
                "plan payload is not valid JSON",
                error=str(exc),
            ) from exc
    elif isinstance(payload, dict):
        raw = payload
    else:
        raise _invalid(
            "plan payload must be a JSON object or JSON text",
            value_type=type(payload).__name__,
        )

    if not isinstance(raw, dict):
        raise _invalid("plan payload must be a JSON object")

    _check_json_shapes(raw, set())

    try:
        plan = OperationPlan.model_validate(raw)
    except ValidationError as exc:
        raise validation_error(exc) from exc

    rebuilt = json.loads(canonical_json(plan.model_dump(mode="json")))
    if canonical_json(rebuilt) != canonical_json(raw):
        raise _invalid("plan payload contains unknown, missing or coerced fields")

    expected_plan_id = plan_id_from_ast(plan.nodes, schema_version=plan.schema_version)
    if plan.plan_id != expected_plan_id:
        raise _invalid(
            "plan_id does not match the content-addressed AST",
            plan_id=plan.plan_id,
            expected_plan_id=expected_plan_id,
        )

    # Deferred import avoids a planner -> serialization -> validation cycle.
    from excel_assistant.planning.validation import validate_plan

    return validate_plan(plan, config, schema)


def plan_fingerprint(plan: OperationPlan | ValidatedPlan) -> str:
    """Hash the complete serialized envelope, including plan id and query."""

    from hashlib import sha256

    return sha256(serialize_plan(plan).encode("utf-8")).hexdigest()


def plans_equal(left: OperationPlan | ValidatedPlan, right: OperationPlan | ValidatedPlan) -> bool:
    return serialize_plan(left) == serialize_plan(right)


__all__ = [
    "canonical_json",
    "deserialize_plan",
    "plan_fingerprint",
    "plans_equal",
    "serialize_plan",
]
