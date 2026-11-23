"""Planning outcome, configuration and serialization contracts."""

from __future__ import annotations

import json

import pytest
from pydantic import ValidationError

from excel_assistant.config import AppConfig, PlanningConfig, load_config
from excel_assistant.errors import PlanningError
from excel_assistant.planning import (
    canonical_json,
    deserialize_plan,
    plan_fingerprint,
    plans_equal,
    serialize_plan,
    validate_plan,
)
from excel_assistant.schemas.plan import (
    AggregateFunction,
    AggregateNode,
    EmitNode,
    FieldRef,
    OperationPlan,
    ScanNode,
)
from excel_assistant.schemas.planning import (
    PlanRejectionReason,
    PlanStatus,
    PlanningOutcome,
    ValidatedPlan,
    require_validated_plan,
)
from tests.planning_helpers import make_schema

pytestmark = pytest.mark.unit


def test_planning_config_defaults_and_env(monkeypatch: pytest.MonkeyPatch) -> None:
    config = load_config()
    assert config.planning.fuzzy_threshold == pytest.approx(0.86)
    assert config.planning.max_candidates == 5

    monkeypatch.setenv("EXCEL_ASSISTANT_PLANNING_FUZZY_THRESHOLD", "0.75")
    monkeypatch.setenv("EXCEL_ASSISTANT_PLANNING_MAX_CANDIDATES", "3")
    overridden = load_config()
    assert overridden.planning.fuzzy_threshold == pytest.approx(0.75)
    assert overridden.planning.max_candidates == 3


def test_planning_config_rejects_invalid_values() -> None:
    with pytest.raises(ValidationError):
        PlanningConfig(fuzzy_threshold=1.1)
    with pytest.raises(ValidationError):
        PlanningConfig(max_candidates=0)


def test_planned_outcome_requires_a_validated_plan(config: AppConfig) -> None:
    validated = validate_plan(_make_plan(), config, make_schema())
    with pytest.raises(ValidationError):
        PlanningOutcome(status=PlanStatus.PLANNED)
    with pytest.raises(ValidationError):
        PlanningOutcome(status=PlanStatus.PLANNED, plan=_make_plan())  # type: ignore[arg-type]
    with pytest.raises(ValidationError):
        PlanningOutcome(
            status=PlanStatus.PLANNED,
            plan=validated,
            rejection=PlanRejectionReason.INVALID_PLAN,
        )


def test_rejected_outcome_requires_reason_and_explanations() -> None:
    with pytest.raises(ValidationError):
        PlanningOutcome(status=PlanStatus.REJECTED, rejection=PlanRejectionReason.INVALID_PLAN)
    with pytest.raises(ValidationError):
        PlanningOutcome(
            status=PlanStatus.REJECTED,
            reasons=("because",),
        )


def test_plan_hash_is_computed_only_when_a_plan_exists(config: AppConfig) -> None:
    plan = _make_plan()
    validated = validate_plan(plan, config, make_schema())
    planned = PlanningOutcome(status=PlanStatus.PLANNED, plan=validated)
    rejected = PlanningOutcome(
        status=PlanStatus.REJECTED,
        rejection=PlanRejectionReason.INVALID_PLAN,
        reasons=("invalid",),
    )
    assert isinstance(planned.plan, ValidatedPlan)
    assert require_validated_plan(planned.plan) is validated
    assert planned.operation_plan is plan
    assert planned.plan_hash == plan.content_hash()
    assert rejected.plan_hash is None
    assert rejected.to_error_payload()["rejection"] == "invalid-plan"


def test_plan_serialization_round_trip_is_canonical(config: AppConfig) -> None:
    plan = validate_plan(_make_plan(), config, make_schema())
    text = serialize_plan(plan)
    assert text == canonical_json(json.loads(text))
    restored = deserialize_plan(text, config, make_schema())
    assert plans_equal(plan, restored)
    assert plan_fingerprint(plan) == plan_fingerprint(restored)
    assert restored.nodes[1].field == FieldRef(
        key="Employees!A", sheet="Employees", header="salary"
    )


def test_deserialize_rejects_forged_plan_id(config: AppConfig) -> None:
    plan = _make_plan()
    payload = json.loads(serialize_plan(plan))
    payload["plan_id"] = "plan-FORGED"

    with pytest.raises(PlanningError) as info:
        deserialize_plan(payload, config, make_schema())

    assert info.value.details["reason"] == PlanRejectionReason.INVALID_PLAN.value
    assert info.value.details["expected_plan_id"] == plan.plan_id


def test_deserialize_rejects_extra_and_coerced_fields(config: AppConfig) -> None:
    plan = _make_plan()
    payload = json.loads(serialize_plan(plan))
    payload["nodes"][1]["operator"] = "sum"
    with pytest.raises(PlanningError) as info:
        deserialize_plan(payload, config, make_schema())
    assert "coerced" in str(info.value) or "unknown" in str(info.value)

    payload = json.loads(serialize_plan(plan))
    payload["unexpected"] = True
    with pytest.raises(PlanningError) as info:
        deserialize_plan(payload, config, make_schema())
    assert "coerced" in str(info.value) or "unknown" in str(info.value)


def test_deserialize_rejects_malformed_json(config: AppConfig) -> None:
    with pytest.raises(PlanningError) as info:
        deserialize_plan("{not json", config, make_schema())
    assert "valid JSON" in str(info.value)


def _make_plan() -> OperationPlan:
    return OperationPlan.from_nodes(
        (
            ScanNode(id="scan1", sheet="Employees"),
            AggregateNode(
                id="aggregate1",
                function=AggregateFunction.SUM,
                field=FieldRef(key="Employees!A", sheet="Employees", header="salary"),
            ),
            EmitNode(id="emit1", source_node="aggregate1"),
        ),
        query="sum salary",
    )
