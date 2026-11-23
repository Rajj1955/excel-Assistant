"""End-to-end Step 3 -> 5 -> 6 planning flow with real rules and metadata."""

from __future__ import annotations

from typing import Any

import pytest

from excel_assistant.config import AppConfig
from excel_assistant.confidence import ConfidenceOrchestrator
from excel_assistant.enums import Decision
from excel_assistant.planning import (
    deserialize_plan,
    plan_operation,
    plans_equal,
    serialize_plan,
    validate_plan,
)
from excel_assistant.schemas.nlu import ComparisonOperator, LogicalOperator
from excel_assistant.schemas.plan import EmitKind, NodeKind
from excel_assistant.schemas.planning import PlanRejectionReason, PlanStatus
from excel_assistant.schemas.workbook import ColumnType
from tests.planning_helpers import (
    make_column,
    make_decision,
    make_schema,
)

pytestmark = pytest.mark.integration


def _schema() -> Any:
    return make_schema(
        (
            make_column("A", "salary", ColumnType.NUMERIC, index=0),
            make_column("B", "region", ColumnType.TEXT, index=1),
            make_column("C", "department", ColumnType.TEXT, index=2),
            make_column("D", "sales", ColumnType.NUMERIC, index=3),
        )
    )


def _decide(query: str, config: AppConfig, predictor: Any):
    decision = ConfidenceOrchestrator(config, predictor=predictor).orchestrate(query)
    assert predictor.calls == []
    return decision


def test_real_rule_filter_plans_with_preserved_evidence(
    config: AppConfig, stub_predictor
) -> None:
    decision = _decide("show rows where region is West", config, stub_predictor())
    assert decision.decision is Decision.PROCEED

    outcome = plan_operation(decision, _schema(), config)
    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.node_kinds() == (
        NodeKind.SCAN,
        NodeKind.FILTER,
        NodeKind.EMIT,
    )
    condition = outcome.plan.nodes[1].conditions[0]
    assert condition.field.key == "Employees!B"
    assert condition.operator is ComparisonOperator.EQ
    assert condition.value == "West"
    assert outcome.plan.nodes[2].kind is EmitKind.TABLE
    assert outcome.warnings == decision.result.warnings


def test_real_rule_aggregate_filter_plans_in_one_ast(
    config: AppConfig, stub_predictor
) -> None:
    decision = _decide("sum salary where region is West", config, stub_predictor())
    outcome = plan_operation(decision, _schema(), config)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.node_kinds() == (
        NodeKind.SCAN,
        NodeKind.FILTER,
        NodeKind.AGGREGATE,
        NodeKind.EMIT,
    )
    assert outcome.plan.nodes[2].function.value == "sum"
    assert outcome.plan.nodes[2].field.key == "Employees!A"


def test_real_or_condition_keeps_group_shape(config: AppConfig, stub_predictor) -> None:
    decision = _decide(
        "show employees where department is IT or region is West",
        config,
        stub_predictor(),
    )
    outcome = plan_operation(decision, _schema(), config)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    tree = outcome.plan.nodes[1].condition_tree
    assert tree is not None
    assert tree.operator is LogicalOperator.OR
    assert [leaf.value for leaf in tree.conditions] == ["IT", "West"]
    assert [leaf.field.key for leaf in tree.conditions] == [
        "Employees!C",
        "Employees!B",
    ]


def test_real_negated_between_is_not_rewritten(config: AppConfig, stub_predictor) -> None:
    decision = _decide(
        "show rows where salary is not between 100 and 200", config, stub_predictor()
    )
    outcome = plan_operation(decision, _schema(), config)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    tree = outcome.plan.nodes[1].condition_tree
    assert tree is not None
    assert tree.negated is True
    leaf = tree.conditions[0]
    assert leaf.operator is ComparisonOperator.BETWEEN
    assert leaf.value == 100
    assert leaf.upper_value == 200
    assert leaf.operator is not ComparisonOperator.NOT_IN


def test_real_sort_plans_direction(config: AppConfig, stub_predictor) -> None:
    decision = _decide("sort by salary descending", config, stub_predictor())
    outcome = plan_operation(decision, _schema(), config)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    sort_node = outcome.plan.nodes[1]
    assert sort_node.node == "sort"
    assert sort_node.keys[0].field.key == "Employees!A"
    assert sort_node.keys[0].ascending is False


def test_top_n_without_field_is_rejected_not_inferred(
    config: AppConfig, stub_predictor
) -> None:
    decision = _decide("show top 5 salaries", config, stub_predictor())
    assert decision.decision is Decision.PROCEED
    outcome = plan_operation(decision, _schema(), config)

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.MISSING_PARAMETER
    assert outcome.plan is None
    assert "no resolved field" in outcome.reasons[0]


def test_formula_without_target_is_rejected_not_inferred(
    config: AppConfig, stub_predictor
) -> None:
    decision = _decide(
        "write formula to sum sales where region is West", config, stub_predictor()
    )
    outcome = plan_operation(decision, _schema(), config)

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.MISSING_PARAMETER
    assert outcome.plan is None
    assert "explicit target cell" in outcome.reasons[0]


def test_negated_operation_warning_survives_even_when_forced_to_plan(
    config: AppConfig, stub_predictor
) -> None:
    decision = _decide("do not sum salary", config, stub_predictor())
    assert decision.decision is Decision.CLARIFY
    blocked = plan_operation(decision, _schema(), config)
    assert blocked.rejection is PlanRejectionReason.DECISION_NOT_PROCEED
    assert any("operation-negated" in item for item in blocked.warnings)

    forced = plan_operation(make_decision(decision.result), _schema(), config)
    assert forced.rejection is PlanRejectionReason.BLOCKED_EVIDENCE
    assert forced.warnings == decision.result.warnings


def test_future_phase_intent_is_blocked_twice(
    config: AppConfig, stub_predictor
) -> None:
    decision = _decide("draw a chart of revenue", config, stub_predictor())
    assert decision.decision is Decision.REJECT

    from_orchestrator = plan_operation(decision, _schema(), config)
    assert from_orchestrator.rejection is PlanRejectionReason.DECISION_NOT_PROCEED
    assert from_orchestrator.plan is None

    forced = plan_operation(make_decision(decision.result), _schema(), config)
    assert forced.rejection is PlanRejectionReason.PHASE_GATED
    assert forced.details["required_phase"] == 3
    assert forced.plan is None


def test_validated_plan_survives_canonical_serialization(
    config: AppConfig, stub_predictor
) -> None:
    decision = _decide("show rows where region is West", config, stub_predictor())
    plan = plan_operation(decision, _schema(), config).plan
    assert plan is not None

    restored = deserialize_plan(serialize_plan(plan), config, _schema())
    assert plans_equal(plan, restored)
    revalidated = validate_plan(restored.plan, config, _schema())
    assert revalidated.plan is restored.plan


def test_planning_never_opens_a_file(monkeypatch, config: AppConfig, stub_predictor) -> None:
    decision = _decide("sum salary where region is West", config, stub_predictor())

    def forbidden_open(*args, **kwargs):  # noqa: ARG001
        raise AssertionError("planner attempted file I/O")

    monkeypatch.setattr("builtins.open", forbidden_open)
    outcome = plan_operation(decision, _schema(), config)
    assert outcome.status is PlanStatus.PLANNED
