"""Safety-boundary verification for Step 3.

Two boundaries are pinned here:

1. Operation negation is evidence only. It has no channel in the executable
   ``OperationPlan`` contract, and the execution layer cannot import the NLU
   layer. A negated request therefore cannot reach execution without an
   explicit future planner/clarification decision.
2. Lookup, chart and pivot nodes remain blocked by phase gating, even though
   the NLU recognises their intents now.
"""

from __future__ import annotations

import inspect

import pytest

import excel_assistant.execution as execution
from excel_assistant.errors import UnsupportedOperationError
from excel_assistant.nlu import interpret_query
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    Intent,
    NegationScope,
    NLUResult,
    intent_phase,
)
from excel_assistant.schemas.plan import (
    AggregateNode,
    ChartNode,
    ChartType,
    EmitNode,
    FieldRef,
    FilterNode,
    JoinNode,
    LookupMode,
    LookupNode,
    NodeKind,
    OperationPlan,
    PivotNode,
    PivotValue,
    ScanNode,
    SortNode,
    WriteNode,
    validate_phase,
)

pytestmark = pytest.mark.integration


def _field(column: str) -> FieldRef:
    return FieldRef(
        key=f"Employees!{column}",
        sheet="Employees",
        header=f"Column {column}",
    )


def _plan(node: object) -> OperationPlan:
    return OperationPlan(
        plan_id=f"plan-{getattr(node, 'id', 'node')}",
        nodes=(
            ScanNode(id="scan1", sheet="Employees"),
            node,  # type: ignore[arg-type]
        ),
    )


def test_operation_negation_is_evidence_only() -> None:
    result = interpret_query("do not sum salary").result

    assert result.intent is Intent.AGGREGATE
    assert result.aggregate_function is AggregateFunction.SUM
    assert result.modifiers.negated is True
    assert result.modifiers.negation_scope is NegationScope.OPERATION

    warnings = [
        warning
        for warning in result.warnings
        if warning.startswith("operation-negated:")
    ]
    assert len(warnings) == 1
    assert "must not be executed without explicit confirmation" in warnings[0]


def test_operation_negation_survives_json_round_trip() -> None:
    result = interpret_query("never show salary below 50000").result
    restored = NLUResult.model_validate(result.model_dump(mode="json"))

    assert restored.modifiers.negated is True
    assert restored.modifiers.negation_scope is NegationScope.OPERATION
    assert any(
        warning.startswith("operation-negated:")
        for warning in restored.warnings
    )


def test_executable_plan_has_no_operation_negation_channel() -> None:
    assert set(OperationPlan.model_fields) == {
        "schema_version",
        "plan_id",
        "query",
        "nodes",
    }
    assert "modifiers" not in OperationPlan.model_fields
    assert "negation_scope" not in OperationPlan.model_fields

    executable_models = (
        ScanNode,
        FilterNode,
        AggregateNode,
        SortNode,
        EmitNode,
        WriteNode,
        LookupNode,
        JoinNode,
        ChartNode,
        PivotNode,
    )
    for model in executable_models:
        assert "modifiers" not in model.model_fields, model.__name__
        assert "negation_scope" not in model.model_fields, model.__name__

    assert "negate" not in {kind.value for kind in NodeKind}


def test_execution_layer_has_no_nlu_dependent_entry_point() -> None:
    for value in vars(execution).values():
        module = getattr(value, "__module__", "")
        assert not module.startswith("excel_assistant.nlu")

    for name, value in vars(execution).items():
        if name.startswith("_") or not callable(value):
            continue
        try:
            signature = inspect.signature(value)
        except (TypeError, ValueError):  # pragma: no cover - builtins
            continue
        for parameter in signature.parameters.values():
            annotation = str(parameter.annotation)
            assert "NLUResult" not in annotation
            assert "RuleInterpretation" not in annotation


@pytest.mark.parametrize(
    ("node", "required_phase"),
    [
        (
            LookupNode(
                id="lookup1",
                mode=LookupMode.VLOOKUP,
                lookup_field=_field("A"),
                return_field=_field("B"),
            ),
            2,
        ),
        (
            ChartNode(
                id="chart1",
                chart_type=ChartType.BAR,
                value_fields=(_field("B"),),
            ),
            3,
        ),
        (
            PivotNode(
                id="pivot1",
                rows=(_field("A"),),
                values=(
                    PivotValue(
                        field=_field("B"),
                        function=AggregateFunction.SUM,
                    ),
                ),
            ),
            4,
        ),
    ],
    ids=["lookup", "chart", "pivot"],
)
def test_future_nodes_are_blocked_before_their_phase(
    node: object,
    required_phase: int,
) -> None:
    plan = _plan(node)

    assert plan.required_phase() == required_phase

    with pytest.raises(UnsupportedOperationError) as info:
        validate_phase(plan, 1)
    error = info.value
    assert error.details == {
        "operation": node.node,  # type: ignore[attr-defined]
        "required_phase": required_phase,
        "current_phase": 1,
    }

    with pytest.raises(UnsupportedOperationError):
        validate_phase(plan, required_phase - 1)


@pytest.mark.parametrize(
    ("node", "required_phase"),
    [
        (
            LookupNode(
                id="lookup1",
                mode=LookupMode.XLOOKUP,
                lookup_field=_field("A"),
                return_field=_field("B"),
            ),
            2,
        ),
        (
            ChartNode(
                id="chart1",
                chart_type=ChartType.LINE,
                value_fields=(_field("B"),),
            ),
            3,
        ),
        (
            PivotNode(
                id="pivot1",
                rows=(_field("A"),),
                values=(
                    PivotValue(
                        field=_field("B"),
                        function=AggregateFunction.COUNT,
                    ),
                ),
            ),
            4,
        ),
    ],
    ids=["lookup", "chart", "pivot"],
)
def test_future_nodes_are_allowed_exactly_at_their_phase(
    node: object,
    required_phase: int,
) -> None:
    validate_phase(_plan(node), required_phase)


@pytest.mark.parametrize(
    ("query", "intent", "required_phase"),
    [
        ("vlookup salary from the Employees sheet", Intent.LOOKUP, 2),
        ("create a bar chart of salary by department", Intent.CREATE_CHART, 3),
        ("pivot table of salary by department", Intent.PIVOT_SUMMARY, 4),
    ],
)
def test_future_intents_are_recognised_with_a_later_phase(
    query: str,
    intent: Intent,
    required_phase: int,
) -> None:
    result = interpret_query(query).result

    assert result.intent is intent
    assert intent_phase(intent) == required_phase
    assert required_phase > 1
