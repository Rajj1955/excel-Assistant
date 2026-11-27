"""Checkpoint B: exact-join NLU, AST, planner and evaluator unit contracts."""

from __future__ import annotations

import json
from typing import Any

import pytest
from pydantic import ValidationError

from excel_assistant.config import AppConfig
from excel_assistant.confidence.orchestrator import ConfidenceOrchestrator, orchestrate_query
from excel_assistant.enums import Decision
from excel_assistant.errors import PlanningError
from excel_assistant.formula.generator import generate_formula
from excel_assistant.nlu import interpret_query
from excel_assistant.planning import plan_operation
from excel_assistant.planning.validation import validate_plan
from excel_assistant.schemas.confidence import ConfidenceSource
from excel_assistant.schemas.nlu import (
    EntityKind,
    Intent,
    JoinKind,
    JoinProjectionSpec,
    JoinSpec,
)
from excel_assistant.schemas.plan import (
    EmitKind,
    EmitNode,
    JoinHow,
    JoinNode,
    JoinProjection,
    OperationPlan,
    ScanNode,
)
from excel_assistant.schemas.planning import (
    PlanRejectionReason,
    PlanStatus,
    require_validated_plan,
)
from excel_assistant.schemas.workbook import ColumnType
from excel_assistant.training.dataset import TRAINING_LABELS
from tests.planning_helpers import (
    config_with_phase,
    make_column,
    make_decision,
    make_entity,
    make_result,
    make_schema,
)

pytestmark = pytest.mark.unit

INNER_QUERY = (
    "inner join Orders with Customers on customer id "
    "select order id as order_id, name as customer_name"
)
LEFT_QUERY = (
    "left outer join Orders with Customers on customer id "
    "select left.order id as order_id, right.name as customer_name"
)


def _sheet(text: str):
    return make_entity(text, kind=EntityKind.SHEET, value=text.casefold())


def _join_spec(
    *,
    how: JoinKind | None = JoinKind.INNER,
    left_sheet: str | None = "Orders",
    right_sheet: str | None = "Customers",
    left_key: str | None = "customer id",
    right_key: str | None = "customer id",
    projections: tuple[tuple[str, str, str | None], ...] = (
        ("order id", "order_id", "left"),
        ("name", "customer_name", "right"),
    ),
    warnings: tuple[str, ...] = (),
) -> JoinSpec:
    return JoinSpec(
        how=how,
        left_sheet=None if left_sheet is None else _sheet(left_sheet),
        right_sheet=None if right_sheet is None else _sheet(right_sheet),
        left_key=None if left_key is None else make_entity(left_key),
        right_key=None if right_key is None else make_entity(right_key),
        projections=tuple(
            JoinProjectionSpec(
                field=make_entity(field),
                alias=alias,
                side=side,  # type: ignore[arg-type]
            )
            for field, alias, side in projections
        ),
        warnings=warnings,
    )


def _join_schema(*, right_key_type: ColumnType = ColumnType.NUMERIC) -> Any:
    left = make_schema(
        (
            make_column("A", "customer id", ColumnType.NUMERIC, index=0),
            make_column("B", "order id", ColumnType.NUMERIC, index=1),
        ),
        sheet_name="Orders",
    )
    right = make_schema(
        (
            make_column("A", "customer id", right_key_type, index=0),
            make_column("B", "name", ColumnType.TEXT, index=1),
        ),
        sheet_name="Customers",
    )
    return left.model_copy(update={"sheets": left.sheets + right.sheets})


def _join_plan(**changes: Any) -> OperationPlan:
    fields: dict[str, Any] = {
        "left_key": "Orders!A",
        "right_key": "Customers!A",
        "projections": (
            {
                "field": "Orders!B",
                "header": "order id",
                "alias": "order_id",
                "side": "left",
            },
            {
                "field": "Customers!B",
                "header": "name",
                "alias": "customer_name",
                "side": "right",
            },
        ),
        "how": JoinHow.INNER,
    }
    fields.update(changes)
    nodes = (
        ScanNode(id="scan1", sheet="Orders"),
        JoinNode(
            id="join1",
            left_sheet="Orders",
            right_sheet="Customers",
            left_key=_field(fields["left_key"], "customer id"),
            right_key=_field(fields["right_key"], "customer id"),
            how=fields["how"],
            projections=tuple(
                JoinProjection(
                    field=_field(item["field"], item["header"]),
                    alias=item["alias"],
                    side=item["side"],
                )
                for item in fields["projections"]
            ),
        ),
        EmitNode(id="emit1", kind=EmitKind.TABLE, source_node="join1"),
    )
    return OperationPlan.from_nodes(nodes, query="exact join test")


def _field(key: str, header: str):
    from excel_assistant.schemas.plan import FieldRef

    sheet = key.split("!", 1)[0]
    return FieldRef(key=key, sheet=sheet, header=header)


def _join_decision(spec: JoinSpec | None = None, query: str = INNER_QUERY):
    result = make_result(Intent.JOIN, raw_query=query)
    return make_decision(result.model_copy(update={"join": spec or _join_spec()}))


# -- NLU recognition and ambiguity ------------------------------------------


@pytest.mark.parametrize(
    ("query", "expected"),
    [
        (INNER_QUERY, JoinKind.INNER),
        (LEFT_QUERY, JoinKind.LEFT),
    ],
)
def test_rules_recognise_explicit_supported_joins(
    query: str, expected: JoinKind
) -> None:
    result = interpret_query(query).result

    assert result.intent is Intent.JOIN
    assert result.join is not None
    assert result.join.how is expected
    assert result.join.left_sheet is not None
    assert result.join.right_sheet is not None
    assert result.join.left_sheet.value == "orders"
    assert result.join.right_sheet.value == "customers"
    assert len(result.join.projections) == 2
    assert result.warnings == ()


@pytest.mark.parametrize(
    ("query", "prefix"),
    [
        (
            "right join Orders with Customers on customer id "
            "select order id as order_id",
            "unsupported-join-evidence:",
        ),
        (
            "full outer join Orders with Customers on customer id "
            "select order id as order_id",
            "unsupported-join-evidence:",
        ),
        (
            "cross join Orders with Customers on customer id "
            "select order id as order_id",
            "unsupported-join-evidence:",
        ),
        (
            "join Orders with Customers on customer id "
            "select order id as order_id",
            "missing-join-type:",
        ),
        (
            "inner join Orders with Customers on customer id select *",
            "unsupported-join-evidence:",
        ),
        (
            "inner join Orders with Customers on customer id "
            "select order id as amount, name as AMOUNT",
            "ambiguous-join-evidence:",
        ),
        (
            "inner join left sheet Orders and left sheet Invoices with right "
            "sheet Customers on customer id select order id as order_id",
            "ambiguous-join-evidence:",
        ),
        (
            "inner join Orders with Customers on customer id = customer id "
            "and on order id = order id select order id as order_id",
            "ambiguous-join-evidence:",
        ),
        (
            "inner join Orders with Customers on customer id using approximate "
            "match select order id as order_id",
            "unsupported-join-evidence:",
        ),
        (
            "inner join Orders with Customers on customer id select order id as "
            "first_id select name as second_name",
            "ambiguous-join-evidence:",
        ),
        (
            "inner join Orders with Customers on customer id join Orders with "
            "Vendors on customer id select order id as order_id",
            "ambiguous-join-evidence:",
        ),
    ],
)
def test_ambiguous_or_unsupported_join_evidence_is_withheld(
    query: str, prefix: str
) -> None:
    result = interpret_query(query).result

    assert result.intent is Intent.JOIN
    assert any(warning.startswith(prefix) for warning in result.warnings)


def test_exact_join_terms_resembling_guard_words_are_not_rejected() -> None:
    result = interpret_query(
        "inner join Orders with Customers on return id "
        "select about as about_value, order id as order-id"
    ).result

    assert result.intent is Intent.JOIN
    assert result.warnings == ()
    assert result.join is not None
    assert [item.alias for item in result.join.projections] == [
        "about_value",
        "order-id",
    ]


def test_lookup_query_is_not_reclassified_as_a_join() -> None:
    result = interpret_query(
        "vlookup salary for 101 by employee id in Employees"
    ).result

    assert result.intent is Intent.LOOKUP
    assert result.join is None
    assert result.lookup is not None


def test_mixed_lookup_and_join_terms_are_not_executed(
    config: AppConfig,
) -> None:
    phase_two = config_with_phase(config, 2)
    query = (
        "inner join Orders with Customers on customer id and vlookup salary "
        "for 101 by employee id in Employees select order id as order_id"
    )

    decision = orchestrate_query(query, config=phase_two)

    assert decision.decision is not Decision.PROCEED
    assert any(
        warning.startswith("intent-ambiguity:")
        for warning in decision.result.warnings
    )


def test_negated_join_is_not_executed(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    decision = orchestrate_query(
        f"do not {INNER_QUERY}", config=phase_two
    )

    assert decision.decision is Decision.CLARIFY
    assert decision.result.join is not None
    assert any(
        warning.startswith("operation-negated:")
        for warning in decision.result.warnings
    )


def test_join_is_rules_only_in_the_frozen_semantic_corpus() -> None:
    assert Intent.JOIN in Intent
    assert Intent.JOIN not in TRAINING_LABELS


# -- Confidence gating ------------------------------------------------------


class _ForbiddenPredictor:
    def predict(self, query: str) -> Any:
        raise AssertionError("a resolved rules join must not consult the model")


def test_complete_join_rules_proceed_without_semantic_fallback(
    config: AppConfig,
) -> None:
    phase_two = config_with_phase(config, 2)

    decision = orchestrate_query(
        INNER_QUERY, config=phase_two, predictor=_ForbiddenPredictor()
    )

    assert decision.decision is Decision.PROCEED
    assert decision.source is ConfidenceSource.RULES
    assert decision.model_prediction is None
    assert decision.result.join is not None


@pytest.mark.parametrize(
    "spec",
    [
        _join_spec(how=None),
        _join_spec(projections=()),
        _join_spec(left_sheet=None),
        _join_spec(warnings=("unsupported-join-evidence: right join",)),
    ],
)
def test_incomplete_join_evidence_never_proceeds(
    config: AppConfig, spec: JoinSpec
) -> None:
    phase_two = config_with_phase(config, 2)
    result = make_result(Intent.JOIN, raw_query=INNER_QUERY).model_copy(
        update={"join": spec, "warnings": spec.warnings}
    )

    from excel_assistant.nlu.rules import IntentCandidate, RuleInterpretation

    interpretation = RuleInterpretation(
        result=result,
        candidates=(IntentCandidate(intent=Intent.JOIN, confidence=0.99),),
        matched_rule_ids=(),
    )
    decision = ConfidenceOrchestrator(
        config=phase_two, interpret=lambda query, config: interpretation
    ).orchestrate(INNER_QUERY)

    assert decision.decision is not Decision.PROCEED
    assert decision.confidence.required_parameters == 0.0


def test_semantic_prediction_cannot_author_a_join_spec(
    config: AppConfig, make_prediction
) -> None:
    from excel_assistant.nlu.rules import IntentCandidate, RuleInterpretation

    unknown = make_result(Intent.UNKNOWN, raw_query="combine the two sheets")
    interpretation = RuleInterpretation(
        result=unknown,
        candidates=(IntentCandidate(intent=Intent.UNKNOWN, confidence=0.40),),
        matched_rule_ids=(),
    )
    predictor = _RecordingPredictor(
        make_prediction(Intent.JOIN, calibrated=0.99, gap=0.70)
    )
    orchestrator = ConfidenceOrchestrator(
        config=config_with_phase(config, 2),
        predictor=predictor,
        interpret=lambda query, config: interpretation,
    )

    decision = orchestrator.orchestrate("combine the two sheets")

    assert decision.decision is Decision.CLARIFY
    assert decision.model_prediction is not None
    assert decision.model_prediction.intent is Intent.JOIN
    assert decision.result.join is None


def test_semantic_join_prediction_cannot_enable_phase_one(
    config: AppConfig, make_prediction
) -> None:
    from excel_assistant.nlu.rules import IntentCandidate, RuleInterpretation

    unknown = make_result(Intent.UNKNOWN, raw_query="combine the two sheets")
    interpretation = RuleInterpretation(
        result=unknown,
        candidates=(IntentCandidate(intent=Intent.UNKNOWN, confidence=0.40),),
        matched_rule_ids=(),
    )
    orchestrator = ConfidenceOrchestrator(
        config=config,
        predictor=_RecordingPredictor(make_prediction(Intent.JOIN)),
        interpret=lambda query, config: interpretation,
    )

    decision = orchestrator.orchestrate("combine the two sheets")

    assert decision.decision is Decision.REJECT
    assert decision.model_prediction is not None
    assert decision.model_prediction.intent is Intent.JOIN


class _RecordingPredictor:
    def __init__(self, prediction: Any) -> None:
        self.prediction = prediction
        self.calls: list[str] = []

    def predict(self, query: str) -> Any:
        self.calls.append(query)
        return self.prediction


# -- Planner ----------------------------------------------------------------


def test_planner_builds_the_canonical_join_ast(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    outcome = plan_operation(
        _join_decision(), _join_schema(), phase_two
    )

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    nodes = outcome.plan.plan.nodes
    assert [node.node for node in nodes] == ["scan", "join", "emit"]
    assert isinstance(nodes[0], ScanNode) and nodes[0].sheet == "Orders"
    assert isinstance(nodes[1], JoinNode)
    assert nodes[1].how is JoinHow.INNER
    assert nodes[1].left_sheet == "Orders"
    assert nodes[1].right_sheet == "Customers"
    assert [projection.side for projection in nodes[1].projections] == [
        "left",
        "right",
    ]
    assert isinstance(nodes[2], EmitNode)
    assert nodes[2].kind is EmitKind.TABLE
    assert nodes[2].source_node == "join1"
    assert outcome.plan.plan_id.startswith("plan-")
    assert outcome.plan_hash == outcome.plan.plan.content_hash()


@pytest.mark.parametrize(
    ("spec", "expected"),
    [
        (_join_spec(how=None), PlanRejectionReason.INVALID_VALUE),
        (_join_spec(projections=()), PlanRejectionReason.MISSING_PARAMETER),
        (
            _join_spec(warnings=("unsupported-join-evidence: right join",)),
            PlanRejectionReason.INVALID_VALUE,
        ),
        (
            _join_spec(right_key=None),
            PlanRejectionReason.MISSING_PARAMETER,
        ),
    ],
)
def test_planner_rejects_unresolved_or_unsupported_join_evidence(
    config: AppConfig, spec: JoinSpec, expected: PlanRejectionReason
) -> None:
    phase_two = config_with_phase(config, 2)
    outcome = plan_operation(_join_decision(spec), _join_schema(), phase_two)

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is expected


def test_planner_rejects_join_at_phase_one(config: AppConfig) -> None:
    outcome = plan_operation(_join_decision(), _join_schema(), config)

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.PHASE_GATED


def test_planner_rejects_semantic_join_origin(
    config: AppConfig, make_prediction
) -> None:
    decision = make_decision(
        _join_decision().result,
        source=ConfidenceSource.SEMANTIC,
        model_prediction=make_prediction(Intent.JOIN),
    )
    outcome = plan_operation(
        decision, _join_schema(), config_with_phase(config, 2)
    )

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.SEMANTIC_ORIGIN


def test_planner_rejects_mismatched_key_column_types(config: AppConfig) -> None:
    outcome = plan_operation(
        _join_decision(),
        _join_schema(right_key_type=ColumnType.TEXT),
        config_with_phase(config, 2),
    )

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.INVALID_FIELD_TYPE


def test_planner_rejects_projection_present_on_both_sheets(
    config: AppConfig,
) -> None:
    spec = _join_spec(
        projections=(("customer id", "customer_id", None),)
    )
    outcome = plan_operation(
        _join_decision(spec), _join_schema(), config_with_phase(config, 2)
    )

    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.AMBIGUOUS_FIELD
    assert "qualify" in outcome.reasons[0]


# -- AST and validated-plan boundary ----------------------------------------


def test_join_ast_round_trips_and_validates(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    plan = _join_plan()

    restored = OperationPlan.model_validate_json(plan.model_dump_json())

    assert restored == plan
    validated = validate_plan(restored, phase_two, _join_schema())
    assert validated.plan_hash == plan.content_hash()
    assert require_validated_plan(validated) is validated


def test_raw_join_plan_cannot_be_executed(config: AppConfig) -> None:
    raw = _join_plan()

    with pytest.raises(PlanningError):
        require_validated_plan(raw)


def test_join_alias_uniqueness_is_enforced_by_both_schemas() -> None:
    from excel_assistant.schemas.plan import FieldRef

    field = FieldRef(key="Orders!B", sheet="Orders", header="order id")
    duplicate = (
        JoinProjection(field=field, alias="value", side="left"),
        JoinProjection(field=field, alias="VALUE", side="right"),
    )

    with pytest.raises(ValidationError):
        JoinNode(
            id="join1",
            left_sheet="Orders",
            right_sheet="Customers",
            left_key=field,
            right_key=field,
            projections=duplicate,
        )
    with pytest.raises(ValidationError):
        _join_spec(
            projections=(
                ("order id", "value", "left"),
                ("name", "VALUE", "right"),
            )
        )


def test_join_keys_do_not_coerce_large_integers_to_float() -> None:
    from excel_assistant.execution.evaluator import _join_key

    base = 2**53
    assert _join_key(base) != _join_key(base + 1)
    assert _join_key(10**30) != _join_key(10**30 + 1)
    assert _join_key(1) == _join_key(1.0)


def test_validation_rejects_non_canonical_join_shapes(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    value_emit = _join_plan().model_copy(
        update={
            "nodes": (
                _join_plan().nodes[0],
                _join_plan().nodes[1],
                EmitNode(id="emit1", kind=EmitKind.VALUE, source_node="join1"),
            )
        }
    )

    with pytest.raises(PlanningError):
        validate_plan(value_emit, phase_two, _join_schema())


def test_join_table_shape_generates_no_formula(
    config: AppConfig, registry
) -> None:
    phase_two = config_with_phase(config, 2)
    validated = validate_plan(_join_plan(), phase_two, _join_schema())

    assert (
        generate_formula(validated, _join_schema(), phase_two, registry=registry)
        is None
    )


def test_join_json_is_safe_for_api_serialization(config: AppConfig) -> None:
    validated = validate_plan(
        _join_plan(), config_with_phase(config, 2), _join_schema()
    )
    payload = validated.plan.model_dump(mode="json")

    assert json.loads(json.dumps(payload))["nodes"][1]["node"] == "join"
