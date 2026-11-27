"""Deterministic NLU-evidence-to-AST planning (Step 6)."""

from __future__ import annotations

import pytest

from excel_assistant.config import AppConfig
from excel_assistant.enums import Decision
from excel_assistant.planning import plan_operation, serialize_plan
from excel_assistant.schemas.confidence import ConfidenceSource
from excel_assistant.schemas.nlu import (
    AggregateFunction,
    ComparisonOperator,
    EntityKind,
    Intent,
    LookupMethod,
    LookupSpec,
    ResolutionStage,
    ResolvedEntity,
    SortDirection,
    SortSpec,
)
from excel_assistant.schemas.plan import EmitKind, LookupMode, NodeKind, WriteContent
from excel_assistant.schemas.planning import PlanRejectionReason, PlanStatus
from excel_assistant.schemas.workbook import ColumnType
from tests.planning_helpers import (
    config_with_phase,
    make_column,
    make_condition,
    make_decision,
    make_entity,
    make_result,
    make_schema,
)

pytestmark = pytest.mark.unit


def _aggregate_result():
    return make_result(
        Intent.AGGREGATE,
        raw_query="sum sales where region is West",
        aggregate_function=AggregateFunction.SUM,
        entities=(
            make_entity("sum", kind=EntityKind.FUNCTION, value="sum"),
            make_entity("region"),
            make_entity("salary"),
        ),
        conditions=(
            make_condition("region", ComparisonOperator.EQ, "West"),
        ),
    )


def _assert_rejected(outcome, reason: PlanRejectionReason) -> None:
    assert outcome.status is PlanStatus.REJECTED
    assert outcome.plan is None
    assert outcome.rejection is reason
    assert outcome.reasons[0].startswith(f"{reason.value}: ")
    assert outcome.to_error_payload()["rejection"] == reason.value


def _lookup_schema():
    return make_schema(
        (
            make_column("A", "employee id", ColumnType.NUMERIC, index=0),
            make_column("B", "salary", ColumnType.NUMERIC, index=1),
            make_column("C", "region", ColumnType.TEXT, index=2),
        )
    )


def _cross_sheet_schema():
    context = make_schema(
        (
            make_column("A", "employee id", ColumnType.NUMERIC, index=0),
            make_column("B", "region", ColumnType.TEXT, index=1),
        ),
        sheet_name="Employees",
    )
    source = make_schema(
        (
            make_column("A", "employee id", ColumnType.NUMERIC, index=0),
            make_column("B", "salary", ColumnType.NUMERIC, index=1),
        ),
        sheet_name="Payroll",
    )
    return context.model_copy(update={"sheets": context.sheets + source.sheets})


def _lookup_result(
    query: str,
    *,
    mode: LookupMethod | None = LookupMethod.VLOOKUP,
    value: object = 101,
    key: str = "employee id",
    return_field: str = "salary",
    sheet: str | None = "Employees",
    context_sheet: str | None = None,
    approximate: bool = False,
    warnings: tuple[str, ...] = (),
    conditions: tuple = (),
    sorts: tuple = (),
    aggregate_function: AggregateFunction | None = None,
):
    result = make_result(
        Intent.LOOKUP,
        raw_query=query,
        conditions=conditions,
        sorts=sorts,
        aggregate_function=aggregate_function,
    )
    spec = LookupSpec(
        mode=mode,
        lookup_value=value,  # type: ignore[arg-type]
        lookup_field=make_entity(key),
        return_field=make_entity(return_field),
        sheet=(
            make_entity(sheet, kind=EntityKind.SHEET, value=sheet.casefold())
            if sheet is not None
            else None
        ),
        context_sheet=(
            make_entity(
                context_sheet,
                kind=EntityKind.SHEET,
                value=context_sheet.casefold(),
            )
            if context_sheet is not None
            else None
        ),
        approximate=approximate,
        warnings=warnings,
    )
    return result.model_copy(update={"lookup": spec})


def test_non_proceed_decision_cannot_be_planned(config: AppConfig) -> None:
    decision = make_decision(_aggregate_result(), decision=Decision.REJECT)
    outcome = plan_operation(decision, make_schema(), config)
    _assert_rejected(outcome, PlanRejectionReason.DECISION_NOT_PROCEED)
    assert outcome.details["decision"] == "reject"


def test_semantic_origin_cannot_authorise_a_plan(
    config: AppConfig, make_prediction
) -> None:
    decision = make_decision(
        _aggregate_result(),
        source=ConfidenceSource.SEMANTIC,
        model_prediction=make_prediction(Intent.AGGREGATE, calibrated=0.99),
    )
    outcome = plan_operation(decision, make_schema(), config)
    _assert_rejected(outcome, PlanRejectionReason.SEMANTIC_ORIGIN)
    assert outcome.details["source"] == "semantic"


def test_blocked_step3_evidence_is_preserved_and_stops_planning(
    config: AppConfig,
) -> None:
    result = make_result(
        Intent.AGGREGATE,
        raw_query="do not sum salary",
        aggregate_function=AggregateFunction.SUM,
        entities=(
            make_entity("sum", kind=EntityKind.FUNCTION, value="sum"),
            make_entity("salary"),
        ),
        warnings=(
            "operation-negated: the user negated the requested operation",
        ),
    )
    outcome = plan_operation(make_decision(result), make_schema(), config)
    _assert_rejected(outcome, PlanRejectionReason.BLOCKED_EVIDENCE)
    assert outcome.warnings == result.warnings
    assert "operation-negated" in outcome.details["evidence"]


def test_all_approved_step3_blocker_strings_stop_planning(config: AppConfig) -> None:
    blockers = (
        "unresolved-filter-field: no column",
        "missing-value-filter: no null operator",
        "multiple-aggregate-functions: two functions",
        "operation-negated: operation",
        "intent-not-recognized: opaque",
        "unsupported-aggregate: median",
        "intent-ambiguity: tie",
        "ambiguous-exclusion-field: several fields",
    )
    for warning in blockers:
        result = make_result(Intent.AGGREGATE, warnings=(warning,))
        outcome = plan_operation(make_decision(result), make_schema(), config)
        assert outcome.rejection is PlanRejectionReason.BLOCKED_EVIDENCE
        assert outcome.warnings == (warning,)


def test_future_phase_intent_is_phase_gated(config: AppConfig) -> None:
    result = make_result(Intent.CREATE_CHART)
    outcome = plan_operation(make_decision(result), make_schema(), config)
    _assert_rejected(outcome, PlanRejectionReason.PHASE_GATED)
    assert outcome.details["required_phase"] == 3
    assert outcome.details["current_phase"] == 1


def test_unsupported_phase1_intent_is_rejected_without_substitution(
    config: AppConfig,
) -> None:
    outcome = plan_operation(
        make_decision(make_result(Intent.UNKNOWN)), make_schema(), config
    )
    _assert_rejected(outcome, PlanRejectionReason.UNSUPPORTED_INTENT)
    assert outcome.details["intent"] == "unknown"


def test_planner_builds_aggregate_with_filter(config: AppConfig) -> None:
    result = _aggregate_result()
    schema = make_schema()
    decision = make_decision(result)
    before = (decision.model_dump(mode="json"), schema.model_dump(mode="json"))

    outcome = plan_operation(decision, schema, config)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.node_kinds() == (
        NodeKind.SCAN,
        NodeKind.FILTER,
        NodeKind.AGGREGATE,
        NodeKind.EMIT,
    )
    filter_node = outcome.plan.nodes[1]
    assert filter_node.conditions[0].field.key == "Employees!B"
    assert filter_node.conditions[0].operator is ComparisonOperator.EQ
    assert filter_node.conditions[0].value == "West"
    aggregate = outcome.plan.nodes[2]
    assert aggregate.field is not None
    assert aggregate.field.key == "Employees!A"
    assert outcome.plan.nodes[3].kind is EmitKind.VALUE
    assert outcome.plan_hash == outcome.plan.content_hash()
    assert outcome.warnings == ()
    assert (decision.model_dump(mode="json"), schema.model_dump(mode="json")) == before


def test_planner_accepts_existing_step3_resolution_without_rescoring(
    config: AppConfig,
) -> None:
    entity = make_entity("the salary column")
    resolved = ResolvedEntity(
        entity=entity,
        key="Employees!A",
        sheet="Employees",
        header_original="salary",
        qualified_name="Employees.salary",
        stage=ResolutionStage.EXACT,
        score=1.0,
    )
    result = make_result(
        Intent.AGGREGATE,
        raw_query="sum the salary column",
        aggregate_function=AggregateFunction.SUM,
        entities=(entity,),
        resolutions=(resolved,),
    )
    outcome = plan_operation(make_decision(result), make_schema(), config)
    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.nodes[1].field.key == "Employees!A"
    assert outcome.traces[0].notes == ("accepted existing Step 3 resolution",)


def test_ambiguous_column_is_rejected_without_choosing_first(
    config: AppConfig,
) -> None:
    columns = (
        make_column("A", "amount", index=0),
        make_column("B", "amount", index=1),
    )
    result = make_result(
        Intent.AGGREGATE,
        raw_query="sum amount",
        aggregate_function=AggregateFunction.SUM,
        entities=(make_entity("amount"),),
    )
    outcome = plan_operation(make_decision(result), make_schema(columns), config)
    _assert_rejected(outcome, PlanRejectionReason.AMBIGUOUS_FIELD)
    assert outcome.details["candidate_count"] == 2


def test_sort_without_field_is_rejected_not_inferred_from_output(
    config: AppConfig,
) -> None:
    result = make_result(
        Intent.SORT_ROWS,
        raw_query="show top 5 salaries",
        sorts=(
            SortSpec(
                field=None,
                direction=SortDirection.DESCENDING,
                limit=5,
            ),
        ),
    )
    outcome = plan_operation(make_decision(result), make_schema(), config)
    _assert_rejected(outcome, PlanRejectionReason.MISSING_PARAMETER)
    assert "aggregate output" in outcome.reasons[0]


def test_aggregate_with_resolved_sort_is_rejected_before_a_sort_node(
    config: AppConfig,
) -> None:
    salary = make_entity("salary")
    region = make_entity("region")
    result = make_result(
        Intent.AGGREGATE,
        raw_query="sum salary sorted by region",
        aggregate_function=AggregateFunction.SUM,
        entities=(salary, region),
        sorts=(SortSpec(field=region, direction=SortDirection.ASCENDING),),
    )

    outcome = plan_operation(make_decision(result), make_schema(), config)

    _assert_rejected(outcome, PlanRejectionReason.INVALID_PLAN)
    assert outcome.details["sort_key_count"] == 1
    assert "scalar" in outcome.reasons[0]


def test_aggregate_with_direction_only_sort_keeps_missing_parameter(
    config: AppConfig,
) -> None:
    result = make_result(
        Intent.AGGREGATE,
        raw_query="sum salary sorted descending",
        aggregate_function=AggregateFunction.SUM,
        entities=(make_entity("salary"),),
        sorts=(SortSpec(field=None, direction=SortDirection.DESCENDING),),
    )

    outcome = plan_operation(make_decision(result), make_schema(), config)

    _assert_rejected(outcome, PlanRejectionReason.MISSING_PARAMETER)
    assert "no resolved field" in outcome.reasons[0]


def test_aggregate_with_unresolved_sort_field_keeps_unresolved_field(
    config: AppConfig,
) -> None:
    result = make_result(
        Intent.AGGREGATE,
        raw_query="sum salary sorted by ghost",
        aggregate_function=AggregateFunction.SUM,
        entities=(make_entity("salary"),),
        sorts=(
            SortSpec(
                field=make_entity("ghost"),
                direction=SortDirection.ASCENDING,
            ),
        ),
    )

    outcome = plan_operation(make_decision(result), make_schema(), config)

    _assert_rejected(outcome, PlanRejectionReason.UNRESOLVED_FIELD)


def test_plain_aggregate_is_still_planned(config: AppConfig) -> None:
    result = make_result(
        Intent.AGGREGATE,
        raw_query="sum salary",
        aggregate_function=AggregateFunction.SUM,
        entities=(make_entity("salary"),),
    )

    outcome = plan_operation(make_decision(result), make_schema(), config)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.node_kinds() == (
        NodeKind.SCAN,
        NodeKind.AGGREGATE,
        NodeKind.EMIT,
    )
    assert outcome.plan.nodes[-1].kind is EmitKind.VALUE


def test_table_sort_is_still_planned(config: AppConfig) -> None:
    result = make_result(
        Intent.SORT_ROWS,
        raw_query="sort employees by salary descending",
        sorts=(
            SortSpec(
                field=make_entity("salary"),
                direction=SortDirection.DESCENDING,
            ),
        ),
    )

    outcome = plan_operation(make_decision(result), make_schema(), config)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.node_kinds() == (
        NodeKind.SCAN,
        NodeKind.SORT,
        NodeKind.EMIT,
    )
    assert outcome.plan.nodes[-1].kind is EmitKind.TABLE


def test_filter_followed_by_sort_is_still_planned(config: AppConfig) -> None:
    result = make_result(
        Intent.FILTER_ROWS,
        raw_query="show employees where region is West sorted by salary descending",
        conditions=(make_condition("region", ComparisonOperator.EQ, "West"),),
        sorts=(
            SortSpec(
                field=make_entity("salary"),
                direction=SortDirection.DESCENDING,
            ),
        ),
    )

    outcome = plan_operation(make_decision(result), make_schema(), config)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.node_kinds() == (
        NodeKind.SCAN,
        NodeKind.FILTER,
        NodeKind.SORT,
        NodeKind.EMIT,
    )
    assert outcome.plan.nodes[-1].kind is EmitKind.TABLE


def test_formula_write_without_target_is_rejected_not_guessed(
    config: AppConfig,
) -> None:
    result = make_result(
        Intent.FORMULA_WRITE,
        raw_query="write formula to sum salary",
        aggregate_function=AggregateFunction.SUM,
        entities=(
            make_entity("sum", kind=EntityKind.FUNCTION, value="sum"),
            make_entity("salary"),
        ),
    )
    outcome = plan_operation(make_decision(result), make_schema(), config)
    _assert_rejected(outcome, PlanRejectionReason.MISSING_PARAMETER)
    assert "explicit target cell" in outcome.reasons[0]


def test_formula_write_with_explicit_target_plans_emit_and_write(
    config: AppConfig,
) -> None:
    result = make_result(
        Intent.FORMULA_WRITE,
        raw_query="write formula to sum salary into B2",
        aggregate_function=AggregateFunction.SUM,
        entities=(
            make_entity("sum", kind=EntityKind.FUNCTION, value="sum"),
            make_entity("salary"),
            make_entity("Employees!B2", kind=EntityKind.RANGE),
        ),
    )
    outcome = plan_operation(make_decision(result), make_schema(), config)
    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.node_kinds() == (
        NodeKind.SCAN,
        NodeKind.AGGREGATE,
        NodeKind.EMIT,
        NodeKind.WRITE,
    )
    emit, write = outcome.plan.nodes[2], outcome.plan.nodes[3]
    assert emit.kind is EmitKind.FORMULA
    assert write.content is WriteContent.FORMULA
    assert write.target_sheet == "Employees"
    assert write.target_cell == "B2"
    assert "formula_text" not in serialize_plan(outcome.plan)


def test_malformed_write_target_is_not_repaired(config: AppConfig) -> None:
    result = make_result(
        Intent.FORMULA_WRITE,
        raw_query="write formula into B2 and C3",
        entities=(
            make_entity("B2 and C3", kind=EntityKind.RANGE),
        ),
    )
    outcome = plan_operation(make_decision(result), make_schema(), config)
    _assert_rejected(outcome, PlanRejectionReason.MISSING_PARAMETER)


def test_repeated_planning_is_deterministic(config: AppConfig) -> None:
    decision = make_decision(_aggregate_result())
    schema = make_schema()
    first = plan_operation(decision, schema, config)
    second = plan_operation(decision, schema, config)
    assert first == second
    assert first.plan is not None and second.plan is not None
    assert serialize_plan(first.plan) == serialize_plan(second.plan)


def test_configured_phase_is_honoured_by_planner(config: AppConfig) -> None:
    two = config_with_phase(config, 2)
    outcome = plan_operation(
        make_decision(make_result(Intent.CREATE_CHART)), make_schema(), two
    )
    _assert_rejected(outcome, PlanRejectionReason.PHASE_GATED)
    assert outcome.details["required_phase"] == 3
    assert outcome.details["current_phase"] == 2


@pytest.mark.parametrize(
    ("method", "mode"),
    [
        (LookupMethod.VLOOKUP, LookupMode.VLOOKUP),
        (LookupMethod.XLOOKUP, LookupMode.XLOOKUP),
        (LookupMethod.INDEX_MATCH, LookupMode.INDEX_MATCH),
    ],
)
def test_planner_builds_exact_scalar_lookup_for_all_methods(
    config: AppConfig,
    method: LookupMethod,
    mode: LookupMode,
) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result("lookup salary for 101", mode=method)

    outcome = plan_operation(make_decision(result), _lookup_schema(), phase_two)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.node_kinds() == (NodeKind.SCAN, NodeKind.LOOKUP, NodeKind.EMIT)
    node = outcome.plan.nodes[1]
    assert node.mode is mode
    assert node.lookup_value == 101
    assert node.lookup_field.key == "Employees!A"
    assert node.return_field.key == "Employees!B"
    assert node.approximate is False
    assert outcome.plan.nodes[2].kind is EmitKind.VALUE
    assert outcome.plan.nodes[2].source_node == "lookup1"
    assert "formula_text" not in serialize_plan(outcome.plan)


@pytest.mark.parametrize(
    ("method", "mode"),
    [
        (LookupMethod.VLOOKUP, LookupMode.VLOOKUP),
        (LookupMethod.XLOOKUP, LookupMode.XLOOKUP),
        (LookupMethod.INDEX_MATCH, LookupMode.INDEX_MATCH),
    ],
)
def test_planner_builds_cross_sheet_exact_lookup_for_all_methods(
    config: AppConfig,
    method: LookupMethod,
    mode: LookupMode,
) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result(
        "lookup salary for 101",
        mode=method,
        sheet="Payroll",
        context_sheet="Employees",
    )

    outcome = plan_operation(
        make_decision(result), _cross_sheet_schema(), phase_two
    )

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.nodes[0].sheet == "Employees"
    assert outcome.plan.node_kinds() == (NodeKind.SCAN, NodeKind.LOOKUP, NodeKind.EMIT)
    node = outcome.plan.nodes[1]
    assert node.mode is mode
    assert node.lookup_field.key == "Payroll!A"
    assert node.return_field.key == "Payroll!B"
    assert node.approximate is False
    assert outcome.plan.nodes[2].kind is EmitKind.VALUE
    assert outcome.plan.nodes[2].source_node == "lookup1"


def test_context_sheet_without_lookup_source_is_rejected(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result(
        "vlookup salary for 101", sheet=None, context_sheet="Employees"
    )

    outcome = plan_operation(
        make_decision(result), _cross_sheet_schema(), phase_two
    )

    _assert_rejected(outcome, PlanRejectionReason.MISSING_PARAMETER)
    assert "lookup source sheet" in outcome.reasons[0]


def test_unknown_cross_sheet_lookup_source_is_rejected(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result(
        "vlookup salary for 101", sheet="Ghost", context_sheet="Employees"
    )

    outcome = plan_operation(
        make_decision(result), _cross_sheet_schema(), phase_two
    )

    _assert_rejected(outcome, PlanRejectionReason.UNRESOLVED_FIELD)


def test_cross_sheet_lookup_fields_must_belong_to_source_sheet(
    config: AppConfig,
) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result(
        "vlookup region for 101",
        key="region",
        return_field="salary",
        sheet="Payroll",
        context_sheet="Employees",
    )

    outcome = plan_operation(
        make_decision(result), _cross_sheet_schema(), phase_two
    )

    _assert_rejected(outcome, PlanRejectionReason.UNRESOLVED_FIELD)


def test_lookup_is_phase_gated_at_default_phase(config: AppConfig) -> None:
    result = _lookup_result("vlookup salary for 101")

    outcome = plan_operation(make_decision(result), _lookup_schema(), config)

    _assert_rejected(outcome, PlanRejectionReason.PHASE_GATED)
    assert outcome.details["required_phase"] == 2
    assert outcome.details["current_phase"] == 1


def test_lookup_without_structured_evidence_is_rejected(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)

    outcome = plan_operation(
        make_decision(make_result(Intent.LOOKUP, raw_query="look up salary")),
        _lookup_schema(),
        phase_two,
    )

    _assert_rejected(outcome, PlanRejectionReason.MISSING_PARAMETER)
    assert "structured lookup evidence" in outcome.reasons[0]


@pytest.mark.parametrize(
    ("result", "reason"),
    [
        (
            _lookup_result("lookup salary", mode=None),
            PlanRejectionReason.MISSING_PARAMETER,
        ),
        (
            _lookup_result("vlookup salary", value=None),
            PlanRejectionReason.MISSING_PARAMETER,
        ),
        (
            _lookup_result("vlookup salary", approximate=True),
            PlanRejectionReason.INVALID_VALUE,
        ),
        (
            _lookup_result(
                "vlookup salary",
                warnings=("ambiguous-lookup-evidence: multiple methods",),
            ),
            PlanRejectionReason.AMBIGUOUS_FIELD,
        ),
        (
            _lookup_result(
                "vlookup salary",
                warnings=("unsupported-lookup-approximate: fuzzy",),
            ),
            PlanRejectionReason.INVALID_VALUE,
        ),
        (
            _lookup_result(
                "vlookup salary",
                warnings=("unsupported-lookup-value: expression",),
            ),
            PlanRejectionReason.INVALID_VALUE,
        ),
    ],
)
def test_unsafe_lookup_evidence_is_rejected_without_guessing(
    config: AppConfig,
    result,
    reason: PlanRejectionReason,
) -> None:
    phase_two = config_with_phase(config, 2)

    outcome = plan_operation(make_decision(result), _lookup_schema(), phase_two)

    _assert_rejected(outcome, reason)


def test_lookup_field_ambiguity_is_rejected(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    schema = make_schema(
        (
            make_column("A", "employee id", ColumnType.NUMERIC, index=0),
            make_column("B", "employee id", ColumnType.NUMERIC, index=1),
            make_column("C", "salary", ColumnType.NUMERIC, index=2),
        )
    )
    result = _lookup_result("vlookup salary for 101")

    outcome = plan_operation(make_decision(result), schema, phase_two)

    _assert_rejected(outcome, PlanRejectionReason.AMBIGUOUS_FIELD)
    assert outcome.details["candidate_count"] == 2


def test_lookup_unresolved_field_is_rejected(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result("vlookup salary for 101", key="ghost")

    outcome = plan_operation(make_decision(result), _lookup_schema(), phase_two)

    _assert_rejected(outcome, PlanRejectionReason.UNRESOLVED_FIELD)


def test_lookup_value_must_match_key_field_type(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result("vlookup salary for abc", value="abc")

    outcome = plan_operation(make_decision(result), _lookup_schema(), phase_two)

    _assert_rejected(outcome, PlanRejectionReason.INVALID_VALUE)
    assert outcome.details["column_type"] == "numeric"


@pytest.mark.parametrize(
    ("kwargs", "expected_text"),
    [
        (
            {"conditions": (make_condition("region", ComparisonOperator.EQ, "West"),)},
            "filter",
        ),
        (
            {"sorts": (SortSpec(field=make_entity("region")),)},
            "sort",
        ),
        ({"aggregate_function": AggregateFunction.SUM}, "aggregate"),
    ],
    ids=["filter", "sort", "aggregate"],
)
def test_lookup_rejects_non_scalar_evidence(
    config: AppConfig,
    kwargs,
    expected_text: str,
) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result("vlookup salary for 101", **kwargs)

    outcome = plan_operation(make_decision(result), _lookup_schema(), phase_two)

    _assert_rejected(outcome, PlanRejectionReason.INVALID_PLAN)
    assert expected_text in outcome.reasons[0]


def test_vlookup_rejects_return_column_left_of_key(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result(
        "vlookup employee id for 101",
        mode=LookupMethod.VLOOKUP,
        key="salary",
        return_field="employee id",
    )

    outcome = plan_operation(make_decision(result), _lookup_schema(), phase_two)

    _assert_rejected(outcome, PlanRejectionReason.INVALID_VALUE)
    assert "right of" in outcome.reasons[0]


def test_xlookup_accepts_return_column_left_of_key(config: AppConfig) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result(
        "xlookup employee id for 101",
        mode=LookupMethod.XLOOKUP,
        key="salary",
        return_field="employee id",
    )

    outcome = plan_operation(make_decision(result), _lookup_schema(), phase_two)

    assert outcome.status is PlanStatus.PLANNED
    assert outcome.plan is not None
    assert outcome.plan.nodes[1].return_field.key == "Employees!A"


def test_semantic_origin_cannot_authorise_lookup(
    config: AppConfig,
    make_prediction,
) -> None:
    phase_two = config_with_phase(config, 2)
    result = _lookup_result("vlookup salary for 101")
    decision = make_decision(
        result,
        source=ConfidenceSource.SEMANTIC,
        model_prediction=make_prediction(Intent.LOOKUP, calibrated=0.99),
    )

    outcome = plan_operation(decision, _lookup_schema(), phase_two)

    _assert_rejected(outcome, PlanRejectionReason.SEMANTIC_ORIGIN)
