"""Checkpoint 3 integration tests for confirmation-aware planner safety."""

from __future__ import annotations

from typing import Any

import pytest

from excel_assistant.enums import Decision
from excel_assistant.errors import PlanningError
from excel_assistant.pipeline_session import (
    ConfirmationAuthority,
    ConfirmationEligibilityError,
)
from excel_assistant.planning.planner import OperationPlanner
from excel_assistant.resume_store import ResumeStore
from excel_assistant.schemas.confidence import (
    ConfirmedDecision,
    ConfidenceBand,
    ConfidenceDecision,
    ConfidenceSource,
    _waived_confirmation_warning,
)
from excel_assistant.schemas.dialogue import (
    ClarificationAnswer,
    ClarificationKind,
    QuickReply,
)
from excel_assistant.schemas.nlu import AggregateFunction, ConfidenceReport, Intent
from excel_assistant.schemas.plan import canonical_digest
from excel_assistant.schemas.planning import PlanRejectionReason, PlanStatus
from excel_assistant.schemas.resume import (
    CONFIRMABLE_OPERATION_NEGATION_WARNING,
    ConfirmationEligibility,
    ConfirmationProvenance,
    PendingClarificationSnapshot,
)
from excel_assistant.schemas.workbook import WorkbookSchema
from tests.planning_helpers import make_entity, make_result, make_schema

pytestmark = pytest.mark.integration

_FINGERPRINT = "a" * 64
_P2_REASON = "rules-weaker-than-threshold: confidence 0.65 < 0.70"


def _p1_decision(
    *, warnings: tuple[str, ...] = (CONFIRMABLE_OPERATION_NEGATION_WARNING,)
) -> ConfidenceDecision:
    return ConfidenceDecision(
        raw_query="do not sum salary",
        result=make_result(
            Intent.AGGREGATE,
            raw_query="do not sum salary",
            aggregate_function=AggregateFunction.SUM,
            entities=(make_entity("salary"),),
            warnings=warnings,
        ),
        confidence=ConfidenceReport(
            intent=0.70,
            entity_resolution=0.0,
            schema_validity=1.0,
            required_parameters=0.0,
            ambiguity=0.0,
        ),
        decision=Decision.CLARIFY,
        band=ConfidenceBand.MEDIUM,
        source=ConfidenceSource.RULES,
        reasons=(
            "operation-negated: the requested operation is negated and "
            "must not be executed without explicit confirmation",
        ),
        clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
        clarification_options=(
            QuickReply(label="Yes, run it", value="confirm"),
            QuickReply(label="No, cancel", value="cancel"),
        ),
    )


def _p2_decision(*, warnings: tuple[str, ...] = ()) -> ConfidenceDecision:
    return ConfidenceDecision(
        raw_query="sum salary",
        result=make_result(
            Intent.AGGREGATE,
            raw_query="sum salary",
            aggregate_function=AggregateFunction.SUM,
            entities=(make_entity("salary"),),
            warnings=warnings,
        ),
        confidence=ConfidenceReport(
            intent=0.65,
            entity_resolution=1.0,
            schema_validity=1.0,
            required_parameters=1.0,
            ambiguity=0.0,
        ),
        decision=Decision.CLARIFY,
        band=ConfidenceBand.LOW,
        source=ConfidenceSource.RULES,
        reasons=(_P2_REASON,),
        clarification_kind=ClarificationKind.CONFIRM_INTERPRETATION,
        clarification_options=(
            QuickReply(label="Use 'aggregate'", value="aggregate"),
            QuickReply(label="Rephrase the request", value="rephrase"),
        ),
    )


def _snapshot(decision: ConfidenceDecision, provenance: ConfirmationProvenance) -> PendingClarificationSnapshot:
    payload: dict[str, Any] = {
        "contract_version": 1,
        "session_id": "lib-ab12",
        "pending_id": "pc_01",
        "epoch": 17,
        "binding_id": "upload-7",
        "original_query": decision.raw_query,
        "decision": decision.model_dump(mode="json"),
        "provenance": provenance.model_dump(mode="json"),
    }
    payload["decision_fingerprint"] = canonical_digest(payload, ensure_ascii=False)
    return PendingClarificationSnapshot.model_validate(payload)


def _confirmed_p1(
    *, warnings: tuple[str, ...] = (CONFIRMABLE_OPERATION_NEGATION_WARNING,)
) -> ConfirmedDecision:
    provenance = ConfirmationProvenance(
        eligibility=ConfirmationEligibility.OPERATION_NEGATION,
        warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        option_values=("confirm", "cancel"),
        config_fingerprint=_FINGERPRINT,
    )
    store = ResumeStore(store_id="store-1")
    descriptor = store.create(_snapshot(_p1_decision(warnings=warnings), provenance))
    consumed = store.consume(
        ClarificationAnswer(
            session_id=descriptor.session_id,
            pending_id=descriptor.pending_id,
            token=descriptor.token,
            value="confirm",
            source="quick_reply",
            binding_id=descriptor.binding_id,
        )
    )
    return ConfirmationAuthority(store).issue(consumed)


def _confirmed_p2() -> ConfirmedDecision:
    provenance = ConfirmationProvenance(
        eligibility=ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD,
        orchestrator_reason=_P2_REASON,
        option_values=("aggregate", "rephrase"),
        config_fingerprint=_FINGERPRINT,
        rule_confidence=0.65,
        threshold=0.70,
    )
    store = ResumeStore(store_id="store-1")
    descriptor = store.create(_snapshot(_p2_decision(), provenance))
    consumed = store.consume(
        ClarificationAnswer(
            session_id=descriptor.session_id,
            pending_id=descriptor.pending_id,
            token=descriptor.token,
            value="aggregate",
            source="quick_reply",
            binding_id=descriptor.binding_id,
        )
    )
    return ConfirmationAuthority(store).issue(consumed)


def test_p1_confirmation_plans_only_its_exact_warning() -> None:
    confirmed = _confirmed_p1()
    schema = make_schema()

    assert _waived_confirmation_warning(confirmed) == (
        CONFIRMABLE_OPERATION_NEGATION_WARNING
    )
    outcome = OperationPlanner().plan(confirmed, schema)
    assert outcome.status is PlanStatus.PLANNED
    assert outcome.workbook_hash == schema.workbook_hash
    assert CONFIRMABLE_OPERATION_NEGATION_WARNING in outcome.warnings


def test_p2_confirmation_plans_without_warning_suppression() -> None:
    outcome = OperationPlanner().plan(_confirmed_p2(), make_schema())
    assert outcome.status is PlanStatus.PLANNED


def _with_mutated_warnings(
    confirmed: ConfirmedDecision, warnings: tuple[str, ...]
) -> ConfirmedDecision:
    return confirmed.model_copy(
        update={"result": confirmed.result.model_copy(update={"warnings": warnings})}
    )


def test_post_issuance_warning_mutation_cannot_waive_unrelated_blocker() -> None:
    confirmed = _with_mutated_warnings(
        _confirmed_p1(),
        (
            CONFIRMABLE_OPERATION_NEGATION_WARNING,
            "unresolved-filter-field: unknown column",
        ),
    )
    outcome = OperationPlanner().plan(confirmed, make_schema())

    assert _waived_confirmation_warning(confirmed) is None
    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.BLOCKED_EVIDENCE
    assert CONFIRMABLE_OPERATION_NEGATION_WARNING in " ".join(outcome.reasons)
    assert any("unresolved-filter-field" in item for item in outcome.warnings)


def test_post_issuance_warning_mutation_cannot_waive_unsupported_aggregate() -> None:
    confirmed = _with_mutated_warnings(
        _confirmed_p1(),
        (
            CONFIRMABLE_OPERATION_NEGATION_WARNING,
            "unsupported-aggregate: no approved aggregate was requested",
        ),
    )
    outcome = OperationPlanner().plan(confirmed, make_schema())

    assert _waived_confirmation_warning(confirmed) is None
    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.BLOCKED_EVIDENCE


def test_unsupported_operation_remains_blocked_after_confirmation() -> None:
    decision = _p1_decision().model_copy(
        update={
            "result": make_result(
                Intent.UNKNOWN,
                raw_query="do not sum salary",
                warnings=(CONFIRMABLE_OPERATION_NEGATION_WARNING,),
            )
        }
    )
    provenance = ConfirmationProvenance(
        eligibility=ConfirmationEligibility.OPERATION_NEGATION,
        warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        option_values=("confirm", "cancel"),
        config_fingerprint=_FINGERPRINT,
    )
    store = ResumeStore(store_id="store-1")
    descriptor = store.create(_snapshot(decision, provenance))
    consumed = store.consume(
        ClarificationAnswer(
            session_id=descriptor.session_id,
            pending_id=descriptor.pending_id,
            token=descriptor.token,
            value="confirm",
            source="quick_reply",
            binding_id=descriptor.binding_id,
        )
    )
    confirmed = ConfirmationAuthority(store).issue(consumed)

    outcome = OperationPlanner().plan(confirmed, make_schema())
    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.UNSUPPORTED_INTENT


def test_failed_confirmation_preserves_original_warning_behavior() -> None:
    decision = _p1_decision()
    provenance = ConfirmationProvenance(
        eligibility=ConfirmationEligibility.OPERATION_NEGATION,
        warning=CONFIRMABLE_OPERATION_NEGATION_WARNING,
        option_values=("confirm", "cancel"),
        config_fingerprint=_FINGERPRINT,
    )
    store = ResumeStore(store_id="store-1")
    descriptor = store.create(_snapshot(decision, provenance))
    consumed = store.consume(
        ClarificationAnswer(
            session_id=descriptor.session_id,
            pending_id=descriptor.pending_id,
            token=descriptor.token,
            value="cancel",
            source="quick_reply",
            binding_id=descriptor.binding_id,
        )
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)

    outcome = OperationPlanner().plan(decision, make_schema())
    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.DECISION_NOT_PROCEED
    assert CONFIRMABLE_OPERATION_NEGATION_WARNING in outcome.warnings


def test_p2_cannot_confirm_a_hard_blocker() -> None:
    provenance = ConfirmationProvenance(
        eligibility=ConfirmationEligibility.RULES_WEAKER_THAN_THRESHOLD,
        orchestrator_reason=_P2_REASON,
        option_values=("aggregate", "rephrase"),
        config_fingerprint=_FINGERPRINT,
        rule_confidence=0.65,
        threshold=0.70,
    )
    store = ResumeStore(store_id="store-1")
    descriptor = store.create(
        _snapshot(
            _p2_decision(warnings=("unresolved-filter-field: unknown column",)),
            provenance,
        )
    )
    consumed = store.consume(
        ClarificationAnswer(
            session_id=descriptor.session_id,
            pending_id=descriptor.pending_id,
            token=descriptor.token,
            value="aggregate",
            source="quick_reply",
            binding_id=descriptor.binding_id,
        )
    )
    with pytest.raises(ConfirmationEligibilityError):
        ConfirmationAuthority(store).issue(consumed)


def test_unauthorized_confirmed_decision_cannot_yield_validated_plan() -> None:
    payload = _p1_decision().model_dump(mode="json")
    payload["decision"] = Decision.PROCEED.value
    unauthorized = ConfirmedDecision.model_validate(payload)

    outcome = OperationPlanner().plan(unauthorized, make_schema())
    assert outcome.status is PlanStatus.REJECTED
    assert outcome.rejection is PlanRejectionReason.BLOCKED_EVIDENCE
    from excel_assistant.schemas.planning import validated_plan_from_outcome

    with pytest.raises(PlanningError):
        validated_plan_from_outcome(outcome)


def test_authorized_confirmed_decision_yields_validated_plan() -> None:
    from excel_assistant.schemas.planning import validated_plan_from_outcome

    schema: WorkbookSchema = make_schema()
    outcome = OperationPlanner().plan(_confirmed_p1(), schema)
    validated = validated_plan_from_outcome(outcome)
    assert validated.plan is outcome.plan.plan
