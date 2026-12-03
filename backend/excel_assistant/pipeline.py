"""Step 8 end-to-end pipeline facade.

This is the only module that joins natural-language interpretation, confidence
orchestration, deterministic planning and validated execution. It does not add a
second interpretation path: the planner receives the single
:class:`~excel_assistant.schemas.confidence.ConfidenceDecision`, and execution
receives only the validated token issued by the planner's validator.

There is no web framework here. The library API and the developer CLI are the
only public surfaces, and every outcome uses the shared
:class:`~excel_assistant.schemas.api.AssistantResponse` envelope.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Protocol

from pydantic import ValidationError

from excel_assistant.config import AppConfig, load_config
from excel_assistant.confidence import (
    SemanticFallback,
    orchestrate_query,
    to_assistant_response,
)
from excel_assistant.enums import Decision, WritePolicy
from excel_assistant.errors import (
    ConfigurationError,
    ExcelAssistantError,
    QueryTooComplexError,
    UnsupportedOperationError,
)
from excel_assistant import pipeline_resume as resume_integration
from excel_assistant.execution import ExecutionBundle, execute_validated_plan_detailed
from excel_assistant.planning import plan_operation
from excel_assistant.schemas.api import (
    AssistantResponse,
    ErrorPayload,
    ResponseStatus,
)
from excel_assistant.schemas.dialogue import ClarificationAnswer, ResumeDescriptor
from excel_assistant.schemas.execution import ExecutionStatus
from excel_assistant.schemas.nlu import Intent
from excel_assistant.schemas.planning import (
    PlanRejectionReason,
    PlanStatus,
    PlanningOutcome,
    validated_plan_from_outcome,
)
from excel_assistant.schemas.workbook import HeaderConfig, WorkbookSchema
from excel_assistant.workbook import load_workbook_schema
from excel_assistant.workbook.source import open_workbook_source


class Predictor(Protocol):
    """Minimal semantic advisor shape accepted by the pipeline."""

    def predict(self, query: str) -> Any: ...


_UNSUPPORTED_REJECTIONS = frozenset(
    {
        PlanRejectionReason.UNSUPPORTED_INTENT,
        PlanRejectionReason.PHASE_GATED,
        PlanRejectionReason.FORMULA_COMPATIBILITY,
    }
)


def _combined_warnings(*groups: tuple[str, ...]) -> tuple[str, ...]:
    return tuple(dict.fromkeys(item for group in groups for item in group))


def _schema_query_data(schema: WorkbookSchema) -> dict[str, Any]:
    """Expose real workbook metadata for a schema query response."""

    return {
        "workbook_schema": schema.model_dump(mode="json"),
        "columns": [
            {
                "sheet": sheet.name,
                "letter": column.column_letter,
                "key": column.key,
                "header": column.header_original,
                "header_path": list(column.header_path),
                "type": column.data_type.value,
                "is_empty_header": column.is_empty_header,
            }
            for sheet in schema.sheets
            for column in sheet.columns
        ],
    }


def _execution_data(bundle: ExecutionBundle) -> dict[str, Any]:
    validation = bundle.validation
    return {
        "execution": bundle.result.model_dump(mode="json"),
        "validation": (
            validation.model_dump(mode="json") if validation is not None else None
        ),
        "fidelity": bundle.fidelity.model_dump(mode="json"),
        "source_integrity": bundle.source_integrity.model_dump(mode="json"),
    }


def _coerce_write_policy(
    value: WritePolicy | str | None,
) -> WritePolicy | None:
    if value is None or isinstance(value, WritePolicy):
        return value
    try:
        return WritePolicy(value)
    except ValueError as exc:
        raise ConfigurationError(
            f"unknown write policy {value!r}",
            details={"write_policy": value},
        ) from exc


def _planning_response(
    response: AssistantResponse,
    outcome: PlanningOutcome,
    *,
    session_id: str,
) -> AssistantResponse:
    reasons = tuple(outcome.reasons)
    message = reasons[0] if reasons else "the operation plan was rejected"
    rejection = outcome.rejection
    data = dict(response.data)
    data.update(
        {
            "plan_status": outcome.status.value,
            "plan_hash": outcome.plan_hash,
            "workbook_hash": outcome.workbook_hash,
            "plan_reasons": list(reasons),
            "plan_rejection": rejection.value if rejection is not None else None,
        }
    )
    warnings = _combined_warnings(response.warnings, outcome.warnings)

    if outcome.status is PlanStatus.REJECTED and rejection in _UNSUPPORTED_REJECTIONS:
        error = UnsupportedOperationError(
            operation=(rejection.value if rejection is not None else "unsupported-plan"),
            required_phase=int(outcome.details.get("required_phase", 1)),
            current_phase=int(outcome.details.get("current_phase", 1)),
        )
        return AssistantResponse.unsupported_operation(session_id, error).model_copy(
            update={"data": data, "warnings": warnings}
        )

    return AssistantResponse(
        session_id=session_id,
        status=ResponseStatus.ERROR,
        message=message,
        data=data,
        warnings=warnings,
        error=ErrorPayload(
            code="planning_rejected",
            message=message,
            details={
                "reason": rejection.value if rejection is not None else None,
                "reasons": list(reasons),
                "details": dict(outcome.details),
            },
        ),
    )


def _execution_response(
    response: AssistantResponse,
    bundle: ExecutionBundle,
    outcome: PlanningOutcome,
    *,
    session_id: str,
) -> AssistantResponse:
    data = dict(response.data)
    validated = validated_plan_from_outcome(outcome)
    data.update(
        {
            "plan_id": validated.plan_id,
            "plan_hash": validated.plan_hash,
            "workbook_hash": validated.workbook_hash,
        }
    )
    data.update(_execution_data(bundle))
    result = bundle.result
    warnings = _combined_warnings(
        response.warnings, outcome.warnings, result.warnings
    )

    if result.status is not ExecutionStatus.OK:
        return AssistantResponse(
            session_id=session_id,
            status=ResponseStatus.ERROR,
            message=result.message,
            data=data,
            warnings=warnings,
            error=ErrorPayload(
                code="execution_failed",
                message=result.message,
                details={
                    "errors": list(result.errors),
                    "plan_id": validated.plan_id,
                },
            ),
        )

    return response.model_copy(
        update={"message": result.message, "data": data, "warnings": warnings}
    )


def run_query(
    query: str,
    workbook: str | Path,
    *,
    session_id: str | None = None,
    config: AppConfig | None = None,
    write_policy: WritePolicy | str | None = None,
    header_config: HeaderConfig | None = None,
    sample_limit: int = 5,
    predictor: Predictor | None = None,
    clarification_answer: ClarificationAnswer | None = None,
    resume_store: Any | None = None,
    binding_id: str | None = None,
) -> AssistantResponse:
    """Run one query from natural language to an API response envelope.

    The user query is interpreted exactly once by the Step 5 orchestrator. A
    supplied ``clarification_answer`` is an opt-in resume path: it consumes one
    CP2 pending clarification, promotes only exact CP3 P1/P2 evidence, and then
    re-enters the same planner, validator and executor as a fresh query. Every
    executable resume binds a CP4 reservation to the validated plan and workbook
    before the writer runs. Only the client-visible resume descriptor is emitted
    for an initial pending answer; no proof, grant, reservation or consumed
    bearer token is serialized into a response.
    """

    resolved_session_id = (
        session_id if isinstance(session_id, str) and session_id else "session"
    )
    resume_context = None
    try:
        resolved_session_id = resume_integration.resolve_session_id(
            clarification_answer, session_id
        )
        active_config = config or load_config()
        if sample_limit < 1:
            raise ConfigurationError(
                "sample_limit must be at least 1",
                details={"sample_limit": sample_limit},
            )

        advisor = predictor
        if advisor is None and active_config.orchestration.semantic_enabled:
            advisor = SemanticFallback(active_config)

        decision = orchestrate_query(
            query, config=active_config, predictor=advisor
        )
        resume_context = None
        pending_descriptor = None
        if clarification_answer is not None:
            resume_context = resume_integration.begin_resume(
                query=query,
                decision=decision,
                config=active_config,
                answer=clarification_answer,
                store=resume_store,
                session_id=resolved_session_id,
                binding_id=binding_id,
            )
            decision = resume_context.confirmed
        elif resume_store is not None:
            pending_descriptor = resume_integration.prepare_clarification(
                decision=decision,
                session_id=resolved_session_id,
                config=active_config,
                store=resume_store,
                binding_id=binding_id,
            )
        response = to_assistant_response(
            decision, session_id=resolved_session_id, config=active_config
        )
        if resume_context is not None:
            response = resume_integration.attach_public_metadata(
                response, resume_context, status="not_committed"
            )
        elif pending_descriptor is not None:
            response = resume_integration.attach_pending_metadata(
                response, pending_descriptor
            )
        if decision.decision is not Decision.PROCEED:
            return response

        chosen_policy = _coerce_write_policy(write_policy)
        schema = load_workbook_schema(
            str(workbook),
            header_config=header_config,
            sample_limit=sample_limit,
            config=active_config,
        )
        if decision.result.intent is Intent.SCHEMA_QUERY:
            response = response.model_copy(
                update={"data": {**response.data, **_schema_query_data(schema)}}
            )
        outcome = plan_operation(decision, schema, active_config)
        if outcome.status is not PlanStatus.PLANNED:
            return _planning_response(response, outcome, session_id=resolved_session_id)

        validated = validated_plan_from_outcome(outcome)
        authorizer = None
        bundle: ExecutionBundle | None = None
        execution_error: ExcelAssistantError | None = None
        try:
            with open_workbook_source(str(workbook), config=active_config) as source:
                if resume_context is not None:
                    authorizer = resume_integration.reserve_commit(
                        context=resume_context,
                        validated=validated,
                        source=source,
                        config=active_config,
                        policy=chosen_policy,
                    )
                    response = resume_integration.attach_public_metadata(
                        response, resume_context, status="reserved"
                    )
                try:
                    bundle = execute_validated_plan_detailed(
                        validated,
                        source,
                        schema,
                        active_config,
                        policy=chosen_policy,
                        commit_authorizer=authorizer,
                    )
                except ExcelAssistantError as exc:
                    execution_error = exc
        finally:
            if authorizer is not None:
                if bundle is not None:
                    status = resume_integration.commit_status(bundle.result)
                elif execution_error is not None:
                    status = resume_integration.commit_status_from_error(
                        execution_error
                    )
                else:
                    status = "not_committed"
                release_outcome = (
                    "committed"
                    if status == "committed"
                    else "committed_unverified"
                    if status == "committed_unverified"
                    else "failed"
                )
                resume_integration.release_commit_if_pending(
                    authorizer, release_outcome
                )
        if execution_error is not None:
            raise execution_error
        assert bundle is not None
        status = resume_integration.commit_status(bundle.result)
        response = _execution_response(
            response, bundle, outcome, session_id=resolved_session_id
        )
        if resume_context is not None:
            response = resume_integration.attach_public_metadata(
                response, resume_context, status=status
            )
        return response
    except ExcelAssistantError as exc:
        response = AssistantResponse.from_error(resolved_session_id, exc)
        if resume_context is not None:
            response = resume_integration.attach_public_metadata(
                response,
                resume_context,
                status=resume_integration.commit_status_from_error(exc),
            )
        return response
    except RecursionError:
        # Defense in depth: pathological queries must never escape the facade.
        return AssistantResponse.from_error(
            resolved_session_id,
            QueryTooComplexError(
                "query exceeded safe processing depth",
                details={"kind": "recursion"},
            ),
        )
    except ValidationError as exc:
        return AssistantResponse(
            session_id=resolved_session_id,
            status=ResponseStatus.ERROR,
            message="request parameters were invalid",
            error=ErrorPayload.from_validation_error(exc),
        )


def cancel_clarification(
    *,
    descriptor: ResumeDescriptor,
    resume_store: object,
    binding_id: str | None = None,
) -> bool:
    """Cancel one pending clarification through the private resume adapter.

    This is a pure lifecycle operation. It does not interpret the query, load a
    workbook, plan, validate, execute, write, or expose private authority.
    """

    return resume_integration.cancel_clarification(
        descriptor=descriptor,
        store=resume_store,
        binding_id=binding_id,
    )


__all__ = ["Predictor", "cancel_clarification", "run_query"]
