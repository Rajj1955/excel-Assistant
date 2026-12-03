"""Typed exception hierarchy.

Every failure surfaced by the backend is one of these types. Broad
``except Exception`` blocks are forbidden by the project rules: callers catch
the specific type they can handle and let everything else propagate.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from typing import Any, ClassVar


class ExcelAssistantError(Exception):
    """Base class for all backend errors."""

    code: ClassVar[str] = "excel_assistant_error"

    def __init__(self, message: str, *, details: Mapping[str, Any] | None = None) -> None:
        super().__init__(message)
        self.message = message
        self.details: dict[str, Any] = dict(details or {})

    def to_dict(self) -> dict[str, Any]:
        """Serialisable payload suitable for an API error response."""

        return {"code": self.code, "message": self.message, "details": self.details}

    def __str__(self) -> str:  # pragma: no cover - trivial
        return self.message


class ConfigurationError(ExcelAssistantError):
    code = "configuration_error"


class ModelUnavailableError(ExcelAssistantError):
    code = "model_unavailable"

    def __init__(
        self,
        component: str,
        model: str | None = None,
        *,
        hint: str | None = None,
    ) -> None:
        message = f"Required model component '{component}' is not available"
        if model:
            message += f" (model: {model})"
        if hint:
            message += f". {hint}"
        super().__init__(
            message,
            details={"component": component, "model": model, "hint": hint},
        )


class WorkbookError(ExcelAssistantError):
    code = "workbook_error"


class WorkbookNotFoundError(WorkbookError):
    code = "workbook_not_found"


class UnsupportedWorkbookFormatError(WorkbookError):
    code = "unsupported_workbook_format"


class CorruptWorkbookError(WorkbookError):
    code = "corrupt_workbook"


class WorkbookLimitExceededError(WorkbookError):
    """A workbook archive exceeds a configured structural safety bound."""

    code = "workbook_limit_exceeded"


class PasswordProtectedWorkbookError(WorkbookError):
    code = "password_protected_workbook"


class WorkbookLockedError(WorkbookError):
    code = "workbook_locked"


class StaleWorkbookError(WorkbookError):
    """The workbook no longer matches the context used to issue a plan."""

    code = "stale_workbook"


class WorkbookStructureError(WorkbookError):
    code = "workbook_structure_error"


class NLUError(ExcelAssistantError):
    code = "nlu_error"


class EmptyQueryError(NLUError):
    code = "empty_query"


class QueryTooComplexError(NLUError):
    """A query exceeds a safe input length or parser recursion bound."""

    code = "query_too_complex"


class TrainingError(ExcelAssistantError):
    code = "training_error"


class TrainingDataError(TrainingError):
    code = "training_data_error"


class ModelArtifactError(TrainingError):
    code = "model_artifact_error"


class ResolutionError(ExcelAssistantError):
    code = "resolution_error"


class AmbiguousEntityError(ResolutionError):
    code = "ambiguous_entity"

    def __init__(self, target: str, candidates: Sequence[str]) -> None:
        super().__init__(
            f"'{target}' matches multiple candidates: {', '.join(candidates)}",
            details={"target": target, "candidates": list(candidates)},
        )


class EntityNotFoundError(ResolutionError):
    code = "entity_not_found"


class UnsupportedOperationError(ExcelAssistantError):
    code = "unsupported_operation"

    def __init__(self, operation: str, required_phase: int, current_phase: int) -> None:
        super().__init__(
            f"Operation '{operation}' requires phase {required_phase}; "
            f"current phase is {current_phase}",
            details={
                "operation": operation,
                "required_phase": required_phase,
                "current_phase": current_phase,
            },
        )


class PlanningError(ExcelAssistantError):
    code = "planning_error"


class FormulaError(ExcelAssistantError):
    code = "formula_error"


class UnknownFunctionError(FormulaError):
    code = "unknown_function"


class FormulaArityError(FormulaError):
    code = "formula_arity_error"


class FormulaValidationError(FormulaError):
    code = "formula_validation_error"


class ExecutionError(ExcelAssistantError):
    code = "execution_error"


class OutputCollisionError(ExecutionError):
    """An output workbook already exists or changed during a write."""

    code = "output_collision"


class DialogueError(ExcelAssistantError):
    code = "dialogue_error"


class SessionNotFoundError(DialogueError):
    code = "session_not_found"


class ClarificationStateError(DialogueError):
    code = "clarification_state_error"


class LLMDisabledError(ExcelAssistantError):
    code = "llm_disabled"
