"""Step 7 execution layer.

The validated operation plan is the only execution input. This package never
imports :mod:`excel_assistant.nlu` and exposes its public API lazily so that
importing the package itself stays cheap.

Dynamic resolution is limited to this module's documented exports; individual
execution modules use ordinary, explicit imports.
"""

from __future__ import annotations

from importlib import import_module
from typing import Any

_EXPORTS: dict[str, tuple[str, str]] = {
    "ExecutionBundle": ("excel_assistant.execution.executor", "ExecutionBundle"),
    "ExecutionPreflight": ("excel_assistant.execution.executor", "ExecutionPreflight"),
    "EvaluationOutcome": ("excel_assistant.execution.evaluator", "EvaluationOutcome"),
    "WriteOutcome": ("excel_assistant.execution.writer", "WriteOutcome"),
    "build_validation_report": (
        "excel_assistant.execution.executor",
        "build_validation_report",
    ),
    "evaluate_plan": ("excel_assistant.execution.evaluator", "evaluate_plan"),
    "evaluate_plan_from_path": (
        "excel_assistant.execution.evaluator",
        "evaluate_plan_from_path",
    ),
    "execute_planned_outcome": (
        "excel_assistant.execution.executor",
        "execute_planned_outcome",
    ),
    "execute_validated_plan": (
        "excel_assistant.execution.executor",
        "execute_validated_plan",
    ),
    "execute_validated_plan_detailed": (
        "excel_assistant.execution.executor",
        "execute_validated_plan_detailed",
    ),
    "execute_validated_plan_from_path": (
        "excel_assistant.execution.executor",
        "execute_validated_plan_from_path",
    ),
    "preflight_validated_plan": (
        "excel_assistant.execution.executor",
        "preflight_validated_plan",
    ),
    "resolve_output_path": ("excel_assistant.execution.writer", "resolve_output_path"),
    "scan_fidelity": ("excel_assistant.execution.preflight", "scan_fidelity"),
    "scan_source_integrity": (
        "excel_assistant.execution.preflight",
        "scan_source_integrity",
    ),
    "write_execution_result": (
        "excel_assistant.execution.writer",
        "write_execution_result",
    ),
}

__all__ = sorted(_EXPORTS)


def __getattr__(name: str) -> Any:
    try:
        module_name, attribute = _EXPORTS[name]
    except KeyError as exc:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}") from exc
    value = getattr(import_module(module_name), attribute)
    globals()[name] = value
    return value


def __dir__() -> list[str]:
    return sorted(set(globals()) | set(_EXPORTS))
