"""Validated-plan-only Step 7 execution orchestration.

Every public entry point in this module admits only a
:class:`~excel_assistant.schemas.planning.ValidatedPlan` issued by
``validate_plan()`` (or a ``PLANNED`` planning outcome). There is no natural
language input, no raw-plan coercion and no execution facade.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import Path
from typing import Any, Mapping

import numpy as np
import pandas as pd

from excel_assistant.config import AppConfig
from excel_assistant.enums import OutputMode, WritePolicy
from excel_assistant.errors import (
    ExcelAssistantError,
    ExecutionError,
    StaleWorkbookError,
)
from excel_assistant.execution.evaluator import evaluate_plan
from excel_assistant.execution.preflight import (
    scan_fidelity,
    scan_source_integrity,
)
from excel_assistant.execution.writer import (
    resolve_output_path,
    resolve_pivot_recipe_path,
    write_execution_result,
)
from excel_assistant.formula.functions import FunctionRegistry
from excel_assistant.formula.generator import generate_formula, lint_formula
from excel_assistant.schemas.execution import (
    AuditEntry,
    ChartArtifact,
    ChartData,
    ExecutionResult,
    ExecutionStatus,
    FidelityReport,
    FormulaSpec,
    IndependentValue,
    PivotArtifact,
    PivotData,
    PivotRecipe,
    SourceIntegrityReport,
    TableResult,
    Tolerance,
    ValidationReport,
)
from excel_assistant.schemas.planning import (
    PlanningOutcome,
    ValidatedPlan,
    require_validation_issued_plan,
    require_validated_plan,
    validated_plan_from_outcome,
)
from excel_assistant.planning.a1 import parse_a1_cell
from excel_assistant.schemas.plan import (
    ChartNode,
    ChartType,
    PivotNode,
    canonical_digest,
)
from excel_assistant.schemas.workbook import WorkbookSchema
from excel_assistant.workbook.source import WorkbookSource, open_workbook_source


@dataclass(frozen=True)
class ExecutionPreflight:
    """Read-only preflight reports attached to a validated plan."""

    fidelity: FidelityReport
    source_integrity: SourceIntegrityReport
    warnings: tuple[str, ...]


@dataclass(frozen=True)
class ExecutionBundle:
    """The immutable result plus its detailed Step 7 reports."""

    result: ExecutionResult
    validation: ValidationReport | None
    fidelity: FidelityReport
    source_integrity: SourceIntegrityReport


# The evaluator and writer now agree on the full supported Phase 3 chart
# vocabulary. Keep a narrow execution-boundary guard for genuinely unsupported
# types so no future writer fallback can silently substitute another chart.
_WRITER_SUPPORTED_CHART_TYPES = frozenset(
    {
        ChartType.BAR,
        ChartType.COLUMN,
        ChartType.LINE,
        ChartType.PIE,
        ChartType.DOUGHNUT,
        ChartType.AREA,
    }
)


def _assert_plan_context_matches(
    validated: ValidatedPlan,
    source: WorkbookSource,
    schema: WorkbookSchema,
    config: AppConfig,
) -> None:
    """Reject a plan whose config/schema/workbook context has drifted."""

    config_fingerprint = canonical_digest(
        config.model_dump(mode="json", exclude={"paths"})
    )
    schema_fingerprint = canonical_digest(
        schema.model_dump(mode="json", exclude={"path", "created_at"})
    )
    expected_hash = validated.workbook_hash or schema.workbook_hash
    if not expected_hash:
        raise StaleWorkbookError(
            "execution requires a workbook hash; the plan and schema have none",
            details={
                "plan_id": validated.plan_id,
                "source_path": str(source.path),
                "mismatches": {
                    "workbook_hash": {
                        "expected": "a non-empty workbook hash",
                        "actual": None,
                    }
                },
            },
        )
    expected_id = f"wb_{expected_hash[:32]}"

    mismatches: dict[str, object] = {}
    if validated.config_fingerprint != config_fingerprint:
        mismatches["config_fingerprint"] = {
            "expected": validated.config_fingerprint,
            "actual": config_fingerprint,
        }
    if validated.schema_fingerprint != schema_fingerprint:
        mismatches["schema_fingerprint"] = {
            "expected": validated.schema_fingerprint,
            "actual": schema_fingerprint,
        }
    if expected_hash and source.sha256 != expected_hash:
        mismatches["workbook_hash"] = {
            "expected": expected_hash,
            "actual": source.sha256,
        }
    if expected_id and source.workbook_id != expected_id:
        mismatches["workbook_id"] = {
            "expected": expected_id,
            "actual": source.workbook_id,
        }
    if schema.workbook_hash and source.sha256 != schema.workbook_hash:
        mismatches["schema_workbook_hash"] = {
            "expected": schema.workbook_hash,
            "actual": source.sha256,
        }

    if mismatches:
        raise StaleWorkbookError(
            "plan context does not match the workbook, schema or config supplied "
            "for execution",
            details={
                "plan_id": validated.plan_id,
                "source_path": str(source.path),
                "mismatches": mismatches,
            },
        )


def preflight_validated_plan(
    plan: ValidatedPlan,
    source: WorkbookSource,
    config: AppConfig,
) -> ExecutionPreflight:
    """Scan workbook fidelity and source-formula integrity before any write."""

    require_validated_plan(plan)
    require_validation_issued_plan(plan)
    fidelity = scan_fidelity(source.path)
    integrity = scan_source_integrity(source)
    warnings: list[str] = []
    for finding in fidelity.findings:
        parts = ",".join(finding.parts[:3])
        warnings.append(f"fidelity-risk:{finding.risk.value}:{parts}")
    if integrity.has_uncached:
        warnings.append(
            f"source-integrity:{len(integrity.uncached_formula_cells)} uncached "
            "formula cells; values are unknown, never zero"
        )
    return ExecutionPreflight(
        fidelity=fidelity,
        source_integrity=integrity,
        warnings=tuple(dict.fromkeys(warnings)),
    )


def execute_validated_plan_detailed(
    plan: ValidatedPlan,
    source: WorkbookSource,
    schema: WorkbookSchema,
    config: AppConfig,
    *,
    policy: WritePolicy | None = None,
    registry: FunctionRegistry | None = None,
    reference_values: Mapping[str, object] | None = None,
    expected_value: IndependentValue | float | int | None = None,
    commit_authorizer: object | None = None,
) -> ExecutionBundle:
    """Execute a validated plan and return the result with its reports.

    Failures in formula generation, evaluation, validation or writing are
    reported as a typed :class:`ExecutionResult` with ``FAILED`` status. The
    validated-plan admission error is intentionally not swallowed: raw plans
    always raise :class:`PlanningError` before any execution work begins.
    """

    require_validated_plan(plan)
    validated = require_validation_issued_plan(plan)
    chosen = policy or config.write.default_policy
    fidelity = FidelityReport(path=str(source.path))
    integrity = SourceIntegrityReport(path=str(source.path))
    validation: ValidationReport | None = None
    warnings: tuple[str, ...] = ()

    try:
        _assert_plan_context_matches(validated, source, schema, config)
        output_path = resolve_output_path(source.path, config, policy=chosen)
        preflight = preflight_validated_plan(validated, source, config)
        fidelity = preflight.fidelity
        integrity = preflight.source_integrity
        warnings = preflight.warnings

        evaluation = evaluate_plan(validated, source, schema, config)
        warnings = _merge(warnings, evaluation.warnings)
        table = _table_from_frame(evaluation.frame)

        is_chart_plan = any(
            isinstance(node, ChartNode) for node in validated.plan.nodes
        )
        is_pivot_plan = any(
            isinstance(node, PivotNode) for node in validated.plan.nodes
        )
        chart_data = evaluation.chart
        pivot_data = evaluation.pivot
        if is_chart_plan and chart_data is None:  # pragma: no cover - guarded by validation
            raise ExecutionError(
                "a validated chart plan produced no chart data",
                details={"plan_id": validated.plan_id},
            )
        if is_pivot_plan and pivot_data is None:  # pragma: no cover - guarded by validation
            raise ExecutionError(
                "a validated pivot plan produced no static summary data",
                details={"plan_id": validated.plan_id},
            )
        if is_pivot_plan and pivot_data is not None and (
            pivot_data.output_mode is not OutputMode.SUMMARY_TABLE
        ):
            raise ExecutionError(
                "recipe-only pivot output is not supported",
                details={
                    "plan_id": validated.plan_id,
                    "output_mode": pivot_data.output_mode.value,
                },
            )
        if (
            chart_data is not None
            and chart_data.chart_type not in _WRITER_SUPPORTED_CHART_TYPES
        ):
            raise ExecutionError(
                f"writer does not support {chart_data.chart_type.value} charts",
                details={
                    "chart_type": chart_data.chart_type.value,
                    "node_id": chart_data.node_id,
                    "plan_id": validated.plan_id,
                },
            )

        formula = None
        validation = None
        if is_chart_plan or is_pivot_plan:
            # Static charts and pivot summaries are written from independently
            # evaluated cached values. They are not formula plans and never
            # enter formula generation, linting or recalculation validation.
            pass
        else:
            refs = dict(reference_values or {})
            for node_id, node_value in evaluation.node_values.items():
                refs.setdefault(node_id, _scalar_value(node_value))

            formula = generate_formula(
                validated,
                schema,
                config,
                registry=registry,
                reference_values=refs,
            )
            validation = build_validation_report(
                formula,
                evaluation.value,
                config,
                registry=registry,
                expected_value=expected_value,
            )
            if validation is not None:
                warnings = _merge(warnings, validation.notes)
                if not validation.passed:
                    raise ExecutionError(
                        "formula validation did not pass",
                        details={"notes": list(validation.notes)},
                    )

        audit = AuditEntry(
            query=validated.query,
            plan_id=validated.plan_id,
            ast_hash=validated.plan_hash,
            source_path=str(source.path),
            workbook_hash=source.sha256,
            output_path=str(output_path),
            write_policy=chosen,
            formula=formula.formula if formula is not None else None,
            independent_value=evaluation.value,
            warnings=warnings,
        )
        pivot_recipe: PivotRecipe | None = None
        pivot_artifact: PivotArtifact | None = None
        if is_pivot_plan and pivot_data is not None:
            recipe_path = resolve_pivot_recipe_path(output_path, config)
            pivot_recipe = _pivot_recipe(
                pivot_data,
                plan_hash=validated.plan_hash,
                source_hash=source.sha256,
            )
            pivot_artifact = PivotArtifact(
                sheet_name=config.write.pivot_sheet_name,
                anchor_cell=parse_a1_cell(
                    config.write.pivot_anchor_cell, node_id="write.pivot_anchor_cell"
                ),
                recipe=pivot_recipe,
                row_count=pivot_data.row_count,
                column_count=pivot_data.column_count,
                cell_count=pivot_data.cell_count,
                recipe_path=str(recipe_path),
            )

        written = write_execution_result(
            source.path,
            audit,
            config=config,
            policy=chosen,
            formula=formula,
            value=evaluation.value,
            table=table,
            chart=chart_data,
            pivot_data=pivot_data,
            pivot_artifact=pivot_artifact,
            output_path=output_path,
            expected_workbook_hash=source.sha256,
            expected_workbook_id=source.workbook_id,
            commit_authorizer=commit_authorizer,
        )
        warnings = _merge(warnings, written.warnings)
        chart_artifact = (
            _chart_artifact(chart_data, config) if chart_data is not None else None
        )

        result = ExecutionResult(
            status=ExecutionStatus.OK,
            message=_success_message(
                formula,
                evaluation.value,
                table,
                written.formula_written,
                chart_artifact,
                pivot_artifact,
            ),
            formula=formula,
            formula_written=written.formula_written,
            value=evaluation.value,
            table=table,
            chart=chart_artifact,
            pivot=pivot_artifact,
            output_path=str(written.output_path),
            write_policy=chosen,
            audit=audit,
            warnings=warnings,
            commit_outcome="committed",
        )
        return ExecutionBundle(
            result=result,
            validation=validation,
            fidelity=fidelity,
            source_integrity=integrity,
        )
    except ExcelAssistantError as exc:
        code = exc.to_dict()["code"]
        errors = [f"{code}: {exc.message}"]
        notes = exc.details.get("notes")
        if isinstance(notes, (list, tuple)):
            errors.extend(str(note) for note in notes)
        details = exc.details if isinstance(exc.details, dict) else {}
        raw_outcome = details.get("commit_outcome")
        commit_outcome = (
            raw_outcome
            if isinstance(raw_outcome, str)
            and raw_outcome in {"committed", "committed_unverified", "not_committed"}
            else "committed_unverified"
            if details.get("commit_reason")
            in {"post_replacement_failure", "replacement_outcome_indeterminate"}
            else "not_committed"
        )
        failed = ExecutionResult(
            status=ExecutionStatus.FAILED,
            message=exc.message,
            write_policy=chosen,
            warnings=warnings,
            errors=tuple(errors),
            commit_outcome=commit_outcome,
        )
        return ExecutionBundle(
            result=failed,
            validation=validation,
            fidelity=fidelity,
            source_integrity=integrity,
        )


def execute_validated_plan(
    plan: ValidatedPlan,
    source: WorkbookSource,
    schema: WorkbookSchema,
    config: AppConfig,
    *,
    policy: WritePolicy | None = None,
    registry: FunctionRegistry | None = None,
    reference_values: Mapping[str, object] | None = None,
    expected_value: IndependentValue | float | int | None = None,
    commit_authorizer: object | None = None,
) -> ExecutionResult:
    """Execute a validated plan and return the immutable result contract."""

    require_validated_plan(plan)
    validated = require_validation_issued_plan(plan)
    return execute_validated_plan_detailed(
        validated,
        source,
        schema,
        config,
        policy=policy,
        registry=registry,
        reference_values=reference_values,
        expected_value=expected_value,
        commit_authorizer=commit_authorizer,
    ).result


def execute_planned_outcome(
    outcome: PlanningOutcome,
    source: WorkbookSource,
    schema: WorkbookSchema,
    config: AppConfig,
    *,
    policy: WritePolicy | None = None,
    registry: FunctionRegistry | None = None,
    commit_authorizer: object | None = None,
) -> ExecutionResult:
    """Execute only a ``PLANNED`` outcome through the validated token."""

    validated = validated_plan_from_outcome(outcome)
    require_validation_issued_plan(validated)
    return execute_validated_plan(
        validated,
        source,
        schema,
        config,
        policy=policy,
        registry=registry,
        commit_authorizer=commit_authorizer,
    )


def execute_validated_plan_from_path(
    plan: ValidatedPlan,
    path: str | Path,
    schema: WorkbookSchema,
    config: AppConfig,
    *,
    policy: WritePolicy | None = None,
    registry: FunctionRegistry | None = None,
    commit_authorizer: object | None = None,
) -> ExecutionResult:
    """Open a workbook safely, execute a validated plan and close both views."""

    require_validated_plan(plan)
    validated = require_validation_issued_plan(plan)
    with open_workbook_source(path, config=config) as source:
        return execute_validated_plan(
            validated,
            source,
            schema,
            config,
            policy=policy,
            registry=registry,
            commit_authorizer=commit_authorizer,
        )


def build_validation_report(
    formula: FormulaSpec | None,
    value: IndependentValue,
    config: AppConfig,
    *,
    registry: FunctionRegistry | None = None,
    expected_value: IndependentValue | float | int | None = None,
) -> ValidationReport | None:
    """Lint a generated formula and pair it with its independent value."""

    if formula is None:
        return None
    functions = lint_formula(formula.formula, config, registry=registry)
    notes: list[str] = [
        "recalculation is pending; no Excel-side result was used for validation"
    ]
    passed = True
    tolerance = Tolerance(
        rtol=config.validation.numeric_rtol,
        atol=config.validation.numeric_atol,
    )

    if value.error is not None:
        passed = False
        notes.append(f"independent computation returned {value.error}")
    elif value.is_nan:
        notes.append("independent computation is NaN; no numeric comparison possible")
    else:
        notes.append(
            f"numeric tolerance rtol={tolerance.rtol:g}, atol={tolerance.atol:g}"
        )

    if expected_value is not None:
        passed = _compare_expected(value, expected_value, tolerance, notes) and passed

    return ValidationReport(
        formula_valid=True,
        passed=passed,
        functions_checked=functions,
        independent_value=value,
        tolerance=tolerance,
        notes=tuple(dict.fromkeys(notes)),
    )


def _compare_expected(
    actual: IndependentValue,
    expected: IndependentValue | float | int,
    tolerance: Tolerance,
    notes: list[str],
) -> bool:
    expected_value = expected.value if isinstance(expected, IndependentValue) else expected
    if isinstance(expected, IndependentValue):
        if expected.error is not None or expected.is_nan:
            notes.append("expected value is not a finite number; comparison skipped")
            return True
    if actual.value is None or isinstance(actual.value, bool):
        notes.append("independent value is not numeric; comparison skipped")
        return True
    if isinstance(expected_value, bool) or not isinstance(expected_value, (int, float)):
        notes.append("expected value is not numeric; comparison skipped")
        return True
    if not math.isfinite(float(actual.value)) or not math.isfinite(float(expected_value)):
        notes.append("non-finite value; comparison skipped")
        return True
    if math.isclose(
        float(actual.value),
        float(expected_value),
        rel_tol=tolerance.rtol,
        abs_tol=tolerance.atol,
    ):
        notes.append("independent value matches the supplied expected value")
        return True
    notes.append("independent value differs from the supplied expected value")
    return False


def _scalar_value(value: IndependentValue) -> object:
    if value.error is not None or value.is_nan:
        return None
    return value.value


def _table_cell(value: Any) -> str | int | float | bool | None:
    """Convert one evaluated cell into a JSON/workbook-safe scalar."""

    if value is None or value is pd.NA or value is pd.NaT:
        return None
    if isinstance(value, (bool, np.bool_)):
        return bool(value)
    if isinstance(value, (int, np.integer)):
        return int(value)
    if isinstance(value, (float, np.floating)):
        number = float(value)
        return number if math.isfinite(number) else None
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return str(value)


def _table_from_frame(frame: Any | None) -> TableResult | None:
    """Freeze an evaluated dataframe into the immutable result contract."""

    if frame is None:
        return None
    return TableResult(
        columns=tuple(str(column) for column in frame.columns),
        rows=tuple(
            tuple(_table_cell(cell) for cell in row)
            for row in frame.itertuples(index=False, name=None)
        ),
    )


def _pivot_recipe(
    pivot: PivotData,
    *,
    plan_hash: str,
    source_hash: str,
) -> PivotRecipe:
    """Build the versioned replay description for an evaluated summary."""

    return PivotRecipe(
        source_sheet=pivot.source_sheet,
        source_hash=source_hash,
        plan_hash=plan_hash,
        data_hash=pivot.content_hash,
        row_fields=pivot.row_fields,
        column_fields=pivot.column_fields,
        value_fields=pivot.value_fields,
        filters=pivot.filters,
        totals=pivot.totals,
        output_mode=pivot.output_mode,
        cell_count=pivot.cell_count,
    )


def _chart_artifact(
    chart: ChartData,
    config: AppConfig,
) -> ChartArtifact:
    """Describe the deterministic chart placement returned to callers."""

    return ChartArtifact(
        chart_type=chart.chart_type,
        title=chart.title,
        source_sheet=chart.source_sheet,
        sheet_name=config.write.chart_sheet_name,
        anchor_cell=config.write.chart_anchor_cell,
        category_header=chart.category_header,
        value_headers=chart.value_headers,
        series_count=len(chart.series),
        row_count=chart.row_count,
    )


def _success_message(
    formula: FormulaSpec | None,
    value: IndependentValue,
    table: TableResult | None,
    formula_written: bool,
    chart: ChartArtifact | None = None,
    pivot: PivotArtifact | None = None,
) -> str:
    if value.error is not None:
        return f"Execution completed with independent error {value.error}"
    if value.is_nan:
        return "Execution completed with an undefined independent value"
    if pivot is not None:
        return (
            f"Static summary table written with {pivot.row_count} row(s), "
            f"{pivot.column_count} column(s) and a versioned pivot recipe"
        )
    if chart is not None:
        return (
            f"Static {chart.chart_type.value} chart written with "
            f"{chart.row_count} data row(s) and {chart.series_count} series"
        )
    if table is not None:
        return (
            f"Execution completed with {table.row_count} table row(s) "
            f"and independent row count {value.value}"
        )
    if formula is None:
        return f"Execution completed with independent value {value.value}"
    if not formula_written:
        return (
            f"Formula generated but not written; independent value {value.value}"
        )
    return f"Formula written; independent value {value.value} (Excel recalculation pending)"


def _merge(*groups: tuple[str, ...]) -> tuple[str, ...]:
    merged: list[str] = []
    for group in groups:
        for item in group:
            if item not in merged:
                merged.append(item)
    return tuple(merged)


__all__ = [
    "ExecutionBundle",
    "ExecutionPreflight",
    "build_validation_report",
    "execute_planned_outcome",
    "execute_validated_plan",
    "execute_validated_plan_detailed",
    "execute_validated_plan_from_path",
    "preflight_validated_plan",
]
