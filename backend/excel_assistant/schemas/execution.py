"""Execution, provenance and preflight-report contracts."""

from __future__ import annotations

import re
import uuid
from datetime import datetime, timezone
from enum import StrEnum
from typing import Literal

from pydantic import (
    BaseModel,
    ConfigDict,
    Field,
    computed_field,
    field_validator,
    model_validator,
)

from excel_assistant.enums import (
    EngineTag,
    FormulaCompatibility,
    OutputMode,
    RecalcState,
    WritePolicy,
)
from excel_assistant.schemas.plan import (
    ChartType,
    Condition,
    FieldRef,
    PivotTotals,
    PivotValue,
    canonical_digest,
)


class ExecutionStatus(StrEnum):
    OK = "ok"
    FAILED = "failed"
    SKIPPED = "skipped"


class IndependentValue(BaseModel):
    """Value computed by the backend, never by Excel's calculation engine.

    ``error`` carries an Excel-style error code when the independent
    computation cannot produce a value (for example ``#DIV/0!``). ``is_nan``
    records a NaN result explicitly instead of collapsing it to ``None`` or
    zero.
    """

    model_config = ConfigDict(frozen=True)

    value: float | int | str | bool | None = None
    is_nan: bool = False
    error: str | None = None
    engine: EngineTag = EngineTag.PANDAS_INDEPENDENT

    @model_validator(mode="after")
    def _check_value_state(self) -> "IndependentValue":
        if self.error is not None and self.value is not None:
            raise ValueError("an errored value cannot also carry a value")
        if self.is_nan and self.value is not None:
            raise ValueError("a NaN result cannot also carry a value")
        if self.is_nan and self.error is not None:
            raise ValueError("a NaN result cannot also carry an error")
        return self


class Tolerance(BaseModel):
    model_config = ConfigDict(frozen=True)

    rtol: float = Field(default=1e-6, gt=0.0)
    atol: float = Field(default=1e-9, gt=0.0)


class FormulaSpec(BaseModel):
    """A generated Excel formula plus its provenance."""

    model_config = ConfigDict(frozen=True)

    formula: str = Field(min_length=2)
    target_sheet: str = Field(min_length=1)
    target_cell: str | None = None
    explanation: str = ""
    functions_used: tuple[str, ...] = ()
    compatibility: FormulaCompatibility = FormulaCompatibility.MODERN
    #: Legacy SUMPRODUCT masks require CSE-style array entry to avoid implicit
    #: intersection. The writer is the only component that consumes this flag.
    requires_legacy_array_entry: bool = False

    @field_validator("formula")
    @classmethod
    def _check_formula_prefix(cls, value: str) -> str:
        if not value.startswith("="):
            raise ValueError("formula must start with '='")
        return value

    @field_validator("target_cell")
    @classmethod
    def _check_cell(cls, value: str | None) -> str | None:
        if value is None:
            return value
        cleaned = value.replace("$", "").upper()
        if re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]{0,6}", cleaned) is None:
            raise ValueError("target_cell must be a plain A1-style reference")
        return value


class ValidationReport(BaseModel):
    """Result of lint + independent pandas cross-check."""

    model_config = ConfigDict(frozen=True)

    formula_valid: bool
    passed: bool
    functions_checked: tuple[str, ...] = ()
    independent_value: IndependentValue | None = None
    tolerance: Tolerance = Field(default_factory=Tolerance)
    notes: tuple[str, ...] = ()


class FidelityRisk(StrEnum):
    CHARTS = "charts"
    VBA = "vba"
    PIVOT_CACHE = "pivot_cache"
    EXTERNAL_LINKS = "external_links"
    SIGNATURES = "signatures"
    DRAWINGS = "drawings"
    IMAGES = "images"
    SLICERS = "slicers"
    ACTIVEX = "activex"


class FidelityFinding(BaseModel):
    """One at-risk workbook feature discovered before writing."""

    model_config = ConfigDict(frozen=True)

    risk: FidelityRisk
    parts: tuple[str, ...] = ()
    impact: str = ""


class FidelityReport(BaseModel):
    """Informational preflight: what may not survive a save."""

    model_config = ConfigDict(frozen=True)

    path: str = Field(min_length=1)
    findings: tuple[FidelityFinding, ...] = ()

    @computed_field  # type: ignore[prop-decorator]
    @property
    def has_risks(self) -> bool:
        return bool(self.findings)


class SourceFormulaCell(BaseModel):
    model_config = ConfigDict(frozen=True)

    sheet: str = Field(min_length=1)
    cell: str = Field(min_length=1)
    formula: str = Field(min_length=1)


class SourceIntegrityReport(BaseModel):
    """Formula cells in the *source* workbook that have no cached value."""

    model_config = ConfigDict(frozen=True)

    path: str = Field(min_length=1)
    uncached_formula_cells: tuple[SourceFormulaCell, ...] = ()
    cached_formula_cells: int = Field(default=0, ge=0)

    @computed_field  # type: ignore[prop-decorator]
    @property
    def has_uncached(self) -> bool:
        return bool(self.uncached_formula_cells)


class AuditEntry(BaseModel):
    """Execution audit trail entry (mirrored into the results sheet)."""

    model_config = ConfigDict(frozen=True)

    run_id: str = Field(default_factory=lambda: uuid.uuid4().hex)
    timestamp: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))
    query: str = ""
    plan_id: str = Field(min_length=1)
    ast_hash: str = Field(min_length=1)
    source_path: str = Field(min_length=1)
    workbook_hash: str | None = None
    output_path: str | None = None
    write_policy: WritePolicy = WritePolicy.COPY_ONLY
    formula: str | None = None
    independent_value: IndependentValue | None = None
    warnings: tuple[str, ...] = ()


class TableResult(BaseModel):
    """A JSON-safe tabular result emitted by a validated plan."""

    model_config = ConfigDict(frozen=True)

    columns: tuple[str, ...]
    rows: tuple[tuple[str | int | float | bool | None, ...], ...] = ()

    @computed_field  # type: ignore[prop-decorator]
    @property
    def row_count(self) -> int:
        return len(self.rows)


class ChartSeries(BaseModel):
    """One deterministic numeric series destined for a helper worksheet."""

    model_config = ConfigDict(frozen=True)

    name: str = Field(min_length=1)
    values: tuple[float | None, ...]


_PHASE_3_CHART_TYPES = frozenset(
    {
        ChartType.BAR,
        ChartType.COLUMN,
        ChartType.LINE,
        ChartType.PIE,
        ChartType.DOUGHNUT,
        ChartType.AREA,
    }
)
_SINGLE_VALUE_CHART_TYPES = frozenset({ChartType.PIE, ChartType.DOUGHNUT})


class ChartData(BaseModel):
    """JSON-safe chart data evaluated independently from cached cell values."""

    model_config = ConfigDict(frozen=True)

    node_id: str = Field(min_length=1)
    chart_type: ChartType
    title: str | None = None
    source_sheet: str = Field(min_length=1)
    category_header: str = Field(min_length=1)
    categories: tuple[str | int | float | bool | None, ...] = Field(min_length=1)
    value_headers: tuple[str, ...] = Field(min_length=1)
    series: tuple[ChartSeries, ...] = Field(min_length=1)

    @model_validator(mode="after")
    def _check_series_shape(self) -> "ChartData":
        if self.chart_type not in _PHASE_3_CHART_TYPES:
            raise ValueError(
                "Phase 3 supports only bar, column, line, pie, doughnut and area charts"
            )
        if len(self.value_headers) != len(self.series):
            raise ValueError("chart value headers and series must have equal length")
        if self.chart_type in _SINGLE_VALUE_CHART_TYPES and (
            len(self.value_headers) != 1 or len(self.series) != 1
        ):
            raise ValueError(
                f"{self.chart_type.value} charts require exactly one value field"
            )
        if any(len(item.values) != len(self.categories) for item in self.series):
            raise ValueError("every chart series must match the category count")
        return self

    @computed_field  # type: ignore[prop-decorator]
    @property
    def row_count(self) -> int:
        return len(self.categories)


class ChartArtifact(BaseModel):
    """Deterministic workbook placement metadata for a written static chart."""

    model_config = ConfigDict(frozen=True)

    chart_type: ChartType
    title: str | None = None
    source_sheet: str = Field(min_length=1)
    sheet_name: str = Field(min_length=1)
    anchor_cell: str = Field(min_length=1)
    category_header: str = Field(min_length=1)
    value_headers: tuple[str, ...] = Field(min_length=1)
    series_count: int = Field(ge=1)
    row_count: int = Field(ge=1)


PivotScalar = str | int | float | bool | None


class PivotData(BaseModel):
    """JSON-safe static pivot values computed from cached workbook cells.

    This contract records independently computed output only. It does not
    create a native PivotTable and does not imply that Excel has recalculated
    anything. ``cells`` is the flattened summary table in deterministic
    first-seen group order, with totals included only when requested.
    """

    model_config = ConfigDict(frozen=True)

    node_id: str = Field(min_length=1)
    source_sheet: str = Field(min_length=1)
    row_fields: tuple[FieldRef, ...] = Field(min_length=1)
    column_fields: tuple[FieldRef, ...] = ()
    value_fields: tuple[PivotValue, ...] = Field(min_length=1)
    filters: tuple[Condition, ...] = ()
    totals: PivotTotals = Field(default_factory=PivotTotals)
    output_mode: OutputMode = OutputMode.SUMMARY_TABLE
    headers: tuple[str, ...] = Field(min_length=1)
    cells: tuple[tuple[PivotScalar, ...], ...] = ()

    @model_validator(mode="after")
    def _check_pivot_shape(self) -> "PivotData":
        if self.output_mode is not OutputMode.SUMMARY_TABLE:
            raise ValueError("Phase 4 supports only summary_table pivot output")
        width = len(self.headers)
        if any(len(row) != width for row in self.cells):
            raise ValueError("every pivot cell row must match the header count")
        return self

    @computed_field  # type: ignore[prop-decorator]
    @property
    def row_count(self) -> int:
        return len(self.cells)

    @computed_field  # type: ignore[prop-decorator]
    @property
    def column_count(self) -> int:
        return len(self.headers)

    @computed_field  # type: ignore[prop-decorator]
    @property
    def cell_count(self) -> int:
        return self.row_count * self.column_count

    @computed_field  # type: ignore[prop-decorator]
    @property
    def content_hash(self) -> str:
        """Deterministic hash of the evaluated summary, excluding provenance."""

        return canonical_digest(
            {
                "node_id": self.node_id,
                "source_sheet": self.source_sheet,
                "row_fields": [
                    field.model_dump(mode="json") for field in self.row_fields
                ],
                "column_fields": [
                    field.model_dump(mode="json") for field in self.column_fields
                ],
                "value_fields": [
                    field.model_dump(mode="json") for field in self.value_fields
                ],
                "filters": [item.model_dump(mode="json") for item in self.filters],
                "totals": self.totals.model_dump(mode="json"),
                "output_mode": self.output_mode.value,
                "headers": list(self.headers),
                "cells": [list(row) for row in self.cells],
            }
        )


class PivotRecipe(BaseModel):
    """Versioned, hashable description of a written static pivot summary."""

    model_config = ConfigDict(frozen=True)

    recipe_version: Literal[1] = 1
    source_sheet: str = Field(min_length=1)
    source_hash: str = Field(min_length=1)
    plan_hash: str = Field(min_length=1)
    data_hash: str = Field(min_length=1)
    row_fields: tuple[FieldRef, ...] = Field(min_length=1)
    column_fields: tuple[FieldRef, ...] = ()
    value_fields: tuple[PivotValue, ...] = Field(min_length=1)
    filters: tuple[Condition, ...] = ()
    totals: PivotTotals = Field(default_factory=PivotTotals)
    output_mode: OutputMode = OutputMode.SUMMARY_TABLE
    cell_count: int = Field(default=0, ge=0)

    @model_validator(mode="after")
    def _check_recipe_mode(self) -> "PivotRecipe":
        if self.output_mode is not OutputMode.SUMMARY_TABLE:
            raise ValueError("recipe-only pivot output is not supported")
        return self

    @computed_field  # type: ignore[prop-decorator]
    @property
    def recipe_hash(self) -> str:
        """Deterministic hash of the recipe payload, excluding the hash itself."""

        return canonical_digest(
            {
                "recipe_version": self.recipe_version,
                "source_sheet": self.source_sheet,
                "source_hash": self.source_hash,
                "plan_hash": self.plan_hash,
                "data_hash": self.data_hash,
                "row_fields": [
                    field.model_dump(mode="json") for field in self.row_fields
                ],
                "column_fields": [
                    field.model_dump(mode="json") for field in self.column_fields
                ],
                "value_fields": [
                    field.model_dump(mode="json") for field in self.value_fields
                ],
                "filters": [item.model_dump(mode="json") for item in self.filters],
                "totals": self.totals.model_dump(mode="json"),
                "output_mode": self.output_mode.value,
                "cell_count": self.cell_count,
            }
        )


class PivotArtifact(BaseModel):
    """Deterministic workbook placement metadata for a static pivot summary."""

    model_config = ConfigDict(frozen=True)

    sheet_name: str = Field(min_length=1)
    anchor_cell: str = Field(min_length=1)
    recipe: PivotRecipe
    row_count: int = Field(default=0, ge=0)
    column_count: int = Field(default=0, ge=0)
    cell_count: int = Field(default=0, ge=0)
    recipe_path: str | None = None

    @field_validator("anchor_cell")
    @classmethod
    def _check_anchor(cls, value: str) -> str:
        cleaned = value.replace("$", "").upper()
        if re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]{0,6}", cleaned) is None:
            raise ValueError("anchor_cell must be a plain A1-style reference")
        return value

    @model_validator(mode="after")
    def _check_counts(self) -> "PivotArtifact":
        if self.cell_count != self.recipe.cell_count:
            raise ValueError("pivot artifact cell count must match the recipe")
        if self.row_count * self.column_count != self.cell_count:
            raise ValueError("pivot artifact counts must describe a rectangular grid")
        return self

    @computed_field  # type: ignore[prop-decorator]
    @property
    def recipe_hash(self) -> str:
        return self.recipe.recipe_hash

    @computed_field  # type: ignore[prop-decorator]
    @property
    def artifact_hash(self) -> str:
        """Deterministic hash of placement plus recipe provenance."""

        return canonical_digest(
            {
                "sheet_name": self.sheet_name,
                "anchor_cell": self.anchor_cell,
                "recipe_hash": self.recipe_hash,
                "row_count": self.row_count,
                "column_count": self.column_count,
                "cell_count": self.cell_count,
                "recipe_path": self.recipe_path,
            }
        )


CommitOutcome = Literal["committed", "committed_unverified", "not_committed"]


class ExecutionResult(BaseModel):
    """What the executor returns to the pipeline / UI layer."""

    model_config = ConfigDict(frozen=True)

    status: ExecutionStatus
    message: str = Field(min_length=1)
    formula: FormulaSpec | None = None
    formula_written: bool | None = None
    value: IndependentValue | None = None
    table: TableResult | None = None
    chart: ChartArtifact | None = None
    pivot: PivotArtifact | None = None
    output_path: str | None = None
    write_policy: WritePolicy = WritePolicy.COPY_ONLY
    audit: AuditEntry | None = None
    warnings: tuple[str, ...] = ()
    errors: tuple[str, ...] = ()
    commit_outcome: CommitOutcome | None = None

    @computed_field  # type: ignore[prop-decorator]
    @property
    def recalc_state(self) -> RecalcState | None:
        """Excel recalculates written formulas on open; values are pending.

        A generated formula that was not written has no Excel-side state, and a
        pure independently computed value has no Excel-side recalculation. Both
        report ``None`` rather than inventing a pending state.
        """

        if self.formula_written is False:
            return None
        return RecalcState.PENDING if self.formula is not None else None

    @model_validator(mode="after")
    def _check_status(self) -> "ExecutionResult":
        if self.status is ExecutionStatus.FAILED and not self.errors:
            raise ValueError("failed executions must carry at least one error")
        if self.commit_outcome == "committed" and self.status is not ExecutionStatus.OK:
            raise ValueError("committed outcome requires an OK execution status")
        return self
