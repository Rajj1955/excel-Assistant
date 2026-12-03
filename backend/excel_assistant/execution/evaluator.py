"""Independent, pandas-backed evaluation of validated operation plans.

Execution never asks Excel to calculate anything and never reads generated
formula text. The plan is admitted through
:func:`~excel_assistant.schemas.planning.require_validated_plan`, worksheet
values come from the cached-value view of the source, and every scalar is
wrapped in an :class:`~excel_assistant.schemas.execution.IndependentValue` that
distinguishes numbers, NaN and Excel errors.

The evaluator deliberately does not write to the workbook and does not import
the NLU layer: the validated AST is its only instruction source.
"""

from __future__ import annotations

import math
import re
from collections.abc import Mapping
from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from types import MappingProxyType
from typing import Any

import numpy as np
import pandas as pd

from excel_assistant.config import AppConfig
from excel_assistant.enums import OutputMode
from excel_assistant.errors import ExecutionError
from excel_assistant.schemas.execution import (
    ChartData,
    ChartSeries,
    IndependentValue,
    PivotData,
    PivotScalar,
)
from excel_assistant.schemas.nlu import AggregateFunction, ComparisonOperator, LogicalOperator
from excel_assistant.schemas.plan import (
    AggregateNode,
    ChartNode,
    Condition,
    EmitKind,
    EmitNode,
    FieldRef,
    FilterGroup,
    FilterNode,
    JoinNode,
    LookupNode,
    PivotNode,
    ScanNode,
    SortNode,
    WriteNode,
)
from excel_assistant.schemas.planning import (
    ValidatedPlan,
    require_validation_issued_plan,
    require_validated_plan,
)
from excel_assistant.schemas.workbook import ColumnMeta, ColumnType, WorkbookSchema
from excel_assistant.workbook.source import WorkbookSource, open_workbook_source

_EXCEL_ERRORS = frozenset(
    {
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#GETTING_DATA",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#CONNECT!",
        "#BUSY!",
        "#UNKNOWN!",
    }
)
_RANGE_RE = re.compile(
    r"^([A-Za-z]{1,3})([1-9][0-9]{0,6})(?::([A-Za-z]{1,3})([1-9][0-9]{0,6}))?$"
)
_PIVOT_BLANK_LABEL = "(blank)"
_PIVOT_MISSING_LABEL = "(missing)"
_PIVOT_SUBTOTAL_LABEL = "(subtotal)"
_PIVOT_COLUMN_TOTAL_LABEL = "(column total)"
_PIVOT_GRAND_LABEL = "(grand total)"
_PIVOT_NO_COLUMN_GROUPS_LABEL = "(no column groups)"


_CRITERIA_WILDCARDS = frozenset({"*", "?", "~"})
_CRITERIA_OPERATOR_PREFIXES = ("<>", ">=", "<=", "=", "<", ">")

#: Header tokens that denote a person/entity name column for profile search.
_PROFILE_NAME_TOKENS = frozenset(
    {
        "name",
        "person",
        "people",
        "employee",
        "customer",
        "client",
        "contact",
        "salesperson",
        "member",
        "user",
        "owner",
        "author",
        "manager",
        "staff",
    }
)
#: Header tokens that denote a money/total column for a transaction summary.
_PROFILE_REVENUE_TOKENS = frozenset(
    {
        "revenue",
        "amount",
        "sales",
        "total",
        "price",
        "value",
        "cost",
        "income",
        "spend",
        "spent",
    }
)
_PROFILE_SUMMARY_COUNT = 5



def _has_excel_criteria_syntax(text: str) -> bool:
    if any(char in text for char in _CRITERIA_WILDCARDS):
        return True
    return text.startswith(_CRITERIA_OPERATOR_PREFIXES)


def _validate_text_criteria(condition: Condition, column: ColumnMeta) -> None:
    if column.data_type is ColumnType.DATE:
        return
    for value in (condition.value, condition.upper_value, *condition.values):
        if isinstance(value, str) and _has_excel_criteria_syntax(value):
            raise ExecutionError(
                f"text criterion {value!r} uses Excel wildcard or operator syntax "
                "that cannot be evaluated consistently",
                details={"field": condition.field.key, "value": value},
            )


def _excel_text_key(value: object) -> object:
    return value.upper() if isinstance(value, str) else value


def _excel_text_series(series: pd.Series) -> pd.Series:
    return series.map(_excel_text_key)


def _is_countable_number(value: object) -> bool:
    """Excel COUNT counts numeric cells only, ignoring text, blanks and errors."""

    if isinstance(value, (bool, np.bool_)):
        return False
    if isinstance(value, (datetime, date)):
        # Excel stores dates as numeric serials, so COUNT includes them.
        return True
    if isinstance(value, (float, np.floating)):
        return math.isfinite(float(value))
    return isinstance(value, (int, np.integer))


@dataclass(frozen=True)
class EvaluationOutcome:
    """Independent scalar, optional final table and per-node scalar results."""

    value: IndependentValue
    frame: Any | None
    node_values: Mapping[str, IndependentValue]
    warnings: tuple[str, ...]
    chart: ChartData | None = None
    pivot: PivotData | None = None


class _ScalarSignal(Exception):
    """Internal early-exit carrying an errored independent scalar."""

    def __init__(self, value: IndependentValue) -> None:
        super().__init__(value.error or "independent evaluation stopped")
        self.value = value


@dataclass
class _SheetFrame:
    """Cached cached-value view of one worksheet participating in a plan."""

    frame: pd.DataFrame
    labels: dict[str, str]
    columns: dict[str, ColumnMeta]


@dataclass
class _State:
    schema: WorkbookSchema
    config: AppConfig
    frame: pd.DataFrame
    scan_sheet: str
    labels: dict[str, str] = field(default_factory=dict)
    columns: dict[str, ColumnMeta] = field(default_factory=dict)
    sheet_frames: dict[str, _SheetFrame] = field(default_factory=dict)
    node_values: dict[str, IndependentValue] = field(default_factory=dict)
    frames: dict[str, pd.DataFrame] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    previous_id: str | None = None
    chart: ChartData | None = None
    pivot: PivotData | None = None


def evaluate_plan(
    plan: ValidatedPlan,
    source: WorkbookSource,
    schema: WorkbookSchema,
    config: AppConfig,
) -> EvaluationOutcome:
    """Evaluate ``plan`` against cached worksheet values, independently of Excel."""

    require_validated_plan(plan)
    validated = require_validation_issued_plan(plan)
    operation_plan = validated.plan
    if not operation_plan.nodes:  # pragma: no cover - OperationPlan forbids this
        raise ExecutionError(
            "a validated plan has no nodes", details={"plan_id": validated.plan_id}
        )

    scan_node = operation_plan.nodes[0]
    if not isinstance(scan_node, ScanNode):
        raise ExecutionError(
            "independent evaluation requires a validated plan starting with a scan node",
            details={"node_id": scan_node.id},
        )

    frame, labels, columns, warnings = _build_scan_frame(source, schema, scan_node)
    state = _State(
        schema=schema,
        config=config,
        frame=frame,
        scan_sheet=scan_node.sheet,
        labels=labels,
        columns=columns,
        warnings=list(warnings),
    )

    secondary_sheets = {
        node.lookup_field.sheet
        for node in operation_plan.nodes
        if isinstance(node, LookupNode)
        and node.lookup_field.sheet.casefold() != scan_node.sheet.casefold()
    }
    secondary_sheets.update(
        node.right_sheet
        for node in operation_plan.nodes
        if isinstance(node, JoinNode)
        and node.right_sheet.casefold() != scan_node.sheet.casefold()
    )
    for sheet in sorted(secondary_sheets, key=str.casefold):
        secondary_frame, secondary_labels, secondary_columns, secondary_warnings = (
            _build_scan_frame(
                source,
                schema,
                ScanNode(id=f"lookup_source:{sheet}", sheet=sheet),
            )
        )
        state.sheet_frames[sheet] = _SheetFrame(
            frame=secondary_frame,
            labels=secondary_labels,
            columns=secondary_columns,
        )
        for warning in secondary_warnings:
            if warning not in state.warnings:
                state.warnings.append(warning)

    final_value: IndependentValue | None = None
    final_frame: pd.DataFrame | None = None
    try:
        for node in operation_plan.nodes:
            if isinstance(node, ScanNode):
                state.frames[node.id] = state.frame
            elif isinstance(node, FilterNode):
                current = _source_frame(
                    state, node.id, getattr(node, "source_node", None)
                )
                mask = _filter_mask(state, node, current)
                state.frames[node.id] = current.loc[mask].reset_index(drop=True)
            elif isinstance(node, AggregateNode):
                current = _source_frame(state, node.id, getattr(node, "source_node", None))
                state.node_values[node.id] = _aggregate(state, node, current)
                # Aggregation produces a scalar but must not discard the table:
                # later sort/filter keys still reference the scanned columns.
                state.frames[node.id] = current
            elif isinstance(node, SortNode):
                current = _source_frame(state, node.id, getattr(node, "source_node", None))
                state.frames[node.id] = _sort_frame(state, node, current)
            elif isinstance(node, LookupNode):
                state.node_values[node.id] = _evaluate_lookup(state, node)
            elif isinstance(node, JoinNode):
                current = _source_frame(
                    state, node.id, getattr(node, "source_node", None)
                )
                state.frames[node.id] = _evaluate_join(state, node, current)
            elif isinstance(node, ChartNode):
                state.chart = _evaluate_chart(state, node)
                final_value = IndependentValue(value=state.chart.row_count)
                final_frame = None
                state.node_values[node.id] = final_value
            elif isinstance(node, PivotNode):
                current = _source_frame(
                    state, node.id, getattr(node, "source_node", None)
                )
                state.pivot = _evaluate_pivot(state, node, current)
                final_value = IndependentValue(value=state.pivot.cell_count)
                final_frame = None
                state.node_values[node.id] = final_value
            elif isinstance(node, EmitNode):
                source_id = node.source_node or state.previous_id
                if source_id is None:
                    raise ExecutionError(
                        f"emit node {node.id!r} has no source", details={"node": node.id}
                    )
                if node.kind is EmitKind.TABLE:
                    table = state.frames.get(source_id)
                    if table is None:
                        raise ExecutionError(
                            f"emit node {node.id!r} references {source_id!r}, which has no table",
                            details={"node": node.id, "source": source_id},
                        )
                    final_value = IndependentValue(value=int(len(table)))
                    final_frame = table
                else:
                    final_value = _scalar_for(state, node.id, source_id)
                    final_frame = None
                state.node_values[node.id] = final_value
            elif isinstance(node, WriteNode):
                source_id = node.source_node or state.previous_id
                if source_id is None:
                    raise ExecutionError(
                        f"write node {node.id!r} has no source", details={"node": node.id}
                    )
                final_value = _scalar_for(state, node.id, source_id)
                final_frame = None
            else:  # pragma: no cover - schema discriminator limits node types
                kind = getattr(node, "node", type(node).__name__)
                raise ExecutionError(
                    f"unsupported execution node kind {kind!r}",
                    details={"node": getattr(node, "id", None)},
                )
            state.previous_id = node.id
    except _ScalarSignal as signal:
        return EvaluationOutcome(
            value=signal.value,
            frame=None,
            node_values=MappingProxyType(dict(state.node_values)),
            warnings=tuple(state.warnings),
            chart=state.chart,
            pivot=state.pivot,
        )

    if final_value is None:  # pragma: no cover - validated plans always terminate
        raise ExecutionError("the validated plan produced no terminal value")
    return EvaluationOutcome(
        value=final_value,
        frame=final_frame,
        node_values=MappingProxyType(dict(state.node_values)),
        warnings=tuple(state.warnings),
        chart=state.chart,
        pivot=state.pivot,
    )


def evaluate_plan_from_path(
    plan: ValidatedPlan,
    path: str | Path,
    schema: WorkbookSchema,
    config: AppConfig,
) -> EvaluationOutcome:
    """Open ``path`` safely for reading, evaluate, and close both workbook views."""

    require_validated_plan(plan)
    require_validation_issued_plan(plan)
    with open_workbook_source(path, config=config) as source:
        return evaluate_plan(plan, source, schema, config)


# -- worksheet frame construction ------------------------------------------


def _parse_scan_range(value: str, *, node_id: str) -> tuple[int, int, int, int]:
    """Return ``(min_col, min_row, max_col, max_row)`` with zero-based columns."""

    match = _RANGE_RE.fullmatch(value.strip())
    if match is None:
        raise ExecutionError(
            f"scan node {node_id!r} has an invalid data rectangle {value!r}",
            details={"node": node_id, "cell_range": value},
        )
    start_col = _a1_column(match.group(1))
    start_row = int(match.group(2))
    if match.group(3) is None or match.group(4) is None:
        return start_col, start_row, start_col, start_row
    end_col = _a1_column(match.group(3))
    end_row = int(match.group(4))
    if end_col < start_col or end_row < start_row:
        raise ExecutionError(
            f"scan node {node_id!r} has inverted data rectangle {value!r}",
            details={"node": node_id, "cell_range": value},
        )
    return start_col, start_row, end_col, end_row


def _a1_column(letters: str) -> int:
    result = 0
    for char in letters.upper():
        result = result * 26 + (ord(char) - ord("A") + 1)
    return result - 1


def _worksheet(source: WorkbookSource, requested: str) -> Any:
    workbook = source.workbook_values
    for title in workbook.sheetnames:
        if title.casefold() == requested.casefold():
            return workbook[title]
    raise ExecutionError(
        f"the cached-value view has no worksheet named {requested!r}",
        details={"sheet": requested, "path": str(source.path)},
    )


def _build_scan_frame(
    source: WorkbookSource,
    schema: WorkbookSchema,
    scan: ScanNode,
) -> tuple[pd.DataFrame, dict[str, str], dict[str, ColumnMeta], list[str]]:
    sheet_meta = schema.sheet(scan.sheet)
    if sheet_meta is None:
        raise ExecutionError(
            f"scan node {scan.id!r} references sheet {scan.sheet!r}, which is not in the schema",
            details={"node": scan.id, "sheet": scan.sheet},
        )
    worksheet = _worksheet(source, scan.sheet)
    warnings: list[str] = []
    header = sheet_meta.header_config
    header_end = header.start_row + header.row_count - 1
    data_start = header_end + 1

    rows: range = range(0)
    allowed_columns: tuple[int, int] | None = None
    if scan.cell_range is not None:
        min_col, min_row, max_col, max_row = _parse_scan_range(scan.cell_range, node_id=scan.id)
        allowed_columns = (min_col, max_col)
        if min_row <= header_end and max_row >= header.start_row:
            warnings.append(
                f"scan node {scan.id!r} data rectangle {scan.cell_range!r} overlaps "
                f"configured header rows {header.start_row}-{header_end}; header rows excluded"
            )
            min_row = max(min_row, data_start)
            if min_row > max_row:
                raise ExecutionError(
                    f"scan node {scan.id!r} data rectangle {scan.cell_range!r} has "
                    "no data rows after header clipping",
                    details={"node": scan.id, "cell_range": scan.cell_range},
                )
        if min_row <= max_row:
            rows = range(min_row, max_row + 1)
    elif sheet_meta.row_count:
        rows = range(data_start, data_start + sheet_meta.row_count)

    selected = [
        column
        for column in sheet_meta.columns
        if allowed_columns is None
        or allowed_columns[0] <= column.index <= allowed_columns[1]
    ]
    labels: dict[str, str] = {}
    used: set[str] = set()
    ordered_labels: list[str] = []
    for column in selected:
        label = column.header_original.strip() or column.key
        if label in used:
            label = column.key
        while label in used:
            label = f"{label}_"
        used.add(label)
        labels[column.key] = label
        ordered_labels.append(label)

    records: list[dict[str, Any]] = []
    for row_number in rows:
        record: dict[str, Any] = {}
        for column in selected:
            # None from the data_only view is kept as a null/NaN cell; it is
            # never replaced by zero.
            record[labels[column.key]] = worksheet.cell(
                row=row_number, column=column.index + 1
            ).value
        records.append(record)

    frame = pd.DataFrame.from_records(records, columns=ordered_labels)
    return (
        frame,
        labels,
        {column.key: column for column in selected},
        warnings,
    )


# -- deterministic chart helpers --------------------------------------------


def _chart_category_value(value: object, *, field_key: str) -> str | int | float | bool | None:
    """Convert one cached category cell to a JSON-safe chart label."""

    if _is_excel_error(value):
        raise ExecutionError(
            f"chart category field {field_key!r} contains an Excel error",
            details={"field": field_key, "error": str(value).strip().upper()},
        )
    if value is None or value is pd.NA:
        return None
    if isinstance(value, (bool, np.bool_)):
        return bool(value)
    if isinstance(value, (int, np.integer)):
        return int(value)
    if isinstance(value, (float, np.floating)):
        number = float(value)
        return None if math.isnan(number) else number
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, str):
        return value
    raise ExecutionError(
        f"chart category field {field_key!r} has an unsupported cached value type",
        details={"field": field_key, "value_type": type(value).__name__},
    )


def _chart_numeric_values(
    series: pd.Series,
    *,
    field_key: str,
) -> tuple[float | None, ...]:
    """Read numeric cached values without inventing zeros for blanks or errors."""

    values: list[float | None] = []
    for raw in series:
        if _is_excel_error(raw):
            raise ExecutionError(
                f"chart value field {field_key!r} contains an Excel error",
                details={"field": field_key, "error": str(raw).strip().upper()},
            )
        if raw is None or raw is pd.NA:
            values.append(None)
            continue
        if isinstance(raw, (bool, np.bool_)):
            raise ExecutionError(
                f"chart value field {field_key!r} contains a boolean value",
                details={"field": field_key},
            )
        try:
            number = float(raw)
        except (TypeError, ValueError) as exc:
            raise ExecutionError(
                f"chart value field {field_key!r} has a non-numeric cached value",
                details={"field": field_key, "value_type": type(raw).__name__},
            ) from exc
        if math.isnan(number):
            values.append(None)
            continue
        if not math.isfinite(number):
            raise ExecutionError(
                f"chart value field {field_key!r} has a non-finite cached value",
                details={"field": field_key},
            )
        values.append(number)
    return tuple(values)


def _evaluate_chart(state: _State, node: ChartNode) -> ChartData:
    """Build chart data from the cached scan frame, in scan-row order."""

    if node.category_field is None:
        raise ExecutionError(
            f"chart node {node.id!r} has no category field",
            details={"node": node.id},
        )
    current = _source_frame(state, node.id, node.source_node)
    try:
        category_label = state.labels[node.category_field.key]
        value_labels = tuple(state.labels[field.key] for field in node.value_fields)
    except KeyError as exc:
        raise ExecutionError(
            f"chart node {node.id!r} references a field outside the scan frame",
            details={"node": node.id, "field": str(exc.args[0])},
        ) from exc

    categories = tuple(
        _chart_category_value(value, field_key=node.category_field.key)
        for value in current[category_label]
    )
    series = tuple(
        ChartSeries(
            name=label,
            values=_chart_numeric_values(current[label], field_key=field.key),
        )
        for field, label in zip(node.value_fields, value_labels)
    )
    return ChartData(
        node_id=node.id,
        chart_type=node.chart_type,
        title=node.title,
        source_sheet=state.scan_sheet,
        category_header=node.category_field.header or category_label,
        categories=categories,
        value_headers=value_labels,
        series=series,
    )


# -- independent scalar helpers --------------------------------------------


def _is_excel_error(value: object) -> bool:
    return isinstance(value, str) and value.strip().upper() in _EXCEL_ERRORS


def _to_independent(value: object) -> IndependentValue:
    if _is_excel_error(value):
        return IndependentValue(error=str(value).strip().upper())
    if value is None or value is pd.NA:
        return IndependentValue(is_nan=True)
    if isinstance(value, (float, np.floating)):
        number = float(value)
        if math.isnan(number):
            return IndependentValue(is_nan=True)
        return IndependentValue(value=number)
    if isinstance(value, (bool, np.bool_)):
        return IndependentValue(value=bool(value))
    if isinstance(value, (int, np.integer)):
        return IndependentValue(value=int(value))
    if isinstance(value, (datetime, date)):
        return IndependentValue(value=value.isoformat())
    if isinstance(value, str):
        return IndependentValue(value=value)
    raise ExecutionError(
        f"cannot represent value of type {type(value).__name__} independently",
        details={"value_type": type(value).__name__},
    )


def _parse_iso_date(value: str) -> datetime:
    text = value.strip()
    try:
        if "T" in text or " " in text:
            return datetime.fromisoformat(text)
        return datetime.combine(date.fromisoformat(text), time.min)
    except ValueError as exc:
        raise ExecutionError(
            f"invalid ISO date literal {value!r} for a DATE field",
            details={"value": value},
        ) from exc


def _normalize_date_series(series: pd.Series) -> pd.Series:
    def convert(value: object) -> object:
        if isinstance(value, datetime):
            return value
        if isinstance(value, date):
            return datetime.combine(value, time.min)
        return value

    return series.map(convert)


def _numeric_series(series: pd.Series, *, field_key: str) -> pd.Series:
    numeric = pd.to_numeric(series, errors="coerce")
    invalid = series.notna() & numeric.isna() & ~series.map(_is_excel_error)
    if bool(invalid.any()):
        raise ExecutionError(
            f"field {field_key!r} has non-numeric values where a number is required",
            details={"field": field_key},
        )
    return numeric.astype(float)


def _first_error(series: pd.Series) -> str | None:
    for value in series:
        if _is_excel_error(value):
            return str(value).strip().upper()
    return None


def _lookup_error(reason: str, message: str, **details: object) -> ExecutionError:
    error = ExecutionError(message, details={"reason": reason, **details})
    error.code = reason
    return error


def _lookup_kind(node: LookupNode, column: ColumnMeta | None) -> str:
    """Classify a literal without coercing number, text, date or boolean."""

    value = node.lookup_value
    if value is None:
        raise _lookup_error(
            "lookup-invalid-value",
            f"lookup node {node.id!r} has no literal lookup value",
            node=node.id,
        )
    if isinstance(value, (bool, np.bool_)):
        return "boolean"
    if isinstance(value, (int, float, np.integer, np.floating)):
        try:
            finite = math.isfinite(float(value))
        except OverflowError:
            finite = False
        if not finite:
            raise _lookup_error(
                "lookup-invalid-value",
                f"lookup node {node.id!r} has a non-finite numeric value",
                node=node.id,
            )
        return "number"
    if isinstance(value, str):
        if column is not None and column.data_type is ColumnType.DATE:
            return "date"
        if any(char in value for char in _CRITERIA_WILDCARDS):
            raise _lookup_error(
                "lookup-unsupported-text",
                f"lookup value {value!r} uses Excel wildcard syntax",
                node=node.id,
                value=value,
            )
        return "text"
    raise _lookup_error(
        "lookup-invalid-value",
        f"lookup node {node.id!r} has an unsupported literal type "
        f"{type(value).__name__}",
        node=node.id,
        value_type=type(value).__name__,
    )


def _lookup_cell_matches(kind: str, literal: object, cell: object) -> bool:
    if _is_excel_error(cell) or cell is None or cell is pd.NA:
        return False
    if isinstance(cell, (float, np.floating)) and math.isnan(float(cell)):
        return False

    if kind == "text":
        return (
            isinstance(cell, str)
            and cell.upper() == str(literal).upper()
        )
    if kind == "number":
        if isinstance(cell, (bool, np.bool_)) or not isinstance(
            cell, (int, float, np.integer, np.floating)
        ):
            return False
        try:
            return math.isfinite(float(cell)) and float(cell) == float(literal)
        except OverflowError:
            return False
    if kind == "boolean":
        return isinstance(cell, (bool, np.bool_)) and bool(cell) == bool(literal)
    if kind == "date":
        try:
            expected = _parse_iso_date(str(literal))
        except ExecutionError as exc:
            raise _lookup_error(
                "lookup-invalid-value",
                f"lookup value {literal!r} is not a valid ISO date literal",
                value=literal,
            ) from exc
        if isinstance(cell, datetime):
            return cell == expected
        if isinstance(cell, date):
            return datetime.combine(cell, time.min) == expected
        return False
    return False  # pragma: no cover - guarded by _lookup_kind


def _evaluate_lookup(
    state: _State,
    node: LookupNode,
) -> IndependentValue:
    """Resolve an exact scalar lookup directly from worksheet values."""

    if node.approximate:
        raise _lookup_error(
            "lookup-approximate",
            f"lookup node {node.id!r} requires approximate matching",
            node=node.id,
        )
    frame, labels, columns = _lookup_frame(state, node)
    lookup_column, lookup_label = _resolve_field_in(
        node.lookup_field, node.id, labels, columns
    )
    _, return_label = _resolve_field_in(
        node.return_field, node.id, labels, columns
    )
    kind = _lookup_kind(node, lookup_column)
    literal = node.lookup_value
    matches = [
        index
        for index, cell in enumerate(frame[lookup_label])
        if _lookup_cell_matches(kind, literal, cell)
    ]
    if len(matches) > 1:
        raise _lookup_error(
            "lookup-ambiguous",
            f"lookup node {node.id!r} found {len(matches)} exact matches",
            node=node.id,
            match_count=len(matches),
            value=repr(literal),
        )
    if not matches:
        raise _lookup_error(
            "lookup-no-match",
            f"lookup node {node.id!r} found no exact match",
            node=node.id,
            value=repr(literal),
        )
    return _to_independent(frame[return_label].iloc[matches[0]])


# -- exact joins ------------------------------------------------------------


def _join_error(reason: str, message: str, **details: object) -> ExecutionError:
    error = ExecutionError(message, details={"reason": reason, **details})
    error.code = reason
    return error


def _join_key(value: object) -> tuple[str, object] | None:
    """Represent one scalar join key without coercion, wildcards or errors."""

    if _is_excel_error(value) or value is None or value is pd.NA or value is pd.NaT:
        return None
    if isinstance(value, (bool, np.bool_)):
        return "boolean", bool(value)
    if isinstance(value, (float, np.floating)):
        number = float(value)
        # Decimal(str(...)) preserves the displayed decimal value while keeping
        # 1 and 1.0 equal; converting large integers to float would collapse
        # distinct Excel numbers above 2**53.
        return (
            ("number", Decimal(str(number)))
            if math.isfinite(number)
            else None
        )
    if isinstance(value, (int, np.integer)):
        return ("number", Decimal(int(value)))
    if isinstance(value, datetime):
        return "date", value
    if isinstance(value, date):
        return "date", datetime.combine(value, time.min)
    if isinstance(value, str):
        # Excel exact text matching is case-insensitive; '*', '?' and '~' are
        # literal characters here, never wildcards.
        return "text", value.upper()
    return None


def _join_right_frame(
    state: _State,
    node: JoinNode,
) -> tuple[pd.DataFrame, Mapping[str, str], Mapping[str, ColumnMeta]]:
    if node.right_sheet.casefold() == state.scan_sheet.casefold():
        return state.frame, state.labels, state.columns
    secondary = state.sheet_frames.get(node.right_sheet)
    if secondary is None:  # pragma: no cover - validated plans preload the sheet
        raise _join_error(
            "join-unloaded-sheet",
            f"join node {node.id!r} references unloaded sheet "
            f"{node.right_sheet!r}",
            node=node.id,
            sheet=node.right_sheet,
        )
    return secondary.frame, secondary.labels, secondary.columns


def _evaluate_join(
    state: _State,
    node: JoinNode,
    left_frame: pd.DataFrame,
) -> pd.DataFrame:
    """Evaluate an exact INNER/LEFT join while preserving left-row ordering."""

    right_frame, right_labels, right_columns = _join_right_frame(state, node)
    if node.how.value not in {"inner", "left"}:
        raise _join_error(
            "join-unsupported-type",
            f"join node {node.id!r} uses unsupported type {node.how.value!r}",
            node=node.id,
            how=node.how.value,
        )

    _, left_key_label = _resolve_field_in(
        node.left_key, node.id, state.labels, state.columns
    )
    _, right_key_label = _resolve_field_in(
        node.right_key, node.id, right_labels, right_columns
    )

    right_index: dict[tuple[str, object], int] = {}
    for row_index, cell in enumerate(right_frame[right_key_label]):
        key = _join_key(cell)
        if key is None:
            continue
        if key in right_index:
            raise _join_error(
                "join-duplicate-right-key",
                f"join node {node.id!r} found duplicate right-side key {cell!r}",
                node=node.id,
                key=repr(cell),
                first_row=right_index[key],
                duplicate_row=row_index,
            )
        right_index[key] = row_index

    aliases = [projection.alias for projection in node.projections]
    if len(aliases) != len(set(alias.casefold() for alias in aliases)):
        raise _join_error(
            "join-duplicate-alias",
            f"join node {node.id!r} has duplicate projection aliases",
            node=node.id,
            aliases=aliases,
        )

    rows: list[tuple[object, ...]] = []
    for left_index, cell in enumerate(left_frame[left_key_label]):
        key = _join_key(cell)
        right_index_value = right_index.get(key) if key is not None else None
        if right_index_value is None:
            if node.how.value == "left":
                # An unmatched left row keeps its own projected values; only
                # right-side projections become null.
                unmatched: list[object] = []
                for projection in node.projections:
                    if projection.side == "left":
                        _, label = _resolve_field_in(
                            projection.field, node.id, state.labels, state.columns
                        )
                        unmatched.append(left_frame[label].iloc[left_index])
                    else:
                        unmatched.append(None)
                rows.append(tuple(unmatched))
            continue

        row: list[object] = []
        for projection in node.projections:
            if projection.side == "left":
                _, label = _resolve_field_in(
                    projection.field, node.id, state.labels, state.columns
                )
                row.append(left_frame[label].iloc[left_index])
            else:
                _, label = _resolve_field_in(
                    projection.field, node.id, right_labels, right_columns
                )
                row.append(right_frame[label].iloc[right_index_value])
        rows.append(tuple(row))

    return pd.DataFrame.from_records(rows, columns=aliases)


@dataclass(frozen=True)
class _AggregateResult:
    """One aggregate plus the numeric population that produced it."""

    value: PivotScalar
    count: int


def _aggregate_series(
    series: pd.Series,
    function: AggregateFunction,
    *,
    field_key: str,
    node_id: str,
) -> _AggregateResult:
    """The Phase 1 aggregate semantics shared with static pivot cells."""

    if function is AggregateFunction.COUNT:
        count = int(series.map(_is_countable_number).sum())
        return _AggregateResult(value=count, count=count)

    error = _first_error(series)
    if error is not None:
        return _AggregateResult(value=error, count=0)

    numeric = _numeric_series(series, field_key=field_key).dropna()
    count = int(len(numeric))
    if function is AggregateFunction.SUM:
        return _AggregateResult(
            value=0 if numeric.empty else float(numeric.sum()),
            count=count,
        )
    if numeric.empty:
        return _AggregateResult(value=None, count=0)
    if function is AggregateFunction.AVERAGE:
        return _AggregateResult(value=float(numeric.mean()), count=count)
    if function is AggregateFunction.MIN:
        return _AggregateResult(value=float(numeric.min()), count=count)
    if function is AggregateFunction.MAX:
        return _AggregateResult(value=float(numeric.max()), count=count)
    raise ExecutionError(
        f"unsupported aggregate function {function.value!r}",
        details={"node": node_id, "function": function.value},
    )


def _aggregate(state: _State, node: AggregateNode, frame: pd.DataFrame) -> IndependentValue:
    if node.field is None:
        if node.function is not AggregateFunction.COUNT:
            raise ExecutionError(
                f"aggregate node {node.id!r} has no target field",
                details={"node": node.id},
            )
        return IndependentValue(
            value=int(
                sum(
                    frame[label].map(_is_countable_number).sum()
                    for label in frame.columns
                )
            )
        )

    _, label = _resolve_field(state, node.field, node.id)
    result = _aggregate_series(
        frame[label],
        node.function,
        field_key=node.field.key,
        node_id=node.id,
    )
    if isinstance(result.value, str) and result.value in _EXCEL_ERRORS:
        return IndependentValue(error=result.value)
    if result.value is None:
        return IndependentValue(is_nan=True)
    return _to_independent(result.value)


# -- static pivot summaries --------------------------------------------------


def _pivot_error(reason: str, message: str, **details: object) -> ExecutionError:
    """Create a typed pivot failure with a stable machine-readable code."""

    error = ExecutionError(message, details={"reason": reason, **details})
    error.code = reason
    return error


@dataclass(frozen=True)
class _PivotKeyPart:
    """One deterministic grouping key component and its display label."""

    kind: str
    value: object
    label: PivotScalar


def _pivot_group_key(value: object, *, field_key: str) -> _PivotKeyPart:
    """Key a cached cell without coercing, dropping or inventing its value."""

    if _is_excel_error(value):
        text = str(value).strip().upper()
        return _PivotKeyPart("error", text, text)
    if value is None:
        return _PivotKeyPart("blank", None, _PIVOT_BLANK_LABEL)
    if value is pd.NA or value is pd.NaT:
        return _PivotKeyPart("missing", None, _PIVOT_MISSING_LABEL)
    if isinstance(value, (bool, np.bool_)):
        result = bool(value)
        return _PivotKeyPart("boolean", result, result)
    if isinstance(value, datetime):
        return _PivotKeyPart("date", value, value.isoformat())
    if isinstance(value, date):
        moment = datetime.combine(value, time.min)
        return _PivotKeyPart("date", moment, moment.isoformat())
    if isinstance(value, Decimal):
        if not value.is_finite():
            raise _pivot_error(
                "pivot-unsupported-group-value",
                f"pivot field {field_key!r} has a non-finite decimal value",
                field=field_key,
            )
        return _PivotKeyPart("number", value, float(value))
    if isinstance(value, (int, np.integer)):
        result = int(value)
        return _PivotKeyPart("number", Decimal(result), result)
    if isinstance(value, (float, np.floating)):
        number = float(value)
        if math.isnan(number):
            return _PivotKeyPart("missing", None, _PIVOT_MISSING_LABEL)
        if not math.isfinite(number):
            raise _pivot_error(
                "pivot-unsupported-group-value",
                f"pivot field {field_key!r} has a non-finite numeric value",
                field=field_key,
            )
        return _PivotKeyPart("number", Decimal(str(number)), number)
    if isinstance(value, str):
        return _PivotKeyPart("text", value, value)
    raise _pivot_error(
        "pivot-unsupported-group-value",
        f"pivot field {field_key!r} has an unsupported cached value type",
        field=field_key,
        value_type=type(value).__name__,
    )


def _pivot_unique_header(base: str, used: set[str]) -> str:
    candidate = (base or "column").strip() or "column"
    while candidate.casefold() in used:
        candidate = f"{candidate}_"
    used.add(candidate.casefold())
    return candidate


def _pivot_field_header(
    state: _State,
    field: FieldRef,
    used: set[str],
) -> str:
    base = (field.header or state.labels.get(field.key) or field.key).strip()
    return _pivot_unique_header(base, used)


def _pivot_value_base_header(
    state: _State,
    item: Any,
    used: set[str],
) -> str:
    if item.alias and item.alias.strip():
        base = item.alias.strip()
    else:
        field = (item.field.header or state.labels.get(item.field.key) or item.field.key).strip()
        base = f"{field}_{item.function.value}"
    return _pivot_unique_header(base, used)


@dataclass
class _PivotGroupNode:
    """One node in a row or column grouping hierarchy."""

    key: tuple[_PivotKeyPart, ...] = ()
    rows: list[int] = field(default_factory=list)
    children: dict[_PivotKeyPart, "_PivotGroupNode"] = field(default_factory=dict)
    order: list[_PivotKeyPart] = field(default_factory=list)


def _pivot_build_tree(
    frame: pd.DataFrame,
    field_keys: tuple[str, ...],
    field_labels: tuple[str, ...],
    indices: tuple[int, ...],
) -> _PivotGroupNode:
    root = _PivotGroupNode()
    for row_index in indices:
        parent = root
        prefix: tuple[_PivotKeyPart, ...] = ()
        for field_key, label in zip(field_keys, field_labels):
            part = _pivot_group_key(frame[label].iloc[row_index], field_key=field_key)
            prefix = (*prefix, part)
            child = parent.children.get(part)
            if child is None:
                child = _PivotGroupNode(key=prefix)
                parent.children[part] = child
                parent.order.append(part)
            child.rows.append(row_index)
            parent = child
    return root


@dataclass(frozen=True)
class _PivotRowSpec:
    kind: str
    labels: tuple[PivotScalar, ...]
    rows: tuple[int, ...]


def _pivot_row_specs(
    root: _PivotGroupNode,
    depth_count: int,
    totals: Any,
    all_rows: tuple[int, ...],
) -> tuple[_PivotRowSpec, ...]:
    specs: list[_PivotRowSpec] = []

    def visit(node: _PivotGroupNode, depth: int) -> None:
        if depth == depth_count:
            specs.append(
                _PivotRowSpec(
                    "detail",
                    tuple(part.label for part in node.key),
                    tuple(node.rows),
                )
            )
            return
        for part in node.order:
            child = node.children[part]
            visit(child, depth + 1)
            if totals.rows and depth + 1 < depth_count:
                labels = tuple(item.label for item in child.key) + (
                    _PIVOT_SUBTOTAL_LABEL,
                ) * (depth_count - depth - 1)
                specs.append(_PivotRowSpec("subtotal", labels, tuple(child.rows)))

    visit(root, 0)
    if totals.grand:
        specs.append(
            _PivotRowSpec(
                "grand",
                (_PIVOT_GRAND_LABEL,) * depth_count,
                tuple(all_rows),
            )
        )
    return tuple(specs)


@dataclass(frozen=True)
class _PivotColumnSpec:
    kind: str
    label: str
    rows: tuple[int, ...]
    row_set: frozenset[int]


def _pivot_composite_label(
    parts: tuple[PivotScalar, ...],
    headers: tuple[str, ...],
) -> str:
    filled = parts + (_PIVOT_COLUMN_TOTAL_LABEL,) * (len(headers) - len(parts))
    return " | ".join(
        f"{header}={value}" for header, value in zip(headers, filled)
    )


def _pivot_column_specs(
    root: _PivotGroupNode,
    headers: tuple[str, ...],
    totals: Any,
    all_rows: tuple[int, ...],
) -> tuple[_PivotColumnSpec, ...]:
    if not headers:
        return (
            _PivotColumnSpec("all", "", tuple(all_rows), frozenset(all_rows)),
        )

    specs: list[_PivotColumnSpec] = []

    def add(kind: str, parts: tuple[PivotScalar, ...], rows: list[int]) -> None:
        specs.append(
            _PivotColumnSpec(
                kind,
                _pivot_composite_label(parts, headers),
                tuple(rows),
                frozenset(rows),
            )
        )

    def visit(node: _PivotGroupNode, depth: int) -> None:
        if depth == len(headers):
            if depth > 0:
                add(
                    "detail",
                    tuple(item.label for item in node.key),
                    node.rows,
                )
            return
        for part in node.order:
            child = node.children[part]
            visit(child, depth + 1)
            if totals.columns and depth + 1 < len(headers):
                add(
                    "subtotal",
                    tuple(item.label for item in child.key),
                    child.rows,
                )

    visit(root, 0)
    if totals.grand:
        add("grand", (_PIVOT_GRAND_LABEL,) * len(headers), list(all_rows))
    if not specs:
        specs.append(
            _PivotColumnSpec(
                "empty",
                _PIVOT_NO_COLUMN_GROUPS_LABEL,
                (),
                frozenset(),
            )
        )
    return tuple(specs)


def _pivot_headers(
    state: _State,
    node: PivotNode,
    column_specs: tuple[_PivotColumnSpec, ...],
) -> tuple[str, ...]:
    used: set[str] = set()
    headers = [
        _pivot_field_header(state, field, used) for field in node.rows
    ]
    if not node.columns:
        headers.extend(
            _pivot_value_base_header(state, item, used) for item in node.values
        )
        return tuple(headers)
    for spec in column_specs:
        for item in node.values:
            base = _pivot_value_base_header(state, item, set())
            full = f"{spec.label} | {base}" if spec.label else base
            headers.append(_pivot_unique_header(full, used))
    return tuple(headers)


def _pivot_enforce_cap(
    state: _State,
    node: PivotNode,
    *,
    row_count: int,
    column_count: int,
) -> None:
    header_cells = column_count
    data_cells = row_count * column_count
    required_cells = header_cells + data_cells
    cap = state.config.phase.pivot_cell_cap
    if required_cells > cap:
        raise _pivot_error(
            "pivot-cell-cap-exceeded",
            f"pivot node {node.id!r} would materialise {required_cells} summary "
            f"cells, over the configured cap of {cap}",
            node=node.id,
            cap=cap,
            required_cells=required_cells,
            data_cells=data_cells,
            header_cells=header_cells,
            row_count=row_count,
            column_count=column_count,
        )


def _pivot_cell_value(value: PivotScalar) -> PivotScalar:
    if value is None or isinstance(value, (str, bool, int)):
        return value
    if isinstance(value, float):
        if math.isnan(value):
            return None
        if not math.isfinite(value):
            raise _pivot_error(
                "pivot-non-finite-value",
                "a pivot aggregate produced a non-finite value",
                value=repr(value),
            )
        return value
    raise _pivot_error(
        "pivot-unsupported-value",
        f"a pivot aggregate produced an unsupported value type {type(value).__name__}",
        value_type=type(value).__name__,
    )


def _pivot_values_equal(left: object, right: object) -> bool:
    if isinstance(left, float) and math.isnan(left):
        return isinstance(right, float) and math.isnan(right)
    return left == right


def _pivot_cross_check(
    state: _State,
    node: PivotNode,
    frame: pd.DataFrame,
    row_specs: tuple[_PivotRowSpec, ...],
    column_specs: tuple[_PivotColumnSpec, ...],
    all_rows: tuple[int, ...],
) -> None:
    """Verify detail groups partition the same raw rows used for totals."""

    partition_rows = tuple(
        sorted(row for spec in row_specs if spec.kind == "detail" for row in spec.rows)
    )
    checks: list[tuple[str, tuple[int, ...], tuple[int, ...]]] = [
        ("all rows", all_rows, partition_rows)
    ]
    for spec in column_specs:
        if spec.kind not in {"all", "detail"}:
            continue
        checks.append(
            (
                spec.label or "all rows",
                tuple(row for row in all_rows if row in spec.row_set),
                tuple(row for row in partition_rows if row in spec.row_set),
            )
        )

    for item in node.values:
        _, label = _resolve_field(state, item.field, node.id)
        for scope, raw_rows, detail_rows in checks:
            raw = _aggregate_series(
                frame[label].iloc[list(raw_rows)],
                item.function,
                field_key=item.field.key,
                node_id=node.id,
            )
            detail = _aggregate_series(
                frame[label].iloc[list(detail_rows)],
                item.function,
                field_key=item.field.key,
                node_id=node.id,
            )
            if not (
                _pivot_values_equal(raw.value, detail.value)
                and raw.count == detail.count
            ):
                raise _pivot_error(
                    "pivot-total-mismatch",
                    f"pivot node {node.id!r} failed its grand-total cross-check "
                    f"for scope {scope!r}",
                    node=node.id,
                    field=item.field.key,
                    aggregate=item.function.value,
                    scope=scope,
                    raw_value=raw.value,
                    detail_value=detail.value,
                    raw_count=raw.count,
                    detail_count=detail.count,
                )


def _evaluate_pivot(state: _State, node: PivotNode, frame: pd.DataFrame) -> PivotData:
    """Build a deterministic static pivot summary from cached workbook values."""

    if state.config.phase.current_phase < 4:
        raise _pivot_error(
            "pivot-phase-gated",
            f"pivot node {node.id!r} requires phase 4",
            node=node.id,
            required_phase=4,
            current_phase=state.config.phase.current_phase,
        )
    if node.output_mode is not OutputMode.SUMMARY_TABLE:
        raise _pivot_error(
            "pivot-unsupported-output-mode",
            f"pivot node {node.id!r} uses unsupported output mode "
            f"{str(node.output_mode)!r}",
            node=node.id,
            output_mode=str(node.output_mode),
        )

    row_labels = tuple(
        _resolve_field(state, field, node.id)[1] for field in node.rows
    )
    column_labels = tuple(
        _resolve_field(state, field, node.id)[1] for field in node.columns
    )
    for item in node.values:
        _resolve_field(state, item.field, node.id)
    for condition in node.filters:
        _resolve_field(state, condition.field, node.id)

    mask = pd.Series(True, index=frame.index)
    for condition in node.filters:
        mask = mask & _condition_mask(state, condition, node.id, frame)
    all_rows = tuple(
        index for index, keep in enumerate(mask.tolist()) if bool(keep)
    )

    row_tree = _pivot_build_tree(
        frame,
        tuple(field.key for field in node.rows),
        row_labels,
        all_rows,
    )
    column_tree = _pivot_build_tree(
        frame,
        tuple(field.key for field in node.columns),
        column_labels,
        all_rows,
    ) if node.columns else _PivotGroupNode()
    column_display_headers = tuple(
        _pivot_field_header(state, field, set()) for field in node.columns
    )
    row_specs = _pivot_row_specs(
        row_tree, len(node.rows), node.totals, all_rows
    )
    column_specs = _pivot_column_specs(
        column_tree, column_display_headers, node.totals, all_rows
    )
    headers = _pivot_headers(state, node, column_specs)
    expected_width = len(row_labels) + len(column_specs) * len(node.values)
    if len(headers) != expected_width:  # pragma: no cover - defensive invariant
        raise _pivot_error(
            "pivot-shape-mismatch",
            f"pivot node {node.id!r} built {len(headers)} headers for "
            f"{expected_width} value columns",
            node=node.id,
            headers=len(headers),
            expected_width=expected_width,
        )
    _pivot_enforce_cap(
        state,
        node,
        row_count=len(row_specs),
        column_count=len(headers),
    )
    _pivot_cross_check(state, node, frame, row_specs, column_specs, all_rows)

    aggregate_cache: dict[
        tuple[str, AggregateFunction, tuple[int, ...]], _AggregateResult
    ] = {}

    def aggregate(indices: tuple[int, ...], item: Any) -> _AggregateResult:
        key = (item.field.key, item.function, indices)
        cached = aggregate_cache.get(key)
        if cached is None:
            cached = _aggregate_series(
                frame[state.labels[item.field.key]].iloc[list(indices)],
                item.function,
                field_key=item.field.key,
                node_id=node.id,
            )
            aggregate_cache[key] = cached
        return cached

    cells: list[tuple[PivotScalar, ...]] = []
    for row_spec in row_specs:
        values: list[PivotScalar] = []
        for column_spec in column_specs:
            indices = tuple(
                row for row in row_spec.rows if row in column_spec.row_set
            )
            for item in node.values:
                values.append(_pivot_cell_value(aggregate(indices, item).value))
        cells.append((*row_spec.labels, *values))

    return PivotData(
        node_id=node.id,
        source_sheet=state.scan_sheet,
        row_fields=node.rows,
        column_fields=node.columns,
        value_fields=node.values,
        filters=node.filters,
        totals=node.totals,
        output_mode=node.output_mode,
        headers=headers,
        cells=tuple(cells),
    )


def _sort_frame(state: _State, node: SortNode, frame: pd.DataFrame) -> pd.DataFrame:
    by: list[str] = []
    ascending: list[bool] = []
    for key in node.keys:
        _, label = _resolve_field(state, key.field, node.id)
        by.append(label)
        ascending.append(bool(key.ascending))
    result = frame.sort_values(by=by, ascending=ascending, kind="stable")
    if node.limit is not None:
        result = result.head(node.limit)
    return result.reset_index(drop=True)


# -- filters ----------------------------------------------------------------


def _source_frame(state: _State, node_id: str, source_id: str | None) -> pd.DataFrame:
    resolved = source_id or state.previous_id
    if resolved is None:
        raise ExecutionError(f"node {node_id!r} has no tabular source", details={"node": node_id})
    frame = state.frames.get(resolved)
    if frame is None:
        raise ExecutionError(
            f"node {node_id!r} references {resolved!r}, which has no tabular result",
            details={"node": node_id, "source": resolved},
        )
    return frame


def _scalar_for(state: _State, node_id: str, source_id: str) -> IndependentValue:
    value = state.node_values.get(source_id)
    if value is None:
        raise ExecutionError(
            f"node {node_id!r} references {source_id!r}, which has no scalar result",
            details={"node": node_id, "source": source_id},
        )
    return value


def _resolve_field_in(
    field: FieldRef,
    node_id: str,
    labels: Mapping[str, str],
    columns: Mapping[str, ColumnMeta],
) -> tuple[ColumnMeta, str]:
    column = columns.get(field.key)
    if column is None:
        raise ExecutionError(
            f"node {node_id!r} references field {field.key!r}, which is not in the scan rectangle",
            details={"node": node_id, "field": field.key},
        )
    if column.sheet != field.sheet:
        raise ExecutionError(
            f"field {field.key!r} declares sheet {field.sheet!r} but the scan uses "
            f"{column.sheet!r}",
            details={"node": node_id, "field": field.key},
        )
    label = labels.get(field.key)
    if label is None:  # pragma: no cover - labels mirror selected columns
        raise ExecutionError(
            f"field {field.key!r} has no column label",
            details={"node": node_id, "field": field.key},
        )
    return column, label


def _resolve_field(state: _State, field: FieldRef, node_id: str) -> tuple[ColumnMeta, str]:
    return _resolve_field_in(field, node_id, state.labels, state.columns)


def _lookup_frame(
    state: _State,
    node: LookupNode,
) -> tuple[pd.DataFrame, Mapping[str, str], Mapping[str, ColumnMeta]]:
    sheet = node.lookup_field.sheet
    if sheet.casefold() == state.scan_sheet.casefold():
        return state.frame, state.labels, state.columns
    secondary = state.sheet_frames.get(sheet)
    if secondary is None:  # pragma: no cover - validated plans preload the sheet
        raise ExecutionError(
            f"lookup node {node.id!r} references unloaded sheet {sheet!r}",
            details={"node": node.id, "sheet": sheet},
        )
    return secondary.frame, secondary.labels, secondary.columns


def _filter_mask(state: _State, node: FilterNode, frame: pd.DataFrame) -> pd.Series:
    if node.condition_tree is not None:
        return _group_mask(state, node.condition_tree, node.id, frame)
    result: pd.Series | None = None
    for condition in node.conditions:
        current = _condition_mask(state, condition, node.id, frame)
        if result is None:
            result = current
        elif node.combine is LogicalOperator.OR:
            result = result | current
        else:
            result = result & current
    if result is None:  # pragma: no cover - FilterNode requires one representation
        raise ExecutionError(
            f"filter node {node.id!r} has no conditions", details={"node": node.id}
        )
    return result


def _group_mask(
    state: _State,
    group: FilterGroup,
    node_id: str,
    frame: pd.DataFrame,
) -> pd.Series:
    result: pd.Series | None = None
    for child in group.conditions:
        current = (
            _condition_mask(state, child, node_id, frame)
            if isinstance(child, Condition)
            else _group_mask(state, child, node_id, frame)
        )
        if result is None:
            result = current
        elif group.operator is LogicalOperator.OR:
            result = result | current
        else:
            result = result & current
    if result is None:  # pragma: no cover - FilterGroup requires a child
        raise ExecutionError(f"empty filter group in node {node_id!r}", details={"node": node_id})
    return ~result if group.negated else result


def _condition_mask(
    state: _State,
    condition: Condition,
    node_id: str,
    frame: pd.DataFrame,
) -> pd.Series:
    column, label = _resolve_field(state, condition.field, node_id)
    _validate_text_criteria(condition, column)
    series = frame[label]

    if condition.reference_node is not None:
        reference = state.node_values.get(condition.reference_node)
        if reference is None:
            raise ExecutionError(
                f"condition in node {node_id!r} references {condition.reference_node!r}, "
                "which has no scalar result",
                details={"node": node_id, "reference": condition.reference_node},
            )
        if reference.error is not None:
            raise ExecutionError(
                f"condition in node {node_id!r} references errored aggregate "
                f"{condition.reference_node!r} ({reference.error})",
                details={"node": node_id, "reference": condition.reference_node},
            )
        if reference.is_nan or reference.value is None:
            raise ExecutionError(
                f"condition in node {node_id!r} references undefined aggregate "
                f"{condition.reference_node!r}",
                details={"node": node_id, "reference": condition.reference_node},
            )
        if isinstance(reference.value, bool) or not isinstance(reference.value, (int, float)):
            raise ExecutionError(
                f"aggregate reference {condition.reference_node!r} is not numeric",
                details={"node": node_id, "reference": condition.reference_node},
            )
        return _compare_numeric(state, condition, series, float(reference.value))

    if column.data_type is ColumnType.DATE:
        return _compare_dates(condition, _normalize_date_series(series))
    if column.data_type is ColumnType.NUMERIC:
        if isinstance(condition.value, (int, float)) and not isinstance(condition.value, bool):
            return _compare_numeric(state, condition, series, float(condition.value))
        if condition.operator in (ComparisonOperator.IN, ComparisonOperator.NOT_IN):
            numeric_values = [
                float(item)
                for item in condition.values
                if isinstance(item, (int, float)) and not isinstance(item, bool)
            ]
            if len(numeric_values) == len(condition.values):
                return _compare_numeric_set(state, condition, series, numeric_values)

    return _compare_literal(condition, series)


def _valid_numeric_mask(series: pd.Series) -> tuple[pd.Series, pd.Series]:
    numeric = pd.to_numeric(series, errors="coerce")
    valid = numeric.notna() & series.notna() & ~series.map(_is_excel_error)
    return valid, numeric.astype(float)


def _compare_numeric(
    state: _State,
    condition: Condition,
    series: pd.Series,
    value: float,
) -> pd.Series:
    valid, numeric = _valid_numeric_mask(series)
    non_error = ~series.map(_is_excel_error)
    operator = condition.operator
    if operator is ComparisonOperator.EQ:
        result = numeric == value
    elif operator is ComparisonOperator.NEQ:
        # Excel "<>x" is true for blank and non-numeric cells too.
        return (numeric != value) & non_error
    elif operator is ComparisonOperator.GT:
        result = numeric > value
    elif operator is ComparisonOperator.GTE:
        result = numeric >= value
    elif operator is ComparisonOperator.LT:
        result = numeric < value
    elif operator is ComparisonOperator.LTE:
        result = numeric <= value
    elif operator is ComparisonOperator.BETWEEN:
        upper = condition.upper_value
        if not isinstance(upper, (int, float)) or isinstance(upper, bool):
            raise ExecutionError(
                f"BETWEEN upper bound for {condition.field.key!r} is not numeric",
                details={"field": condition.field.key},
            )
        result = (numeric >= value) & (numeric <= float(upper))
    else:
        raise ExecutionError(
            f"operator {operator.value!r} is not valid for a numeric field",
            details={"field": condition.field.key, "operator": operator.value},
        )
    return result & valid


def _compare_numeric_set(
    state: _State,
    condition: Condition,
    series: pd.Series,
    values: list[float],
) -> pd.Series:
    valid, numeric = _valid_numeric_mask(series)
    non_error = ~series.map(_is_excel_error)
    matches = numeric.isin(values)
    if condition.operator is ComparisonOperator.NOT_IN:
        return non_error & ~matches
    return valid & matches


def _compare_dates(condition: Condition, series: pd.Series) -> pd.Series:
    non_error = ~series.map(_is_excel_error)
    valid = series.notna() & non_error
    if condition.operator in {
        ComparisonOperator.IN,
        ComparisonOperator.NOT_IN,
    }:
        values = [_parse_iso_date(str(item)) for item in condition.values]
        matches = series.isin(values)
        if condition.operator is ComparisonOperator.NOT_IN:
            return non_error & ~matches
        return valid & matches
    if condition.value is None:
        raise ExecutionError(
            f"date condition on {condition.field.key!r} has no value",
            details={"field": condition.field.key},
        )
    value = _parse_iso_date(str(condition.value))
    operator = condition.operator
    if operator is ComparisonOperator.EQ:
        result = series == value
    elif operator is ComparisonOperator.NEQ:
        return (series != value) & non_error
    elif operator is ComparisonOperator.GT:
        result = series > value
    elif operator is ComparisonOperator.GTE:
        result = series >= value
    elif operator is ComparisonOperator.LT:
        result = series < value
    elif operator is ComparisonOperator.LTE:
        result = series <= value
    elif operator is ComparisonOperator.BETWEEN:
        if condition.upper_value is None:
            raise ExecutionError(
                f"BETWEEN condition on {condition.field.key!r} has no upper bound",
                details={"field": condition.field.key},
            )
        upper = _parse_iso_date(str(condition.upper_value))
        result = (series >= value) & (series <= upper)
    else:  # pragma: no cover - planner never emits other operators for DATE
        raise ExecutionError(
            f"operator {operator.value!r} is not valid for a DATE field",
            details={"field": condition.field.key, "operator": operator.value},
        )
    return result & valid


def _compare_literal(condition: Condition, series: pd.Series) -> pd.Series:
    folded = _excel_text_series(series)
    non_error = ~series.map(_is_excel_error)
    valid = series.notna() & non_error
    operator = condition.operator
    if operator is ComparisonOperator.IN or operator is ComparisonOperator.NOT_IN:
        values = [_excel_text_key(item) for item in condition.values]
        matches = folded.isin(values)
        if operator is ComparisonOperator.NOT_IN:
            return non_error & ~matches
        return valid & matches
    if condition.operator is ComparisonOperator.CONTAINS:
        pattern = condition.value
        if not isinstance(pattern, str):
            raise ExecutionError(
                f"contains operator requires a string value, got {type(condition.value)}",
                details={"field": condition.field.key},
            )
        # Case-insensitive partial match using pandas str.contains
        matches = series.astype(str).str.contains(pattern, case=False, na=False)
        return valid & matches
    if condition.value is None:
        raise ExecutionError(
            f"condition on {condition.field.key!r} has no value",
            details={"field": condition.field.key},
        )
    value = _excel_text_key(condition.value)
    if operator is ComparisonOperator.EQ:
        result = folded == value
    elif operator is ComparisonOperator.NEQ:
        return (folded != value) & non_error
    elif operator is ComparisonOperator.BETWEEN:
        if condition.upper_value is None:
            raise ExecutionError(
                f"BETWEEN condition on {condition.field.key!r} has no upper bound",
                details={"field": condition.field.key},
            )
        upper = _excel_text_key(condition.upper_value)
        result = (folded >= value) & (folded <= upper)
    else:
        raise ExecutionError(
            f"operator {operator.value!r} cannot be evaluated for this field type",
            details={"field": condition.field.key, "operator": operator.value},
        )
    return result & valid


__all__ = ["EvaluationOutcome", "evaluate_plan", "evaluate_plan_from_path"]
