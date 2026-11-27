"""Safe workbook writing for Step 7 executions.

This module is the only Step 7 component that mutates workbook files. It never
reads natural language and never accepts a raw plan. Writes are driven by
already generated :class:`FormulaSpec` or :class:`ChartData` values and immutable
audit records. Static chart data and its helper worksheet are materialised here
and nowhere else.

The default policy copies the source workbook to ``<name>_assistant.xlsx``.
In-place policies require an explicit caller choice, create a timestamped
backup when configured, and replace the target with an atomic ``os.replace``.
"""

from __future__ import annotations

import hashlib
import os
import re
import shutil
import tempfile
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from zipfile import BadZipFile
from xml.etree.ElementTree import ParseError

from openpyxl import load_workbook
from openpyxl.chart import (
    AreaChart,
    BarChart,
    DoughnutChart,
    LineChart,
    PieChart,
    Reference,
)
from openpyxl.packaging.custom import StringProperty
from openpyxl.utils.exceptions import InvalidFileException
from openpyxl.workbook.properties import CalcProperties
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.formula import ArrayFormula

from excel_assistant.config import AppConfig
from excel_assistant.enums import WritePolicy
from excel_assistant.errors import (
    ConfigurationError,
    ExcelAssistantError,
    ExecutionError,
    PlanningError,
    StaleWorkbookError,
    WorkbookError,
    WorkbookLockedError,
    WorkbookStructureError,
)
from excel_assistant.planning.a1 import parse_a1_cell
from excel_assistant.schemas.execution import (
    AuditEntry,
    ChartData,
    FormulaSpec,
    IndependentValue,
    TableResult,
)
from excel_assistant.schemas.plan import ChartType
from excel_assistant.workbook.source import open_workbook_source

_CONTROL_CHARS = re.compile(r"[\x00-\x1f\x7f]")
_UNSAFE_TEXT_PREFIXES = ("=", "+", "-", "@")
_RESULTS_HEADERS = (
    "run_id",
    "timestamp",
    "query",
    "plan_id",
    "ast_hash",
    "source_path",
    "output_path",
    "write_policy",
    "formula",
    "independent_value",
    "warnings",
    "workbook_hash",
)

# A generated chart helper is identified by workbook provenance plus an in-sheet
# marker. Header equality alone is not sufficient: a real worksheet can share
# the same first row and must never be deleted as a helper.
_CHART_HELPER_PROPERTY = "excel_assistant_chart_helper"
_CHART_HELPER_MARKER_CELL = "ZZ1"
_CHART_HELPER_MARKER = "excel-assistant-chart-helper-v1"
_WRITER_CHART_TYPES = frozenset(
    {
        ChartType.BAR,
        ChartType.COLUMN,
        ChartType.LINE,
        ChartType.PIE,
        ChartType.DOUGHNUT,
        ChartType.AREA,
    }
)
_SINGLE_SERIES_WRITER_TYPES = frozenset({ChartType.PIE, ChartType.DOUGHNUT})
_CACHED_EXCEL_ERRORS = frozenset(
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


@dataclass(frozen=True)
class WriteOutcome:
    """What the safe writer actually did to disk."""

    output_path: Path
    write_policy: WritePolicy
    backup_path: Path | None
    formula_written: bool
    table_written: bool
    chart_written: bool
    warnings: tuple[str, ...]


def resolve_output_path(
    source_path: str | Path,
    config: AppConfig,
    *,
    policy: WritePolicy | None = None,
) -> Path:
    """Return the destination implied by ``policy`` without touching disk."""

    path = Path(source_path).expanduser().resolve()
    chosen = policy or config.write.default_policy
    if chosen is WritePolicy.COPY_ONLY:
        suffix = config.write.output_suffix
        if not suffix:
            raise ConfigurationError("write.output_suffix must not be empty")
        destination = path.with_name(f"{path.stem}{suffix}{path.suffix}")
        if destination == path:
            raise ExecutionError(
                "copy-only output path must differ from the source workbook",
                details={"source_path": str(path)},
            )
        return destination
    return path


def write_execution_result(
    source_path: str | Path,
    audit: AuditEntry,
    *,
    config: AppConfig,
    policy: WritePolicy | None = None,
    formula: FormulaSpec | None = None,
    value: IndependentValue | None = None,
    table: TableResult | None = None,
    chart: ChartData | None = None,
    output_path: str | Path | None = None,
    expected_workbook_hash: str | None = None,
    expected_workbook_id: str | None = None,
) -> WriteOutcome:
    """Write a formula, optional result table and audit row under a write policy.

    ``policy`` is an explicit caller override; otherwise the configured default
    is used. ``COPY_ONLY`` never modifies the source file. Both in-place
    policies replace the source through a temporary file and ``os.replace``.
    When expected workbook identity is supplied, it is checked on open and again
    immediately before replacement to reject stale or TOCTOU writes.
    """

    if chart is not None:
        _check_writer_chart(chart)
    with open_workbook_source(source_path) as source:
        resolved_source = source.path
        is_macro_enabled = source.is_macro_enabled
        _check_expected_identity(
            source.sha256,
            source.workbook_id,
            resolved_source,
            expected_workbook_hash,
            expected_workbook_id,
        )

    chosen = policy or config.write.default_policy
    if output_path is None:
        destination = resolve_output_path(resolved_source, config, policy=chosen)
    else:
        destination = Path(output_path).expanduser().resolve()
        if chosen is WritePolicy.COPY_ONLY and destination == resolved_source:
            raise ExecutionError(
                "copy-only output path must differ from the source workbook",
                details={"source_path": str(resolved_source)},
            )
        if chosen is not WritePolicy.COPY_ONLY and destination != resolved_source:
            raise ExecutionError(
                "an in-place policy cannot write to a different output path",
                details={
                    "source_path": str(resolved_source),
                    "output_path": str(destination),
                    "write_policy": chosen.value,
                },
            )

    if destination.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ExecutionError(
            "output workbooks must use .xlsx or .xlsm",
            details={"output_path": str(destination), "suffix": destination.suffix},
        )

    in_place = chosen is not WritePolicy.COPY_ONLY
    if in_place:
        _probe_writable(resolved_source)

    workbook = _load_writable_workbook(resolved_source, is_macro_enabled)
    _check_chart_sheet_name(workbook, chart, config)
    warnings: set[str] = set()
    temp_path: Path | None = None
    backup_path: Path | None = None
    try:
        _enable_full_recalculation(workbook)
        formula_written = _write_formula(workbook, formula, warnings)
        _write_results_sheet(
            workbook,
            audit=audit,
            config=config,
            value=value,
            output_path=destination,
            policy=chosen,
            warnings=warnings,
        )
        table_written = _write_table(workbook, table, config, warnings)
        chart_written = _write_chart(workbook, chart, config, warnings)

        destination.parent.mkdir(parents=True, exist_ok=True)
        temp_path = _make_temp_path(destination)
        _save_workbook(workbook, temp_path)

        if expected_workbook_hash or expected_workbook_id:
            current_hash = _file_sha256(resolved_source)
            _check_expected_identity(
                current_hash,
                f"wb_{current_hash[:32]}",
                resolved_source,
                expected_workbook_hash,
                expected_workbook_id,
            )

        if chosen is WritePolicy.IN_PLACE_WITH_BACKUP:
            if not config.write.create_backup_in_place:
                raise ConfigurationError(
                    "in-place writes require write.create_backup_in_place=true"
                )
            backup_path = _create_backup(resolved_source)
        try:
            _atomic_replace(temp_path, destination)
        except ExcelAssistantError:
            # os.replace() is atomic: a failure leaves the source untouched, so
            # the backup just created has no recovery role. Sweep it instead of
            # leaving an un-swept artefact behind.
            if backup_path is not None:
                try:
                    backup_path.unlink(missing_ok=True)
                except OSError:
                    pass
                backup_path = None
            raise
        temp_path = None

        combined = tuple(dict.fromkeys((*audit.warnings, *sorted(warnings))))
        return WriteOutcome(
            output_path=destination,
            write_policy=chosen,
            backup_path=backup_path,
            formula_written=formula_written,
            table_written=table_written,
            chart_written=chart_written,
            warnings=combined,
        )
    finally:
        workbook.close()
        if temp_path is not None:
            try:
                temp_path.unlink(missing_ok=True)
            except OSError:
                pass


def _check_expected_identity(
    current_hash: str,
    current_id: str,
    path: Path,
    expected_hash: str | None,
    expected_id: str | None,
) -> None:
    mismatches: dict[str, object] = {}
    if expected_hash and current_hash != expected_hash:
        mismatches["workbook_hash"] = {
            "expected": expected_hash,
            "actual": current_hash,
        }
    if expected_id and current_id != expected_id:
        mismatches["workbook_id"] = {"expected": expected_id, "actual": current_id}
    if mismatches:
        raise StaleWorkbookError(
            f"Workbook changed before writing: {path}",
            details={"path": str(path), "mismatches": mismatches},
        )


def _file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _probe_writable(path: Path) -> None:
    try:
        with path.open("r+b"):
            pass
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked or not writable: {path}",
            details={"path": str(path)},
        ) from exc
    except OSError as exc:
        raise WorkbookError(
            f"Workbook could not be opened for writing: {path}",
            details={"path": str(path), "reason": str(exc)},
        ) from exc


def _load_writable_workbook(path: Path, is_macro_enabled: bool) -> Workbook:
    try:
        return load_workbook(
            filename=path,
            read_only=False,
            data_only=False,
            keep_vba=is_macro_enabled,
            keep_links=False,
        )
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked or not writable: {path}",
            details={"path": str(path)},
        ) from exc
    except (InvalidFileException, BadZipFile, KeyError, ValueError, ParseError) as exc:
        raise WorkbookError(
            f"Workbook could not be loaded for writing: {path}",
            details={"path": str(path), "reason": type(exc).__name__},
        ) from exc
    except OSError as exc:
        raise WorkbookError(
            f"Workbook could not be opened for writing: {path}",
            details={"path": str(path), "reason": str(exc)},
        ) from exc


def _enable_full_recalculation(workbook: Workbook) -> None:
    if workbook.calculation is None:
        workbook.calculation = CalcProperties(fullCalcOnLoad=True)
    else:
        workbook.calculation.fullCalcOnLoad = True


def _write_formula(
    workbook: Workbook,
    formula: FormulaSpec | None,
    warnings: set[str],
) -> bool:
    if formula is None:
        return False
    if formula.target_cell is None:
        warnings.add("formula-not-written-without-target")
        return False
    try:
        target = parse_a1_cell(formula.target_cell, node_id="formula-target")
    except PlanningError as exc:
        raise ExecutionError(
            "generated formula has an invalid A1 target",
            details={"target_cell": formula.target_cell, "reason": exc.message},
        ) from exc
    if formula.target_sheet not in workbook.sheetnames:
        raise WorkbookStructureError(
            f"formula target sheet {formula.target_sheet!r} does not exist",
            details={
                "sheet": formula.target_sheet,
                "available_sheets": tuple(workbook.sheetnames),
            },
        )
    worksheet = workbook[formula.target_sheet]
    if not formula.formula.startswith("="):
        raise ExecutionError(
            "generated formula does not start with '='",
            details={"formula": formula.formula},
        )
    if formula.requires_legacy_array_entry:
        # Legacy Excel needs the CSE marker to array-evaluate nested IFERROR
        # masks. Keep the generated formula text unchanged; only the storage
        # form differs. ArrayFormula.text retains the leading '='.
        worksheet[target] = ArrayFormula(ref=target, text=formula.formula)
    else:
        worksheet[target] = formula.formula
    return True


def _write_results_sheet(
    workbook: Workbook,
    *,
    audit: AuditEntry,
    config: AppConfig,
    value: IndependentValue | None,
    output_path: Path,
    policy: WritePolicy,
    warnings: set[str],
) -> None:
    name = config.write.results_sheet_name
    worksheet = workbook[name] if name in workbook.sheetnames else workbook.create_sheet(name)
    if _sheet_is_empty(worksheet, len(_RESULTS_HEADERS)):
        for column, header in enumerate(_RESULTS_HEADERS, start=1):
            _write_text(worksheet.cell(row=1, column=column), header, warnings)
        row_index = 2
    else:
        row_index = worksheet.max_row + 1
        # Results sheets written before workbook_hash was added have a legacy
        # 11-column header. Fill in any missing headers without moving the old
        # columns or existing rows.
        for column, header in enumerate(_RESULTS_HEADERS, start=1):
            if worksheet.cell(row=1, column=column).value is None:
                _write_text(worksheet.cell(row=1, column=column), header, warnings)

    combined_warnings = tuple(dict.fromkeys((*audit.warnings, *sorted(warnings))))
    row: tuple[Any, ...] = (
        audit.run_id,
        audit.timestamp.isoformat(),
        audit.query,
        audit.plan_id,
        audit.ast_hash,
        audit.source_path,
        str(output_path),
        policy.value,
        audit.formula or "",
        _serialize_value(value),
        "|".join(combined_warnings),
        audit.workbook_hash or "",
    )
    for column, item in enumerate(row, start=1):
        _write_scalar(worksheet.cell(row=row_index, column=column), item, warnings)


def _write_table(
    workbook: Workbook,
    table: TableResult | None,
    config: AppConfig,
    warnings: set[str],
) -> bool:
    """Materialise an emitted table in its own deterministic worksheet."""

    if table is None:
        return False
    name = config.write.table_sheet_name
    if not name:
        raise ExecutionError("write.table_sheet_name must not be empty")
    if name in workbook.sheetnames:
        del workbook[name]
        warnings.add("table-sheet-replaced")
    worksheet = workbook.create_sheet(name)
    for column, header in enumerate(table.columns, start=1):
        _write_text(worksheet.cell(row=1, column=column), header, warnings)
    for row_index, row in enumerate(table.rows, start=2):
        for column, item in enumerate(row, start=1):
            _write_scalar(worksheet.cell(row=row_index, column=column), item, warnings)
    return True


def _chart_helper_provenance(sheet_name: str) -> str:
    """Stable workbook-property value identifying one generated helper sheet."""

    return f"v1|{sheet_name.strip().casefold()}"


def _custom_property(workbook: Workbook, name: str) -> Any | None:
    return next(
        (item for item in workbook.custom_doc_props.props if item.name == name),
        None,
    )


def _is_generated_chart_helper(
    workbook: Workbook,
    existing_name: str,
    expected_header: tuple[str, ...],
) -> bool:
    """Require provenance, in-sheet marker and header agreement before deletion."""

    provenance = _custom_property(workbook, _CHART_HELPER_PROPERTY)
    if provenance is None or provenance.value != _chart_helper_provenance(existing_name):
        return False
    existing = workbook[existing_name]
    if existing[_CHART_HELPER_MARKER_CELL].value != _CHART_HELPER_MARKER:
        return False
    actual = tuple(
        existing.cell(row=1, column=index).value
        for index in range(1, len(expected_header) + 1)
    )
    return actual == expected_header


def _set_chart_helper_provenance(workbook: Workbook, sheet_name: str) -> None:
    value = _chart_helper_provenance(sheet_name)
    provenance = _custom_property(workbook, _CHART_HELPER_PROPERTY)
    if provenance is None:
        workbook.custom_doc_props.append(
            StringProperty(name=_CHART_HELPER_PROPERTY, value=value)
        )
    else:
        provenance.value = value


def _check_chart_sheet_name(
    workbook: Workbook,
    chart: ChartData | None,
    config: AppConfig,
) -> None:
    """Reject unsafe chart helper-sheet names before any workbook mutation.

    The configured chart sheet must not reuse the results or table helper
    sheet. An existing worksheet with that name is replaceable only when it is
    proven to be a generated chart helper: workbook provenance, the in-sheet
    marker and the exact header row must all agree. A genuine worksheet is
    refused without deletion even if its header matches the helper header.
    """

    if chart is None:
        return
    name = config.write.chart_sheet_name
    reserved = {
        config.write.results_sheet_name.strip().casefold(),
        config.write.table_sheet_name.strip().casefold(),
    }
    if name.strip().casefold() in reserved:
        raise ConfigurationError(
            "write.chart_sheet_name must differ from the results and table sheet names",
            details={
                "chart_sheet_name": name,
                "results_sheet_name": config.write.results_sheet_name,
                "table_sheet_name": config.write.table_sheet_name,
            },
        )

    expected = (chart.category_header, *chart.value_headers)
    for existing_name in workbook.sheetnames:
        if existing_name.strip().casefold() != name.strip().casefold():
            continue
        existing = workbook[existing_name]
        actual = tuple(
            existing.cell(row=1, column=index).value
            for index in range(1, len(expected) + 1)
        )
        if not _is_generated_chart_helper(workbook, existing_name, expected):
            raise ConfigurationError(
                f"chart helper sheet name {name!r} collides with an existing worksheet",
                details={
                    "chart_sheet_name": name,
                    "existing_sheet": existing_name,
                    "expected_header": list(expected),
                    "actual_header": list(actual),
                    "generated_helper": False,
                },
            )
        return


def _check_writer_chart(chart: ChartData) -> None:
    """Enforce writer-side chart vocabulary and series shape independently."""

    if chart.chart_type not in _WRITER_CHART_TYPES:
        raise ExecutionError(
            f"writer does not support {chart.chart_type.value} charts",
            details={"chart_type": chart.chart_type.value, "node_id": chart.node_id},
        )
    if not chart.series:
        raise ExecutionError(
            "chart has no value series to write",
            details={"node_id": chart.node_id},
        )
    if len(chart.series) != len(chart.value_headers):
        raise ExecutionError(
            "chart value headers and series must have equal length",
            details={
                "node_id": chart.node_id,
                "value_headers": len(chart.value_headers),
                "series": len(chart.series),
            },
        )
    for category in chart.categories:
        if (
            isinstance(category, str)
            and category.strip().upper() in _CACHED_EXCEL_ERRORS
        ):
            raise ExecutionError(
                f"chart category contains a cached Excel error: {category}",
                details={"node_id": chart.node_id, "category": category},
            )
    for series in chart.series:
        for value in series.values:
            if (
                isinstance(value, str)
                and value.strip().upper() in _CACHED_EXCEL_ERRORS
            ):
                raise ExecutionError(
                    f"chart value contains a cached Excel error: {value}",
                    details={
                        "node_id": chart.node_id,
                        "series": series.name,
                        "value": value,
                    },
                )
    if (
        chart.chart_type in _SINGLE_SERIES_WRITER_TYPES
        and len(chart.series) != 1
    ):
        raise ExecutionError(
            f"{chart.chart_type.value} charts require exactly one value series",
            details={
                "node_id": chart.node_id,
                "chart_type": chart.chart_type.value,
                "series": len(chart.series),
            },
        )


def _make_chart_object(chart: ChartData, data: Reference, categories: Reference) -> Any:
    """Create the actual Excel chart class for one evaluated chart payload."""

    if chart.chart_type is ChartType.LINE:
        chart_object: Any = LineChart()
    elif chart.chart_type is ChartType.PIE:
        chart_object = PieChart()
    elif chart.chart_type is ChartType.DOUGHNUT:
        chart_object = DoughnutChart()
    elif chart.chart_type is ChartType.AREA:
        chart_object = AreaChart()
    else:
        bar = BarChart()
        bar.type = "col" if chart.chart_type is ChartType.COLUMN else "bar"
        chart_object = bar
    chart_object.add_data(data, titles_from_data=True)
    chart_object.set_categories(categories)
    chart_object.title = chart.title
    if chart.chart_type not in _SINGLE_SERIES_WRITER_TYPES:
        chart_object.x_axis.title = chart.category_header
        chart_object.y_axis.title = " / ".join(chart.value_headers)
    return chart_object


def _write_chart(
    workbook: Workbook,
    chart: ChartData | None,
    config: AppConfig,
    warnings: set[str],
) -> bool:
    """Materialise chart data and one real chart object in a helper sheet."""

    if chart is None:
        return False
    _check_writer_chart(chart)
    name = config.write.chart_sheet_name
    if not name:
        raise ExecutionError("write.chart_sheet_name must not be empty")
    matching = next(
        (
            item
            for item in workbook.sheetnames
            if item.strip().casefold() == name.strip().casefold()
        ),
        None,
    )
    if matching is not None:
        del workbook[matching]
        warnings.add("chart-sheet-replaced")
    worksheet = workbook.create_sheet(name)

    headers = (chart.category_header, *chart.value_headers)
    for column, header in enumerate(headers, start=1):
        _write_text(worksheet.cell(row=1, column=column), header, warnings)
    _write_text(worksheet[_CHART_HELPER_MARKER_CELL], _CHART_HELPER_MARKER, warnings)
    _set_chart_helper_provenance(workbook, name)
    for row_index, category in enumerate(chart.categories, start=2):
        _write_scalar(worksheet.cell(row=row_index, column=1), category, warnings)
        for column, series in enumerate(chart.series, start=2):
            _write_scalar(
                worksheet.cell(row=row_index, column=column),
                series.values[row_index - 2],
                warnings,
            )

    last_row = len(chart.categories) + 1
    last_column = len(chart.value_headers) + 1
    data = Reference(
        worksheet,
        min_col=2,
        max_col=last_column,
        min_row=1,
        max_row=last_row,
    )
    categories = Reference(worksheet, min_col=1, min_row=2, max_row=last_row)
    chart_object = _make_chart_object(chart, data, categories)
    anchor = parse_a1_cell(
        config.write.chart_anchor_cell, node_id=chart.node_id
    )
    worksheet.add_chart(chart_object, anchor)
    return True


def _sheet_is_empty(worksheet: Any, width: int) -> bool:
    if worksheet.max_row > 1:
        return False
    return all(worksheet.cell(row=1, column=index).value is None for index in range(1, width + 1))


def _write_scalar(cell: Any, value: Any, warnings: set[str]) -> None:
    if value is None:
        cell.value = None
    elif isinstance(value, str):
        _write_text(cell, value, warnings)
    else:
        cell.value = value


def _write_text(cell: Any, value: str, warnings: set[str]) -> None:
    cleaned = _CONTROL_CHARS.sub("", value)
    if cleaned != value:
        warnings.add("control-characters-removed")
    cell.value = cleaned
    if cleaned.startswith(_UNSAFE_TEXT_PREFIXES):
        cell.data_type = "s"
        warnings.add("text-prefix-escaped")


def _serialize_value(value: IndependentValue | None) -> str:
    if value is None:
        return ""
    if value.error is not None:
        return value.error
    if value.is_nan:
        return "NaN"
    return str(value.value)


def _make_temp_path(destination: Path) -> Path:
    try:
        descriptor, name = tempfile.mkstemp(
            prefix=f".{destination.stem}-",
            suffix=destination.suffix,
            dir=destination.parent,
        )
    except OSError as exc:
        raise ExecutionError(
            f"Could not create a temporary workbook next to {destination}",
            details={"destination": str(destination), "reason": str(exc)},
        ) from exc
    os.close(descriptor)
    return Path(name)


def _save_workbook(workbook: Workbook, destination: Path) -> None:
    try:
        workbook.save(destination)
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked or not writable: {destination}",
            details={"path": str(destination)},
        ) from exc
    except (OSError, ValueError, InvalidFileException, BadZipFile) as exc:
        raise ExecutionError(
            "The output workbook could not be saved",
            details={"path": str(destination), "reason": type(exc).__name__},
        ) from exc


def _atomic_replace(source: Path, destination: Path) -> None:
    try:
        os.replace(source, destination)
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked and cannot be replaced: {destination}",
            details={"path": str(destination)},
        ) from exc
    except OSError as exc:
        raise ExecutionError(
            f"The output workbook could not be atomically replaced: {destination}",
            details={
                "source": str(source),
                "destination": str(destination),
                "reason": str(exc),
            },
        ) from exc


def _create_backup(source: Path) -> Path:
    timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
    candidate = source.with_name(f"{source.stem}{source.suffix}.{timestamp}.bak")
    counter = 1
    while candidate.exists():
        candidate = source.with_name(
            f"{source.stem}{source.suffix}.{timestamp}-{counter}.bak"
        )
        counter += 1
    try:
        shutil.copy2(source, candidate)
    except PermissionError as exc:
        raise WorkbookLockedError(
            f"Workbook is locked and cannot be backed up: {source}",
            details={"path": str(source), "backup_path": str(candidate)},
        ) from exc
    except OSError as exc:
        raise ExecutionError(
            "The source workbook could not be backed up",
            details={
                "source": str(source),
                "backup_path": str(candidate),
                "reason": str(exc),
            },
        ) from exc
    return candidate


__all__ = [
    "WriteOutcome",
    "resolve_output_path",
    "write_execution_result",
]
