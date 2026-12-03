"""Workbook schema extraction.

The extractor is deliberately conservative. It records what the worksheet
actually contains and emits structured warnings when the structure cannot be
interpreted reliably; it never guesses a header, a data type or a missing
value.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal
from math import isfinite
from typing import Final

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from excel_assistant.config import AppConfig
from excel_assistant.enums import Severity
from excel_assistant.errors import WorkbookStructureError
from excel_assistant.schemas.workbook import (
    ColumnMeta,
    ColumnType,
    HeaderConfig,
    ScalarSample,
    SchemaWarning,
    SheetMeta,
    WorkbookSchema,
)
from excel_assistant.workbook.headers import (
    HeaderResolution,
    assemble_header_path,
    header_texts,
    resolve_header_cells,
)
from excel_assistant.workbook.source import WorkbookSource, open_workbook_source

DEFAULT_SAMPLE_LIMIT: Final[int] = 5
_MAX_SAMPLE_CHARS: Final[int] = 300
_WARNING_COLUMN_PREVIEW: Final[int] = 8
_WARNING_ROW_PREVIEW: Final[int] = 8
_EXCEL_ERROR_VALUES: Final[frozenset[str]] = frozenset(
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


@dataclass
class _ColumnObservation:
    types: set[ColumnType] = field(default_factory=set)
    # Excel error strings remain observable in ``types`` and ``samples`` but
    # are not type evidence. Other UNKNOWN values remain evidence so they still
    # block concrete inference.
    evidence_types: set[ColumnType] = field(default_factory=set)
    samples: list[ScalarSample] = field(default_factory=list)
    value_count: int = 0
    uncached_formula_count: int = 0
    error_value_count: int = 0


@dataclass(frozen=True)
class _DataScan:
    observations: dict[int, _ColumnObservation]
    row_has_value: bytearray
    col_has_value: bytearray
    last_data_row: int
    uncached_formula_count: int
    uncached_formula_columns: frozenset[int]


def _is_meaningful(value: object) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return bool(value.strip())
    return True


def _is_excel_error(value: object) -> bool:
    return isinstance(value, str) and value.strip().upper() in _EXCEL_ERROR_VALUES


def _classify_value(value: object) -> ColumnType:
    if isinstance(value, bool):
        return ColumnType.BOOLEAN
    if isinstance(value, (datetime, date, time)):
        return ColumnType.DATE
    if isinstance(value, (int, float, Decimal)):
        return ColumnType.NUMERIC
    if isinstance(value, str):
        return ColumnType.UNKNOWN if _is_excel_error(value) else ColumnType.TEXT
    return ColumnType.UNKNOWN


def _to_sample(value: object) -> ScalarSample:
    if isinstance(value, bool):
        return value
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")[:_MAX_SAMPLE_CHARS]
    if isinstance(value, (date, time)):
        return value.isoformat()[:_MAX_SAMPLE_CHARS]
    if isinstance(value, Decimal):
        value = float(value)
    if isinstance(value, float):
        if not isfinite(value):
            return str(value)
        return value
    if isinstance(value, int):
        return value
    if isinstance(value, str):
        if len(value) <= _MAX_SAMPLE_CHARS:
            return value
        return value[: _MAX_SAMPLE_CHARS - 3] + "..."
    return str(value)[:_MAX_SAMPLE_CHARS]


def _scan_data(
    worksheet: Worksheet,
    value_worksheet: Worksheet,
    *,
    data_start: int,
    max_row: int,
    max_column: int,
    sample_limit: int,
) -> _DataScan:
    row_has_value = bytearray(max(max_row, 1) + 1)
    col_has_value = bytearray(max(max_column, 1) + 1)
    observations: dict[int, _ColumnObservation] = {}
    uncached_formula_count = 0
    uncached_formula_columns: set[int] = set()
    last_data_row = data_start - 1

    if data_start <= max_row:
        for row_cells in worksheet.iter_rows(
            min_row=data_start,
            max_row=max_row,
            min_col=1,
            max_col=max_column,
        ):
            row_nonempty = False
            row_index = row_cells[0].row
            for cell in row_cells:
                column = cell.column
                is_formula = cell.data_type == "f"

                if is_formula:
                    observation = observations.get(column)
                    if observation is None:
                        observation = _ColumnObservation()
                        observations[column] = observation
                    cached = value_worksheet.cell(
                        row=cell.row, column=column
                    ).value
                    if cached is None or not _is_meaningful(cached):
                        observation.uncached_formula_count += 1
                        observation.value_count += 1
                        observation.types.add(ColumnType.UNKNOWN)
                        uncached_formula_count += 1
                        uncached_formula_columns.add(column)
                    else:
                        observation.value_count += 1
                        classified = _classify_value(cached)
                        observation.types.add(classified)
                        if classified is not ColumnType.UNKNOWN or not _is_excel_error(
                            cached
                        ):
                            observation.evidence_types.add(classified)
                        if _is_excel_error(cached):
                            observation.error_value_count += 1
                        if len(observation.samples) < sample_limit:
                            observation.samples.append(_to_sample(cached))
                else:
                    if not _is_meaningful(cell.value):
                        continue
                    observation = observations.get(column)
                    if observation is None:
                        observation = _ColumnObservation()
                        observations[column] = observation
                    observation.value_count += 1
                    classified = _classify_value(cell.value)
                    observation.types.add(classified)
                    if classified is not ColumnType.UNKNOWN or not _is_excel_error(
                        cell.value
                    ):
                        observation.evidence_types.add(classified)
                    if _is_excel_error(cell.value):
                        observation.error_value_count += 1
                    if len(observation.samples) < sample_limit:
                        observation.samples.append(_to_sample(cell.value))

                row_nonempty = True
                col_has_value[column] = 1

            if row_nonempty:
                row_has_value[row_index] = 1
                last_data_row = row_index

    # Remove observations for columns that ended up entirely blank. A formula
    # cell always counts as structural content, even without a cached value.
    observations = {
        column: observation
        for column, observation in observations.items()
        if observation.value_count > 0
    }
    return _DataScan(
        observations=observations,
        row_has_value=row_has_value,
        col_has_value=col_has_value,
        last_data_row=last_data_row,
        uncached_formula_count=uncached_formula_count,
        uncached_formula_columns=frozenset(uncached_formula_columns),
    )


def _has_values_before(
    worksheet: Worksheet,
    *,
    before_row: int,
    max_row: int,
    max_column: int,
) -> bool:
    stop_row = min(before_row - 1, max_row)
    if stop_row < 1:
        return False
    for row_cells in worksheet.iter_rows(
        min_row=1,
        max_row=stop_row,
        min_col=1,
        max_col=max_column,
    ):
        for cell in row_cells:
            if _is_meaningful(cell.value):
                return True
    return False


def _preview_numbers(values: list[int], *, as_letters: bool = False) -> str:
    rendered = [
        get_column_letter(value) if as_letters else str(value)
        for value in values[:_WARNING_COLUMN_PREVIEW if as_letters else _WARNING_ROW_PREVIEW]
    ]
    if len(values) > len(rendered):
        rendered.append("...")
    return ", ".join(rendered)


def _infer_column_type(observation: _ColumnObservation | None) -> ColumnType:
    if observation is None or observation.value_count == 0:
        return ColumnType.EMPTY
    # An uncached formula has no known type; keep the prior conservative result
    # even when other cells in the column do provide evidence.
    if observation.uncached_formula_count:
        return ColumnType.UNKNOWN
    # Excel error values remain UNKNOWN observations but are not evidence. Other
    # unclassifiable values remain evidence and still block concrete inference.
    # A single concrete type from reliable values is enough to describe the
    # column; the error cells are still reported and evaluated as errors. With
    # zero or multiple evidence types, do not guess.
    if len(observation.evidence_types) == 1:
        return next(iter(observation.evidence_types))
    return ColumnType.UNKNOWN


def _sort_warnings(warnings: list[SchemaWarning]) -> tuple[SchemaWarning, ...]:
    return tuple(
        sorted(
            warnings,
            key=lambda warning: (
                warning.code,
                warning.column or "",
                warning.message,
            ),
        )
    )


def extract_sheet_schema(
    worksheet: Worksheet,
    value_worksheet: Worksheet,
    *,
    name: str,
    index: int,
    header_config: HeaderConfig,
    sample_limit: int = DEFAULT_SAMPLE_LIMIT,
) -> SheetMeta:
    """Extract one worksheet's addressable columns and reliability diagnostics."""

    warnings: list[SchemaWarning] = []
    max_row = max(worksheet.max_row or 1, 1)
    max_column = max(worksheet.max_column or 1, 1)
    header_start = header_config.start_row
    header_end = header_start + header_config.row_count - 1
    data_start = header_end + 1

    header_resolution: HeaderResolution = resolve_header_cells(
        worksheet,
        value_worksheet,
        sheet_name=name,
        start_row=header_start,
        row_count=header_config.row_count,
        max_row=max_row,
        max_column=max_column,
        fill_forward_merged=header_config.fill_forward_merged,
    )
    warnings.extend(header_resolution.warnings)

    header_columns = sorted(
        {
            column
            for (row, column), cell in header_resolution.cells.items()
            if cell.value and row in header_resolution.rows
        }
    )
    preamble_has_values = _has_values_before(
        worksheet,
        before_row=header_start,
        max_row=max_row,
        max_column=max_column,
    )
    data_scan = _scan_data(
        worksheet,
        value_worksheet,
        data_start=data_start,
        max_row=max_row,
        max_column=max_column,
        sample_limit=sample_limit,
    )
    data_columns = [
        column for column in range(1, max_column + 1) if data_scan.col_has_value[column]
    ]
    used_columns = sorted(set(header_columns) | set(data_columns))
    any_values = bool(used_columns) or preamble_has_values

    if worksheet.sheet_state != "visible":
        warnings.append(
            SchemaWarning(
                code="hidden-sheet",
                message=(
                    f"Worksheet '{name}' is {worksheet.sheet_state}; it is "
                    "included in the schema but is not visible in Excel."
                ),
                severity=Severity.INFO,
                sheet=name,
            )
        )

    if not any_values:
        warnings.append(
            SchemaWarning(
                code="empty-sheet",
                message=f"Worksheet '{name}' contains no header or data values.",
                severity=Severity.INFO,
                sheet=name,
            )
        )
        return SheetMeta(
            name=name,
            index=index,
            header_config=header_config,
            columns=(),
            row_count=0,
            column_count=0,
            warnings=_sort_warnings(warnings),
            is_reliable=True,
        )

    if header_end > max_row:
        warnings.append(
            SchemaWarning(
                code="header-range-outside-sheet",
                message=(
                    f"Configured header rows {header_start}-{header_end} extend "
                    f"beyond the worksheet's used range (last row {max_row})."
                ),
                severity=Severity.ERROR,
                sheet=name,
            )
        )

    if preamble_has_values:
        warnings.append(
            SchemaWarning(
                code="data-above-header",
                message=(
                    f"Rows before the configured header row {header_start} "
                    "contain values; they are treated as preamble and excluded "
                    "from the table."
                ),
                severity=Severity.INFO,
                sheet=name,
            )
        )

    if not used_columns:
        warnings.append(
            SchemaWarning(
                code="no-tabular-data",
                message=(
                    f"No header or data cells were found in the configured "
                    f"table region of worksheet '{name}'."
                ),
                severity=Severity.WARNING,
                sheet=name,
            )
        )

    if used_columns and not header_columns:
        warnings.append(
            SchemaWarning(
                code="no-header-detected",
                message=(
                    "Data was found but none of the configured header rows "
                    "contain header text; the sheet cannot be reliably "
                    "interpreted."
                ),
                severity=Severity.ERROR,
                sheet=name,
            )
        )

    if used_columns:
        used_set = set(used_columns)
        first_used, last_used = used_columns[0], used_columns[-1]
        blank_columns = [
            column
            for column in range(first_used, last_used + 1)
            if column not in used_set
        ]
        if blank_columns:
            warnings.append(
                SchemaWarning(
                    code="blank-columns-skipped",
                    message=(
                        f"{len(blank_columns)} blank column(s) inside the used "
                        f"range were skipped ({_preview_numbers(blank_columns, as_letters=True)})."
                    ),
                    severity=Severity.INFO,
                    sheet=name,
                )
            )

    last_data_row = data_scan.last_data_row
    row_count = (
        last_data_row - data_start + 1
        if last_data_row >= data_start
        else 0
    )
    if row_count > 0:
        blank_rows = [
            row
            for row in range(data_start, last_data_row + 1)
            if not data_scan.row_has_value[row]
        ]
        if blank_rows:
            warnings.append(
                SchemaWarning(
                    code="blank-data-rows",
                    message=(
                        f"{len(blank_rows)} blank data row(s) inside the used "
                        f"range (rows {_preview_numbers(blank_rows)})."
                    ),
                    severity=Severity.INFO,
                    sheet=name,
                )
            )

    columns: list[ColumnMeta] = []
    for column in used_columns:
        path = assemble_header_path(
            header_resolution.column_values(column),
            header_config.mode,
            fill_forward_flags=header_resolution.column_fill_forward_flags(column),
        )
        original, normalized = header_texts(path)
        observation = data_scan.observations.get(column)
        data_type = _infer_column_type(observation)
        letter = get_column_letter(column)
        is_empty_header = not path

        if used_columns and header_columns and is_empty_header:
            warnings.append(
                SchemaWarning(
                    code="empty-header",
                    message=(
                        f"Column {letter} contains data but has no header text; "
                        "it is addressable by column letter only."
                    ),
                    severity=Severity.WARNING,
                    sheet=name,
                    column=letter,
                )
            )
        if data_type is ColumnType.EMPTY and not is_empty_header:
            warnings.append(
                SchemaWarning(
                    code="empty-column",
                    message=f"Column {letter} has a header but no data values.",
                    severity=Severity.INFO,
                    sheet=name,
                    column=letter,
                )
            )

        if observation is not None and data_type is ColumnType.UNKNOWN:
            concrete = observation.types - {ColumnType.UNKNOWN}
            if len(concrete) > 1:
                type_text = ", ".join(sorted(item.value for item in concrete))
                warnings.append(
                    SchemaWarning(
                        code="mixed-data-types",
                        message=(
                            f"Column {letter} mixes {type_text} values; no "
                            "single data type was inferred."
                        ),
                        severity=Severity.WARNING,
                        sheet=name,
                        column=letter,
                    )
                )
            elif (
                not concrete
                and observation.uncached_formula_count == 0
                and observation.error_value_count == 0
            ):
                warnings.append(
                    SchemaWarning(
                        code="unknown-data-type",
                        message=(
                            f"Column {letter} contains values whose data type "
                            "could not be classified."
                        ),
                        severity=Severity.WARNING,
                        sheet=name,
                        column=letter,
                    )
                )

        columns.append(
            ColumnMeta(
                key=f"{name}!{letter}",
                sheet=name,
                column_letter=letter,
                index=column - 1,
                header_path=path,
                header_original=original,
                header_normalized=normalized,
                data_type=data_type,
                is_merged=header_resolution.is_merged(column),
                is_empty_header=is_empty_header,
                fill_forward_applied=header_resolution.fill_forward_applied(column),
                samples=(
                    tuple(observation.samples) if observation is not None else ()
                ),
            )
        )

    duplicate_groups: dict[str, list[str]] = {}
    for column_meta in columns:
        if column_meta.header_normalized:
            duplicate_groups.setdefault(column_meta.header_normalized, []).append(
                column_meta.column_letter
            )
    for normalized, letters in sorted(duplicate_groups.items()):
        if len(letters) > 1:
            warnings.append(
                SchemaWarning(
                    code="duplicate-header",
                    message=(
                        f"{len(letters)} columns share the normalized header "
                        f"'{normalized}' ({', '.join(letters)}); resolution will "
                        "require clarification."
                    ),
                    severity=Severity.WARNING,
                    sheet=name,
                )
            )

    error_columns = sorted(
        column
        for column, observation in data_scan.observations.items()
        if observation.error_value_count
    )
    if error_columns:
        error_cells = sum(
            data_scan.observations[column].error_value_count
            for column in error_columns
        )
        warnings.append(
            SchemaWarning(
                code="excel-error-values",
                message=(
                    f"{error_cells} cell(s) contain Excel error values in columns "
                    f"{_preview_numbers(error_columns, as_letters=True)}; they are "
                    "excluded from type inference and preserved as errors, never "
                    "as text or zero."
                ),
                severity=Severity.WARNING,
                sheet=name,
            )
        )

    if data_scan.uncached_formula_count:
        affected = sorted(data_scan.uncached_formula_columns)
        warnings.append(
            SchemaWarning(
                code="uncached-formula-values",
                message=(
                    f"{data_scan.uncached_formula_count} formula cell(s) have no "
                    "cached value, so their type and value are unknown (columns "
                    f"{_preview_numbers(affected, as_letters=True)}). Re-save the "
                    "workbook in Excel to populate cached values."
                ),
                severity=Severity.WARNING,
                sheet=name,
            )
        )
    if header_resolution.uncached_formula_cells():
        warnings.append(
            SchemaWarning(
                code="uncached-header-formula",
                message=(
                    "One or more header cells are formulas with no cached value; "
                    "they were treated as empty headers."
                ),
                severity=Severity.WARNING,
                sheet=name,
            )
        )

    is_reliable = not any(
        warning.severity is Severity.ERROR for warning in warnings
    )
    return SheetMeta(
        name=name,
        index=index,
        header_config=header_config,
        columns=tuple(columns),
        row_count=row_count,
        column_count=len(columns),
        warnings=_sort_warnings(warnings),
        is_reliable=is_reliable,
    )


def extract_workbook_schema(
    source: WorkbookSource,
    *,
    header_config: HeaderConfig | None = None,
    sheet_header_configs: Mapping[str, HeaderConfig] | None = None,
    sample_limit: int = DEFAULT_SAMPLE_LIMIT,
) -> WorkbookSchema:
    """Extract a workbook-wide schema from an already opened source."""

    if sample_limit < 1:
        raise ValueError("sample_limit must be at least 1")
    default_header_config = header_config or HeaderConfig()
    formula_workbook = source.workbook_formulas
    value_workbook = source.workbook_values
    value_sheets = {sheet.title: sheet for sheet in value_workbook.worksheets}
    worksheets = list(formula_workbook.worksheets)

    configured: dict[str, HeaderConfig] = {}
    if sheet_header_configs:
        for sheet_name, config in sheet_header_configs.items():
            key = sheet_name.strip().casefold()
            if key in configured:
                raise WorkbookStructureError(
                    f"Header configuration for worksheet '{sheet_name}' is "
                    "provided more than once with different casing.",
                    details={"sheet": sheet_name},
                )
            configured[key] = config
        known = {worksheet.title.casefold() for worksheet in worksheets}
        unknown = sorted(
            key for key in configured if key not in known
        )
        if unknown:
            raise WorkbookStructureError(
                "Header configuration refers to unknown worksheet(s): "
                + ", ".join(unknown),
                details={
                    "unknown_sheets": unknown,
                    "worksheets": [worksheet.title for worksheet in worksheets],
                },
            )

    warnings: list[SchemaWarning] = []
    chart_sheets = list(formula_workbook.chartsheets)
    if chart_sheets:
        warnings.append(
            SchemaWarning(
                code="chart-sheet-skipped",
                message=(
                    "Chart sheet(s) are not worksheets and were skipped: "
                    + ", ".join(sheet.title for sheet in chart_sheets)
                ),
                severity=Severity.INFO,
            )
        )
    if not worksheets:
        warnings.append(
            SchemaWarning(
                code="no-worksheets",
                message="The workbook contains no worksheets.",
                severity=Severity.ERROR,
            )
        )

    sheets: list[SheetMeta] = []
    for index, worksheet in enumerate(worksheets):
        value_worksheet = value_sheets.get(worksheet.title)
        if value_worksheet is None:
            raise WorkbookStructureError(
                f"The cached-value view is missing worksheet '{worksheet.title}'.",
                details={"sheet": worksheet.title},
            )
        sheet_config = configured.get(
            worksheet.title.casefold(),
            default_header_config,
        )
        sheets.append(
            extract_sheet_schema(
                worksheet,
                value_worksheet,
                name=worksheet.title,
                index=index,
                header_config=sheet_config,
                sample_limit=sample_limit,
            )
        )

    is_reliable = all(sheet.is_reliable for sheet in sheets) and not any(
        warning.severity is Severity.ERROR for warning in warnings
    )
    return WorkbookSchema(
        workbook_id=source.workbook_id,
        workbook_hash=source.sha256,
        path=str(source.path),
        sheets=tuple(sheets),
        header_config=default_header_config,
        schema_warnings=tuple(warnings),
        is_reliable=is_reliable,
    )


def load_workbook_schema(
    path: str,
    *,
    header_config: HeaderConfig | None = None,
    sheet_header_configs: Mapping[str, HeaderConfig] | None = None,
    sample_limit: int = DEFAULT_SAMPLE_LIMIT,
    config: AppConfig | None = None,
) -> WorkbookSchema:
    """Open a bounded workbook, extract its schema and close it again."""

    with open_workbook_source(path, config=config) as source:
        return extract_workbook_schema(
            source,
            header_config=header_config,
            sheet_header_configs=sheet_header_configs,
            sample_limit=sample_limit,
        )
